using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Spreadsheet;
using PainTrax.Web.Helper;
using PainTrax.Web.ViewModel;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace PainTrax.Web.Services.Report
{
    public class ReportHelperKDVPC : IReportHelper
    {
        public string GetDisabilityStatement(AIIntakeFormModel data)
        {
            string pct = data.degree ?? "";

            string isNotWorking = (data.IsWorking == "Yes") ? "working" : "not working";
            string isPartially = (data.YesWork == "Parttime") ? "part-time" : "full-time";

            if (isNotWorking == "not working")
                isPartially = "";

            return $"{pct}% - temporarily partially disabled - The patient is currently {isNotWorking} {isPartially}.";
        }

        public string GetHistory(AIIntakeFormModel model)
        {
            // 1. Basic Info
            string genderStr = model.Gender?.ToLower() == "male" ? "male" : "female";
            string handedStr = model.DominantHand == "right-handed" ? "right-handed" : "left-handed";
            string restrainedStr = model.SeatBelt == "Yes" ? "restrained" : "unrestrained";

            // 2. Accident Type Logic
            string accidentTypeStr = (model.InjuryType == "WC") ? "work-related accident" : "motor vehicle accident";
            string doaStr = model.DOA ?? "____";

            // 3. Collision Type (Join array)
            string collisionStr = model.PatientAccidentType != null ? string.Join("/", model.PatientAccidentType) : "____";

            // 4. Airbags and EMS
            string airbagStr = model.Airbagsdeployed == "Yes" ? "deployed" : "did not deploy";
            string emsStr = model.EMS == "Yes" ? "arrived" : "did not arrive";

            // 5. LOC and Bruises
            string locBruiseNarrative = "";
            if (model.LOC == "Yes")
            {
                locBruiseNarrative = $"The patient reports loss of consciousness ({model.OtherLOC}) and bruises ({model.OtherBruises ?? " noted"}).";
            }
            else
            {
                locBruiseNarrative = "The patient denies loss of consciousness.";
            }

            // 6. Complaints (Skeletal injuries)
            var allComplaints = new List<string>();
            if (model.Complaints != null) allComplaints.AddRange(model.Complaints);
            if (!string.IsNullOrEmpty(model.OtherBodyPart)) allComplaints.Add(model.OtherBodyPart);
            string injuriesStr = allComplaints.Count > 0 ? string.Join(", ", allComplaints) : "________";

            // 7. Hospital Logic
            string hospitalNarrative = "";
            if (model.Hospital == "Yes")
            {
                hospitalNarrative = $"The patient was taken on an emergent basis to {model.hospitalname} Hospital where the patient was treated and released.";
            }
            else
            {
                hospitalNarrative = "The patient did not go to any hospital that same day.";
            }

            // Final String Assembly
            return $"The patient is a {model.Age}-year-old {handedStr} {genderStr}, " +
                   $"who was the {restrainedStr} {string.Join(", ", model.PatientAccidentType)} of a vehicle that was involved in a {accidentTypeStr} on {doaStr}. " +
                   $"The patient's vehicle was impacted on the {collisionStr}. " +
                   $"The airbags {airbagStr}. The EMS {emsStr} on the scene. " +
                   $"{locBruiseNarrative} The patient sustained multiple skeletal injuries including injury to {injuriesStr}. " +
                   $"{hospitalNarrative} The patient has been undergoing physical therapy for the past ___ weeks/months. " +
                   $"My evaluation is limited to {injuriesStr} injury sustained in the accident of {doaStr}.";
        }

        public string GenerateCervicalSpineReport(AIIntakeFormModel model)
        {
            var report = new StringBuilder("CERVICAL SPINE: ");

            // 1. Pain and Stiffness
            string stiffnessText = model.NeckStiffness.Contains("Stiffness") ? "pain and stiffness" : "pain";
            report.Append($"The patient complains of {stiffnessText} in the neck region. ");

            // 2. Radiation
            if (!string.IsNullOrEmpty(model.NeckRadiatesTo) || model.NeckRadiates.Any())
            {
                string side = model.NeckRadiatesTo ?? "";
                if (side == "Bilateral") side = "bilateral";

                string radiationAreas = model.NeckRadiates.Any()
                    ? string.Join(", ", model.NeckRadiates).ToLower()
                    : "areas";

                report.Append($"The pain radiates from the neck to {side} {radiationAreas} ");
            }

            // 3. Associated Symptoms
            if (model.NeckAssociated.Any())
            {
                string associated = string.Join(", ", model.NeckAssociated).ToLower();
                // Replace last comma with 'and' for better grammar
                int lastComma = associated.LastIndexOf(',');
                if (lastComma != -1)
                    associated = associated.Remove(lastComma, 1).Insert(lastComma, " and");

                report.Append($"and associated with {associated}. ");
            }

            // 4. Difficulties (Turning/Gripping)
            var difficulties = new List<string>();
            if (model.NeckStiffness.Contains("Diff turning") || model.NeckStiffness.Contains("rotating head"))
                difficulties.Add("turning/rotating the head");
            if (model.NeckStiffness.Contains("Diff gripping hand"))
                difficulties.Add("gripping objects");

            if (difficulties.Any())
            {
                report.Append($"The patient has difficulty {string.Join(" and ", difficulties)}. ");
            }

            // 5. PT Improvement
            if (!string.IsNullOrEmpty(model.NeckSustainedStiffness))
            {
                report.Append($"{model.NeckSustainedStiffness}. ");
            }

            // 6. Worsening/Improving Factors (Optional based on your UI)
            if (model.NeckWorsens.Any())
                report.Append($"Symptoms are worsened by {string.Join(", ", model.NeckWorsens).ToLower()}. ");

            // 7. Pain Score
            report.Append($"Pain score is {model.NeckPain ?? "0"}/10.");

            return report.ToString();
        }

        public string GetDiagnosis(string html)
        {
            // 1. Extract the text inside each <li> tag
            var matches = Regex.Matches(html, @"<li>(.*?)</li>", RegexOptions.IgnoreCase);

            // 2. Add the number and a space to each item
            var lines = matches.Cast<Match>()
                .Select((m, index) => $"{index + 1}. {m.Groups[1].Value.Trim()}");

            // 3. Join them using a NewLine character so each starts on a new line
            return string.Join(Environment.NewLine, lines);
        }

        public string GetPalpation(dynamic model)
        {
            // 1. Tenderness Logic
            // Handles: No/mild/moderate/severe ... bilaterally/right/left
            string palpationSeverity = model.Palpation ?? "No";
            string palpationSide = model.Palpationtenderness ?? "";

            string tendernessPart = $"{palpationSeverity} tenderness to palpation of the midline and paraspinal muscles {palpationSide}".Trim();

            // 2. Trigger Points Logic (Checkboxes)
            // Joins multiple selected items with a comma
            string triggerPointsText = "none";
            if (model.PETriggerCervical != null && model.PETriggerCervical.Count > 0)
            {
                triggerPointsText = string.Join(", ", model.PETriggerCervical);
            }

            string triggerPart = $"Trigger points noted in {triggerPointsText}";

            // 3. Muscle Spasm Logic
            // Handles: none/mild/moderate/severe ... bilaterally/right/left
            string spasmSeverity = model.PEMuscleCervical ?? "none";
            string spasmSide = (spasmSeverity == "none") ? "" : (model.PEMuscleCervicalSide ?? "");

            string spasmPart = $"Muscle spasms are {spasmSeverity} {spasmSide}".Trim();

            // Combine all parts into the final paragraph
            return $"{tendernessPart}. {triggerPart}. {spasmPart}.";
        }
        public string GenerateSocialHistory(AIIntakeFormModel modal)
        {
            var parts = new List<string>();
            var denials = new List<string>();

            // 1. Smoking
            if (string.Equals(modal.Smoke, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                parts.Add(!string.IsNullOrWhiteSpace(modal.PPD)
                    ? $"The patient is a smoker ({modal.PPD.Trim()} PPD)."
                    : "The patient is a smoker.");
            }
            else
            {
                denials.Add("smoking");
            }

            // 2. Alcohol
            // Since the HTML 'Y' radio button value is "The patient drinks alcohol occasionally."
            if (!string.IsNullOrWhiteSpace(modal.Alcohol) &&
                modal.Alcohol.Contains("drinks alcohol", StringComparison.OrdinalIgnoreCase) &&
                !modal.Alcohol.Contains("does not", StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrWhiteSpace(modal.txtAlcohol))
                {
                    parts.Add($"The patient {modal.txtAlcohol.Trim()} drinks alcohol occasionally.");
                }
                else
                {
                    parts.Add("The patient drinks alcohol occasionally.");
                }
            }
            else
            {
                denials.Add("drinking");
            }

            // 3. Recreational Drugs
            if (string.Equals(modal.OtherDrugs, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                parts.Add(!string.IsNullOrWhiteSpace(modal.OtherDrugsTxt)
                    ? $"The patient uses recreational drugs ({modal.OtherDrugsTxt.Trim()})."
                    : "The patient uses recreational drugs.");
            }
            else
            {
                denials.Add("drugs");
            }

            // Combine denials based on selection
            if (denials.Count == 1)
            {
                parts.Add($"The patient denies {denials[0]}.");
            }
            else if (denials.Count == 2)
            {
                parts.Add($"The patient denies {denials[0]} or {denials[1]}.");
            }
            else if (denials.Count == 3)
            {
                parts.Add($"The patient denies {denials[0]}, {denials[1]} or {denials[2]}.");
            }

            return string.Join(" ", parts);
        }

        public string GenerateJob(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var activities = new List<string>();

            // 1. Standard hour-based activities
            AddHourActivity(activities, model.JobSitting, "sitting");
            AddHourActivity(activities, model.JobStanding, "standing");
            AddHourActivity(activities, model.JobDriving, "driving");
            AddHourActivity(activities, model.JobBending, "bending");
            AddHourActivity(activities, model.WalkHr, "walking");
            AddHourActivity(activities, model.JobKneeling, "kneeling");
            AddHourActivity(activities, model.KneelHr, "stooping");
            AddHourActivity(activities, model.JobCrouching, "crouching");

            // 2. Lifting (handles hours, weight checkboxes, or both)
            string liftingPart = BuildLiftingText(model.JobLifting, model.LiftingWeight);
            if (!string.IsNullOrEmpty(liftingPart))
            {
                activities.Add(liftingPart);
            }

            // 3. Optional reaching radio buttons (included only when "Yes")
            if (string.Equals(model.ReachOverhead, "Yes", StringComparison.OrdinalIgnoreCase))
                activities.Add("reaching overhead");

            if (string.Equals(model.ReachBelowWaist, "Yes", StringComparison.OrdinalIgnoreCase))
                activities.Add("reaching below waist");

            if (activities.Count == 0)
                return string.Empty;

            // 4. Join items naturally: "A, B, C and D."
            string joinedActivities = JoinWithCommaAnd(activities);
            return $"Patient's job activities included {joinedActivities}.";
        }
        private void AddHourActivity(List<string> list, string hoursValue, string activityName)
        {
            if (IsValidHourValue(hoursValue))
            {
                string val = hoursValue.Trim();
                string unit = val == "1" ? "hour" : "hours";
                list.Add($"{val} {unit} of {activityName}");
            }
        }
        private string BuildLiftingText(string liftingHours, List<string> weights)
        {
            bool hasHours = IsValidHourValue(liftingHours);
            var validWeights = weights?
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim())
                .ToList() ?? new List<string>();

            if (!hasHours && validWeights.Count == 0)
                return string.Empty;

            string text = string.Empty;

            if (hasHours)
            {
                string val = liftingHours.Trim();
                string unit = val == "1" ? "hour" : "hours";
                text = $"{val} {unit} of lifting";
            }
            else
            {
                text = "lifting";
            }

            if (validWeights.Count > 0)
            {
                text += $" {JoinWithCommaAnd(validWeights)} pounds";
            }

            return text;
        }
        private bool IsValidHourValue(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return false;
            string trimmed = value.Trim();
            return trimmed != "0" && trimmed != "0.0";
        }

        private string JoinWithCommaAnd(List<string> items)
        {
            if (items.Count == 1) return items[0];
            if (items.Count == 2) return $"{items[0]} and {items[1]}";

            return string.Join(", ", items.Take(items.Count - 1)) + " and " + items.Last();
        }
        public string GenerateInjectionFUNote(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var parts = new List<string>();

            // 1. StatusPost
            if (!string.IsNullOrWhiteSpace(model.StatusPost))
            {
                parts.Add(FormatSentence($"The patient is status post {model.StatusPost}"));
            }

            // 2. Reported (%) & SymptomsImprov (duration)
            if (!string.IsNullOrWhiteSpace(model.Reported) || !string.IsNullOrWhiteSpace(model.SymptomsImprov))
            {
                var sb = new StringBuilder("Patient reports");
                if (!string.IsNullOrWhiteSpace(model.Reported))
                    sb.Append($" {model.Reported.Trim()}%");

                sb.Append(" symptom improvement");

                if (!string.IsNullOrWhiteSpace(model.SymptomsImprov))
                    sb.Append($" for {model.SymptomsImprov.Trim()}");

                parts.Add(FormatSentence(sb.ToString()));
            }

            // 3. InjectionSymptomsBaseline ("have" / "have not")
            if (!string.IsNullOrWhiteSpace(model.InjectionSymptomsBaseline))
            {
                parts.Add($"Patient symptoms {model.InjectionSymptomsBaseline.Trim()} returned to baseline.");
            }

            // 4. Optional "During" period prefix
            var duringPrefix = !string.IsNullOrWhiteSpace(model.During)
                ? $"During that {model.During.Trim()} period patient reported: "
                : string.Empty;

            // 5. Radicularsymptoms + RadicularPecentage + RadicularSys
            var radicularSymptoms = model.Radicularsymptoms?
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim().TrimEnd('.'))
                .ToList() ?? new List<string>();

            var radicularPercentages = model.RadicularPecentage?
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim())
                .ToList() ?? new List<string>();

            if (radicularSymptoms.Any())
            {
                var sb = new StringBuilder();
                if (!string.IsNullOrEmpty(duringPrefix))
                {
                    sb.Append(duringPrefix);
                    duringPrefix = string.Empty;
                }

                sb.Append(string.Join(", ", radicularSymptoms));

                if (radicularPercentages.Any() && !string.IsNullOrWhiteSpace(model.RadicularSys))
                {
                    sb.Append($" {string.Join(" ", radicularPercentages)} {model.RadicularSys.Trim()}%");
                }

                parts.Add(FormatSentence(sb.ToString()));
            }

            // 6. VASpainscores + VASPecentage + txtVASPecentage
            var vasPainScores = model.VASpainscores?
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim().TrimEnd('.'))
                .ToList() ?? new List<string>();

            var vasPercentages = model.VASPecentage?
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim())
                .ToList() ?? new List<string>();

            if (vasPainScores.Any())
            {
                var sb = new StringBuilder();
                if (!string.IsNullOrEmpty(duringPrefix))
                {
                    sb.Append(duringPrefix);
                    duringPrefix = string.Empty;
                }

                sb.Append(string.Join(", ", vasPainScores));

                if (vasPercentages.Any() && !string.IsNullOrWhiteSpace(model.txtVASPecentage))
                {
                    sb.Append($" {string.Join(" ", vasPercentages)} {model.txtVASPecentage.Trim()}%");
                }

                parts.Add(FormatSentence(sb.ToString()));
            }

            // 7. PostInjection checkboxes (clinical items)
            var postInjectionList = model.PostInjection ?? new List<string>();

            foreach (var item in postInjectionList.Where(x => !string.IsNullOrWhiteSpace(x) && !TherapyTypes.Contains(x.Trim())))
            {
                var text = !string.IsNullOrEmpty(duringPrefix)
                    ? $"{duringPrefix}{item.Trim()}"
                    : item.Trim();

                duringPrefix = string.Empty;
                parts.Add(FormatSentence(text));
            }

            // 8. PostInjectionOther (textarea)
            if (!string.IsNullOrWhiteSpace(model.PostInjectionOther))
            {
                parts.Add(FormatSentence(model.PostInjectionOther));
            }

            // 9. PT / Chiro / Acupuncture + PatientDoing
            var therapies = postInjectionList
                .Where(x => !string.IsNullOrWhiteSpace(x) && TherapyTypes.Contains(x.Trim()))
                .Select(x => x.Trim())
                .ToList();

            if (therapies.Any() || !string.IsNullOrWhiteSpace(model.PatientDoing))
            {
                var sb = new StringBuilder("The patient is doing");

                if (therapies.Any())
                    sb.Append($" {string.Join("/", therapies)}");

                if (!string.IsNullOrWhiteSpace(model.PatientDoing))
                    sb.Append($" {model.PatientDoing.Trim()}x a week");

                parts.Add(FormatSentence(sb.ToString()));
            }

            return string.Join(" ", parts);
        }
        private readonly HashSet<string> TherapyTypes = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "PT", "Chiro", "Acupuncture"
        };
        private string FormatSentence(string text)
        {
            text = text.Trim();
            return text.EndsWith(".") || text.EndsWith("!") || text.EndsWith("?")
                ? text
                : $"{text}.";
        }

        public string GenerateNormalFUNote(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var parts = new List<string>();

            // 1. StatusPostNormal
            if (!string.IsNullOrWhiteSpace(model.StatusPostNormal))
            {
                parts.Add(FormatSentence($"The patient is status post {model.StatusPostNormal}"));
            }

            // 2. SymptomPercent & SymptomImprovementFor
            if (!string.IsNullOrWhiteSpace(model.SymptomPercent) || !string.IsNullOrWhiteSpace(model.SymptomImprovementFor))
            {
                var sb = new StringBuilder("Patient reports");
                if (!string.IsNullOrWhiteSpace(model.SymptomPercent))
                    sb.Append($" {model.SymptomPercent.Trim()}%");

                sb.Append(" symptom improvement");

                if (!string.IsNullOrWhiteSpace(model.SymptomImprovementFor))
                    sb.Append($" for {model.SymptomImprovementFor.Trim()}");

                parts.Add(FormatSentence(sb.ToString()));
            }

            // 3. SymptomsBaseline ("have" / "have not")
            if (!string.IsNullOrWhiteSpace(model.SymptomsBaseline))
            {
                parts.Add($"Patient symptoms {model.SymptomsBaseline.Trim()} returned to baseline.");
            }

            // 4. RadicularStatus ("improved" / "unchanged")
            if (!string.IsNullOrWhiteSpace(model.RadicularStatus))
            {
                var status = model.RadicularStatus.Trim();
                var radicularSentence = status.Equals("improved", StringComparison.OrdinalIgnoreCase)
                    ? "Patient reports radicular symptoms have improved."
                    : status.Equals("unchanged", StringComparison.OrdinalIgnoreCase)
                        ? "Patient reports radicular symptoms are unchanged."
                        : $"Patient reports radicular symptoms {status}.";

                parts.Add(radicularSentence);
            }

            // 5. NormalFUCheck checkboxes (uses exact model values)
            if (model.NormalFUCheck != null)
            {
                foreach (var item in model.NormalFUCheck.Where(x => !string.IsNullOrWhiteSpace(x)))
                {
                    parts.Add(FormatSentence(item));
                }
            }

            // 6. TherapyType + TherapyFreq (only added if selected/entered)
            var therapies = model.TherapyType?
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim())
                .ToList() ?? new List<string>();

            if (therapies.Any() || !string.IsNullOrWhiteSpace(model.TherapyFreq))
            {
                var sb = new StringBuilder("The patient is doing");

                if (therapies.Any())
                    sb.Append($" {string.Join("/", therapies)}");

                if (!string.IsNullOrWhiteSpace(model.TherapyFreq))
                    sb.Append($" {model.TherapyFreq.Trim()}x/week");

                parts.Add(FormatSentence(sb.ToString()));
            }

            // 7. NormalFUOther (textarea)
            if (!string.IsNullOrWhiteSpace(model.NormalFUOther))
            {
                parts.Add(FormatSentence(model.NormalFUOther));
            }

            return string.Join(" ", parts);
        }
        public string NeckCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.NeckPain);
            var symptoms = modal.NeckSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of neck pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.NeckPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Radiates To
            var radiatesParts = BuildRadiatingLocations(modal.NeckRadiatesTo, modal.NeckRadiates, modal.NeckRadiatesOther);
            if (radiatesParts.Any())
            {
                sentences.Add($"The neck pain radiates to {JoinWithAnd(radiatesParts)}.");
            }

            // 3. Associated With
            var assocSymptoms = modal.NeckAssociated
                .Where(x => !string.IsNullOrWhiteSpace(x) && AssociatedSymptomKeywords.Contains(x.Trim()))
                .Select(x => x.Trim().Equals("tingling to", StringComparison.OrdinalIgnoreCase)
                    ? "tingling"
                    : x.Trim().ToLowerInvariant())
                .ToList();

            var assocLocations = modal.NeckAssociated
                .Where(x => !string.IsNullOrWhiteSpace(x) && !AssociatedSymptomKeywords.Contains(x.Trim()))
                .Select(x => PluralizeIfBilateral(x.Trim().ToLowerInvariant(), modal.NeckAssociatedTo))
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.NeckAssociatedOther))
            {
                assocLocations.Add(modal.NeckAssociatedOther.Trim());
            }

            if (assocSymptoms.Any() || assocLocations.Any())
            {
                var sb = new StringBuilder("Neck pain is associated with ");

                if (assocSymptoms.Any())
                {
                    sb.Append(JoinWithAnd(assocSymptoms));
                }

                if (assocLocations.Any())
                {
                    if (assocSymptoms.Any())
                    {
                        sb.Append(" to the ");
                    }

                    if (!string.IsNullOrWhiteSpace(modal.NeckAssociatedTo))
                    {
                        sb.Append($"{modal.NeckAssociatedTo.Trim().ToLowerInvariant()} ");
                    }

                    sb.Append(JoinWithAnd(assocLocations));
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 4. Worsens With
            var worsens = modal.NeckWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Neck pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 5. Improves With (optional if selected)
            var improves = modal.NeckImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.NeckImprovesOther))
            {
                improves.Add(modal.NeckImprovesOther.Trim());
            }

            if (improves.Any())
            {
                sentences.Add($"Neck pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }
        public string MidbackCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.MbPain);
            var symptoms = modal.MbSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of mid back pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.MbPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.MbWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.MbWorse))
            {
                worsens.Add(modal.MbWorse.Trim().TrimEnd('.'));
            }

            if (worsens.Any())
            {
                sentences.Add($"Mid back pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.MbImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.MbImprovesOther))
            {
                improves.Add(modal.MbImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Mid back pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }
        private static List<string> BuildRadiatingLocations(string? side, List<string> bodyParts, string? other)
        {
            var result = new List<string>();
            string sidePrefix = string.IsNullOrWhiteSpace(side) ? string.Empty : side.Trim().ToLowerInvariant();

            foreach (var part in bodyParts.Where(p => !string.IsNullOrWhiteSpace(p)))
            {
                string formattedPart = PluralizeIfBilateral(part.Trim().ToLowerInvariant(), side);
                result.Add(string.IsNullOrEmpty(sidePrefix)
                    ? formattedPart
                    : $"{sidePrefix} {formattedPart}");
            }

            if (!string.IsNullOrWhiteSpace(other))
            {
                result.Add(other.Trim());
            }

            return result;
        }

        private static string PluralizeIfBilateral(string bodyPart, string? side)
        {
            if (!string.Equals(side?.Trim(), "Bilateral", StringComparison.OrdinalIgnoreCase))
            {
                return bodyPart;
            }

            return bodyPart switch
            {
                "shoulder" => "shoulders",
                "arm" => "arms",
                "forearm" => "forearms",
                "hand" => "hands",
                "wrist" => "wrists",
                "buttock" => "buttocks",
                "hip" => "hips",
                "thigh" => "thighs",
                "knee" => "knees",
                "leg" => "legs",
                "ankle" => "ankles",
                "foot" => "feet",
                _ => bodyPart // "scapulae" and "fingers" are already plural
            };
        }

        private static string JoinWithAnd(IList<string> items)
        {
            return items.Count switch
            {
                0 => string.Empty,
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join(", ", items.Take(items.Count - 1))} and {items[^1]}"
            };
        }
    
        // Known symptom values inside NeckAssociated (separates them from body locations)
        private static readonly HashSet<string> AssociatedSymptomKeywords = new(StringComparer.OrdinalIgnoreCase)
        {
            "numbness", "tingling", "tingling to", "burning sensation"
        };

        #region Lowback

        public string LowBackCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LBPain);
            var symptoms = modal.LBSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of lower back pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LBPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Radiates To
            var radiatesParts = BuildRadiatingLocationsLB(modal.LBRadiatesTo, modal.LBRadiates, modal.LBRadiatesOther);
            if (radiatesParts.Any())
            {
                sentences.Add($"The lower back pain radiates to {JoinWithAnd(radiatesParts)}.");
            }

            // 3. Associated With
            var assocSymptoms = modal.LBAssociated
                .Where(x => !string.IsNullOrWhiteSpace(x) && AssociatedSymptomKeywords.Contains(x.Trim()))
                .Select(x => x.Trim().Equals("tingling to", StringComparison.OrdinalIgnoreCase)
                    ? "tingling"
                    : x.Trim().ToLowerInvariant())
                .ToList();

            var assocLocations = modal.LBAssociated
                .Where(x => !string.IsNullOrWhiteSpace(x) && !AssociatedSymptomKeywords.Contains(x.Trim()))
                .Select(x => PluralizeIfBilateral(x.Trim().ToLowerInvariant(), modal.LBAssociatedTo))
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.LBAssociatedOther))
            {
                assocLocations.Add(modal.LBAssociatedOther.Trim().TrimEnd('.'));
            }

            if (assocSymptoms.Any() || assocLocations.Any())
            {
                var sb = new StringBuilder("Lower back pain is associated with ");

                if (assocSymptoms.Any())
                {
                    sb.Append(JoinWithAnd(assocSymptoms));
                }

                if (assocLocations.Any())
                {
                    if (assocSymptoms.Any())
                    {
                        sb.Append(" to the ");
                    }

                    if (!string.IsNullOrWhiteSpace(modal.LBAssociatedTo))
                    {
                        sb.Append($"{modal.LBAssociatedTo.Trim().ToLowerInvariant()} ");
                    }

                    sb.Append(JoinWithAnd(assocLocations));
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 4. Worsens With
            var worsens = modal.LBWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.LBWorse))
            {
                worsens.Add(modal.LBWorse.Trim().TrimEnd('.'));
            }

            if (worsens.Any())
            {
                sentences.Add($"Lower back pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 5. Improves With
            var improves = modal.LBImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.LBImprovesOther))
            {
                improves.Add(modal.LBImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Lower back pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }
        private static List<string> BuildRadiatingLocationsLB(string? side, List<string> bodyParts, string? other)
        {
            var result = new List<string>();
            string sidePrefix = string.IsNullOrWhiteSpace(side) ? string.Empty : side.Trim().ToLowerInvariant();

            foreach (var part in bodyParts.Where(p => !string.IsNullOrWhiteSpace(p)))
            {
                string formattedPart = PluralizeIfBilateral(part.Trim().ToLowerInvariant(), side);
                result.Add(string.IsNullOrEmpty(sidePrefix)
                    ? formattedPart
                    : $"{sidePrefix} {formattedPart}");
            }

            if (!string.IsNullOrWhiteSpace(other))
            {
                result.Add(other.Trim().TrimEnd('.'));
            }

            return result;
        }
        private string PluralizeLowerBodyPart(string part, string laterality = null)
        {
            if (string.IsNullOrWhiteSpace(part)) return part;

            bool isBilateral = string.Equals(laterality?.Trim(), "bilateral", StringComparison.OrdinalIgnoreCase);

            switch (part.Trim().TrimEnd('.').ToLower())
            {
                case "hip":
                    return isBilateral ? "Hips" : "Hip";

                case "thigh":
                    return isBilateral ? "Thighs" : "Thigh";

                case "knee":
                    return isBilateral ? "Knees" : "Knee";

                case "leg":
                    return isBilateral ? "Legs" : "Leg";

                case "ankle":
                    return isBilateral ? "Ankles" : "Ankle";

                case "foot":
                case "feet":
                    return isBilateral ? "Feet" : "Foot";

                case "toe":
                case "toes":
                    return isBilateral ? "Toes" : "Toe";

                default:
                    return part;
            }
        }


        #endregion

        #region Shoulder
        public string RightShoulderCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RShPain);
            var symptoms = modal.RShSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right shoulder pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RShPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.RShWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Right shoulder pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.RSHImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.RSHImprovesOther))
            {
                improves.Add(modal.RSHImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Right shoulder pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftShoulderCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LShPain);
            var symptoms = modal.LShSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left shoulder pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LShPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.LShWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Left shoulder pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.LSHImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.LSHImprovesOther))
            {
                improves.Add(modal.LSHImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Left shoulder pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }
        #endregion

        #region Knee
        public string RightKneeCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RKnPain);
            var symptoms = modal.RKnSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right knee pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RKnPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.RKnWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Right knee pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.RKNImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.RKNImprovesOther))
            {
                improves.Add(modal.RKNImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Right knee pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftKneeCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LKnPain);
            var symptoms = modal.LKnSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left knee pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LKnPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.LKnWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Left knee pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.LKNImproves
                .Where(i => !string.IsNullOrWhiteSpace(i) && !i.Equals("Others", StringComparison.OrdinalIgnoreCase))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (!string.IsNullOrWhiteSpace(modal.LKNImprovesOther))
            {
                improves.Add(modal.LKNImprovesOther.Trim().TrimEnd('.'));
            }

            if (improves.Any())
            {
                sentences.Add($"Left knee pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        #region Knee Helper Methods

        private string NormalizeKneeWorseningTerm(string term)
        {
            if (string.IsNullOrWhiteSpace(term)) return string.Empty;

            term = term.Trim().TrimEnd('.').ToLower();

            switch (term)
            {
                case "climb stairs":
                    return "climbing stairs";
                case "get up from chair":
                    return "getting up from chair";
                case "get out of car":
                    return "getting out of car";
                default:
                    return term;
            }
        }

        private string NormalizeKneeImprovementTerm(string term)
        {
            if (string.IsNullOrWhiteSpace(term)) return string.Empty;

            term = term.Trim().TrimEnd('.').ToLower();

            switch (term)
            {
                case "sleep":
                    return "sleeping";
                default:
                    return term;
            }
        }

        #endregion
        #endregion

        #region Ankle
        public string RightAnkleCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RAnkPain);
            var symptoms = modal.RAnkSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right ankle pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RAnkPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Ankle Locations
            var specialLocations = modal.RAnkPainSpecial
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x =>
                {
                    string trimmed = x.Trim();
                    return trimmed.Equals("achilles tendon", StringComparison.OrdinalIgnoreCase)
                        ? "Achilles tendon"
                        : trimmed.ToLowerInvariant();
                })
                .ToList();

            if (specialLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specialLocations)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftAnkleCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LAnkPain);
            var symptoms = modal.LAnkSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left ankle pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LAnkPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Ankle Locations
            var specialLocations = modal.LAnkPainSpecial
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x =>
                {
                    string trimmed = x.Trim();
                    return trimmed.Equals("achilles tendon", StringComparison.OrdinalIgnoreCase)
                        ? "Achilles tendon"
                        : trimmed.ToLowerInvariant();
                })
                .ToList();

            if (specialLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specialLocations)}.");
            }

            return string.Join(" ", sentences);
        }
        #endregion

        #region Elbow

        public string RightElbowCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RElPain);
            var symptoms = modal.RElSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right elbow pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RElPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Elbow Locations
            var specificLocations = modal.RElcomplains
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x =>
                {
                    string trimmed = x.Trim().ToLowerInvariant();
                    return trimmed == "epicondyle" ? "medial epicondyle" : trimmed;
                })
                .ToList();

            if (specificLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specificLocations)}.");
            }

            // 3. Worsens With
            var worsens = modal.RElWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Right elbow pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 4. Improves With
            var improves = modal.RElImproves
                .Where(i => !string.IsNullOrWhiteSpace(i))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (improves.Any())
            {
                sentences.Add($"Right elbow pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftElbowCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LElPain);
            var symptoms = modal.LElSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left elbow pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LElPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Elbow Locations
            var specificLocations = modal.LElcomplains
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x =>
                {
                    string trimmed = x.Trim().ToLowerInvariant();
                    return trimmed == "epicondyle" ? "medial epicondyle" : trimmed;
                })
                .ToList();

            if (specificLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specificLocations)}.");
            }

            // 3. Worsens With
            var worsens = modal.LElWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Left elbow pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 4. Improves With
            var improves = modal.LElImproves
                .Where(i => !string.IsNullOrWhiteSpace(i))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (improves.Any())
            {
                sentences.Add($"Left elbow pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        #endregion

        #region Hip
        public string RightHipCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RHipPain);
            var symptoms = modal.RHipSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right hip pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RHipPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.RHipWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Right hip pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.RHipImproves
                .Where(i => !string.IsNullOrWhiteSpace(i))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (improves.Any())
            {
                sentences.Add($"Right hip pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftHipCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LHipPain);
            var symptoms = modal.LHipSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left hip pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LHipPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Worsens With
            var worsens = modal.LHipWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Left hip pain is worsened with {JoinWithAnd(worsens)}.");
            }

            // 3. Improves With
            var improves = modal.LHipImproves
                .Where(i => !string.IsNullOrWhiteSpace(i))
                .Select(i => i.Trim().ToLowerInvariant())
                .ToList();

            if (improves.Any())
            {
                sentences.Add($"Left hip pain improves with {JoinWithAnd(improves)}.");
            }

            return string.Join(" ", sentences);
        }
        #endregion

        #region Wrist
        public string RightWristCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.RWristPain);
            var symptoms = modal.RWristSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of right wrist pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.RWristPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Wrist Locations
            var specificLocations = modal.RWristcomplains
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim().ToLowerInvariant())
                .ToList();

            if (specificLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specificLocations)}.");
            }

            // 3. Worsens With
            var worsens = modal.RWristWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Right wrist pain is worsened with {JoinWithAnd(worsens)}.");
            }

            return string.Join(" ", sentences);
        }

        public string LeftWristCC(AIIntakeFormModel modal)
        {
            var sentences = new List<string>();

            // 1. Pain Score & Symptoms
            bool hasPain = !string.IsNullOrWhiteSpace(modal.LWristPain);
            var symptoms = modal.LWristSymptoms
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().ToLowerInvariant())
                .ToList();

            if (hasPain || symptoms.Any())
            {
                var sb = new StringBuilder("The patient complains of left wrist pain");

                if (hasPain)
                {
                    sb.Append($" that is {modal.LWristPain.Trim()}/10, with 10 being the worst");
                }

                if (symptoms.Any())
                {
                    sb.Append(hasPain ? ", which is " : " that is ");
                    sb.Append($"{JoinWithAnd(symptoms)} in nature");
                }

                sb.Append(".");
                sentences.Add(sb.ToString());
            }

            // 2. Specific Wrist Locations
            var specificLocations = modal.LWristcomplains
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x.Trim().ToLowerInvariant())
                .ToList();

            if (specificLocations.Any())
            {
                sentences.Add($"The patient complains of pain specifically at the {JoinWithAnd(specificLocations)}.");
            }

            // 3. Worsens With
            var worsens = modal.LWristWorsens
                .Where(w => !string.IsNullOrWhiteSpace(w))
                .Select(w => w.Trim().TrimEnd('.').ToLowerInvariant())
                .ToList();

            if (worsens.Any())
            {
                sentences.Add($"Left wrist pain is worsened with {JoinWithAnd(worsens)}.");
            }

            return string.Join(" ", sentences);
        }
        #endregion
        #region PE

        private string GenerateNeckExamSentence(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var sentences = new List<string>();

            // --- 1. Tenderness & Spasms Sentence ---
            var tendernessParts = new List<string>();

            // Format Levels (e.g., "C3/4, C4/5 levels")
            string levelsText = (model.NeckTendernessOptions != null && model.NeckTendernessOptions.Any())
                ? string.Join(", ", model.NeckTendernessOptions.Select(x => x.Trim())) + " levels"
                : "cervical levels";

            // Format Position ("bilateral" -> "bilaterally", "left" -> "on the left", "right" -> "on the right")
            string positionText = "";
            if (!string.IsNullOrWhiteSpace(model.NeckTendernessPosition))
            {
                string pos = model.NeckTendernessPosition.Trim().ToLower();
                positionText = pos switch
                {
                    "bilateral" => "bilaterally",
                    "left" => "on the left",
                    "right" => "on the right",
                    _ => pos
                };
            }

            string tendernessSentence = "";
            if (!string.IsNullOrEmpty(positionText))
            {
                tendernessSentence += $" Patient has pain and tenderness over the {positionText} at {levelsText}";
                tendernessSentence += ".";
            }

            if (!string.IsNullOrEmpty(tendernessSentence))
            {
                sentences.Add(tendernessSentence);
                sentences.Add(" Facet loading maneuvers are positive.");
            }
            // --- 2. Spurling's Test Sentence ---
            if (!string.IsNullOrWhiteSpace(model.NeckSpurlingTest))
            {
                string spurlingResult = model.NeckSpurlingTest.Trim().ToLower();
                string spurlingSentence = $"The Spurling's test is {spurlingResult}";

                if (!string.IsNullOrWhiteSpace(model.NeckSpurlingTestOther))
                {
                    spurlingSentence += $" {model.NeckSpurlingTestOther.Trim()}";
                }
                spurlingSentence += ".";
                sentences.Add(spurlingSentence);
            }


            return string.Join(" ", sentences);
        }

        private string GenerateLowerBackNarrative(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var lines = new List<string>();

            // --- 1. Tenderness & Facet Joints ---
            string position = model.LBTendernessPosition?.Trim() ?? string.Empty;
            string levels = (model.LBTendernessOptions != null && model.LBTendernessOptions.Any())
                ? string.Join(", ", model.LBTendernessOptions.Select(x => x.Trim()))
                : string.Empty;

            // Combine position and levels with appropriate spacing
            string targetArea = !string.IsNullOrWhiteSpace(levels) ? string.Join(" ", new[] { position, " at ", levels }.Where(s => !string.IsNullOrWhiteSpace(s))) : string.Empty;
            string targetPrefix = !string.IsNullOrWhiteSpace(targetArea) ? $"{targetArea} " : string.Empty;

            if (!string.IsNullOrEmpty(targetPrefix))
                lines.Add($"Patient has pain and tenderness over the {targetPrefix} facet joints. Facet loading maneuvers are positive.");

            // --- 2. SI Joint & Special Signs ---
            bool hasSiJoint = !string.IsNullOrWhiteSpace(model.LBOnexam);
            bool hasSiSigns = model.LBSign != null && model.LBSign.Any();

            if (hasSiJoint || hasSiSigns)
            {
                var siParts = new List<string>();

                if (hasSiJoint)
                {
                    siParts.Add($"On exam, patient has tenderness over the {model.LBOnexam.Trim()} SI joints.");
                }

                if (hasSiSigns)
                {
                    string signs = string.Join(", ", model.LBSign.Select(s => s.Trim()));
                    siParts.Add($"{signs} sign are positive.");
                }

                lines.Add(string.Join(" ", siParts));
            }

            // --- 3. SLR Test ---
            if (!string.IsNullOrWhiteSpace(model.LBSlrTest))
            {
                string slrLine = $"Straight leg raise test is {model.LBSlrTest.Trim().ToLower()}";

                if (!string.IsNullOrWhiteSpace(model.LBSlrTestOther))
                {
                    slrLine += $" {model.LBSlrTestOther.Trim()}";
                }

                lines.Add(slrLine);
            }

            return string.Join(Environment.NewLine, lines);
        }

        #endregion

        #region AI Content

        public string GetCC(AIIntakeFormModel model)
        {
            string pe = "";
            if (model.Complaints.Contains("neck", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + this.NeckCC(model);
            }
            if (model.Complaints.Contains("midback", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.MidbackCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("lowback", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LowBackCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right shoulder", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightShoulderCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left shoulder", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftShoulderCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right knee", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightKneeCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left knee", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftKneeCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right ankle", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightAnkleCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left ankle", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftAnkleCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right Elbow", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightElbowCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left elbow", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftElbowCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right hip", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightHipCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left hip", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftHipCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("right wrist", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.RightWristCC(model) + "<br/></p>";
            }
            if (model.Complaints.Contains("left wrist", StringComparer.OrdinalIgnoreCase))
            {
                pe = pe + "<p>" + this.LeftWristCC(model) + "<br/></p>";
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart1))
            {
                pe = pe + "<p>" + this.GenerateOther(model.Other1PainScale, model.Other1PainType, model.OtherBodyPart1) + "<br/></p>";
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart2))
            {
                pe = pe + "<p>" + this.GenerateOther(model.Other2PainScale, model.Other2PainType, model.OtherBodyPart2) + "<br/></p>";
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart3))
            {
                pe = pe + "<p>" + this.GenerateOther(model.Other3PainScale, model.Other3PainType, model.OtherBodyPart3) + "<br/></p>";
            }
            return pe.Replace(", and", " and");
        }
        #region Other


        public string GenerateOther(string PainScale, List<string> PainTypes, string title)
        {

            // If no values were entered, return empty
            bool hasScale = !string.IsNullOrWhiteSpace(PainScale);
            bool hasTypes = PainTypes != null && PainTypes.Any();

            if (!hasScale && !hasTypes)
                return string.Empty;

            var sb = new StringBuilder();

            if (hasScale)
            {
                sb.Append($"The patient complains of {title} pain that is {PainScale.Trim()}/10, with 10 being the worst.");
            }

            if (hasTypes)
            {
                var formattedTypes = string.Join(", ", PainTypes.Select(t => t.Trim()));

                if (hasScale)
                    sb.Append($", which is {formattedTypes.ToLower()}.");
                else
                    sb.Append($"Pain is described as {formattedTypes.ToLower()}.");
            }
            else
            {
                sb.Append(".");
            }

            return sb.ToString();
        }


        #endregion
        #region wrist
        public string RightWristSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceRwrist(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests (Tinel's, Phalen's, Finkelstein's)
                var tests = BuildTestsSentenceRwrist(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. Pain upon movement findings
                var pain = BuildPainSentenceRwrist(model);
                if (!string.IsNullOrEmpty(pain))
                    sentences.Add(pain);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceRwrist(AIIntakeFormModel model)
        {
            var mappedSites = (model.RWristTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim().TrimEnd('.'))
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.ToLower() switch
                {
                    "ulna" => "ulnar",
                    "radius" => "radial",
                    "dorsum" => "dorsal",
                    "palmar of the wrist" => "palmar",
                    _ => x
                })
                .ToList();

            string? inputText = model.RWristTenderness?.Trim().TrimEnd('.');

            if (mappedSites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            if (mappedSites.Count == 0)
                return $"Reveals tenderness upon palpation of the {inputText}.";

            string prefix = !string.IsNullOrWhiteSpace(inputText)
                ? $"of the {inputText} "
                : "of the ";

            return $"Reveals tenderness upon palpation {prefix}{FormatAndList(mappedSites)} side of the wrist.";
        }

        private string BuildTestsSentenceRwrist(AIIntakeFormModel model)
        {
            var testClauses = new List<string>();

            foreach (var raw in model.RWristOther ?? new List<string>())
            {
                string? item = raw?.Trim().TrimEnd('.');
                if (string.IsNullOrWhiteSpace(item))
                    continue;

                // Normalize curly apostrophe if present ("Tinel’s" -> "Tinel's")
                string normalizedKey = item.Replace("’", "'").ToLower();

                string? testName = normalizedKey switch
                {
                    "tinel's" or "tinels" or "tinel" => "Tinel's test",
                    "phalens" or "phalen's" or "phalen" => "Phalen's test",
                    "finkelsteins" or "finkelstein's" or "finkelstein" => "Finkelstein's test",
                    _ => null
                };

                if (testName != null)
                    testClauses.Add($"{testName} is positive");
            }

            if (testClauses.Count == 0)
                return string.Empty;

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildPainSentenceRwrist(AIIntakeFormModel model)
        {
            var painMovements = new List<string>();

            foreach (var raw in model.RWristOther ?? new List<string>())
            {
                string? item = raw?.Trim().TrimEnd('.');
                if (string.IsNullOrWhiteSpace(item))
                    continue;

                if (item.StartsWith("Pain upon ", StringComparison.OrdinalIgnoreCase))
                {
                    painMovements.Add(item["Pain upon ".Length..].Trim());
                }
            }

            if (painMovements.Count == 0)
                return string.Empty;

            return $"Pain upon {FormatAndList(painMovements)}.";
        }

        public string LeftWristSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceLwrist(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests (Tinel's, Phalen's, Finkelstein's)
                var tests = BuildTestsSentenceLwrist(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. Pain upon movement findings
                var pain = BuildPainSentenceLwrist(model);
                if (!string.IsNullOrEmpty(pain))
                    sentences.Add(pain);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceLwrist(AIIntakeFormModel model)
        {
            var mappedSites = (model.lWristTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim().TrimEnd('.'))
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.ToLower() switch
                {
                    "ulna" => "ulnar",
                    "radius" => "radial",
                    "dorsum" => "dorsal",
                    "palmar of the wrist" => "palmar",
                    _ => x
                })
                .ToList();

            string? inputText = model.LWristTenderness?.Trim().TrimEnd('.');

            if (mappedSites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            if (mappedSites.Count == 0)
                return $"Reveals tenderness upon palpation of the {inputText}.";

            string prefix = !string.IsNullOrWhiteSpace(inputText)
                ? $"of the {inputText} "
                : "of the ";

            return $"Reveals tenderness upon palpation {prefix}{FormatAndList(mappedSites)} side of the wrist.";
        }

        private string BuildTestsSentenceLwrist(AIIntakeFormModel model)
        {
            var testClauses = new List<string>();

            foreach (var raw in model.LWristOther ?? new List<string>())
            {
                string? item = raw?.Trim().TrimEnd('.');
                if (string.IsNullOrWhiteSpace(item))
                    continue;

                string normalizedKey = item.Replace("’", "'").ToLower();

                string? testName = normalizedKey switch
                {
                    "tinnels" or "tinel's" or "tinels" or "tinel" => "Tinel's test",
                    "phalens" or "phalen's" or "phalen" => "Phalen's test",
                    "finkelsteins" or "finkelstein's" or "finkelstein" => "Finkelstein's test",
                    _ => null
                };

                if (testName != null)
                    testClauses.Add($"{testName} is positive");
            }

            if (testClauses.Count == 0)
                return string.Empty;

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildPainSentenceLwrist(AIIntakeFormModel model)
        {
            var painMovements = new List<string>();

            foreach (var raw in model.LWristOther ?? new List<string>())
            {
                string? item = raw?.Trim().TrimEnd('.');
                if (string.IsNullOrWhiteSpace(item))
                    continue;

                if (item.StartsWith("Pain upon ", StringComparison.OrdinalIgnoreCase))
                {
                    painMovements.Add(item["Pain upon ".Length..].Trim());
                }
            }

            if (painMovements.Count == 0)
                return string.Empty;

            return $"Pain upon {FormatAndList(painMovements)}.";
        }
        #endregion
        #region Elbow
        // Computed property generating the narrative
        public string RightElbowSummary(AIIntakeFormModel model)
        {
            
            {
                var romParts = new List<string>();

                if (!string.IsNullOrWhiteSpace(model.RElbTenderness))
                    romParts.Add(model.RElbTenderness.Trim());

                if (!string.IsNullOrWhiteSpace(model.RElbTendernessOptions))
                    romParts.Add(model.RElbTendernessOptions.Trim().ToLower());

                var tests = (model.RElbTests ?? new List<string>())
                    .Select(x => x?.Trim())
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Select(x => $"{x} is positive")
                    .ToList();

                // Return empty if nothing in Right Elbow was filled/selected
                if (romParts.Count == 0 && tests.Count == 0)
                    return string.Empty;

                var sentences = new List<string>
            {
                // 1. Tenderness sentence (Right Elbow)
                "There is tenderness upon palpation of the right elbow."
            };

                // 2. Range of motion sentence
                if (romParts.Count > 0)
                    sentences.Add($"Range of motion is {string.Join(" ", romParts)} decreased.");

                // 3. Special tests sentence (e.g., "Tinel is positive.")
                if (tests.Count > 0)
                    sentences.Add($"{FormatAndList(tests)}.");

                return string.Join(" ", sentences);
            }
        }
        public string LeftElbowSummary(AIIntakeFormModel model)
        {
            
            {
                var romParts = new List<string>();

                if (!string.IsNullOrWhiteSpace(model.LElbTenderness))
                    romParts.Add(model.LElbTenderness.Trim());

                if (!string.IsNullOrWhiteSpace(model.LElbTendernessOptions))
                    romParts.Add(model.LElbTendernessOptions.Trim().ToLower());

                var tests = (model.LElbTests ?? new List<string>())
                    .Select(x => x?.Trim())
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Select(x => $"{x} is positive")
                    .ToList();

                // Return empty if nothing in Left Elbow was filled/selected
                if (romParts.Count == 0 && tests.Count == 0)
                    return string.Empty;

                var sentences = new List<string>
            {
                // 1. Tenderness sentence (Left Elbow)
                "There is tenderness upon palpation of the left elbow."
            };

                // 2. Range of motion sentence
                if (romParts.Count > 0)
                    sentences.Add($"Range of motion is {string.Join(" ", romParts)} decreased.");

                // 3. Special tests sentence (e.g., "Tinel is positive.")
                if (tests.Count > 0)
                    sentences.Add($"{FormatAndList(tests)}.");

                return string.Join(" ", sentences);
            }
        }
        #endregion
        #region Hip
        public string RightHipSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceRHip(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests
                var tests = BuildTestsSentenceRHip(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. ROM
                var rom = BuildRomSentenceRHip(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceRHip(AIIntakeFormModel model)
        {
            var sites = (model.RHipTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim().TrimEnd('.'))
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.ToLower()) // e.g., "Greater trochanter" -> "greater trochanter"
                .ToList();

            string? inputText = model.RHipTenderness?.Trim().TrimEnd('.');

            if (sites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            string? side = "right";

            if (!string.IsNullOrWhiteSpace(inputText))
            {
                if (inputText.Equals("left", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("bilateral", StringComparison.OrdinalIgnoreCase))
                {
                    side = inputText.ToLower();
                }
                else if (inputText.StartsWith("left ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("right ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("bilateral ", StringComparison.OrdinalIgnoreCase))
                {
                    side = null; // Side is already included in inputText
                    sites.Insert(0, inputText);
                }
                else
                {
                    sites.Insert(0, inputText);
                }
            }

            string prefix = side != null ? $"of the {side}" : "of the";
            string sitesText = sites.Count > 0 ? $" {FormatAndList(sites)}" : string.Empty;

            return $"Reveals tenderness upon palpation {prefix}{sitesText}.";
        }

        private string BuildTestsSentenceRHip(AIIntakeFormModel model)
        {
            var cleanedTests = (model.RHipTests ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "obers test" => "Ober's test",
                    "faber test" => "Faber test",
                    "trendelenburg test" => "Trendelenburg test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildRomSentenceRHip(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.RHipFlexionROM !="")
                items.Add($"flexion is {model.RHipFlexionROM} degrees, normal is 120 degrees");

            if (model.RHipIRotationROM != "")
                items.Add($"internal rotation is {model.RHipIRotationROM} degrees, normal is 45 degrees");

            if (model.RHipERotationROM != "")
                items.Add($"external rotation is {model.RHipERotationROM} degrees, normal is 45 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }

        public string LeftHipSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceLHip(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests
                var tests = BuildTestsSentenceLHip(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. ROM
                var rom = BuildRomSentenceLHip(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceLHip(AIIntakeFormModel model)
        {
            var sites = (model.LHipTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim().TrimEnd('.'))
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.ToLower()) // e.g., "Greater trochanter" -> "greater trochanter"
                .ToList();

            string? inputText = model.LHipTenderness?.Trim().TrimEnd('.');

            if (sites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            string? side = "left";

            if (!string.IsNullOrWhiteSpace(inputText))
            {
                if (inputText.Equals("left", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("bilateral", StringComparison.OrdinalIgnoreCase))
                {
                    side = inputText.ToLower();
                }
                else if (inputText.StartsWith("left ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("right ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("bilateral ", StringComparison.OrdinalIgnoreCase))
                {
                    side = null; // Side is already included in inputText
                    sites.Insert(0, inputText);
                }
                else
                {
                    sites.Insert(0, inputText);
                }
            }

            string prefix = side != null ? $"of the {side}" : "of the";
            string sitesText = sites.Count > 0 ? $" {FormatAndList(sites)}" : string.Empty;

            return $"Reveals tenderness upon palpation {prefix}{sitesText}.";
        }

        private string BuildTestsSentenceLHip(AIIntakeFormModel model)
        {
            var cleanedTests = (model.LHipTests ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "obers test" => "Ober's test",
                    "faber test" => "Faber test",
                    "trendelenburg test" => "Trendelenburg test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildRomSentenceLHip(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.LHipFlexionROM !="")
                items.Add($"flexion is {model.LHipFlexionROM} degrees, normal is 120 degrees");

            if (model.LHipIRotationROM != "")
                items.Add($"internal rotation is {model.LHipIRotationROM} degrees, normal is 45 degrees");

            if (model.LHipERotationROM != "")
                items.Add($"external rotation is {model.LHipERotationROM} degrees, normal is 45 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }
        #endregion
        #region Ankle
        public string RightAnkleSummary(AIIntakeFormModel model)
        {
           
            {
                var sentences = new List<string>();

                // 1. ROM & Tenderness sentence
                var romAndTenderness = BuildRomAndTendernessSentenceRAnk(model);
                if (!string.IsNullOrEmpty(romAndTenderness))
                    sentences.Add(romAndTenderness);

                // 2. Pain worsened with sentence
                var worsened = BuildWorsenedSentenceRAnk(model);
                if (!string.IsNullOrEmpty(worsened))
                    sentences.Add(worsened);

                // 3. Edema / Ecchymosis sentence
                var other = BuildOtherSentenceRAnk(model);
                if (!string.IsNullOrEmpty(other))
                    sentences.Add(other);

                return string.Join(" ", sentences);
            }
        }

        private string BuildRomAndTendernessSentenceRAnk(AIIntakeFormModel model)
        {
            var allOptions = (model.RAnkTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            var romModifiers = new List<string>();

            if (!string.IsNullOrWhiteSpace(model.RAnkTenderness))
                romModifiers.Add(model.RAnkTenderness.Trim());

            var severity = allOptions.FirstOrDefault(x => SeverityKeywords.Contains(x!));
            if (!string.IsNullOrWhiteSpace(severity))
                romModifiers.Add(severity.ToLower());

            var locations = allOptions
                .Where(x => !SeverityKeywords.Contains(x!))
                .Select(x => x!)
                .ToList();

            bool hasRom = romModifiers.Count > 0;
            bool hasLocations = locations.Count > 0;

            if (!hasRom && !hasLocations)
                return string.Empty;

            string romPart = hasRom
                ? $"Range of motion is {string.Join(" ", romModifiers)} decreased"
                : string.Empty;

            string locationPart = hasLocations
                ? $"local tenderness upon palpation of the {FormatAndList(locations)}"
                : string.Empty;

            if (hasRom && hasLocations)
                return $"{romPart} with {locationPart}.";

            if (hasRom)
                return $"{romPart}.";

            // Only locations selected (no ROM severity)
            return $"Reveals {locationPart}.";
        }

        private string BuildWorsenedSentenceRAnk(AIIntakeFormModel model)
        {
            var items = (model.RAnkWorsened ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!)
                .ToList();

            if (items.Count == 0)
                return string.Empty;

            return $"The ankle pain is worsened with {FormatAndList(items)}.";
        }

        private string BuildOtherSentenceRAnk(AIIntakeFormModel model)
        {
            var items = (model.RAnkother ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!)
                .ToList();

            if (items.Count == 0)
                return string.Empty;

            return $"There is {FormatAndList(items)} over the ankle.";
        }
        private static readonly HashSet<string> SeverityKeywords = new(StringComparer.OrdinalIgnoreCase)
    {
        "Mildly",
        "Moderately",
        "Severely"
    };
        private static readonly HashSet<string> OtherKeywords = new(StringComparer.OrdinalIgnoreCase)
    {
        "edema",
        "ecchymosis"
    };
        public string LeftAnkleSummary(AIIntakeFormModel model)
        {
           
            {
                var sentences = new List<string>();

                // 1. ROM & Tenderness sentence
                var romAndTenderness = BuildRomAndTendernessSentenceLAnk(model);
                if (!string.IsNullOrEmpty(romAndTenderness))
                    sentences.Add(romAndTenderness);

                // 2. Pain worsened with sentence
                var worsened = BuildWorsenedSentenceLAnk(model);
                if (!string.IsNullOrEmpty(worsened))
                    sentences.Add(worsened);

                // 3. Edema / Ecchymosis sentence
                var other = BuildOtherSentenceLAnk(model);
                if (!string.IsNullOrEmpty(other))
                    sentences.Add(other);

                return string.Join(" ", sentences);
            }
        }

        private string BuildRomAndTendernessSentenceLAnk(AIIntakeFormModel model)
        {
            var allOptions = (model.LAnkTendernessOptions ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            var romModifiers = new List<string>();

            if (!string.IsNullOrWhiteSpace(model.LAnkTenderness))
                romModifiers.Add(model.LAnkTenderness.Trim());

            var severity = allOptions.FirstOrDefault(x => SeverityKeywords.Contains(x!));
            if (!string.IsNullOrWhiteSpace(severity))
                romModifiers.Add(severity.ToLower());

            var locations = allOptions
                .Where(x => !SeverityKeywords.Contains(x!))
                .Select(x => x!)
                .ToList();

            bool hasRom = romModifiers.Count > 0;
            bool hasLocations = locations.Count > 0;

            if (!hasRom && !hasLocations)
                return string.Empty;

            string romPart = hasRom
                ? $"Range of motion is {string.Join(" ", romModifiers)} decreased"
                : string.Empty;

            string locationPart = hasLocations
                ? $"local tenderness upon palpation of the {FormatAndList(locations)}"
                : string.Empty;

            if (hasRom && hasLocations)
                return $"{romPart} with {locationPart}.";

            if (hasRom)
                return $"{romPart}.";

            // Only locations selected (no ROM severity)
            return $"Reveals {locationPart}.";
        }

        private string BuildWorsenedSentenceLAnk(AIIntakeFormModel model)
        {
            var items = (model.LAnkWorsened ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x) && !OtherKeywords.Contains(x!))
                .Select(x => x!)
                .ToList();

            if (items.Count == 0)
                return string.Empty;

            return $"The ankle pain is worsened with {FormatAndList(items)}.";
        }

        private string BuildOtherSentenceLAnk(AIIntakeFormModel model)
        {
            var fromWorsened = (model.LAnkWorsened ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x) && OtherKeywords.Contains(x!))
                .Select(x => x!);

            var fromOther = (model.LAnkother ?? new List<string>())
                .Select(x => x?.Trim())
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!);

            var items = fromWorsened
                .Concat(fromOther)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (items.Count == 0)
                return string.Empty;

            return $"There is {FormatAndList(items)} over the ankle.";
        }
        #endregion
        #region Knee
        public string RightKneeSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceRkn(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests
                var tests = BuildTestsSentenceRkn(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. ROM
                var rom = BuildRomSentenceRkn(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceRkn(AIIntakeFormModel model)
        {
            var sites = (model.RknTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .ToList();

            string? inputText = CleanText(model.RKnTenderness.ToString())?.TrimEnd('.');

            if (sites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            string? side = "right";
            bool inputHasAspect = false;

            if (!string.IsNullOrWhiteSpace(inputText))
            {
                if (inputText.Equals("left", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("bilateral", StringComparison.OrdinalIgnoreCase))
                {
                    side = inputText.ToLower();
                }
                else if (inputText.StartsWith("left ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("right ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("bilateral ", StringComparison.OrdinalIgnoreCase))
                {
                    side = null; // Side is already in inputText
                    sites.Insert(0, inputText);
                    inputHasAspect = inputText.EndsWith("aspect", StringComparison.OrdinalIgnoreCase) ||
                                     inputText.EndsWith("aspects", StringComparison.OrdinalIgnoreCase);
                }
                else
                {
                    sites.Insert(0, inputText);
                    inputHasAspect = inputText.EndsWith("aspect", StringComparison.OrdinalIgnoreCase) ||
                                     inputText.EndsWith("aspects", StringComparison.OrdinalIgnoreCase);
                }
            }

            string prefix = side != null ? $"of the {side}" : "of the";

            if (sites.Count == 0)
                return $"Reveals tenderness upon palpation {prefix}.";

            string siteList = FormatAndList(sites!);
            string suffix = inputHasAspect && sites.Count == 1
                ? string.Empty
                : (sites.Count == 1 ? " aspect" : " aspects");

            return $"Reveals tenderness upon palpation {prefix} {siteList}{suffix}.";
        }

        private string BuildTestsSentenceRkn(AIIntakeFormModel model)
        {
            var cleanedTests = (model.RknTests ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "mcmurray test" => "McMurray test",
                    "lachmans test" => "Lachman test",
                    "anterior drawer test" => "anterior drawer test",
                    "posterior drawer test" => "posterior drawer test",
                    "varus stress test" => "varus stress test",
                    "valgus stress test" => "valgus stress test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildRomSentenceRkn(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.RKNExtROM !="")
                items.Add($"extension is {model.RKNExtROM} degrees, normal is 0 degrees");

            if (model.RKNFlexionROM != "")
                items.Add($"flexion is {model.RKNFlexionROM} degrees, normal is 150 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }

        public string LeftKneeSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceLkn(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Special Tests
                var tests = BuildTestsSentenceLkn(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 3. ROM
                var rom = BuildRomSentenceLkn(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceLkn(AIIntakeFormModel model)
        {
            var sites = (model.LknTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .ToList();

            string? inputText = CleanText(model.LknTenderness)?.TrimEnd('.');

            if (sites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            string? side = "left";
            bool inputHasAspect = false;

            if (!string.IsNullOrWhiteSpace(inputText))
            {
                if (inputText.Equals("left", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("bilateral", StringComparison.OrdinalIgnoreCase))
                {
                    side = inputText.ToLower();
                }
                else if (inputText.StartsWith("left ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("right ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("bilateral ", StringComparison.OrdinalIgnoreCase))
                {
                    side = null; // Side is already in inputText
                    sites.Insert(0, inputText);
                    inputHasAspect = inputText.EndsWith("aspect", StringComparison.OrdinalIgnoreCase) ||
                                     inputText.EndsWith("aspects", StringComparison.OrdinalIgnoreCase);
                }
                else
                {
                    sites.Insert(0, inputText);
                    inputHasAspect = inputText.EndsWith("aspect", StringComparison.OrdinalIgnoreCase) ||
                                     inputText.EndsWith("aspects", StringComparison.OrdinalIgnoreCase);
                }
            }

            string prefix = side != null ? $"of the {side}" : "of the";

            if (sites.Count == 0)
                return $"Reveals tenderness upon palpation {prefix}.";

            string siteList = FormatAndList(sites!);
            string suffix = inputHasAspect && sites.Count == 1
                ? string.Empty
                : (sites.Count == 1 ? " aspect" : " aspects");

            return $"Reveals tenderness upon palpation {prefix} {siteList}{suffix}.";
        }

        private string BuildTestsSentenceLkn(AIIntakeFormModel model)
        {
            var cleanedTests = (model.LknTests ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "mcmurray test" => "McMurray test",
                    "lachmans test" => "Lachman test",
                    "anterior drawer test" => "anterior drawer test",
                    "posterior drawer test" => "posterior drawer test",
                    "varus stress test" => "varus stress test",
                    "valgus stress test" => "valgus stress test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildRomSentenceLkn(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.LKNExtROM !="")
                items.Add($"extension is {model.LKNExtROM} degrees, normal is 0 degrees");

            if (model.LKNFlexionROM != "")
                items.Add($"flexion is {model.LKNFlexionROM} degrees, normal is 150 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }
        #endregion
        #region Shoulder
        public string LeftShoulderSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceLsh(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. "There is ..." findings (ecchymosis, edema, severe limitation in range of motion)
                var thereIs = BuildThereIsSentenceLsh(model);
                if (!string.IsNullOrEmpty(thereIs))
                    sentences.Add(thereIs);

                // 3. Special Tests
                var tests = BuildTestsSentenceLsh(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 4. Palpable taut bands / trigger points
                var triggerPoints = BuildTriggerPointsSentenceLsh(model);
                if (!string.IsNullOrEmpty(triggerPoints))
                    sentences.Add(triggerPoints);

                // 5. ROM
                var rom = BuildRomSentenceLsh(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceLsh(AIIntakeFormModel model)
        {
            var sites = (model.LshTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .Where(x => !ThereIsKeywords.Contains(x))
                .ToList();

            string? inputText = CleanText(model.lshTenderness.ToString())?.TrimEnd('.');

            if (sites.Count == 0 && string.IsNullOrWhiteSpace(inputText))
                return string.Empty;

            // Determine side ("left" default for L/Sh) and whether lshTenderness is a side or a site (e.g., "medial aspect")
            string? side = "left";

            if (!string.IsNullOrWhiteSpace(inputText))
            {
                if (inputText.Equals("left", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("right", StringComparison.OrdinalIgnoreCase) ||
                    inputText.Equals("bilateral", StringComparison.OrdinalIgnoreCase))
                {
                    side = inputText.ToLower();
                }
                else if (inputText.StartsWith("left ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("right ", StringComparison.OrdinalIgnoreCase) ||
                         inputText.StartsWith("bilateral ", StringComparison.OrdinalIgnoreCase))
                {
                    side = null; // Side is already included in inputText (e.g., "left medial aspect")
                    sites.Insert(0, inputText);
                }
                else
                {
                    // e.g., inputText == "medial aspect" -> keeps side = "left" and prepends to sites
                    sites.Insert(0, inputText);
                }
            }

            // Handle special phrase "deep labral region with muscle spasm present at"
            const string spasmMarker = "deep labral region with muscle spasm present at";
            int spasmIndex = sites.FindIndex(x =>
                x!.Equals(spasmMarker, StringComparison.OrdinalIgnoreCase));

            string prefix = side != null ? $"of the {side}" : "of the";

            if (spasmIndex >= 0 && spasmIndex < sites.Count - 1)
            {
                var beforeSpasm = sites.Take(spasmIndex + 1).ToList()!;
                var afterSpasm = sites.Skip(spasmIndex + 1).ToList()!;
                return $"Reveals tenderness upon palpation {prefix} {FormatAndList(beforeSpasm!)} {FormatAndList(afterSpasm!)}.";
            }

            string sitesText = sites.Count > 0 ? $" {FormatAndList(sites!)}" : string.Empty;
            return $"Reveals tenderness upon palpation {prefix}{sitesText}.";
        }

        private string BuildThereIsSentenceLsh(AIIntakeFormModel model)
        {
            var findings = (model.LshTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .Where(x => ThereIsKeywords.Contains(x))
                .ToList();

            if (findings.Count == 0)
                return string.Empty;

            return $"There is {FormatAndList(findings!)}.";
        }

        private string BuildTestsSentenceLsh(AIIntakeFormModel model)
        {
            var cleanedTests = (model.LshTests ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "the neers test" => "Neer test",
                    "hawkins test" => "Hawkins test",
                    "yergason test" => "Yergason test",
                    "drop arm test" => "drop arm test",
                    "reverse beer can test" => "reverse beer can test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildTriggerPointsSentenceLsh(AIIntakeFormModel model)
        {
            var muscles = (model.lshpalpableOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (muscles.Count == 0)
                return string.Empty;

            string? sidePrefix = string.IsNullOrWhiteSpace(model.lshpalpabletaut)
                ? null
                : model.lshpalpabletaut.Trim().ToLower();

            var formattedMuscles = muscles
                .Select(m => sidePrefix != null ? $"{sidePrefix} {m}" : m!)
                .ToList();

            return $"There are palpable taut bands/trigger points with referral patterns at {FormatAndList(formattedMuscles)}.";
        }

        private string BuildRomSentenceLsh(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.LSHAbductionROM !="")
                items.Add($"abduction is {model.LSHAbductionROM} degrees, normal is 180 degrees");

            if (model.LSHFlexionROM != "")
                items.Add($"flexion is {model.LSHFlexionROM} degrees, normal is 180 degrees");

            if (model.LSHAdductionROM != "")
                items.Add($"adduction is {model.LSHAdductionROM} degrees, normal is 50 degrees");

            if (model.LSHERROM != "")
                items.Add($"external rotation is {model.LSHERROM} degrees, normal is 90 degrees");

            if (model.LSHIRROM != "")
                items.Add($"internal rotation is {model.LSHIRROM} degrees, normal is 90 degrees");

            if (model.LSHExtOM != "")
                items.Add($"extension is {model.LSHExtOM} degrees, normal is 50 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }
        public string RightShoulderSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceRsh(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. "There is ..." findings (ecchymosis, edema, severe limitation in range of motion)
                var thereIs = BuildThereIsSentenceRsh(model);
                if (!string.IsNullOrEmpty(thereIs))
                    sentences.Add(thereIs);

                // 3. Special Tests
                var tests = BuildTestsSentenceRsh(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 4. Palpable taut bands / trigger points
                var triggerPoints = BuildTriggerPointsSentenceRsh(model);
                if (!string.IsNullOrEmpty(triggerPoints))
                    sentences.Add(triggerPoints);

                // 5. ROM
                var rom = BuildRomSentenceRsh(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private static readonly HashSet<string> ThereIsKeywords = new(StringComparer.OrdinalIgnoreCase)
    {
        "ecchymosis",
        "edema",
        "severe limitation in range of motion"
    };

        private string BuildTendernessSentenceRsh(AIIntakeFormModel model)
        {
            var cleanedOptions = (model.RshTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .Where(x => !ThereIsKeywords.Contains(x))
                .ToList();

            if (cleanedOptions.Count == 0 && string.IsNullOrWhiteSpace(model.rshTenderness))
                return string.Empty;

            // Default to "right" because this is the Right Shoulder (R/Sh) section
            string sideOrNote = string.IsNullOrWhiteSpace(model.rshTenderness)
                ? "right"
                : model.rshTenderness.Trim();

            // Handle special phrase "deep labral region with muscle spasm present at"
            const string spasmMarker = "deep labral region with muscle spasm present at";
            int spasmIndex = cleanedOptions.FindIndex(x =>
                x.Equals(spasmMarker, StringComparison.OrdinalIgnoreCase));

            if (spasmIndex >= 0 && spasmIndex < cleanedOptions.Count - 1)
            {
                var beforeSpasm = cleanedOptions.Take(spasmIndex + 1).ToList();
                var afterSpasm = cleanedOptions.Skip(spasmIndex + 1).ToList();
                return $"Reveals tenderness upon palpation of the {sideOrNote} {FormatAndList(beforeSpasm)} {FormatAndList(afterSpasm)}.";
            }

            string sitesText = cleanedOptions.Count > 0
                ? $" {FormatAndList(cleanedOptions)}"
                : string.Empty;

            return $"Reveals tenderness upon palpation of the {sideOrNote}{sitesText}.";
        }

        private string BuildThereIsSentenceRsh(AIIntakeFormModel model)
        {
            var findings = (model.RshTendernessOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .Select(x => x!.TrimEnd('.'))
                .Where(x => ThereIsKeywords.Contains(x))
                .ToList();

            if (findings.Count == 0)
                return string.Empty;

            return $"There is {FormatAndList(findings)}.";
        }

        private string BuildTestsSentenceRsh(AIIntakeFormModel model)
        {
            var cleanedTests = (model.RShTests ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (cleanedTests.Count == 0)
                return string.Empty;

            var testClauses = cleanedTests.Select(test =>
            {
                string normalized = test!.ToLower() switch
                {
                    "the neers test" => "Neer test",
                    "hawkins test" => "Hawkins test",
                    "yergason test" => "Yergason test",
                    "drop arm test" => "drop arm test",
                    "reverse beer can test" => "reverse beer can test",
                    _ => test
                };

                return $"{normalized} is positive";
            }).ToList();

            // Capitalize first word of the sentence
            testClauses[0] = char.ToUpper(testClauses[0][0]) + testClauses[0][1..];

            return $"{FormatAndList(testClauses)}.";
        }

        private string BuildTriggerPointsSentenceRsh(AIIntakeFormModel model)
        {
            var muscles = (model.rshpalpableOptions ?? new List<string>())
                .Select(CleanText)
                .Where(x => !string.IsNullOrWhiteSpace(x))
                .ToList();

            if (muscles.Count == 0)
                return string.Empty;

            string? sidePrefix = string.IsNullOrWhiteSpace(model.rshpalpabletaut)
                ? null
                : model.rshpalpabletaut.Trim().ToLower();

            var formattedMuscles = muscles
                .Select(m => sidePrefix != null ? $"{sidePrefix} {m}" : m!)
                .ToList();

            return $"There are palpable taut bands/trigger points with referral patterns at {FormatAndList(formattedMuscles)}.";
        }

        private string BuildRomSentenceRsh(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.RSHAbductionROM !="")
                items.Add($"abduction is {model.RSHAbductionROM} degrees, normal is 180 degrees");

            if (model.RSHFlexionROM != "")
                items.Add($"flexion is {model.RSHFlexionROM} degrees, normal is 180 degrees");

            if (model.RSHAdductionROM != "")
                items.Add($"adduction is {model.RSHAdductionROM} degrees, normal is 50 degrees");

            if (model.RSHERROM != "")
                items.Add($"external rotation is {model.RSHERROM} degrees, normal is 90 degrees");

            if (model.RSHIRROM != "")
                items.Add($"internal rotation is {model.RSHIRROM} degrees, normal is 90 degrees");

            if (model.RSHExtOM != "")
                items.Add($"extension is {model.RSHExtOM} degrees, normal is 50 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }

        private static string FormatAndList(List<string> items)
        {
            return items.Count switch
            {
                0 => string.Empty,
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join(", ", items.Take(items.Count - 1))} and {items.Last()}"
            };
        }

        // Strips invisible zero-width spaces present in values like "​scapular region" and "​teres major"
        private static string? CleanText(string? value)
        {
            return value?.Replace("\u200B", string.Empty).Trim();
        }
        #endregion
        public string LowBackSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentenceLB(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Trigger points (without blanching yet)
                var (triggerSentence, hasTriggerPoints) = BuildTriggerPointsSentenceLB(model);
                if (!string.IsNullOrEmpty(triggerSentence))
                    sentences.Add(triggerSentence);

                // 3. ROM
                var rom = BuildRomSentenceLB(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                // 4. Special Tests
                var tests = BuildTestsSentenceLB(model);
                if (!string.IsNullOrEmpty(tests))
                    sentences.Add(tests);

                // 5. Other findings (e.g., "The patient pain is exacerbated by axial loading...")
                if (!string.IsNullOrWhiteSpace(model.LBSlrTestOther))
                {
                    var other = model.LBSlrTestOther.Trim();
                    sentences.Add(other.EndsWith(".") ? other : $"{other}.");
                }

                // 6. Blanching note (included when trigger points are documented)
                if (hasTriggerPoints)
                    sentences.Add("There is blanching noted at the sites of the trigger points.");

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceLB(AIIntakeFormModel model)
        {
            string? level = string.IsNullOrWhiteSpace(model.LBTenderness) ? null : model.LBTenderness.Trim();
            string? position = FormatSideAdverb(model.LBTendernessPosition);

            if (level == null && position == null)
                return string.Empty;

            var parts = new List<string> { "Reveals tenderness upon palpation" };

            if (level != null)
                parts.Add($"at {level} levels");

            if (position != null)
                parts.Add(position);

            parts.Add("with muscle spasm present.");

            return string.Join(" ", parts);
        }

        private (string Sentence, bool HasTriggerPoints) BuildTriggerPointsSentenceLB(AIIntakeFormModel model)
        {
            string? side = string.IsNullOrWhiteSpace(model.LBTriggerpoints)
                ? null
                : model.LBTriggerpoints.Trim().ToLower();

            string? level = string.IsNullOrWhiteSpace(model.LBTrigger)
                ? null
                : model.LBTrigger.Trim();

            // Only generate if side is selected (or level was explicitly filled alongside side)
            if (side == null)
                return (string.Empty, false);

            var parts = new List<string>
        {
            $"Trigger points with palpable taut bands were noted at {side} paraspinal levels"
        };

            if (level != null)
                parts.Add(level);

            parts.Add("with referral patterns laterally to the region in a fan-like pattern.");

            return (string.Join(" ", parts), true);
        }

        private string BuildRomSentenceLB(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.LBExt!="")
                items.Add($"extension is {model.LBExt} degrees, normal is 30 degrees");

            if (model.LBFFROM != "")
                items.Add($"forward flexion is {model.LBFFROM} degrees, normal is 90 degrees");

            if (model.LBRotRight != "")
                items.Add($"right rotation is {model.LBRotRight} degrees, normal is 30 degrees");

            if (model.LBRotLeft != "")
                items.Add($"left rotation is {model.LBRotLeft} degrees, normal is 30 degrees");

            if (model.LBFFRight != "")
                items.Add($"right lateral flexion is {model.LBFFRight} degrees, normal is 30 degrees");

            if (model.LBFFLeft != "")
                items.Add($"left lateral flexion is {model.LBFFLeft} degrees, normal is 30 degrees");

            if (items.Count == 0)
                return string.Empty;

            items[0] = CapitalizeFirstLetter(items[0]);

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }

        private string BuildTestsSentenceLB(AIIntakeFormModel model)
        {
            var selectedSet = new HashSet<string>(
                (model.LowbackTests ?? new List<string>()).Select(t => t.Trim()),
                StringComparer.OrdinalIgnoreCase
            );

            if (selectedSet.Count == 0)
                return string.Empty;

            // Map checkbox values to report phrasing + their corresponding side property
            var testDefinitions = new (string Value, string Phrase, string? Side)[]
            {
            ("SLR Test", "straight leg raise exam", model.LBSLRTest),
            ("Sacral notch test", "sacral notch tenderness", model.LBSacralTest),
            ("Braggard's test", "Braggard's test", model.LBBraggardTest),
            ("Kernig's sign", "Kernig's sign", model.LBKernigTest),
            ("Brudzinski's test", "Brudzinski's test", model.LBBrudzinskiTest),
            ("Sacroiliac compression", "sacroiliac compression test", model.LBSacroiliacTest),
            ("Ober's test causing pain at the SI joint", "Ober's test causing pain at the SI joint", model.LBOberTest)
            };

            var testClauses = new List<string>();

            foreach (var test in testDefinitions)
            {
                if (selectedSet.Contains(test.Value))
                {
                    string? side = FormatSideAdverb(test.Side);
                    string clause = side != null
                        ? $"{test.Phrase} is positive {side}"
                        : $"{test.Phrase} is positive";
                    testClauses.Add(clause);
                }
            }

            if (testClauses.Count == 0)
                return string.Empty;

            testClauses[0] = CapitalizeFirstLetter(testClauses[0]);

            string joined = testClauses.Count switch
            {
                1 => testClauses[0],
                2 => $"{testClauses[0]} and {testClauses[1]}",
                _ => $"{string.Join(", ", testClauses.Take(testClauses.Count - 1))} and {testClauses.Last()}"
            };

            return joined + ".";
        }

        private static string? FormatSideAdverb(string? side)
        {
            return side?.Trim().ToLower() switch
            {
                "bilateral" => "bilaterally",
                "left" => "on the left",
                "right" => "on the right",
                _ => null
            };
        }
        public string MidBackSummary(AIIntakeFormModel model)
        {
           
            {
                var sentences = new List<string>();

                // 1. Tenderness sentence
                var tenderness = BuildTendernessSentenceMB(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Trigger points sentence
               
                var triggerPoints = BuildTriggerPointsSentenceMB(model);
                if (!string.IsNullOrEmpty(triggerPoints))
                    sentences.Add(triggerPoints);

                // 3. ROM sentence
                var rom = BuildRomSentenceMB(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentenceMB(AIIntakeFormModel model)
        {
            string? level = string.IsNullOrWhiteSpace(model.MbTenderness) ? null : model.MbTenderness.Trim();
            string? position = model.MBTendernessPosition?.Trim().ToLower() switch
            {
                "bilateral" => "bilaterally",
                "left" => "on the left",
                "right" => "on the right",
                _ => null
            };

            if (level == null && position == null)
                return string.Empty;

            var parts = new List<string> { "Reveals tenderness upon palpation" };

            if (level != null)
                parts.Add($"at {level} levels");

            if (position != null)
                parts.Add(position);

            parts.Add("with muscle spasm present.");

            return string.Join(" ", parts);
        }
        private string BuildTriggerPointsSentenceMB(AIIntakeFormModel model)
        {
            // Strip accidental "☐" (\u2610) and zero-width space (\u200B) from HTML value
            var muscles = (model.MBTendernessOptions ?? new List<string>())
                .Select(m => m?
                    .Replace("☐", string.Empty)
                    .Replace("\u200B", string.Empty)
                    .Trim())
                .Where(m => !string.IsNullOrWhiteSpace(m))
                .ToList();

            if (muscles.Count == 0)
                return string.Empty;

            string? sidePrefix = string.IsNullOrWhiteSpace(model.MBpalpabletaut)
                ? null
                : model.MBpalpabletaut.Trim().ToLower();

            var formattedMuscles = muscles
                .Select(m => sidePrefix != null ? $"{sidePrefix} {m}" : m!)
                .ToList();

            // Joins as "A, B and C" (matching your sample)
            string muscleList = formattedMuscles.Count switch
            {
                1 => formattedMuscles[0],
                2 => $"{formattedMuscles[0]} and {formattedMuscles[1]}",
                _ => $"{string.Join(", ", formattedMuscles.Take(formattedMuscles.Count - 1))} and {formattedMuscles.Last()}"
            };

            string sentence = $"Trigger points with palpable taut bands were noted at {muscleList}";

            if (!string.IsNullOrWhiteSpace(model.MbReferral))
                sentence += $" {model.MbReferral.Trim()}";

            return sentence + ".";
        }
        private string BuildRomSentenceMB(AIIntakeFormModel model)
        {
            var romParts = new List<string>();

            if (!string.IsNullOrWhiteSpace(model.MROM))
                romParts.Add(model.MROM.Trim());

            if (!string.IsNullOrWhiteSpace(model.midTendernessOptions))
                romParts.Add(model.midTendernessOptions.Trim().ToLower());

            if (romParts.Count == 0)
                return string.Empty;

            return $"ROM is {string.Join(" ", romParts)} decreased.";
        }

        // Computed property generating the narrative
        public string NeckSummary(AIIntakeFormModel model)
        {
            
            {
                var sentences = new List<string>();

                // 1. Tenderness
                var tenderness = BuildTendernessSentence(model);
                if (!string.IsNullOrEmpty(tenderness))
                    sentences.Add(tenderness);

                // 2. Spurling's Test
                if (!string.IsNullOrWhiteSpace(model.NeckSpurlingTest))
                    sentences.Add($"The Spurling's test is {model.NeckSpurlingTest.Trim().ToLower()}.");

                // 3. Spurling's Other
                if (!string.IsNullOrWhiteSpace(model.NeckSpurlingTestOther))
                {
                    var other = model.NeckSpurlingTestOther.Trim();
                    sentences.Add(other.EndsWith(".") ? other : $"{other}.");
                }

                // 4. Cervical Distraction Test
                if (!string.IsNullOrWhiteSpace(model.NeckcervicaldistractionTest))
                    sentences.Add($"The cervical distraction test is {model.NeckcervicaldistractionTest.Trim().ToLower()}.");

                // 5. Palpable taut bands / trigger points
                var tautBands = BuildTautBandsSentence(model);
                if (!string.IsNullOrEmpty(tautBands))
                    sentences.Add(tautBands);

                // 6. ROM
                var rom = BuildRomSentence(model);
                if (!string.IsNullOrEmpty(rom))
                    sentences.Add(rom);

                return string.Join(" ", sentences);
            }
        }

        private string BuildTendernessSentence(AIIntakeFormModel model)
        {
            string? level = string.IsNullOrWhiteSpace(model.NeckTenderness) ? null : model.NeckTenderness.Trim();
            string? position = model.NeckTendernessPosition?.Trim().ToLower() switch
            {
                "bilateral" => "bilaterally",
                "left" => "on the left",
                "right" => "on the right",
                _ => null
            };

            if (level == null && position == null)
                return string.Empty;

            var parts = new List<string> { "Reveals tenderness upon palpation" };

            if (level != null)
                parts.Add($"at {level} levels");

            if (position != null)
                parts.Add(position);

            return string.Join(" ", parts) + ".";
        }

        private string BuildTautBandsSentence(AIIntakeFormModel model)
        {
            // Clean out any zero-width spaces (like the one in "​splenius cervicis" in HTML)
            var muscles = (model.NeckTendernessOptions ?? new List<string>())
                .Select(m => m?.Replace("\u200B", string.Empty).Trim())
                .Where(m => !string.IsNullOrWhiteSpace(m))
                .ToList();

            string? sidePrefix = string.IsNullOrWhiteSpace(model.Neckpalpabletaut)
                ? null
                : model.Neckpalpabletaut.Trim().ToLower();

            if (muscles.Count == 0 && string.IsNullOrWhiteSpace(model.Neckpalpable))
                return string.Empty;

            var formattedMuscles = muscles
                .Select(m => sidePrefix != null ? $"{sidePrefix} {m}" : m!)
                .ToList();

            // Joins as "A, B and C" (matching your sample punctuation)
            string muscleListText = formattedMuscles.Count switch
            {
                0 => string.Empty,
                1 => formattedMuscles[0],
                2 => $"{formattedMuscles[0]} and {formattedMuscles[1]}",
                _ => $"{string.Join(", ", formattedMuscles.Take(formattedMuscles.Count - 1))} and {formattedMuscles.Last()}"
            };

            var sentence = "There are palpable taut bands/trigger points at";

            if (!string.IsNullOrWhiteSpace(model.Neckpalpable) && !string.IsNullOrEmpty(muscleListText))
                sentence += $" {model.Neckpalpable.Trim()} {muscleListText}";
            else if (!string.IsNullOrEmpty(muscleListText))
                sentence += $" {muscleListText}";
            else
                sentence += $" {model.Neckpalpable!.Trim()}";

            return sentence + ".";
        }

        private string BuildRomSentence(AIIntakeFormModel model)
        {
            var items = new List<string>();

            if (model.NeckExt!="")
                items.Add($"extension is {model.NeckExt} degrees, normal is 50 degrees");

            if (model.NeckFFROM != "")
                items.Add($"forward flexion is {model.NeckFFROM} degrees, normal is 60 degrees");

            if (model.NeckFFRight != "")
                items.Add($"right rotation is {model.NeckFFRight} degrees, normal is 80 degrees");

            if (model.NeckFFLeft != "")
                items.Add($"left rotation is {model.NeckFFLeft} degrees, normal is 80 degrees");

            if (model.NeckExtRight != "")
                items.Add($"right lateral flexion is {model.NeckExtRight} degrees, normal is 50 degrees");

            if (model.NeckExtLeft != "")
                items.Add($"left lateral flexion is {model.NeckExtLeft} degrees, normal is 50 degrees");

            if (items.Count == 0)
                return string.Empty;

            // Capitalize the first ROM item ("Extension is ...")
            items[0] = char.ToUpper(items[0][0]) + items[0][1..];

            string joined = items.Count switch
            {
                1 => items[0],
                2 => $"{items[0]} and {items[1]}",
                _ => $"{string.Join("; ", items.Take(items.Count - 1))} and {items.Last()}"
            };

            return $"ROM is as follows: {joined}.";
        }

        public string GetPE(AIIntakeFormModel model, string path)
        {
            string pe = "";

            if (model.Complaints.Contains("neck", StringComparer.OrdinalIgnoreCase))
            {
                //pe = NeckSummary(model);

                 pe = WebUtility.HtmlEncode(NeckSummary(model));
                return $"<strong><u>Cervical Spine Examination:</u></strong><p>{pe}</p>";
                //var topSection = this.GenerateNeckExamSentence(model);
                //pe = pe + "<br/>" + GetROM(model, "neck", "Neck.html", topSection, path);
            }
            if (model.Complaints.Contains("midback", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "midback", "Midback.html", "", path);
                //pe = MidBackSummary(model);
                pe = WebUtility.HtmlEncode(MidBackSummary(model));
                return $"<strong><u>Thoracic Spine Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("lowback", StringComparer.OrdinalIgnoreCase))
            {
                //var topSection = this.GenerateLowerBackNarrative(model);
                //pe = pe + "<br/>" + GetROM(model, "lowback", "Lowback.html", topSection, path);
                //pe = LowBackSummary(model);
                pe = WebUtility.HtmlEncode(LowBackSummary(model));
                return $"<strong><u>Lumbar Spine Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right shoulder", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right shoulder", "Shoulder.html", "", path);
                //pe = RightShoulderSummary(model);
                pe = WebUtility.HtmlEncode(RightShoulderSummary(model));
                return $"<strong><u>Right Shoulder Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left shoulder", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left shoulder", "Shoulder.html", "", path);
                //pe = LeftShoulderSummary(model);
                pe = WebUtility.HtmlEncode(LeftShoulderSummary(model));
                return $"<strong><u>Left Shoulder Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right knee", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right knee", "Knee.html", "", path);
                //pe = RightKneeSummary(model);
                pe = WebUtility.HtmlEncode(RightKneeSummary(model));
                return $"<strong><u>Right Knee Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left knee", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left knee", "Knee.html", "", path);
                //pe = LeftKneeSummary(model);
                pe = WebUtility.HtmlEncode(LeftKneeSummary(model));
                return $"<strong><u>Left Knee Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right ankle", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right ankle", "Ankle.html", "", path);
                //pe = RightAnkleSummary(model);
                pe = WebUtility.HtmlEncode(RightAnkleSummary(model));
                return $"<strong><u>Right Ankle Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left ankle", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left ankle", "Ankle.html", "", path);
                //pe = LeftAnkleSummary(model);
                pe = WebUtility.HtmlEncode(LeftAnkleSummary(model));
                return $"<strong><u>Left Ankle Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right Elbow", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right elbow", "Elbow.html", "", path);
                //pe = RightElbowSummary(model);
                pe = WebUtility.HtmlEncode(RightElbowSummary(model));
                return $"<strong><u>Right Elbow Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left elbow", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left elbow", "Elbow.html", "", path);
                //pe = LeftElbowSummary(model);
                pe = WebUtility.HtmlEncode(LeftElbowSummary(model));
                return $"<strong><u>Left Elbow Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right hip", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right hip", "Hip.html", "", path);
                //pe = RightHipSummary(model);
                pe = WebUtility.HtmlEncode(RightHipSummary(model));
                return $"<strong><u>Right Hip Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left hip", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left hip", "Hip.html", "", path);
                //pe = LeftHipSummary(model);
                pe = WebUtility.HtmlEncode(LeftHipSummary(model));
                return $"<strong><u>Left Hip Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("right wrist", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "right wrist", "Wrist.html", "", path);
                //pe = RightWristSummary(model);
                pe = WebUtility.HtmlEncode(RightWristSummary(model));
                return $"<strong><u>Right Wrist Examination:</u></strong><p>{pe}</p>";
            }
            if (model.Complaints.Contains("left wrist", StringComparer.OrdinalIgnoreCase))
            {
                //pe = pe + "<br/>" + GetROM(model, "left wrist", "Wrist.html", "", path);
                //pe = LeftWristSummary(model);
                pe = WebUtility.HtmlEncode(LeftWristSummary(model));
                return $"<strong><u>Left Wrist Examination:</u></strong><p>{pe}</p>";
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart1))
            {
                pe = pe + "<br/><b>" + model.OtherBodyPart1 + "</b><br/>" + GetOtherROM(model.Other1FlexionTitle, model.Other1FlexionROM, model.Other1FlexionNormal,
                    model.Other1ExtTitle, model.Other1ExtRROM, model.Other1ExtRNormal, path);
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart2))
            {
                pe = pe + "<br/><b>" + model.OtherBodyPart2 + "</b><br/>" + GetOtherROM(model.Other2FlexionTitle, model.Other2FlexionROM, model.Other2FlexionNormal,
                    model.Other2ExtTitle, model.Other2ExtRROM, model.Other2ExtRNormal, path);
            }
            if (!string.IsNullOrEmpty(model.OtherBodyPart3))
            {
                pe = pe + "<br/><b>" + model.OtherBodyPart3 + "</b><br/>" + GetOtherROM(model.Other3FlexionTitle, model.Other3FlexionROM, model.Other3FlexionNormal,
                    model.Other3ExtTitle, model.Other3ExtRROM, model.Other3ExtRNormal, path);
            }
            return pe;
        }

        public string GetDTR(AIIntakeFormModel model, string path, ISession session)
        {
            //try
            //{

            var templateDir = Path.Combine(path, "templates");

            //var filePath = templateDir + "/" + HttpContext.Session.GetString(SessionKeys.SessionCmpClientId) + "/BHF";
            var filePath = templateDir + "/KDVPC/DTR.html";


            // 2. Read the entire file content into a string asynchronously
            string htmlString = System.IO.File.ReadAllText(filePath);

            
            string modifiedHtml = htmlString; // or document.DocumentElement.OuterHtml


            modifiedHtml = modifiedHtml.Replace("#TricepsLeft", string.IsNullOrEmpty(model.TricepsLeft) ? "2+" : model.TricepsLeft)
                                          .Replace("#TricepsRight", string.IsNullOrEmpty(model.TricepsRight) ? "2+" : model.TricepsRight)
                                          .Replace("#BicepsLeft", string.IsNullOrEmpty(model.BicepsLeft) ? "2+" : model.BicepsLeft)
                                          .Replace("#BicepsRight", string.IsNullOrEmpty(model.BicepsRight) ? "2+" : model.BicepsRight)
                                          .Replace("#BrachioradialisLeft", string.IsNullOrEmpty(model.BrachioradialisLeft) ? "2+" : model.BrachioradialisLeft)
                                          .Replace("#BrachioradialisRight", string.IsNullOrEmpty(model.BrachioradialisRight) ? "2+" : model.BrachioradialisRight)
                                          .Replace("#KneeRELeft", string.IsNullOrEmpty(model.KneeRELeft) ? "2+" : model.KneeRELeft)
                                          .Replace("#KneeRERight", string.IsNullOrEmpty(model.KneeRERight) ? "2+" : model.KneeRERight)
                                          .Replace("#AnkleRELeft", string.IsNullOrEmpty(model.AnkleRELeft) ? "2+" : model.AnkleRELeft)
                                          .Replace("#AnkleRERight", string.IsNullOrEmpty(model.AnkleRERight) ? "2+" : model.AnkleRERight);

            if (!string.IsNullOrEmpty(model.Reflex))
                modifiedHtml = "<p>" + model.Reflex + "</p>" + modifiedHtml;

            return modifiedHtml;
            //}
            //catch (Exception ex)
            //{
            //    //this.SaveLog(ex, "");
            //    return "";
            //}

        }

        public string GetSensory(AIIntakeFormModel model, string path, ISession session)
        {
            try
            {
                string strSE = "";

                if (model.SE != null && model.SE.Any())
                {
                    string seItems = model.SE.Count > 1
                        ? $"{string.Join(", ", model.SE.Take(model.SE.Count - 1))} and {model.SE.Last()}"
                        : model.SE.First();

                    strSE = $"{seItems}".TrimEnd('.') + ". " + model.Sensory;
                }
                else
                {
                    strSE = model.Sensory;
                }


                var templateDir = Path.Combine(path, "templates");

                //var filePath = templateDir + "/" + HttpContext.Session.GetString(SessionKeys.SessionCmpClientId) + "/BHF";
                var filePath = templateDir + "/KDVPC/Sensory.html";


                // 2. Read the entire file content into a string asynchronously
                string htmlString = System.IO.File.ReadAllText(filePath);

              

                htmlString = htmlString.Replace("#UpperShoulderLeft", string.IsNullOrEmpty(model.UpperShoulderLeft) ? "Normal" : model.UpperShoulderLeft)
                                              .Replace("#UpperShoulderRight", string.IsNullOrEmpty(model.UpperShoulderRight) ? "Normal" : model.UpperShoulderRight)
                                              .Replace("#LateralArmLeft", string.IsNullOrEmpty(model.LateralArmLeft) ? "Normal" : model.LateralArmLeft)
                                              .Replace("#LateralArmRight", string.IsNullOrEmpty(model.LateralArmRight) ? "Normal" : model.LateralArmRight)
                                              .Replace("#ForearmC6Left", string.IsNullOrEmpty(model.ForearmC6Left) ? "Normal" : model.ForearmC6Left)
                                              .Replace("#ForearmC6Right", string.IsNullOrEmpty(model.ForearmC6Right) ? "Normal" : model.ForearmC6Right)
                                              .Replace("#MiddleFingerLeft", string.IsNullOrEmpty(model.MiddleFingerLeft) ? "Normal" : model.MiddleFingerLeft)
                                              .Replace("#MiddleFingerRight", string.IsNullOrEmpty(model.MiddleFingerRight) ? "Normal" : model.MiddleFingerRight)
                                              .Replace("#ForearmC8Left", string.IsNullOrEmpty(model.ForearmC8Left) ? "Normal" : model.ForearmC8Left)
                                              .Replace("#ForearmC8Right", string.IsNullOrEmpty(model.ForearmC8Right) ? "Normal" : model.ForearmC8Right)
                                              .Replace("#MedialArmLeft", string.IsNullOrEmpty(model.MedialArmLeft) ? "Normal" : model.MedialArmLeft)
                                              .Replace("#MedialArmRight", string.IsNullOrEmpty(model.MedialArmRight) ? "Normal" : model.MedialArmRight)
                                              .Replace("#CervicalLeft", string.IsNullOrEmpty(model.CervicalLeft) ? "Normal" : model.CervicalLeft)
                                              .Replace("#CervicalRight", string.IsNullOrEmpty(model.CervicalRight) ? "Normal" : model.CervicalRight)
                                              .Replace("#ThighLeft", string.IsNullOrEmpty(model.ThighLeft) ? "Normal" : model.ThighLeft)
                                              .Replace("#ThighRight", string.IsNullOrEmpty(model.ThighRight) ? "Normal" : model.ThighRight)
                                              .Replace("#FootMedialLeft", string.IsNullOrEmpty(model.FootMedialLeft) ? "Normal" : model.FootMedialLeft)
                                              .Replace("#FootMedialRight", string.IsNullOrEmpty(model.FootMedialRight) ? "Normal" : model.FootMedialRight)
                                              .Replace("#FootDorsumLeft", string.IsNullOrEmpty(model.FootDorsumLeft) ? "Normal" : model.FootDorsumLeft)
                                              .Replace("#FootDorsumRight", string.IsNullOrEmpty(model.FootDorsumRight) ? "Normal" : model.FootDorsumRight)
                                              .Replace("#FootLateralLeft", string.IsNullOrEmpty(model.FootLateralLeft) ? "Normal" : model.FootLateralLeft)
                                              .Replace("#FootLateralRight", string.IsNullOrEmpty(model.FootLateralRight) ? "Normal" : model.FootLateralRight)
                                              .Replace("#LumbarLeft", string.IsNullOrEmpty(model.LumbarLeft) ? "Normal" : model.LumbarLeft)
                                              .Replace("#LumbarRight", string.IsNullOrEmpty(model.LumbarRight) ? "Normal" : model.LumbarRight);

                if (!string.IsNullOrEmpty(strSE))
                    htmlString = "<p>To " + strSE + "</p><br/>" + htmlString;

                return htmlString;
            }
            catch (Exception ex)
            {
                return "";
            }

        }

        public string GetMMST(AIIntakeFormModel model, string path = "", ISession session = null)
        {

            try
            {
                var templateDir = Path.Combine(path, "templates");

                //var filePath = templateDir + "/" + HttpContext.Session.GetString(SessionKeys.SessionCmpClientId) + "/BHF";
                var filePath = templateDir + "/KDVPC/MMST.html";


                // 2. Read the entire file content into a string asynchronously
                string htmlString = System.IO.File.ReadAllText(filePath);

                

                htmlString = htmlString.Replace("#ShoulderAbductionLeft", string.IsNullOrEmpty(model.ShoulderAbductionLeft) ? "5" : model.ShoulderAbductionLeft)
                                              .Replace("#ShoulderAbductionRight", string.IsNullOrEmpty(model.ShoulderAbductionRight) ? "5" : model.ShoulderAbductionRight)
                                              .Replace("#ShoulderFlexionLeft", string.IsNullOrEmpty(model.ShoulderFlexionLeft) ? "5" : model.ShoulderFlexionLeft)
                                              .Replace("#ShoulderFlexionRight", string.IsNullOrEmpty(model.ShoulderFlexionRight) ? "5" : model.ShoulderFlexionRight)
                                              .Replace("#ElbowExtensionLeft", string.IsNullOrEmpty(model.ElbowExtensionLeft) ? "5" : model.ElbowExtensionLeft)
                                              .Replace("#ElbowExtensionRight", string.IsNullOrEmpty(model.ElbowExtensionRight) ? "5" : model.ElbowExtensionRight)
                                              .Replace("#ElbowFlexionLeft", string.IsNullOrEmpty(model.ElbowFlexionLeft) ? "5" : model.ElbowFlexionLeft)
                                              .Replace("#ElbowFlexionRight", string.IsNullOrEmpty(model.ElbowFlexionRight) ? "5" : model.ElbowFlexionRight)
                                              .Replace("#ElbowSupinationLeft", string.IsNullOrEmpty(model.ElbowSupinationLeft) ? "5" : model.ElbowSupinationLeft)
                                              .Replace("#ElbowSupinationRight", string.IsNullOrEmpty(model.ElbowSupinationRight) ? "5" : model.ElbowSupinationRight)
                                              .Replace("#ElbowPronationLeft", string.IsNullOrEmpty(model.ElbowPronationLeft) ? "5" : model.ElbowPronationLeft)
                                              .Replace("#ElbowPronationRight", string.IsNullOrEmpty(model.ElbowPronationRight) ? "5" : model.ElbowPronationRight)
                                              .Replace("#WristFlexionLeft", string.IsNullOrEmpty(model.WristFlexionLeft) ? "5" : model.WristFlexionLeft)
                                              .Replace("#WristFlexionRight", string.IsNullOrEmpty(model.WristFlexionRight) ? "5" : model.WristFlexionRight)
                                              .Replace("#WristExtensionLeft", string.IsNullOrEmpty(model.WristExtensionLeft) ? "5" : model.WristExtensionLeft)
                                              .Replace("#WristExtensionRight", string.IsNullOrEmpty(model.WristExtensionRight) ? "5" : model.WristExtensionRight)
                                              .Replace("#GripLeft", string.IsNullOrEmpty(model.GripLeft) ? "5" : model.GripLeft)
                                              .Replace("#GripRight", string.IsNullOrEmpty(model.GripRight) ? "5" : model.GripRight)
                                              .Replace("#FingerAbductionLeft", string.IsNullOrEmpty(model.FingerAbductionLeft) ? "5" : model.FingerAbductionLeft)
                                              .Replace("#FingerAbductionRight", string.IsNullOrEmpty(model.FingerAbductionRight) ? "5" : model.FingerAbductionRight)
                                              .Replace("#HipFlexionLeft", string.IsNullOrEmpty(model.HipFlexionLeft) ? "5" : model.HipFlexionLeft)
                                              .Replace("#HipFlexionRight", string.IsNullOrEmpty(model.HipFlexionRight) ? "5" : model.HipFlexionRight)
                                              .Replace("#HipAbductionLeft", string.IsNullOrEmpty(model.HipAbductionLeft) ? "5" : model.HipAbductionLeft)
                                              .Replace("#HipAbductionRight", string.IsNullOrEmpty(model.HipAbductionRight) ? "5" : model.HipAbductionRight)
                                              .Replace("#KneeExtensionLeft", string.IsNullOrEmpty(model.KneeExtensionLeft) ? "5" : model.KneeExtensionLeft)
                                              .Replace("#KneeExtensionRight", string.IsNullOrEmpty(model.KneeExtensionRight) ? "5" : model.KneeExtensionRight)
                                              .Replace("#KneeFlexionLeft", string.IsNullOrEmpty(model.KneeFlexionLeft) ? "5" : model.KneeFlexionLeft)
                                              .Replace("#KneeFlexionRight", string.IsNullOrEmpty(model.KneeFlexionRight) ? "5" : model.KneeFlexionRight)
                                              .Replace("#AnkleDorsiLeft", string.IsNullOrEmpty(model.AnkleDorsiLeft) ? "5" : model.AnkleDorsiLeft)
                                              .Replace("#AnkleDorsiRight", string.IsNullOrEmpty(model.AnkleDorsiRight) ? "5" : model.AnkleDorsiRight)
                                              .Replace("#AnklePlantarLeft", string.IsNullOrEmpty(model.AnklePlantarLeft) ? "5" : model.AnklePlantarLeft)
                                              .Replace("#AnklePlantarRight", string.IsNullOrEmpty(model.AnklePlantarRight) ? "5" : model.AnklePlantarRight)
                                              .Replace("#EHLLeft", string.IsNullOrEmpty(model.EHLLeft) ? "5" : model.EHLLeft)
                                              .Replace("#EHLRight", string.IsNullOrEmpty(model.EHLRight) ? "5" : model.EHLRight);

                if (!string.IsNullOrEmpty(model.Motor))
                    htmlString = "<p>" + model.Motor + "</p>" + htmlString;


                return htmlString;

            }
            catch (Exception ex)
            {
                return "";
            }
        }

        private string GetROM(AIIntakeFormModel model, string bodyPart, string fileName, string topSection = "", string path = "")
        {
            string rom = "";

            var templateDir = Path.Combine(path, "templates");

            //var filePath = templateDir + "/" + HttpContext.Session.GetString(SessionKeys.SessionCmpClientId) + "/BHF";
            var filePath = templateDir + "/KDVPC/" + fileName;


            // 2. Read the entire file content into a string asynchronously
            string htmlString = System.IO.File.ReadAllText(filePath);


            switch (bodyPart.ToLower())
            {
                case "neck":
                    htmlString = htmlString.Replace("#ForwardFlexionROM", model.NeckFFROM)
                                           .Replace("#LRotationROM", model.NeckFFLeft)
                                           .Replace("#RRotationROM", model.NeckFFRight)
                                           .Replace("#ExtensionROM", model.NeckExt)
                                           .Replace("#LLateralFlexionROM", model.NeckExtLeft)
                                           .Replace("#RLateralFlexionROM", model.NeckExtRight)
                                           .Replace("#RLateralFlexionROM", model.NeckExtRight)
                                           .Replace("#topSection", topSection);
                    break;
                case "midback":
                    htmlString = htmlString.Replace("#MbFFROM", model.MbFFROM)
                                           .Replace("#MbFFLeft", model.MbFFLeft)
                                           .Replace("#MbFFRight", model.MbFFRight)
                                           .Replace("#MbExt", model.MbExt);
                    break;
                case "lowback":
                    htmlString = htmlString.Replace("#LbFFROM", model.LBFFROM)
                                           .Replace("#LbFFLeft", model.LBFFLeft)
                                           .Replace("#LbFFRight", model.LBFFRight)
                                           .Replace("#LbExt", model.LBExt)
                                           .Replace("#SLRTest", model.LBSlrTest)
                                            .Replace("#topSection", topSection);
                    break;
                case "left shoulder":
                    htmlString = htmlString.Replace("#AbductionROM", model.LSHAbductionROM)
                                           .Replace("#ExternalRotationROM", model.LSHERROM)
                                           .Replace("#FlexionROM", model.LSHFlexionROM)
                                           .Replace("#InternalRotationROM", model.LSHIRROM)
                                           .Replace("#AdductionROM", model.LSHAdductionROM)
                                           .Replace("#ExtensionROM", model.LSHExtOM)
                                           .Replace("#side", "LEFT");
                    break;
                case "right shoulder":
                    htmlString = htmlString.Replace("#AbductionROM", model.RSHAbductionROM)
                                           .Replace("#ExternalRotationROM", model.RSHERROM)
                                           .Replace("#FlexionROM", model.RSHFlexionROM)
                                           .Replace("#InternalRotationROM", model.RSHIRROM)
                                           .Replace("#AdductionROM", model.RSHAdductionROM)
                                           .Replace("#ExtensionROM", model.RSHExtOM)
                                           .Replace("#side", "RIGHT");
                    break;
                case "left knee":
                    htmlString = htmlString.Replace("#FlexionROM", model.LKNFlexionROM)
                                           .Replace("#ExtensionROM", model.LKNExtROM)
                                           .Replace("#FlexionNormal", model.LKNFlexionNormal)
                                           .Replace("#ExtensionNormal", model.LKNExtNormal)
                                           .Replace("#FlexionTitle", model.LKNTitleROM)
                                           .Replace("#ExtensionTitle", model.LKNExtTitleROM)
                                           .Replace("#side", "LEFT");
                    break;
                case "right knee":
                    htmlString = htmlString.Replace("#FlexionROM", model.RKNFlexionROM)
                                          .Replace("#ExtensionROM", model.RKNExtROM)
                                          .Replace("#FlexionNormal", model.RKNFlexionNormal)
                                          .Replace("#ExtensionNormal", model.RKNExtNormal)
                                          .Replace("#FlexionTitle", model.RKNTitleROM)
                                          .Replace("#ExtensionTitle", model.RKNExtTitleROM)
                                          .Replace("#side", "RIGHT");
                    break;
                case "left ankle":
                    htmlString = htmlString.Replace("#PlantarFlexionROM", model.LAnkleFlexionROM)
                                           .Replace("#InversionROM", model.LAnkleInversionROM)
                                           .Replace("#DorsiflexionROM", model.LAnkleDorsiflexionROM)
                                           .Replace("#EversionROM", model.LAnkleEversionROM)
                                           .Replace("#side", "LEFT");

                    break;
                case "right ankle":
                    htmlString = htmlString.Replace("#PlantarFlexionROM", model.RAnkleFlexionROM)
                                           .Replace("#InversionROM", model.RAnkleInversionROM)
                                           .Replace("#DorsiflexionROM", model.RAnkleDorsiflexionROM)
                                           .Replace("#EversionROM", model.RAnkleEversionROM)
                                           .Replace("#side", "RIGHT");
                    break;
                case "left elbow":
                    htmlString = htmlString.Replace("#FlexionROM", model.LElbowFlexionROM)
                                           .Replace("#ExtensionROM", model.LElbowExtensionROM)
                                           .Replace("#SupinationROM", model.LElbowSupinationROM)
                                           .Replace("#PronationROM", model.LElbowPronationROM)
                                           .Replace("#side", "LEFT");
                    break;
                case "right elbow":
                    htmlString = htmlString.Replace("#FlexionROM", model.RElbowFlexionROM)
                                           .Replace("#ExtensionROM", model.RElbowExtensionROM)
                                           .Replace("#SupinationROM", model.RElbowSupinationROM)
                                           .Replace("#PronationROM", model.RElbowPronationROM)
                                           .Replace("#side", "RIGHT");
                    break;
                case "left hip":
                    htmlString = htmlString.Replace("#FlexionROM", model.LHipFlexionROM)
                                           .Replace("#AdductionROM", model.LHipExtensionROM)
                                           .Replace("#ExtensionROM", model.LHipExtensionROM)
                                           .Replace("#InternalRotationROM", model.LHipIRotationROM)
                                           .Replace("#AbductionROM", model.LHipAbductionROM)
                                           .Replace("#ExternalRotationROM", model.LHipERotationROM)
                                           .Replace("#side", "LEFT");
                    break;
                case "right hip":
                    htmlString = htmlString.Replace("#FlexionROM", model.RHipFlexionROM)
                                           .Replace("#AdductionROM", model.RHipExtensionROM)
                                           .Replace("#ExtensionROM", model.RHipExtensionROM)
                                           .Replace("#InternalRotationROM", model.RHipIRotationROM)
                                           .Replace("#AbductionROM", model.RHipAbductionROM)
                                           .Replace("#ExternalRotationROM", model.RHipERotationROM)
                                            .Replace("#side", "RIGHT");
                    break;
                case "right wrist":
                    htmlString = htmlString.Replace("#FlexionROM", model.RWristFlexionROM)
                                           .Replace("#UlnarDeviationROM", model.RWristUDROM)
                                           .Replace("#ExtensionROM", model.RWristExtensionROM)
                                           .Replace("#RadialDeviationROM", model.RWristRDROM)
                                           .Replace("#side", "RIGHT");

                    break;
                case "left wrist":
                    htmlString = htmlString.Replace("#FlexionROM", model.LWristFlexionROM)
                                           .Replace("#UlnarDeviationROM", model.LWristUDROM)
                                           .Replace("#ExtensionROM", model.LWristExtensionROM)
                                           .Replace("#RadialDeviationROM", model.LWristRDROM)
                                             .Replace("#side", "LEFT");
                    break;
                default:
                    rom = "No ROM data available for this body part.";
                    break;
            }
            return htmlString;
        }

        public string GetOtherROM(string NeckFFROM, string NeckFFLeft, string NeckFFRight,
            string NeckExt, string NeckExtLeft, string NeckExtRight, string path)
        {
            string rom = "";

            var templateDir = Path.Combine(path, "templates");

            //var filePath = templateDir + "/" + HttpContext.Session.GetString(SessionKeys.SessionCmpClientId) + "/BHF";
            var filePath = templateDir + "/KDVPC/Other.html";


            // 2. Read the entire file content into a string asynchronously
            string htmlString = System.IO.File.ReadAllText(filePath);

            htmlString = htmlString.Replace("#FlexionTitle", NeckFFROM)
                                          .Replace("#FlexionROM", NeckFFLeft)
                                          .Replace("#FlexionNormal", NeckFFRight)
                                          .Replace("#ExtTitle", NeckExt)
                                          .Replace("#ExtRROM", NeckExtLeft)
                                          .Replace("#ExtRNormal", NeckExtRight);

            return htmlString;

        }
        #endregion

        #region History

       

        public string GenerateHistory(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var sentences = new List<string>();

            // Determine pronouns (safe if Gender is null/blank)
            bool isFemale = string.Equals(model.Gender?.Trim(), "Female", StringComparison.OrdinalIgnoreCase);
            string pronounSubj = isFemale ? "she" : "he";
            string pronounSubjCap = isFemale ? "She" : "He";
            string pronounPoss = isFemale ? "her" : "his";
            string pName = $"{model.FN} {model.LN}".Trim();

            // 1. Encounter / Introduction
            string accidentType = string.Equals(model.InjuryType?.Trim(), "wc", StringComparison.OrdinalIgnoreCase)
                ? "work-related incident"
                : "motor vehicle accident";

            string formattedDoa = "an unspecified date";
            if (!string.IsNullOrWhiteSpace(model.lblDOA))
            {
                formattedDoa = DateTime.TryParse(model.lblDOA.Trim(), out DateTime parsedDoa)
                    ? parsedDoa.ToString("MM/dd/yyyy")
                    : model.lblDOA.Trim();
            }

            string title = isFemale ? "Ms." : "Mr.";
            string patientName = !string.IsNullOrWhiteSpace(pName) ? pName : "Patient";
            string handedness = !string.IsNullOrWhiteSpace(model.DominantHand) ? model.DominantHand.Trim() : "right-handed";

            string doeStr = !string.IsNullOrWhiteSpace(model.DOE) ? $"On {model.DOE.Trim()}, " : string.Empty;
            string ageRaw = Convert.ToString(model.Age)?.Trim();
            string ageStr = !string.IsNullOrWhiteSpace(ageRaw) && ageRaw != "0" ? $"{ageRaw}-year-old " : string.Empty;
            string genderStr = !string.IsNullOrWhiteSpace(model.Gender) ? model.Gender.Trim().ToLower() : "patient";

            sentences.Add($"{doeStr}{title} {patientName}, a {handedness} {ageStr}{genderStr} presents for the initial evaluation of the injuries sustained in a {accidentType} which occurred on {formattedDoa}.");

            // 2. Patient Role & Impact Type
            var patientType = model.PatientType?.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x))?.Trim();
            var vehicleHit = model.VehicleHit?.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x))?.Trim();

            if (!string.IsNullOrWhiteSpace(patientType) || !string.IsNullOrWhiteSpace(vehicleHit))
            {
                string roleText;
                if (!string.IsNullOrWhiteSpace(patientType))
                {
                    if (patientType.Equals("Belted Driver", StringComparison.OrdinalIgnoreCase))
                        roleText = "the restrained driver of a vehicle";
                    else if (patientType.Equals("Pedestrian", StringComparison.OrdinalIgnoreCase))
                        roleText = "a pedestrian";
                    else if (patientType.Equals("Bicyclist", StringComparison.OrdinalIgnoreCase))
                        roleText = "a bicyclist";
                    else
                        roleText = $"a {patientType.ToLower()}";
                }
                else
                {
                    roleText = "an occupant of a vehicle";
                }

                string hitText = !string.IsNullOrWhiteSpace(vehicleHit)
                    ? $" which was involved in a {vehicleHit.ToLower()} collision."
                    : ".";

                sentences.Add($"The patient states {pronounSubj} was {roleText}{hitText}");
            }

            // 3. Free-text Mechanism of Accident (NFDescription)
            if (!string.IsNullOrWhiteSpace(model.NFDescription))
            {
                string desc = model.NFDescription.Trim();
                if (!desc.EndsWith(".")) desc += ".";
                sentences.Add($"Patient states {desc}");
            }

            // 4. Direct Impact
            if (string.Equals(model.DirectImpact?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase) &&
                !string.IsNullOrWhiteSpace(model.DirectImpactBodyPart))
            {
                sentences.Add($"Due to the impact, {pronounSubj} injured {pronounPoss} {model.DirectImpactBodyPart.Trim()}.");
            }

            // 5. Loss of Consciousness
            if (string.Equals(model.LoseConsciousness?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
            {
                string locDuration = !string.IsNullOrWhiteSpace(model.LOCForHowLong)
                    ? $" for {model.LOCForHowLong.Trim()}"
                    : string.Empty;
                sentences.Add($"Patient had loss of consciousness{locDuration}.");
            }

            // 6. EMS
            if (string.Equals(model.EMS?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
            {
                sentences.Add("The patient states that an EMS team arrived.");
            }

            // 7. Hospital Visit
            if (string.Equals(model.Hospital?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
            {
                string hospName = !string.IsNullOrWhiteSpace(model.HospitalName)
                    ? model.HospitalName.Trim()
                    : "the hospital";

                string transportMethod = !string.IsNullOrWhiteSpace(model.TransportOther)
                    ? model.TransportOther.Trim()
                    : (!string.IsNullOrWhiteSpace(model.Transport) ? model.Transport.Trim() : string.Empty);

                string transportStr = !string.IsNullOrWhiteSpace(transportMethod)
                    ? (transportMethod.ToLower().Contains("with") || transportMethod.ToLower().Contains("by")
                        ? transportMethod.ToLower()
                        : $"with {transportMethod.ToLower()}")
                    : string.Empty;

                string timingStr = string.Equals(model.SameDay?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase)
                    ? "the same day the accident occurred"
                    : (!string.IsNullOrWhiteSpace(model.DaysLater) ? $"{model.DaysLater.Trim()} days after the accident occurred" : "subsequently");

                string hospSentence = $"Patient went to {hospName} {transportStr} {timingStr}.";
                sentences.Add(hospSentence);

                // Hospital Tests
                if (string.Equals(model.IsHospitalTest?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
                {
                    var validTests = model.HospitalTest?
                        .Where(t => !string.IsNullOrWhiteSpace(t))
                        .Select(t => t.Trim())
                        .ToList();

                    string tests = (validTests != null && validTests.Any())
                        ? string.Join(" and ", validTests)
                        : "diagnostic testing";

                    string testOther = !string.IsNullOrWhiteSpace(model.HospitalTestOther)
                        ? $" {model.HospitalTestOther.Trim()}"
                        : string.Empty;

                    sentences.Add($"At the hospital, the patient had {tests}{testOther}.");
                }

                // Hospital Medication
                if (string.Equals(model.IsHospitalMedication?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
                {
                    string meds = !string.IsNullOrWhiteSpace(model.HospitalMedication)
                        ? model.HospitalMedication.Trim()
                        : "pain medication";

                    sentences.Add($"At the hospital, prescription was given for {meds}.");
                }
            }

            // 8. Past Accident
            if (string.Equals(model.IsAccidentPast?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase))
            {
                string pastDate = !string.IsNullOrWhiteSpace(model.AccidentPast) ? model.AccidentPast.Trim() : "a previous date";
                string injuredParts = !string.IsNullOrWhiteSpace(model.AccidentBodyPart) ? model.AccidentBodyPart.Trim() : "";
                string recovered = model.IsAccidentRecover;

                string recoveryStr = string.IsNullOrWhiteSpace(recovered) ? "" : (recovered.ToLower() == "yes" ? "has completely recovered" : "has not completely recovered");
                if (!string.IsNullOrEmpty(injuredParts))
                    sentences.Add($"Patient had a previous accident on {pastDate} and injured {pronounPoss} {injuredParts} and {recoveryStr}.");
                else if (!string.IsNullOrEmpty(recoveryStr))
                    sentences.Add($"Patient had a previous accident on {pastDate} and {recoveryStr}.");
                else
                    sentences.Add($"Patient had a previous accident on {pastDate}.");
            }

            // Complaints (safe if InjuryType or Complaints is null/empty)
            var validComplaints = model.Complaints?
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Select(c => c.Trim())
                .ToList();

            if (!string.IsNullOrWhiteSpace(model.InjuryType) &&
                !string.Equals(model.InjuryType.Trim(), "mm", StringComparison.OrdinalIgnoreCase) &&
                validComplaints != null && validComplaints.Any())
            {
                string complaintsText = (validComplaints.Count switch
                {
                    0 => string.Empty,
                    1 => validComplaints[0],
                    2 => $"{validComplaints[0]} and {validComplaints[1]}",
                    _ => $"{string.Join(", ", validComplaints.Take(validComplaints.Count - 1))} and {validComplaints[^1]}"
                }).ToLower();
                sentences.Add($"During the accident, the patient reports injuries to {complaintsText}");
            }

            // 9. Physical Therapy & Chiropractic Care
            bool hadPT = string.Equals(model.PT?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase);
            bool hadChiro = string.Equals(model.Chiro?.Trim(), "Yes", StringComparison.OrdinalIgnoreCase);

            string ptFreqStr = !string.IsNullOrWhiteSpace(model.PTFreq) ? $" {model.PTFreq.Trim()}x a week" : string.Empty;
            string chiroFreqStr = !string.IsNullOrWhiteSpace(model.ChiroFreq) ? $" {model.ChiroFreq.Trim()}x a week" : string.Empty;

            if (hadPT && hadChiro)
            {
                sentences.Add($"The patient has been receiving physical therapy{ptFreqStr} and chiropractic care{chiroFreqStr}.");
            }
            else if (hadPT)
            {
                sentences.Add($"The patient has been receiving physical therapy{ptFreqStr}.");
            }
            else if (hadChiro)
            {
                sentences.Add($"The patient has been receiving chiropractic care{chiroFreqStr}.");
            }

            // Clean multiple whitespace characters and join sentences
            string fullParagraph = string.Join(" ", sentences);
            return Regex.Replace(fullParagraph, @"\s{2,}", " ").Trim();
        }
        public string GeneratePmh(string isPmh, List<string> pmhList, string pmhOther)
        {
            // 1. If "No"
            if (string.Equals(isPmh, "No", StringComparison.OrdinalIgnoreCase))
            {
                return "Noncontributory.";
            }

            // 2. If "Yes"
            if (string.Equals(isPmh, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                var conditions = new List<string>();

                // Add selected checkboxes
                if (pmhList != null && pmhList.Count > 0)
                {
                    conditions.AddRange(pmhList.Where(x => !string.IsNullOrWhiteSpace(x)));
                }

                // Add "Other" if provided
                if (!string.IsNullOrWhiteSpace(pmhOther))
                {
                    conditions.Add(pmhOther.Trim());
                }

                // If "Yes" was selected but nothing was checked or typed
                if (conditions.Count == 0)
                {
                    return "Past medical history is positive, but no conditions were specified.";
                }

                // Single condition
                if (conditions.Count == 1)
                {
                    return $"{conditions[0]}.";
                }

                // Multiple conditions joined with commas and "and"
                string formattedList = string.Join(", ", conditions.Take(conditions.Count - 1))
                                       + " and "
                                       + conditions.Last();

                return $"{formattedList}.";
            }

            return string.Empty;
        }

        public string GeneratePsh(string isSmh, string pshDetails)
        {
            // 1. If "No"
            if (string.Equals(isSmh, "No", StringComparison.OrdinalIgnoreCase))
            {
                return "Noncontributory.";
            }

            // 2. If "Yes"
            if (string.Equals(isSmh, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                // If the user selected "Yes" but left the text box empty
                if (string.IsNullOrWhiteSpace(pshDetails) ||
                    string.Equals(pshDetails.Trim(), "none", StringComparison.OrdinalIgnoreCase))
                {
                    return "Past surgical history is positive, but no details were specified.";
                }

                // Clean up text and ensure it ends with a single period
                string details = pshDetails.Trim().TrimEnd('.');

                return $"{details}.";
            }

            return string.Empty;
        }

        public string GenerateMeds(string meds, string medsDetails)
        {
            // 1. If "No"
            if (string.Equals(meds, "No", StringComparison.OrdinalIgnoreCase))
            {
                return "None.";
            }

            // 2. If "Yes"
            if (string.Equals(meds, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                // If "Yes" was selected but the text field is empty
                if (string.IsNullOrWhiteSpace(medsDetails) ||
                    string.Equals(medsDetails.Trim(), "none", StringComparison.OrdinalIgnoreCase))
                {
                    return "Patient reports taking medications, but none were specified.";
                }

                // Remove trailing periods to avoid double punctuation ("..")
                string cleanDetails = medsDetails.Trim().TrimEnd('.');

                return $"{cleanDetails}.";
            }

            return string.Empty;
        }



        public string GenerateAllergy(string allergy, string allergyDetails)
        {
            // 1. If "No"
            if (string.Equals(allergy, "No", StringComparison.OrdinalIgnoreCase))
            {
                return "NO KNOWN DRUG ALLERGIES.";
            }

            // 2. If "Yes"
            if (string.Equals(allergy, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                // If "Yes" was selected but the text field is empty
                if (string.IsNullOrWhiteSpace(allergyDetails) ||
                    string.Equals(allergyDetails.Trim(), "none", StringComparison.OrdinalIgnoreCase))
                {
                    return "Patient reports drug allergies, but no details were specified.";
                }

                // Remove trailing period to avoid double punctuation
                string cleanDetails = allergyDetails.Trim().TrimEnd('.');

                return $"{cleanDetails}.";
            }

            return string.Empty;
        }

        public string GenerateGait(string gaitRadio, List<string> gaitCheckboxes, string gaitOther)
        {
            // 1. Primary gait (defaults to 'Normal' if nothing selected)
            string primaryGait = string.IsNullOrWhiteSpace(gaitRadio) ? "Normal" : gaitRadio.Trim();

            // 2. Check if cane checkbox was selected
            bool hasCane = gaitCheckboxes != null &&
                           gaitCheckboxes.Any(x => x.Equals("Ambulates with a cane", StringComparison.OrdinalIgnoreCase));

            // 3. Clean up other text
            string otherDetails = !string.IsNullOrWhiteSpace(gaitOther) ? gaitOther.Trim().TrimEnd('.') : string.Empty;

            // Case A: Normal gait with no assistive devices or extra notes
            if (primaryGait.Equals("Normal", StringComparison.OrdinalIgnoreCase) && !hasCane && string.IsNullOrEmpty(otherDetails))
            {
                return "Normal.";
            }

            // Case B: Normal gait but uses a cane
            if (primaryGait.Equals("Normal", StringComparison.OrdinalIgnoreCase) && hasCane && string.IsNullOrEmpty(otherDetails))
            {
                return "Normal, but patient ambulates with a cane.";
            }

            // Case C: Antalgic / Altered or with notes
            var sentenceParts = new List<string>();

            primaryGait = CapitalizeFirstLetter(primaryGait);

            if (!string.IsNullOrEmpty(otherDetails))
            {
                sentenceParts.Add($"{primaryGait} ({otherDetails})");
            }
            else
            {
                sentenceParts.Add($"{primaryGait}");
            }

            if (hasCane)
            {
                sentenceParts.Add("Patient ambulates with a cane");
            }

            return string.Join(". ", sentenceParts) + ".";
        }

        public string GenerateGait(string gaitRdo,
   string gaitOther,
   string gaitOtherTxt)
        {
            var sentences = new List<string>();

            // 1. Gait pattern (Radio: GAITrdo)
            if (!string.IsNullOrWhiteSpace(gaitRdo))
            {
                string gait = gaitRdo.Trim().ToLower();
                string article = "aeiou".IndexOf(gait[0]) >= 0 ? "an" : "a";

                sentences.Add($"The patient has {article} {gait} gait pattern.");
            }

            // 2. Ambulates with (Radio: GAITOther + Textbox: GAITOthertxt)
            string device = gaitOther?.Trim().ToLower();
            string extra = gaitOtherTxt?.Trim();

            if (!string.IsNullOrWhiteSpace(device) && !string.IsNullOrWhiteSpace(extra))
            {
                sentences.Add($"The patient ambulates with a {device} ({extra}).");
            }
            else if (!string.IsNullOrWhiteSpace(device))
            {
                sentences.Add($"The patient ambulates with a {device}.");
            }
            else if (!string.IsNullOrWhiteSpace(extra))
            {
                sentences.Add($"The patient ambulates with {extra}.");
            }

            return string.Join(" ", sentences);
        }
        #endregion

        #region ROS

        private readonly List<string> AllRosOptions = new List<string>
        {
            "headaches",
            "chest pain/shortness of breath",
            "abdominal pain",
            "dizziness",
            "nausea",
            "ringing in ears",
            "bladder incontinence",
            "bowel incontinence",
            "seizure history",
            "sleep issues/difficulty",
            "anxiety/depression",
            "muscle spasms"

        };

        

        public string GenerateRos(List<string> selectedRos, string rosOther = null)
        {
            var admits = new List<string>();

            // 1. Gather all selected options
            if (selectedRos != null)
            {
                admits.AddRange(selectedRos.Where(s => !string.IsNullOrWhiteSpace(s)).Select(s => s.Trim()));
            }

            // Add custom other symptom if filled
            if (!string.IsNullOrWhiteSpace(rosOther))
            {
                admits.Add(rosOther.Trim());
            }

            // 2. Gather unselected options (Denies)
            var denies = AllRosOptions
                .Where(opt => !admits.Any(a => string.Equals(a, opt, StringComparison.OrdinalIgnoreCase)))
                .ToList();

            // 3. Build sentences
            var parts = new List<string>();

            if (admits.Any())
            {
                parts.Add($"The patient admits to {FormatList(admits)}.");
            }

            if (denies.Any())
            {
                parts.Add($"The patient denies {FormatList(denies)}.");
            }

            return string.Join(" ", parts);
        }

        public string GenerateRosIrina(AIIntakeFormModel model)
        {
            var items = new (string Label, string SystemKey, string Value)[]
 {
            ("GENERAL", "General", model.GeneralROS),
            ("SKIN", "Skin", model.SkinROS),
            ("HEENT", "HEENT", model.HEENTROS),
            ("NECK", "Neck", model.NeckROS),
            ("CARDIOVASCULAR", "Cardiovascular", model.CardiovascularROS),
            ("RESPIRATORY", "Respiratory", model.RespiratoryROS),
            ("GASTROINTESTINAL", "Gastrointestinal", model.GastrointestinalROS),
            ("URINARY", "Urinary", model.UrinaryROS),
            ("PERIPHERAL VASCULAR", "Peripheral vascular", model.PeripheralvascularROS),
            ("MUSCULOSKELETAL", "Musculoskeletal", model.MusculoskeletalROS),
            ("NEUROLOGICAL", "Neurological", model.NeurologicalROS),
            ("ENDOCRINE", "Endocrine", model.EndocrineROS)
 };

            var sb = new StringBuilder();

            foreach (var item in items)
            {
                if (!string.IsNullOrWhiteSpace(item.Value))
                {
                    // Custom user text entered (e.g. "pain, stiffness")
                    string description = item.Value.Trim();
                    if (!description.EndsWith("."))
                    {
                        description += ".";
                    }
                    sb.AppendLine($"{item.Label}: {description}");
                }
            }
            return sb.ToString().TrimEnd();
        }

        // Helper to format items with commas and "and"
        private string FormatList(List<string> items)
        {
            if (items == null || items.Count == 0) return string.Empty;
            if (items.Count == 1) return items[0];
            if (items.Count == 2) return $"{items[0]} and {items[1]}";

            return $"{string.Join(", ", items.Take(items.Count - 1))} and {items.Last()}";
        }

        #endregion

        #region ADL
        public string GenerateADL(AIIntakeFormModel model)
        {
            if (model == null) return string.Empty;

            var items = new List<(string Activity, string Perform, string Comment, string Difficulty)>
        {
            ("Personal hygiene, grooming, dressing, toileting", model.ADLPersonalHygienePerform, model.ADLPersonalHygieneDifficulty,model.ADLPersonalHygieneDifficultyRadio),
            ("Walking, transferring, ambulating", model.ADLWalkingPerform, model.ADLWalkingDifficulty,model.ADLWalkingDifficultyRadio),
            ("Eating independently", model.ADLEatingPerform, model.ADLEatingDifficulty, model.ADLEatingDifficultyRadio),
            ("Cook, clean, maintain households", model.ADLHouseholdPerform, model.ADLHouseholdDifficulty,model.ADLHouseholdDifficultyRadio),
            ("Shop for food", model.ADLShoppingPerform, model.ADLShoppingDifficulty,model.ADLShoppingDifficultyRadio),
            ("Sleeping", model.ADLSleepingPerform,model.ADLSleepingDifficulty ,model.ADLSleepingDifficultyRadio)
        };

            var sb = new StringBuilder();

            foreach (var (activity, perform, comment, difficulty) in items)
            {
                string line = FormatAdlRow(activity, perform, comment, difficulty);
                if (!string.IsNullOrEmpty(line))
                {
                    sb.AppendLine("<p>" + line + "</p>");
                }
            }

            return sb.ToString().TrimEnd();
        }

        private string FormatAdlRow(string activity, string perform, string rawComment, string difficulty)
        {
            string comment = rawComment?.Trim()?.TrimEnd('.');
            string strdifficulty = "";

            if (string.Equals(difficulty, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                strdifficulty = "with difficulty";
            }


            // 1. When Perform (Yes) is selected
            if (string.Equals(perform, "Yes", StringComparison.OrdinalIgnoreCase))
            {
                return !string.IsNullOrEmpty(comment)
                    ? $"{activity} - able to perform {strdifficulty} {comment}."
                    : $"{activity} - able to perform {strdifficulty}.";
            }

            // 2. When Not Perform (No) is selected
            if (string.Equals(perform, "No", StringComparison.OrdinalIgnoreCase))
            {
                return !string.IsNullOrEmpty(comment)
                    ? $"{activity} - cannot perform {strdifficulty} {comment}."
                    : $"{activity} - cannot perform {strdifficulty}.";
            }

            // 3. Neither radio is checked, but comments exist
            if (!string.IsNullOrEmpty(comment))
            {
                return $"{activity} {strdifficulty}- {comment}.";
            }

            return null;
        }
        #endregion

        #region Occupation
        public string GenerateOccupation(string occupation, string jobTitle)
        {
            // 1. If "No"
            if (string.IsNullOrEmpty(occupation))
            {
                return string.Empty;
            }
            else
            {

                if (!string.IsNullOrWhiteSpace(jobTitle))
                {
                    return "Patient worked as " + occupation.TrimEnd('.') + ". " + jobTitle;
                }

                return "Patient worked as " + occupation.TrimEnd('.') + ".";
            }

        }


        

        private string FormatListWithAnd(List<string> items)
        {
            if (items == null || items.Count == 0) return string.Empty;
            if (items.Count == 1) return items[0];
            if (items.Count == 2) return $"{items[0]} and {items[1]}";

            return $"{string.Join(", ", items.Take(items.Count - 1))} and {items.Last()}";
        }
        #endregion

        #region Recommandation
        private static readonly HashSet<string> TherapyOptions = new(StringComparer.OrdinalIgnoreCase)
        {
            "PT", "Chiro", "Acupuncture", "HEP"
        };
        public string GenerateRecommandation(AIIntakeFormModel model)
        {
            var sentences = new List<string>();

            // 1. Recommend (PT, Chiro, Acupuncture, HEP)
            var recommendTherapies = model.RECOMMENDATIONS
                .Where(r => !string.IsNullOrWhiteSpace(r) && TherapyOptions.Contains(r.Trim()))
                .Select(r => r.Trim())
                .ToList();

            if (recommendTherapies.Any())
            {
                sentences.Add($"Recommend {JoinWithAnd(recommendTherapies)}.");
            }

            // 2. Recommend to continue (PT, Chiro, Acupuncture, HEP)
            var continueTherapies = model.RECOMMENDATIONSCONTINUE
                .Where(r => !string.IsNullOrWhiteSpace(r))
                .Select(r => r.Trim())
                .ToList();

            if (continueTherapies.Any())
            {
                sentences.Add($"Recommend to continue {JoinWithAnd(continueTherapies)}.");
            }

            // 3. Recommend to continue current medications
            if (model.RECOMMENDATIONS.Any(r => r.Equals("Continue current medications", StringComparison.OrdinalIgnoreCase)))
            {
                sentences.Add("Recommend to continue current medications.");
            }

            // 4. Prescribed Medications (only include dosages for checked medications)
            var prescribedMeds = BuildMedicationList(model);
            if (prescribedMeds.Any())
            {
                sentences.Add($"{JoinWithAnd(prescribedMeds)} prescribed.");
            }

            // 5. Med Supplies
            var supplies = model.Medsupplies
                .Where(s => !string.IsNullOrWhiteSpace(s))
                .Select(s => s.Trim().TrimEnd('.'))
                .ToList();

            if (!string.IsNullOrWhiteSpace(model.MedSuppliesOther))
            {
                supplies.Add(model.MedSuppliesOther.Trim().TrimEnd('.'));
            }

            if (supplies.Any())
            {
                sentences.Add($"Med supplies: {JoinWithAnd(supplies)}.");
            }

            // 6. Refer to orthopedist / Spine surgeon / Other
            bool referOrtho = model.RECOMMENDATIONS.Any(r => r.Equals("Refer to orthopedist", StringComparison.OrdinalIgnoreCase));
            bool referSpine = model.RECOMMENDATIONS.Any(r => r.Equals("Spine surgeon", StringComparison.OrdinalIgnoreCase));

            var referrals = new List<string>();
            if (referOrtho) referrals.Add("orthopedist");
            if (referSpine) referrals.Add("spine surgeon");
            if (!string.IsNullOrWhiteSpace(model.orthopedistother)) referrals.Add(model.orthopedistother.Trim().TrimEnd('.'));

            if (referrals.Any())
            {
                sentences.Add($"Refer to {JoinWithAnd(referrals)}.");
            }

            // 7. Follow-up with orthopedist
            if (model.RECOMMENDATIONS.Any(r => r.Equals("Follow-up with orthopedist", StringComparison.OrdinalIgnoreCase)))
            {
                sentences.Add("Follow-up with orthopedist.");
            }

            // 8. Additional Free-Text Recommendations
            AddSentenceIfNotEmpty(sentences, model.RecommandationOther1);
            AddSentenceIfNotEmpty(sentences, model.RecommandationOther2);

            return string.Join(" ", sentences);
        }
        private List<string> BuildMedicationList(AIIntakeFormModel model)
        {
            var result = new List<string>();

            var dosageLookup = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase)
            {
                ["cyclobenzaprine"] = model.cyclobenzaprine,
                ["Vimovo"] = model.Vimovo,
                ["lidocaine"] = model.lidocaine,
                ["capsaicin"] = model.capsaicin,
                ["Dolobid"] = model.Dolobid,
                ["methyl salicylate"] = model.methyl
            };

            foreach (var med in model.currentmedications.Where(m => !string.IsNullOrWhiteSpace(m)))
            {
                string medName = med.Trim();
                if (dosageLookup.TryGetValue(medName, out var dosage) && !string.IsNullOrWhiteSpace(dosage))
                {
                    result.Add($"{medName} {dosage.Trim().TrimEnd('.')}");
                }
                else
                {
                    result.Add(medName);
                }
            }

            if (!string.IsNullOrWhiteSpace(model.PrescribedMedicationText1))
            {
                result.Add(model.PrescribedMedicationText1.Trim().TrimEnd('.'));
            }

            return result;
        }

        private static void AddSentenceIfNotEmpty(List<string> sentences, string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return;

            string cleaned = text.Trim();
            if (!cleaned.EndsWith("."))
            {
                cleaned += ".";
            }
            sentences.Add(cleaned);
        }

        // Helper: Formats list into "Item 1, Item 2 and Item 3"
        //private  string FormatListWithAnd(List<string> items)
        //{
        //    if (items == null || items.Count == 0) return string.Empty;
        //    if (items.Count == 1) return items[0];
        //    if (items.Count == 2) return $"{items[0]} and {items[1]}";
        //    return $"{string.Join(", ", items.Take(items.Count - 1))} and {items.Last()}";
        //}
        #endregion

        #region Private Method

        public string CapitalizeFirstLetter(string input)
        {
            if (string.IsNullOrEmpty(input))
                return input;

            return char.ToUpperInvariant(input[0]) + input.Substring(1);
        }

        #endregion

    }
}
