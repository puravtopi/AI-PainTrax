namespace PainTrax.Web.ViewModel
{
    public class AIIntakeFormModel
    {
        public string Address { get; set; }
        public string City { get; set; }
        public string state { get; set; }
        public string Zip { get; set; }
        public string home_ph { get; set; }
        public string mobile { get; set; }
        public string email { get; set; }
        public string vaccinated { get; set; }
        public string ssn { get; set; }
        public string mc { get; set; }
        public string mc_details { get; set; }

        // primary Insuance
        public string prime_cmpname { get; set; }
        public string prime_address { get; set; }
        public string prime_phone { get; set; }
        public string prime_claim_no { get; set; }
        public string prime_policy_no { get; set; }
        public string prime_WCB_group { get; set; }

        // Secondary Insuance
        public string sec_cmpname { get; set; }
        public string sec_address { get; set; }
        public string sec_phone { get; set; }
        public string sec_claim_no { get; set; }
        public string sec_policy_no { get; set; }
        public string sec_WCB_group { get; set; }

        // Employer Details
        public string emp_name { get; set; }
        public string emp_address { get; set; }
        public string emp_phone { get; set; }
        public string emp_fax_no { get; set; }

        // Attorney Details
        public string attory_name { get; set; }
        public string attory_phone { get; set; }
        public string attory_email { get; set; }
        public string? Paralegal { get; set; }


        // Adjuster Details
        public string adj_name { get; set; }
        public string adj_phone { get; set; }
        public string adj_email { get; set; }
        public string adj_fax_no { get; set; }
        public string Id { get; set; }
        public string FN { get; set; }
        public string LN { get; set; }
        public string Age { get; set; }
        public string LocationId { get; set; }
        public string ProviderId { get; set; }
        public string DOA { get; set; }
        public string DOB { get; set; }
        public string DOE { get; set; }
        public string EMS { get; set; }
        public string IsPMH { get; set; }
        public List<string> PMH { get; set; }
        public string PPD { get; set; }
        public string IsSMH { get; set; }
        public string PSH { get; set; }
        public string Sit { get; set; }
        public string Meds { get; set; }
        public string Walk { get; set; }
        public string HdId { get; set; }
        public string Chiro { get; set; }
        public string Smoke { get; set; }
        public string Stand { get; set; }
        public string Airbag { get; set; }
        public string Gender { get; set; }
        public string Height { get; set; }
        public string Heightft { get; set; }
        public string Heightinch { get; set; }
        public string PTFreq { get; set; }
        public string Police { get; set; }
        public string SitMin { get; set; }
        public List<string> Unable { get; set; }
        public string Weight { get; set; }
        public string SpO { get; set; }
        public string HR { get; set; }
        public string BMI { get; set; }
        public string LblDOA { get; set; }
        public string Alcohol { get; set; }
        public string Allergy { get; set; }
        public List<string> LKnType { get; set; }
        public List<string> LShType { get; set; }
        public List<string> RKnType { get; set; }
        public List<string> RShInsp { get; set; }
        public string RShReachOverhead { get; set; }
        public string RShReachBack { get; set; }
        public string RShSleepIssue { get; set; }
        public List<string> RShPalp { get; set; }
        // Palpable taut bands / trigger points
        public string? rshpalpabletaut { get; set; } // "left", "right", "bilateral"
        public List<string> rshpalpableOptions { get; set; } = new();
        public string RShProm { get; set; }
        public List<string> RShType { get; set; }
        public string Records { get; set; }
        public string Activity { get; set; }
        public string BodyPart { get; set; }
        public string Cannabis { get; set; }
        public string Hospital { get; set; }
        public string Incident { get; set; }
        public string JobTitle { get; set; }
        public string PMHOther { get; set; }
        public string PTRelief { get; set; }
        public List<string> RShNeuro { get; set; }
        public List<string> RShTests { get; set; } = new();
        public List<string> LshTests { get; set; } = new();
        public string StandMin { get; set; }
        public string ChiroFreq { get; set; }
        public string IsWorking { get; set; }
        public string DisabilityPercentage { get; set; }
        public string Mechanism { get; set; }
        public string MedsOther { get; set; }
        public string OtherMeds { get; set; }
        public string PreInjury { get; set; }
        public string Transport { get; set; }
        public List<string> Complaints { get; set; }
        public string Compliance { get; set; }
        public string InjuryType { get; set; }
        public List<string> LKnImprove { get; set; }
        public List<string> LShImprove { get; set; }
        public string OtherDrugs { get; set; }
        public string PTDuration { get; set; }
        public string PainEffect { get; set; }
        public List<string> RKnImprove { get; set; }
        public string RShAbdPain { get; set; }

        public string RShExtPain { get; set; }
        public List<string> RShImprove { get; set; }
        public string RshFlexion { get; set; }
        public List<string> VehicleHit { get; set; }
        public string WalkBlocks { get; set; }
        public string AllergyDrug { get; set; }
        public string ChiroRelief { get; set; }
        public List<string> LKnSymptomsPatient { get; set; }
        public List<string> RKnSymptomsPatient { get; set; }
        public string LKnReachOverhead { get; set; }
        public string LKnReachBack { get; set; }
        public string LKnSleepIssue { get; set; }
        public List<string> PatientType { get; set; }
        public string RKnImproveOther { get; set; }
        public string LKnImproveOther { get; set; }
        public string RHipImproveOther { get; set; }
        public string LHipImproveOther { get; set; }
        public string RElbowImproveOther { get; set; }
        // Input: name="RElbTenderness" (optional ROM modifier before Mildly/Moderately/Severely)
        public string? RElbTenderness { get; set; }

        // Radio: name="RElbTendernessOptions" ("Mildly", "Moderately", "Severely")
        public string? RElbTendernessOptions { get; set; }

        // Checkboxes: name="RElbTests" ("Tinel")
        public List<string> RElbTests { get; set; } = new();
        public string LElbowImproveOther { get; set; }
        // Input: name="LElbTenderness" (optional ROM modifier before Mildly/Moderately/Severely)
        public string? LElbTenderness { get; set; }

        // Radio: name="LElbTendernessOptions" ("Mildly", "Moderately", "Severely")
        public string? LElbTendernessOptions { get; set; }

        // Checkboxes: name="LElbTests" ("Tinel")
        public List<string> LElbTests { get; set; } = new();
        public string RShExternal { get; set; }
        public string RKnReachOverhead { get; set; }
        public string RKnReachBack { get; set; }
        public string RKnSleepIssue { get; set; }
        public string RShFlexPain { get; set; }
        public string RShInternal { get; set; }
        public List<string> RShRomLimit { get; set; }
        public List<string> RShStrength { get; set; }
        public string AccidentType { get; set; }
        public string DominantHand { get; set; }
        public string txtDominantHand { get; set; }
        public string txtLOC { get; set; }
        public string txtPriorSymptoms { get; set; }
        public string txtPriorTrauma { get; set; }
        public string OtherComplaints { get; set; }
        public string hospitalname { get; set; }
        public string IncidentType { get; set; }
        public string PatientFName { get; set; }
        public string PatientLName { get; set; }
        public string PoliceReport { get; set; }
        public string RShAbduction { get; set; }
        public string SymptomOnset { get; set; }
        public string ChiroDuration { get; set; }
        public string LShSleepIssue { get; set; }
        public string txtAlcohol { get; set; }
        public string OtherDrugsTxt { get; set; }
        public string SymptomsStart { get; set; }
        public bool TreatmentPlan { get; set; }
        public string SymptomPattern { get; set; }
        public string AllergyReaction { get; set; }
        public string DailyActivities { get; set; }
        public string MechanismChoice { get; set; }
        public string LShReachOverhead { get; set; }
        public string LShReachBack { get; set; }
        public string NotWorkingReason { get; set; }
        public string PreInjuryDetails { get; set; }
        public string SymptomsProgress { get; set; }
        public string DiscontinueReason { get; set; }
        public string MechanismInvolving { get; set; }
        public string MechanismResulting { get; set; }
        public string AccidentDescription { get; set; }
        public string AccidentDescriptionAudio { get; set; }
        public string StoppedAfterAccident { get; set; }
        public string __RequestVerificationToken { get; set; }
        public string PatientSubmitDate { get; set; }
        public string DLPath { get; set; }
        public string Diagnosis { get; set; }
        public string TreatmentIds { get; set; }
        public string TreatmentDesc { get; set; }
        public string TreatmentDelimitDesc { get; set; }
        public string Treatment { get; set; }
        public string AccidentAudio { get; set; }


        // Saranya
        public string Occupation { get; set; }
        public string CCText { get; set; }
        public string YesWork { get; set; }
        public string degree { get; set; }
        public string Asymptomatic { get; set; }
        public string Priortrauma { get; set; }
        public string PatientAT { get; set; }
        public List<string> PatientAccidentType { get; set; }
        public string SeatBelt { get; set; }
        public string Airbagsdeployed { get; set; }
        public string LOC { get; set; }
        public string Bruises { get; set; }
        public string privatecar { get; set; }
        public string OtherBodyPart { get; set; }
        public string PT { get; set; }
        public string PProcedures { get; set; }
        public string NeckPain { get; set; }
        public string NeckSustainedStiffness { get; set; }
        public List<string> NeckStiffness { get; set; }
        //public string NeckDiffturning { get; set; }
        //public string Neckrotatinghead { get; set; }
        //public string NeckDiffgrippinghand { get; set; }
        //public string Necksustained { get; set; }

        public List<string> NeckSymptoms { get; set; }
        public string PainOption { get; set; }
        public string NeckRadiatesOther { get; set; }
        public string NeckAssociatedOther { get; set; }
        public string NeckImprovesOther { get; set; }
        public List<string> Axial { get; set; }
        public string NeckRadiatesTo { get; set; }
        public string NeckAssociatedTo { get; set; }
        public List<string> NeckRadiates { get; set; }
        public List<string> NeckAssociated { get; set; }
        public List<string> NeckWorsens { get; set; }
        public List<string> NeckImproves { get; set; }
        // Trigger points / palpable taut bands
        public string? MBpalpabletaut { get; set; }            // "left", "right", "bilateral"
        public List<string> MBTendernessOptions { get; set; } = new();
        // Optional: add a matching input in HTML if referral is dynamic
        public string? MbReferral { get; set; }
        // Tenderness
        public string? MbTenderness { get; set; }              // e.g., "T1-T12"
        public string? MBTendernessPosition { get; set; }
        // ROM
        public string? MROM { get; set; }                      // Optional custom ROM text
        public string? midTendernessOptions { get; set; }
        public string MbPain { get; set; }
        public string MidbackSection { get; set; }
        public string mdbackSustainedPain { get; set; }
        public string MidbackRadiatesTo { get; set; }
        public List<string> MbSymptoms { get; set; } = new List<string>();
        public List<string> MbWorsens { get; set; } = new List<string>();
        public string MbWorse { get; set; }
        public List<string> MbImproves { get; set; } = new List<string>();
        public string MbImprovesOther { get; set; }

        public List<string> mdbackPain { get; set; } = new List<string>();
        public List<string> MidbackWorsens { get; set; } = new List<string>();
        public List<string> MidbackImproves { get; set; } = new List<string>();
        public string MidbackImprovesOther { get; set; }

        public string LowBackPain { get; set; }
        public List<string> lbackPain { get; set; }
        public List<string> LowbackTests { get; set; } = new();
        public string? LBSLRTest { get; set; }
        public string? LBSacralTest { get; set; }
        public string? LBBraggardTest { get; set; }
        public string? LBKernigTest { get; set; }
        public string? LBBrudzinskiTest { get; set; }
        public string? LBSacroiliacTest { get; set; }
        public string? LBOberTest { get; set; }
        
        //public string lbackDiffsleeping { get; set; }
        //public string lbackDifflifting { get; set; }
        //public string lbackDiffbending { get; set; }
        //public string lbacksustained { get; set; }
        // Pain score and descriptors
        public string LBPain { get; set; }
        public List<string> LBSymptoms { get; set; } = new List<string>();

        // Pain classification & Axial triggers
        public string lbackSustainedPain { get; set; } // FACET PAIN, SI JOINT PAIN, RADICULAR PAIN
        public string LowBackRadiatesTo { get; set; } // FACET PAIN, SI JOINT PAIN, RADICULAR PAIN
        public string LBPainOption { get; set; } // FACET PAIN, SI JOINT PAIN, RADICULAR PAIN
        public List<string> LowBackRadiates { get; set; } = new List<string>();
        public List<string> LowBackAssociated { get; set; } = new List<string>();
        public List<string> LowBackWorsens { get; set; } = new List<string>();
        public List<string> LowBackImproves { get; set; } = new List<string>();
        public List<string> LBAxial { get; set; } = new List<string>();

        public List<string> LbackPain { get; set; } = new();             // Stiffness, Diff sleeping, etc.
        public string LbackSustainedPain { get; set; }                   // Radio: Sustained improvement with PT
     

        // Radiation
        public string LBRadiatesTo { get; set; } // Left, Right, Bilateral
        public List<string> LBRadiates { get; set; } = new List<string>();
        public string LBRadiatesOther { get; set; }

        // Associated symptoms
        public List<string> LBAssociated { get; set; } = new List<string>();
        public string LBAssociatedTo { get; set; } // Left, Right, Bilateral
        public string LBAssociatedOther { get; set; }

        // Aggravating and Relieving factors
        public List<string> LBWorsens { get; set; } = new List<string>();
        public string? LBWorse { get; set; }
        public List<string> LBImproves { get; set; } = new List<string>();
        public string LBImprovesOther { get; set; }

        public string LShPain { get; set; }
        public List<string> LShSymptoms { get; set; } = new List<string>();
        public List<string> LShWorsens { get; set; } = new List<string>();
        public List<string> LSHImproves { get; set; } = new List<string>();
        public string LSHImprovesOther { get; set; }
        // Palpable taut bands / trigger points
        public string? lshpalpabletaut { get; set; } // "left", "right", "bilateral"
        public List<string> lshpalpableOptions { get; set; } = new();

        public string RShPain { get; set; }
        public List<string> RShSymptoms { get; set; } = new List<string>();
        public List<string> RShWorsens { get; set; } = new List<string>();
        public List<string> RSHImproves { get; set; } = new List<string>();

        //knee

        public string RKnPain { get; set; }
        public List<string> RKnSymptoms { get; set; } = new List<string>();
        public List<string> RKnWorsens { get; set; } = new List<string>();
        public List<string> RKNImproves { get; set; } = new List<string>();
        public string RKNImprovesOther { get; set; }
        public string RSHImprovesOther { get; set; }

        public string LKnPain { get; set; }
        public List<string> LKnSymptoms { get; set; } = new List<string>();
        public List<string> LKnWorsens { get; set; } = new List<string>();
        public List<string> LKNImproves { get; set; } = new List<string>();
        public string LKNImprovesOther { get; set; }

        //ANkle

        public string RAnkPain { get; set; }
        public List<string> RAnkSymptoms { get; set; } = new List<string>();
        public List<string> RAnkPainSpecial { get; set; } = new List<string>();

        public string LAnkPain { get; set; }
        public List<string> LAnkSymptoms { get; set; } = new List<string>();
        public List<string> LAnkPainSpecial { get; set; } = new List<string>();

        //Elbow

        public string RElPain { get; set; }
        public List<string> RElSymptoms { get; set; } = new List<string>();
        public List<string> RElWorsens { get; set; } = new List<string>();
        public List<string> RElImproves { get; set; } = new List<string>();

        public string LElPain { get; set; }
        public List<string> LElSymptoms { get; set; } = new List<string>();
        public List<string> LElcomplains { get; set; } = new();
        public List<string> RElcomplains { get; set; } = new();
        public List<string> LElWorsens { get; set; } = new List<string>();
        public List<string> LElImproves { get; set; } = new List<string>();


        //Hip

        public string RHipPain { get; set; }
        public List<string> RHipSymptoms { get; set; } = new List<string>();
        public List<string> RHipWorsens { get; set; } = new List<string>();
        public List<string> RHipImproves { get; set; } = new List<string>();

        public string LHipPain { get; set; }
        public List<string> LHipSymptoms { get; set; } = new List<string>();
        public List<string> LHipWorsens { get; set; } = new List<string>();
        public List<string> LHipImproves { get; set; } = new List<string>();

        //wrist
        // Input: name="RWristTenderness" (optional qualifier, e.g., "right" or custom note)
        public string? RWristTenderness { get; set; }

        // Checkboxes: name="RWristTendernessOptions" ("ulna", "radius", "dorsum", "palmar of the wrist")
        public List<string> RWristTendernessOptions { get; set; } = new();

        // Checkboxes: name="RWristOther" (tests + "Pain upon ..." findings)
        public List<string> RWristOther { get; set; } = new();
        public string RWristPain { get; set; }
        public List<string> RWristSymptoms { get; set; } = new List<string>();
        public List<string> RWristWorsens { get; set; } = new List<string>();
        public List<string> RWristcomplains { get; set; } = new();
        public List<string> LWristcomplains { get; set; } = new();
        public string LWristPain { get; set; }
        public List<string> LWristSymptoms { get; set; } = new List<string>();
        public List<string> LWristWorsens { get; set; } = new List<string>();
        // Input: name="LWristTenderness" (optional qualifier, e.g., "left" or custom note)
        public string? LWristTenderness { get; set; }

        // Checkboxes: name="lWristTendernessOptions" ("ulna", "radius", "dorsum", "palmar of the wrist")
        public List<string> lWristTendernessOptions { get; set; } = new();

        // Checkboxes: name="LWristOther" (tests + "Pain upon ..." findings)
        public List<string> LWristOther { get; set; } = new();

        //public string GeneralNormal { get; set; }
        public string GeneralROS { get; set; }
        //public string SkinNormal { get; set; }
        public string SkinROS { get; set; }
        // public string HEENTNormal { get; set; }
        public string HEENTROS { get; set; }

        //public string NeckNormal { get; set; }
        public string NeckROS { get; set; }
        //public string CardiovascularNormal { get; set; }
        public string CardiovascularROS { get; set; }
        //public string RespiratoryNormal { get; set; }
        public string RespiratoryROS { get; set; }

        // public string GastrointestinalNormal { get; set; }
        public string GastrointestinalROS { get; set; }
        // public string UrinaryNormal { get; set; }
        public string UrinaryROS { get; set; }
        //public string PeripheralvascularNormal { get; set; }
        public string PeripheralvascularROS { get; set; }

        //public string MusculoskeletalNormal { get; set; }
        public string MusculoskeletalROS { get; set; }
        //public string NeurologicalNormal { get; set; }
        public string NeurologicalROS { get; set; }
        // public string EndocrineNormal { get; set; }
        public string EndocrineROS { get; set; }

        public List<string> CervicalPE { get; set; }
        public string Palpation { get; set; }
        public string Palpationtenderness { get; set; }
        public List<string> PETriggerCervical { get; set; }
        public string PEMuscleCervical { get; set; }
        public string PEMuscleCervicalSide { get; set; }

        public string CervicalFlexion { get; set; }
        public string CervicalExtension { get; set; }
        public string CervicalLeftRotation { get; set; }
        public string CervicalRightRotation { get; set; }
        public string CervicalLeftLateralbending { get; set; }
        public string CervicalrightLateralbending { get; set; }

        public string CERVICALRightDeltoid { get; set; }
        public string CERVICALRightBiceps { get; set; }
        public string CERVICALRightTriceps { get; set; }
        public string CERVICALRightWristext { get; set; }
        public string CERVICALRightWristflex { get; set; }
        public string CERVICALRightIntrinsic { get; set; }
        public string CERVICALLEFTDeltoid { get; set; }
        public string CERVICALLEFTBiceps { get; set; }
        public string CERVICALLEFTTriceps { get; set; }
        public string CERVICALLeftWristext { get; set; }
        public string CERVICALLEFTWristflex { get; set; }
        public string CERVICALLEFTIntrinsic { get; set; }

        public string CERVICALRightC5 { get; set; }
        public string CERVICALRightC6 { get; set; }
        public string CERVICALRightC7 { get; set; }
        public string CERVICALRightC8 { get; set; }
        public string CERVICALRightT1 { get; set; }

        public string CERVICALLeftC5 { get; set; }
        public string CERVICALLeftC6 { get; set; }
        public string CERVICALLeftC7 { get; set; }
        public string CERVICALLeftC8 { get; set; }
        public string CERVICALLeftT1 { get; set; }

        public string CevicalSpurling { get; set; }
        public List<string> CevicalSpurlingTest { get; set; }
        public string CERVICALRighttxt { get; set; }
        public string CERVICALLefttxt { get; set; }
        public string CERVICALbilateraltxt { get; set; }

        public string CevicalCompression { get; set; }
        public string CevicalCompressionTest { get; set; }

        public string THORACICBicepstendonright { get; set; }
        public string THORACICBicepstendonleft { get; set; }

        public string THORACICTricepstendonright { get; set; }
        public string THORACICTricepstendonleft { get; set; }
        public string CERVICALSPINEEXAMtxt { get; set; }
        public string THORACICEXAMtxt { get; set; }
        public string LUMBAREXAMtxt { get; set; }
        public List<string> THORACICPE { get; set; }
        public string THORACICPalpation { get; set; }
        public string THORACICPalpationmidline { get; set; }
        public List<string> PETriggerTHORACIC { get; set; }
        public string PEMuscleTHORACIC { get; set; }

        public string THORACICFlexion { get; set; }
        public string THORACICExtension { get; set; }
        public string THORACICLeftRotation { get; set; }
        public string THORACICRightRotation { get; set; }
        public string THORACICLeftLateralbending { get; set; }
        public string THORACICrightLateralbending { get; set; }

        public List<string> LUMBARPE { get; set; }
        public string LUMBARPalpation { get; set; }
        public string LUMBARPalpationmidline { get; set; }
        public List<string> PETriggerLUMBAR { get; set; }
        public string PEMuscleLUMBAR { get; set; }
        public string PEMuscleLUMBARside { get; set; }

        public string LUMBARFlexion { get; set; }
        public string LUMBARExtension { get; set; }
        public string LUMBARLeftRotation { get; set; }
        public string LUMBARRightRotation { get; set; }
        public string LUMBARLeftLateralbending { get; set; }
        public string LUMBARightLateralbending { get; set; }

        public string LUMBARRightIliopsoas { get; set; }
        public string LUMBARRightQuadriceps { get; set; }
        public string LUMBARRightHamstrings { get; set; }
        public string LUMBARRightTibant { get; set; }
        public string LUMBARRightEHL { get; set; }
        public string LUMBARRightGS { get; set; }

        public string LUMBARLEFTIliopsoas { get; set; }
        public string LUMBARLEFTQuadriceps { get; set; }
        public string LUMBARLEFTHamstrings { get; set; }
        public string LUMBARLEFTTibant { get; set; }
        public string LUMBARLEFTEHL { get; set; }
        public string LUMBARLEFTGS { get; set; }

        public string LUMBARRightL2 { get; set; }
        public string LUMBARRightL3 { get; set; }
        public string LUMBARRightL4 { get; set; }
        public string LUMBARRightL5 { get; set; }
        public string LUMBARRightS1 { get; set; }

        public string LUMBARLeftL2 { get; set; }
        public string LUMBARLeftL3 { get; set; }
        public string LUMBARLeftL4 { get; set; }
        public string LUMBARLeftL5 { get; set; }
        public string LUMBARLeftS1 { get; set; }

        public string LumbarStraight { get; set; }
        public List<string> LumbarStraightRight { get; set; }
        public List<string> LumbarStraightTest { get; set; }
        public string LumbarStraightRighttxt { get; set; }
        public string LumbarStraightLefttxt { get; set; }
        public string LumbarStraightbilateraltxt { get; set; }

        public string LumbarFacetloading { get; set; }
        public string LumbarFacetloadingRight { get; set; }

        public string LumbarFacetloadingTest { get; set; }

        public string LUMBARPatellartendonright { get; set; }
        public string LUMBARPatellartendonleft { get; set; }

        public string LUMBARAchillestendonright { get; set; }
        public string LUMBARAchillestendonleft { get; set; }
        public string GAITrdo { get; set; }
        public string GAITOther { get; set; }
        public string GAITOthertxt { get; set; }
        public string GAITMultiR { get; set; }
        public List<string> GAITMulti { get; set; } = new List<string>();
        public List<string> ADL { get; set; }
        public string ADLSit { get; set; }
        public string ADLSittxt { get; set; }
        public string ADLStand { get; set; }
        public string ADLStandtxt { get; set; }
        public string ADLWalk { get; set; }
        public string ADLWalktxt { get; set; }
        public string PlanStart { get; set; }

        public List<string> PlanPT { get; set; }
        //public List<string> MedicationRx { get; set; }
        public List<string> PlanMedication { get; set; }
        //public List<string> PlanOrderMRI { get; set; }
        public List<string> PlanMRI { get; set; }
        public List<string> PlanCT { get; set; }
        public List<string> PlanXray { get; set; }
        public string PlanOrder { get; set; }
        //public List<string> PlanOrderEMG { get; set; }
        public List<string> PlanEMG { get; set; }
        public List<string> PlanNCV { get; set; }
        public List<string> PlanUTPI { get; set; }
        public List<string> PlanImaging { get; set; }
        public List<string> Plantreatment { get; set; }
        //public List<string> PlanRecommendation { get; set; }
        public List<string> Recommendation { get; set; }
        public string FollowUpOther { get; set; }
        public string FollowUpDate { get; set; }
        public string FollowUp { get; set; }
        public string OtherAsymptomatic { get; set; }
        public string OtherAsymptomaticAudio { get; set; }
        public string OtherPriortrauma { get; set; }
        public string OtherPriortraumaAudio { get; set; }
        public string OtherLOC { get; set; }
        public string OtherBruises { get; set; }

        public string PatientIEId { get; set; }
        public string PatientId { get; set; }
        public List<string> Goniometerwasused { get; set; }
        public List<string> InterpreterUsed { get; set; }

        public string Dictation { get; set; }
        public string InjuryTypeHPI { get; set; }
        public string InjuryTypeOther { get; set; }
        public string PatientTypeYN { get; set; }
        public string PriorSymptoms { get; set; }
        public List<string> Transportation { get; set; }
        public string TransportationOther { get; set; }
        public string DailyLifeAssistance { get; set; }
        public string DailyLifeAssistanceOther { get; set; }
        public List<string> PSHM { get; set; }
        public string txtPSH { get; set; }
        public string PTWeek { get; set; }
        public string PTMonth { get; set; }
        public string PTYear { get; set; }
        //public string PTRelief { get; set; }
        public List<string> RShPainIn { get; set; }
        public List<string> RShPatient { get; set; }
        public List<string> RShPainWith { get; set; }
        public string RShImproveOther { get; set; }
        public List<string> LShPainIn { get; set; }
        public List<string> LShPatient { get; set; }
        public List<string> LShPainWith { get; set; }
        public string LShImproveOther { get; set; }
        public List<string> RKnPainIn { get; set; }
        public string RKnSwelling { get; set; }
        public string RKnRisingFromChair { get; set; }
        public string RKnUpDown { get; set; }
        public List<string> RKnDiffi { get; set; }
        //public List<string> RKnImprove { get; set; }
        public List<string> LKnPainIn { get; set; }
        public string LKnSwelling { get; set; }
        public string LKnRisingFromChair { get; set; }
        public string LKnUpDown { get; set; }
        public List<string> LKndiff { get; set; }
        public string RKndiff { get; set; }
        public List<string> LKnDiffi { get; set; }

        public List<string> RHipPainIn { get; set; }
        public string RHipSwelling { get; set; }
        public List<string> RHipPainWith { get; set; }
        public List<string> RHipImprove { get; set; }

        public List<string> LHipPainIn { get; set; }
        public string LHipSwelling { get; set; }
        public List<string> LHipPainWith { get; set; }
        public List<string> LHipImprove { get; set; }
        public string RElbowPain { get; set; }
        public List<string> RElbowSymptoms { get; set; }
        public string RElbowSwelling { get; set; }
        public List<string> RElbowPainWith { get; set; }
        public List<string> RElbowImprove { get; set; }
        public string LElbowPain { get; set; }
        public List<string> LElbowSymptoms { get; set; }
        public string LElbowSwelling { get; set; }
        public List<string> LElbowPainWith { get; set; }
        public List<string> LElbowImprove { get; set; }

        public string RShPESwelling { get; set; }
        public string rshTenderness { get; set; }
        public List<string> RShTenderness { get; set; }
        public List<string> RshTendernessOptions { get; set; } = new();
        public string RShTemplate { get; set; }
        //public string RShAbduction { get; set; }
        public string RShAdduction { get; set; }
        public string RShForwardFlexion { get; set; }
        public string RShExtension { get; set; }
        public string RShExternalRotation { get; set; }
        public string RShInternalRotation { get; set; }

        public string LShSwelling { get; set; }
        
        public string lshTenderness { get; set; }
        public List<string> LshTendernessOptions { get; set; } = new();
        public string LShTemplate { get; set; }
        public string LShAbduction { get; set; }
        public string LShAdduction { get; set; }
        public string LShForwardFlexion { get; set; }
        public string LShExtension { get; set; }
        public string LShExternalRotation { get; set; }
        public string LShInternalRotation { get; set; }

        public string LPEKnSwelling { get; set; }
        public List<string> LKnTenderness { get; set; }
        public string LKnTemplate { get; set; }
        public string LKnFlexion { get; set; }
        public string LKnExtension { get; set; }
        public string LKnGrindTest { get; set; }
        public string LKnDeepFlexion { get; set; }

        public string RKnPESwelling { get; set; }
        public List<string> RKnTenderness { get; set; }
        public List<string> RknTendernessOptions { get; set; } = new();
        // Special Tests
        public List<string> RknTests { get; set; } = new();

        // Tenderness
        public string? LknTenderness { get; set; } // Optional qualifier or custom text (defaults to "left" for Left Knee)
        public List<string> LknTendernessOptions { get; set; } = new();

        // Special Tests
        public List<string> LknTests { get; set; } = new();
        public string RKnTemplate { get; set; }
        public string RKnFlexion { get; set; }
        public string RKnExtension { get; set; }
        public string RKnGrindTest { get; set; }
        public string RKnDeepFlexion { get; set; }

        public string RHipGait { get; set; }
        public string RHipSLR { get; set; }
        public List<string> RHipSLRType { get; set; }
        public string RHipTemplate { get; set; }
        public string RHipTenderness { get; set; }
        public List<string> RHipTendernessOptions { get; set; } = new();
        // Special Tests
        public List<string> RHipTests { get; set; } = new();
        public string RHipAbduction { get; set; }
        public string RHipAdduction { get; set; }
        public string RHipFlexion { get; set; }
        public string RHipInternalRotation { get; set; }
        public string RHipExternalRotation { get; set; }
        public string RHipFADIR { get; set; }
        public string RHipFABER { get; set; }
        public string RHipOBER { get; set; }

        public string LHipGait { get; set; }
        public string LHipSLR { get; set; }
        public List<string> LHipSLRType { get; set; }
        public string LHipTemplate { get; set; }
        public string LHipTenderness { get; set; }
        public List<string> LHipTendernessOptions { get; set; } = new();

        // Special Tests
        public List<string> LHipTests { get; set; } = new();
        public string LHipAbduction { get; set; }
        public string LHipAdduction { get; set; }
        public string LHipFlexion { get; set; }
        public string LHipInternalRotation { get; set; }
        public string LHipExternalRotation { get; set; }
        public string LHipFADIR { get; set; }
        public string LHipFABER { get; set; }
        public string LHipOBER { get; set; }

        public string RShElbowSwelling { get; set; }
        public List<string> RShElbowTenderness { get; set; }
        public string RShElbowVarus { get; set; }
        public string RShElbowValgus { get; set; }
        public string RShElbowTinels { get; set; }
        public string RShElbowFlexion { get; set; }
        public string RShElbowExtension { get; set; }
        public string RShElbowSupination { get; set; }
        public string RShElbowPronation { get; set; }

        public string LShElbowSwelling { get; set; }
        public List<string> LShElbowTenderness { get; set; }
        public string LShElbowVarus { get; set; }
        public string LShElbowValgus { get; set; }
        public string LShElbowTinels { get; set; }
        public string LShElbowFlexion { get; set; }
        public string LShElbowExtension { get; set; }
        public string LShElbowSupination { get; set; }
        public string LShElbowPronation { get; set; }


        public List<string> XrayOffice { get; set; }
        public string XrayViews { get; set; }
        public List<string> ImagingFindings { get; set; }
        public string ImagingFindingsDetails { get; set; }
        public string XRayDetails { get; set; }
        public string MRICTDetails { get; set; }

        public string DiagnosisOthers { get; set; }

        public string Plansurgical { get; set; }
        public string SurgicalOthers { get; set; }
        public List<string> TreatmentPlanC { get; set; }
        public List<string> SurgicalArea { get; set; }
        public string ContinuePT { get; set; }
        public List<string> InjectionStatus { get; set; }
        public List<string> InjectionArea { get; set; }
        public List<string> GelInjection { get; set; }
        public string GelInjectionNo { get; set; }
        public List<string> GelInjectionOffice { get; set; }
        public List<string> MRIArea { get; set; }
        public List<string> XrayArea { get; set; }
        public string FollowUpDuration { get; set; }
        public List<string> FollowUpType { get; set; }
        public List<string> TreatmentPlanUltrasound { get; set; }
        public string TreatmentPlanUltrasoundtxt { get; set; }
        public List<string> TreatmentPlanRefer { get; set; }
        public string PESwelling { get; set; }
        public string PESwellingLS { get; set; }
        public string txtRSh { get; set; }
        public string txtLSh { get; set; }
        public string txtrknPE { get; set; }
        public string txtlknPE { get; set; }
        public string txtrhipPE { get; set; }
        public string txtlhipPE { get; set; }
        public string txtrelbowPE { get; set; }
        public string txtlelbowPE { get; set; }
        public string StartPhysical { get; set; }
        public List<string> Planexercises { get; set; }
        public string txtPlanexercises { get; set; }
        public string MRIordered { get; set; }
        public string Xrayordered { get; set; }
        public string PESwellingRKn { get; set; }
        public string PESwellingLKn { get; set; }
        public string PESwellingrelbow { get; set; }
        public string PESwellinglelbow { get; set; }

        public string txtGait { get; set; }
        public string txtPAStatementOther { get; set; }
        public string txtPAStatement { get; set; }
        public string DrNote { get; set; }
        public string txtNeuro { get; set; }
        public string VisitType { get; set; }
        public List<string> currentmedications { get; set; }
        public string? cyclobenzaprine { get; set; }
        public string? Vimovo { get; set; }
        public string? lidocaine { get; set; }
        public string? capsaicin { get; set; }
        public string? Dolobid { get; set; }
        public string? methyl { get; set; }
        public string? PrescribedMedicationText1 { get; set; }
        public string? orthopedistother { get; set; }

        // Medical supplies
        public List<string> Medsupplies { get; set; } = new();
        public string? MedSuppliesOther { get; set; }


        //Left Knee and Right Knee ROM
        public string LKNTitleROM { get; set; }
        public string LKNFlexionROM { get; set; }
        public string LKNFlexionNormal { get; set; }
        public string LKNExtTitleROM { get; set; }
        public string LKNExtROM { get; set; }
        public string LKNExtNormal { get; set; }

        public string RKNTitleROM { get; set; }
        public string RKNFlexionROM { get; set; }
        public string RKNFlexionNormal { get; set; }
        public string RKNExtTitleROM { get; set; }
        public string RKNExtROM { get; set; }
        public string RKNExtNormal { get; set; }

        //left Ankle and Right Ankle ROM
        // Input: name="RAnkTenderness"
        public string? RAnkTenderness { get; set; }

        // Radio ("Mildly", "Moderately", "Severely") + Checkboxes ("medial malleolus", "lateral malleolus", "Achilles tendon")
        public List<string> RAnkTendernessOptions { get; set; } = new();
        // Checkboxes: name="RAnkWorsened"
        public List<string> RAnkWorsened { get; set; } = new();
        // Checkboxes: name="RAnkother"
        public List<string> RAnkother { get; set; } = new();
        public string RAnkleFlexionROM { get; set; }
        public string LAnkleFlexionROM { get; set; }
        public string RAnkleInversionROM { get; set; }
        public string LAnkleInversionROM { get; set; }
        public string RAnkleDorsiflexionROM { get; set; }
        public string LAnkleDorsiflexionROM { get; set; }
        public string RAnkleEversionROM { get; set; }
        public string LAnkleEversionROM { get; set; }
        // Input: name="LAnkTenderness"
        public string? LAnkTenderness { get; set; }

        // Radio ("Mildly", "Moderately", "Severely") + Checkboxes ("medial malleolus", "lateral malleolus", "Achilles tendon")
        public List<string> LAnkTendernessOptions { get; set; } = new();

        // Checkboxes: name="LAnkWorsened" (also currently includes "edema" and "ecchymosis" in your HTML)
        public List<string> LAnkWorsened { get; set; } = new();

        // Optional: in case you rename the edema/ecchymosis checkboxes to name="LAnkother"
        public List<string> LAnkother { get; set; } = new();

        //left shoulder and right shoulder ROM

        public string RSHAbductionROM { get; set; }
        public string RSHERROM { get; set; }
        public string RSHFlexionROM { get; set; }
        public string RSHIRROM { get; set; }
        public string RSHAdductionROM { get; set; }
        public string RSHExtOM { get; set; }

        public string LSHAbductionROM { get; set; }
        public string LSHERROM { get; set; }
        public string LSHFlexionROM { get; set; }
        public string LSHIRROM { get; set; }
        public string LSHAdductionROM { get; set; }
        public string LSHExtOM { get; set; }

        //left and right elbow ROM

        public string RElbowFlexionROM { get; set; }
        public string RElbowSupinationROM { get; set; }
        public string RElbowExtensionROM { get; set; }
        public string RElbowPronationROM { get; set; }

        public string LElbowFlexionROM { get; set; }
        public string LElbowSupinationROM { get; set; }
        public string LElbowExtensionROM { get; set; }
        public string LElbowPronationROM { get; set; }

        //left and right Hip ROM

        public string RHipFlexionROM { get; set; }
        public string RHipAdductionROM { get; set; }
        public string RHipExtensionROM { get; set; }
        public string RHipIRotationROM { get; set; }
        public string RHipAbductionROM { get; set; }
        public string RHipERotationROM { get; set; }

        public string LHipFlexionROM { get; set; }
        public string LHipAdductionROM { get; set; }
        public string LHipExtensionROM { get; set; }
        public string LHipIRotationROM { get; set; }
        public string LHipAbductionROM { get; set; }
        public string LHipERotationROM { get; set; }

        //left and right Wrist ROM

        public string RWristFlexionROM { get; set; }
        public string RWristUDROM { get; set; }
        public string RWristExtensionROM { get; set; }
        public string RWristRDROM { get; set; }

        public string LWristFlexionROM { get; set; }
        public string LWristUDROM { get; set; }
        public string LWristExtensionROM { get; set; }
        public string LWristRDROM { get; set; }

        // Neck ROM

        public string NeckFFROM { get; set; }
        public string NeckFFLeft { get; set; }
        public string NeckFFRight { get; set; }
        public string NeckExt { get; set; }
        public string NeckExtLeft { get; set; }
        public string NeckExtRight { get; set; }


        // lowback ROM
        public string LBFFROM { get; set; }
        public string LBFFLeft { get; set; }
        public string LBFFRight { get; set; }
        public string LBExt { get; set; }
        public string LBRotLeft { get; set; }    // Left Rotation (Normal: 30)
        public string LBRotRight { get; set; }   // Right Rotation (Normal: 30)
        // Midback ROM
        public string MbFFROM { get; set; }
        public string MbFFLeft { get; set; }
        public string MbFFRight { get; set; }
        public string MbExt { get; set; }

        //NE

        public string TricepsLeft { get; set; }
        public string TricepsRight { get; set; }
        public string BicepsLeft { get; set; }
        public string BicepsRight { get; set; }
        public string BrachioradialisLeft { get; set; }
        public string BrachioradialisRight { get; set; }
        public string KneeRELeft { get; set; }
        public string KneeRERight { get; set; }
        public string AnkleRELeft { get; set; }
        public string AnkleRERight { get; set; }
        public string UpperShoulderLeft { get; set; }
        public string UpperShoulderRight { get; set; }
        public string LateralArmLeft { get; set; }
        public string LateralArmRight { get; set; }
        public string ForearmC6Left { get; set; }
        public string ForearmC6Right { get; set; }
        public string MiddleFingerLeft { get; set; }
        public string MiddleFingerRight { get; set; }
        public string ForearmC8Left { get; set; }
        public string ForearmC8Right { get; set; }
        public string MedialArmLeft { get; set; }
        public string MedialArmRight { get; set; }
        public string CervicalLeft { get; set; }
        public string CervicalRight { get; set; }
        public string ThighLeft { get; set; }
        public string ThighRight { get; set; }
        public string FootMedialLeft { get; set; }
        public string FootMedialRight { get; set; }
        public string FootDorsumLeft { get; set; }
        public string FootDorsumRight { get; set; }
        public string FootLateralLeft { get; set; }
        public string FootLateralRight { get; set; }
        public string LumbarLeft { get; set; }
        public string LumbarRight { get; set; }

        public string ShoulderAbductionLeft { get; set; }
        public string ShoulderAbductionRight { get; set; }

        public string ShoulderFlexionLeft { get; set; }
        public string ShoulderFlexionRight { get; set; }

        public string ElbowExtensionLeft { get; set; }
        public string ElbowExtensionRight { get; set; }

        public string ElbowFlexionLeft { get; set; }
        public string ElbowFlexionRight { get; set; }

        public string ElbowSupinationLeft { get; set; }
        public string ElbowSupinationRight { get; set; }

        public string ElbowPronationLeft { get; set; }
        public string ElbowPronationRight { get; set; }

        public string WristFlexionLeft { get; set; }
        public string WristFlexionRight { get; set; }

        public string WristExtensionLeft { get; set; }
        public string WristExtensionRight { get; set; }

        public string GripLeft { get; set; }
        public string GripRight { get; set; }

        public string FingerAbductionLeft { get; set; }
        public string FingerAbductionRight { get; set; }


        public string HipFlexionLeft { get; set; }
        public string HipFlexionRight { get; set; }

        public string HipAbductionLeft { get; set; }
        public string HipAbductionRight { get; set; }

        public string KneeExtensionLeft { get; set; }
        public string KneeExtensionRight { get; set; }

        public string KneeFlexionLeft { get; set; }
        public string KneeFlexionRight { get; set; }

        public string AnkleDorsiLeft { get; set; }
        public string AnkleDorsiRight { get; set; }

        public string AnklePlantarLeft { get; set; }
        public string AnklePlantarRight { get; set; }

        public string EHLLeft { get; set; }
        public string EHLRight { get; set; }

        //public string RWristRDROM { get; set; }
        public List<string> Headachesare { get; set; }
        public List<string> Headache { get; set; }
        public string OtherBodyPart1 { get; set; }
        public string Other1PainScale { get; set; }
        public List<string> Other1PainType { get; set; }

        public string OtherBodyPart2 { get; set; }
        public string Other2PainScale { get; set; }
        public List<string> Other2PainType { get; set; }

        public string OtherBodyPart3 { get; set; }
        public string Other3PainScale { get; set; }
        public List<string> Other3PainType { get; set; }

        public string Other1FlexionTitle { get; set; }
        public string Other1FlexionROM { get; set; }
        public string Other1FlexionNormal { get; set; }
        public string Other1ExtTitle { get; set; }
        public string Other1ExtRROM { get; set; }
        public string Other1ExtRNormal { get; set; }

        public string Other2FlexionTitle { get; set; }
        public string Other2FlexionROM { get; set; }
        public string Other2FlexionNormal { get; set; }
        public string Other2ExtTitle { get; set; }
        public string Other2ExtRROM { get; set; }
        public string Other2ExtRNormal { get; set; }

        public string Other3FlexionTitle { get; set; }
        public string Other3FlexionROM { get; set; }
        public string Other3FlexionNormal { get; set; }
        public string Other3ExtTitle { get; set; }
        public string Other3ExtRROM { get; set; }
        public string Other3ExtRNormal { get; set; }
        public string Reflex { get; set; }
        public string Motor { get; set; }
        public string Sensory { get; set; }
        public List<string> SE { get; set; }

        // Radio values: "left", "right", or "bilateral"
        public string? NeckTenderness { get; set; }
        public string NeckTendernessPosition { get; set; }
        public string? Neckpalpabletaut { get; set; }           // "left", "right", "bilateral"
        public string? Neckpalpable { get; set; }
        // Cervical Distraction Test
        public string? NeckcervicaldistractionTest { get; set; } // "Positive", "Negative"

        // Checkbox values: e.g., ["C3/4", "C4/5", "C5/6", "C6/7"]
        public List<string> NeckTendernessOptions { get; set; } = new List<string>();

        // Radio values: "Positive" or "Negative"
        public string NeckSpurlingTest { get; set; }

        // Text input: additional notes / other findings
        public string NeckSpurlingTestOther { get; set; }

        // Optional flags (defaulted to true)
        public bool HasMuscleSpasms { get; set; } = true;
        public bool IncludeRomStatement { get; set; } = true;

        // Radio values: "left", "right", or "bilateral"
        public string? LBTenderness { get; set; }
        public string LBTendernessPosition { get; set; }
        // Trigger Points
        public string? LBTriggerpoints { get; set; }          // "left", "right", "bilateral"
        public string? LBTrigger { get; set; }

        // Checkbox values: e.g., ["L3/4", "L4/5", "L5/S1"]
        public List<string> LBTendernessOptions { get; set; } = new List<string>();

        // Radio values for SI Joint: "left", "right", or "bilateral"
        public string LBOnexam { get; set; }

        // Checkbox values for SI signs: e.g., ["Faber", "Gaenslen", "Yeoman"]
        public List<string> LBSign { get; set; } = new List<string>();

        // Radio values: "Positive" or "Negative"
        public string LBSlrTest { get; set; }

        // Text input: additional notes for SLR
        public string LBSlrTestOther { get; set; }

        //History

        public string NFDescription { get; set; }
        public string lblDOA { get; set; }
        public string StatesOther { get; set; }
        public string DirectImpact { get; set; }
        public string DirectImpactBodyPart { get; set; }
        public string LoseConsciousness { get; set; }
        public string LOCForHowLong { get; set; }
        public string HospitalName { get; set; }
        public string TransportOther { get; set; }
        public string SameDay { get; set; }
        public string DaysLater { get; set; }
        public string IsHospitalTest { get; set; }
        public string HospitalTestOther { get; set; }
        public string IsHospitalMedication { get; set; }
        public string HospitalMedication { get; set; }
        public string IsAccidentPast { get; set; }
        public string AccidentPast { get; set; }
        public string AccidentBodyPart { get; set; }
        public string IsAccidentRecover { get; set; }
        public string OtherSymptoms { get; set; }
        public List<string> HospitalTest { get; set; }
        public List<string> StatesType { get; set; }
        public List<string> ROS { get; set; }
        public string ROSOther { get; set; }
        public string DiagnosisOther { get; set; }

        //ADL

        public string ADLPersonalHygienePerform { get; set; }
        public string ADLPersonalHygieneDifficulty { get; set; }
        public string ADLPersonalHygieneDifficultyRadio { get; set; }

        public string ADLWalkingPerform { get; set; }
        public string ADLWalkingDifficulty { get; set; }
        public string ADLWalkingDifficultyRadio { get; set; }

        public string ADLEatingPerform { get; set; }
        public string ADLEatingDifficulty { get; set; }
        public string ADLEatingDifficultyRadio { get; set; }

        public string ADLHouseholdPerform { get; set; }
        public string ADLHouseholdDifficulty { get; set; }
        public string ADLHouseholdDifficultyRadio { get; set; }

        public string ADLShoppingPerform { get; set; }
        public string ADLShoppingDifficulty { get; set; }
        public string ADLShoppingDifficultyRadio { get; set; }

        public string ADLSleepingPerform { get; set; }
        public string ADLSleepingDifficulty { get; set; }
        public string ADLSleepingDifficultyRadio { get; set; }

        // JOb Description

        // Job specific fields
        public string JobSitting { get; set; }
        public string JobStanding { get; set; }
        public string JobDriving { get; set; }
        public string JobBending { get; set; }
        public string JobKneeling { get; set; }
        public string JobCrouching { get; set; }
        public string JobLifting { get; set; }
        public string WalkHr { get; set; }
        public string KneelHr { get; set; }
        public string ReachOverhead { get; set; }
        public string ReachBelowWaist { get; set; }
        public List<string> LiftingWeight { get; set; } = new List<string>();

        //RECOMMENDATIONS

        // Checkbox groups sharing name="RECOMMENDATIONS"
        public List<string> RECOMMENDATIONS { get; set; } = new();

        // Checkbox groups with unique names
        public List<string> RECOMMENDATIONSCONTINUE { get; set; } = new();
        public List<string> RECOMMENDATIONSExecuted { get; set; } = new();

        // Dosages & text inputs
        public string Ibuprofen { get; set; }
        public string Flexeril { get; set; }
        public string Lidoderm { get; set; }
        public string Lidocaine { get; set; }
        public string Cyclobenzaprine { get; set; }
        public string PrescribedMedicationText { get; set; }

        // Orthopedist
        public string Refertoorthopedist { get; set; }
        public string followuporthopedist { get; set; }

        // Other text inputs
        public string ScheduleEMGOther { get; set; }
        public string CervicalInjectionOther { get; set; }
        public string LumbarInjectionOther { get; set; }
        public string MRIRequestOther { get; set; }
        public string CTRequestOther { get; set; }
        public string XRRequestOther { get; set; }
        public string TPIOther { get; set; }

        // Additional recommendations
        public string RecommandationOther1 { get; set; }
        public string RecommandationOther2 { get; set; }

        public string client_code { get; set; }

        public string? PatientAType { get; set; }  // "Driver", "Front Pass", "Rear Pass", "Pedestrian", "Bicyclist"
    
        public string? PhysicalTherapyDuration { get; set; }
        public string? OtherCollision { get; set; }
        public string? TxtAlcohol { get; set; }


        public string? StatusPost { get; set; }
        public string? Reported { get; set; }
        public string? SymptomsImprov { get; set; }
        public string? During { get; set; }

        public List<string> Radicularsymptoms { get; set; } = new List<string>();
        public List<string> RadicularPecentage { get; set; } = new List<string>();
        public string? RadicularSys { get; set; }

        public List<string> VASpainscores { get; set; } = new List<string>();
        public List<string> VASPecentage { get; set; } = new List<string>();
        public string? txtVASPecentage { get; set; }

        // Binds both clinical PostInjection checkboxes and PT/Chiro/Acupuncture
        public List<string> PostInjection { get; set; } = new List<string>();

        public string? InjectionSymptomsBaseline { get; set; }
        public string? PatientDoing { get; set; }
        public string? PostInjectionOther { get; set; }
        public string? FUType { get; set; }

        public string? StatusPostNormal { get; set; }
        public string? SymptomPercent { get; set; }
        public string? SymptomImprovementFor { get; set; }
        public string? SymptomsBaseline { get; set; }
        public string? RadicularStatus { get; set; }

        public List<string> NormalFUCheck { get; set; } = new List<string>();
        public List<string> TherapyType { get; set; } = new List<string>();

        public string? TherapyFreq { get; set; }
        public string? NormalFUOther { get; set; }

        public string? RadiatingNeckPain { get; set; }
        public string? RadiatingLowerbackPain { get; set; }
    }
}

