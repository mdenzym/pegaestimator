import { useState, useMemo, createContext, useContext, useEffect, useRef, lazy, Suspense } from "react";
import { isLocalAuth, getLocalToken, clearLocalToken } from "./authMode";
import LocalSignInScreen from "./LocalSignInScreen";

// Lazy-load AzureSignInScreen so that @azure/msal-browser is NOT imported
// when VITE_AUTH_MODE=local.  This avoids a crash from MSAL constructing
// a PublicClientApplication with an empty clientId.
const AzureSignInScreen = lazy(() => import("./AzureSignInScreen"));

// ─── THEME CONTEXT ────────────────────────────────────────────────────────────
const ThemeCtx = createContext({ dark: false, C: {} });
const useTheme = () => useContext(ThemeCtx);

// ─── COGNIZANT BRAND TOKENS ───────────────────────────────────────────────────
// Primary: Cognizant Blue #0033A0  Accent: Cognizant Orange #FF6600
// Secondary blues, greys per brand guidelines
const BRAND = {
  blue:    "#0033A0",   // Cognizant primary blue
  orange:  "#FF6600",   // Cognizant accent orange
  ltBlue:  "#0066CC",   // Link / interactive blue
  navy:    "#001F5B",   // Deep navy for headers
  teal:    "#00A0AF",   // Secondary teal
  green:   "#00875A",
  red:     "#D93025",
  amber:   "#B45309",
  purple:  "#6B21A8",
};

function makeColors(dark) {
  return dark ? {
    // ── Dark mode (midnight navy)
    bg:    "#05091a", surf:  "#0b1330", surf2: "#0f1a3e", border: "#1a2b5a",
    text:  "#e8edf8", sub:   "#8fa0cc", muted: "#4a5c8a", dim:    "#1a2b5a",
    hdr:   "#03061a", nav:   "#06091e",
    blue:   "#4d80e4",   // lightened brand blue for dark bg
    indigo: "#7c9de8",
    orange: "#FF8040",
    amber:  "#fbbf24",
    green:  "#34d399",
    red:    "#f87171",
    purple: "#a78bfa",
    teal:   "#2dd4bf",
    inp:   { bg: "#0b1330", border: "#1a2b5a", text: "#e8edf8" },
    rowEven: "#080e26", rowHdr: "#0b1538", totRow: "#060b20",
    badge:  { bg: "22", border: "44" },
    metCard: "linear-gradient(145deg, #08102a, #0d1840)",
    banner:  "linear-gradient(135deg, #071040, #0a1850)",
    accentGrad: "linear-gradient(135deg, #4d80e4, #7c9de8)",
    orangeGrad: "linear-gradient(135deg, #FF8040, #FF6600)",
  } : {
    // ── Light mode (Cognizant brand)
    bg:    "#f4f6fb", surf:  "#ffffff", surf2: "#f0f4fa", border: "#d1dae8",
    text:  "#0d1429", sub:   "#374868", muted: "#7a8db0", dim:    "#e2e8f4",
    hdr:   "#ffffff", nav:   "#f7f9fd",
    blue:   BRAND.blue,
    indigo: BRAND.ltBlue,
    orange: BRAND.orange,
    amber:  "#c2410c",
    green:  BRAND.green,
    red:    BRAND.red,
    purple: BRAND.purple,
    teal:   BRAND.teal,
    inp:   { bg: "#ffffff", border: "#c0cde0", text: "#0d1429" },
    rowEven: "#f7f9fd", rowHdr: "#edf2fb", totRow: "#eef1f9",
    badge:  { bg: "12", border: "30" },
    metCard: "linear-gradient(145deg, #ffffff, #f4f8ff)",
    banner:  "linear-gradient(135deg, #eef3ff, #e8f0fe)",
    accentGrad: `linear-gradient(135deg, ${BRAND.blue}, ${BRAND.ltBlue})`,
    orangeGrad: `linear-gradient(135deg, ${BRAND.orange}, #e65c00)`,
  };
}

// ─── DEFAULT CONFIG (all editable values) ─────────────────────────────────────
const DEFAULT_CONFIG = {
  // Case Feature effort hours matrix
  caseEffortHrs: {
    "New": {
      "Case Type": { "OOTB": 20, "Low": 40, "Medium": 80, "High": 116.25, "Complex": 160 },
      "Stage":     { "OOTB": 8,  "Low": 16, "Medium": 24, "High": 36,     "Complex": 52  },
      "Epic":      { "OOTB": 4,  "Low": 8,  "Medium": 16, "High": 24,     "Complex": 36  },
      "User Story":{ "OOTB": 2,  "Low": 4,  "Medium": 8,  "High": 12,     "Complex": 20  },
    },
    "Extend": {
      "Case Type": { "OOTB": 10, "Low": 20, "Medium": 40, "High": 60,  "Complex": 90 },
      "Stage":     { "OOTB": 4,  "Low": 8,  "Medium": 16, "High": 24,  "Complex": 36 },
      "Epic":      { "OOTB": 2,  "Low": 4,  "Medium": 8,  "High": 16,  "Complex": 24 },
      "User Story":{ "OOTB": 1,  "Low": 2,  "Medium": 4,  "High": 8,   "Complex": 12 },
    },
    "OOB (Existing)": {
      "Case Type": { "OOTB": 4,   "Low": 8,  "Medium": 16, "High": 24, "Complex": 36 },
      "Stage":     { "OOTB": 2,   "Low": 4,  "Medium": 8,  "High": 12, "Complex": 20 },
      "Epic":      { "OOTB": 1,   "Low": 2,  "Medium": 4,  "High": 8,  "Complex": 12 },
      "User Story":{ "OOTB": 0.5, "Low": 1,  "Medium": 2,  "High": 4,  "Complex": 8  },
    },
  },
  // Effort splits [Design%, Build%, Test%]
  caseSplit: [0.30, 0.40, 0.30],
  intSplit:  [0.30, 0.40, 0.30],
  rptSplit:  [0.04, 0.80, 0.16],
  // Interface hrs per interchange by complexity
  intHrsPerInterchange: { "OOTB": 4, "Low": 6, "Medium": 8, "High": 10, "Complex": 14 },
  // Report base hours [type][businessImpact][complexity]
  reportHrs: {
    "Emulate Existing": { "Low":{"Low":8,"Medium":12,"High":16},  "Medium":{"Low":12,"Medium":20,"High":28}, "High":{"Low":20,"Medium":32,"High":48} },
    "Brand New":        { "Low":{"Low":12,"Medium":20,"High":28}, "Medium":{"Low":20,"Medium":32,"High":48}, "High":{"Low":32,"Medium":48,"High":72} },
    "Out of the Box":   { "Low":{"Low":4,"Medium":8,"High":12},   "Medium":{"Low":8,"Medium":12,"High":20},  "High":{"Low":12,"Medium":20,"High":32} },
    "Correspondence":   { "Low":{"Low":4,"Medium":8,"High":12},   "Medium":{"Low":8,"Medium":16,"High":24},  "High":{"Low":12,"Medium":20,"High":36} },
  },
  // ── GenAI Factors: Case Feature lookup (itemMaturity|itemType|complexity → factor)
  // Factor applies ONLY when a Gen AI Tool is selected. Source: GenAIFactors sheet cols A-E.
  caseGenAIFactors: {
    // New: standard productivity gain -- most custom work, AI helps moderately
    "New|Case Type|OOTB":0.30, "New|Case Type|Low":0.25, "New|Case Type|Medium":0.20, "New|Case Type|High":0.15, "New|Case Type|Complex":0.10,
    "New|Stage|OOTB":0.30,     "New|Stage|Low":0.25,     "New|Stage|Medium":0.20,     "New|Stage|High":0.15,     "New|Stage|Complex":0.10,
    "New|Epic|OOTB":0.30,      "New|Epic|Low":0.25,      "New|Epic|Medium":0.20,      "New|Epic|High":0.15,      "New|Epic|Complex":0.10,
    "New|User Story|OOTB":0.30,"New|User Story|Low":0.25,"New|User Story|Medium":0.20,"New|User Story|High":0.15,"New|User Story|Complex":0.10,
    // Extend: existing baseline makes AI suggestions more targeted -- higher gains
    "Extend|Case Type|OOTB":0.35, "Extend|Case Type|Low":0.30, "Extend|Case Type|Medium":0.25, "Extend|Case Type|High":0.18, "Extend|Case Type|Complex":0.12,
    "Extend|Stage|OOTB":0.35,     "Extend|Stage|Low":0.30,     "Extend|Stage|Medium":0.25,     "Extend|Stage|High":0.18,     "Extend|Stage|Complex":0.12,
    "Extend|Epic|OOTB":0.35,      "Extend|Epic|Low":0.30,      "Extend|Epic|Medium":0.25,      "Extend|Epic|High":0.18,      "Extend|Epic|Complex":0.12,
    "Extend|User Story|OOTB":0.35,"Extend|User Story|Low":0.30,"Extend|User Story|Medium":0.25,"Extend|User Story|High":0.18,"Extend|User Story|Complex":0.12,
    // OOB (Existing): highly predictable patterns -- Blueprint gap analysis & Autopilot reuse most effective here
    "OOB (Existing)|Case Type|OOTB":0.40, "OOB (Existing)|Case Type|Low":0.35, "OOB (Existing)|Case Type|Medium":0.30, "OOB (Existing)|Case Type|High":0.22, "OOB (Existing)|Case Type|Complex":0.15,
    "OOB (Existing)|Stage|OOTB":0.40,     "OOB (Existing)|Stage|Low":0.35,     "OOB (Existing)|Stage|Medium":0.30,     "OOB (Existing)|Stage|High":0.22,     "OOB (Existing)|Stage|Complex":0.15,
    "OOB (Existing)|Epic|OOTB":0.40,      "OOB (Existing)|Epic|Low":0.35,      "OOB (Existing)|Epic|Medium":0.30,      "OOB (Existing)|Epic|High":0.22,      "OOB (Existing)|Epic|Complex":0.15,
    "OOB (Existing)|User Story|OOTB":0.40,"OOB (Existing)|User Story|Low":0.35,"OOB (Existing)|User Story|Medium":0.30,"OOB (Existing)|User Story|High":0.22,"OOB (Existing)|User Story|Complex":0.15,
  },
  // ── GenAI Factors: Report lookup (type|businessImpact|complexity → factor)
  // Logical monotonic gradient: higher complexity & higher business impact → lower AI benefit.
  // Type ranking by AI amenability: OOTB > Emulate Existing ≈ Correspondence > Brand New
  reportGenAIFactors: {
    // Emulate Existing: AI tools excel at replicating known patterns
    "Emulate Existing|Low|Low":0.35,    "Emulate Existing|Low|Medium":0.30,    "Emulate Existing|Low|High":0.25,
    "Emulate Existing|Medium|Low":0.30, "Emulate Existing|Medium|Medium":0.25, "Emulate Existing|Medium|High":0.20,
    "Emulate Existing|High|Low":0.25,   "Emulate Existing|High|Medium":0.20,   "Emulate Existing|High|High":0.15,
    // Brand New: most custom effort, moderate AI benefit
    "Brand New|Low|Low":0.25,           "Brand New|Low|Medium":0.20,           "Brand New|Low|High":0.15,
    "Brand New|Medium|Low":0.20,        "Brand New|Medium|Medium":0.15,        "Brand New|Medium|High":0.12,
    "Brand New|High|Low":0.15,          "Brand New|High|Medium":0.12,          "Brand New|High|High":0.10,
    // Out of the Box: minimal custom work, mostly activation -- highest AI benefit
    "Out of the Box|Low|Low":0.40,      "Out of the Box|Low|Medium":0.35,      "Out of the Box|Low|High":0.30,
    "Out of the Box|Medium|Low":0.35,   "Out of the Box|Medium|Medium":0.30,   "Out of the Box|Medium|High":0.25,
    "Out of the Box|High|Low":0.30,     "Out of the Box|High|Medium":0.25,     "Out of the Box|High|High":0.20,
    // Correspondence: template-heavy, repetitive -- Autopilot generates these well
    "Correspondence|Low|Low":0.35,      "Correspondence|Low|Medium":0.30,      "Correspondence|Low|High":0.25,
    "Correspondence|Medium|Low":0.30,   "Correspondence|Medium|Medium":0.25,   "Correspondence|Medium|High":0.20,
    "Correspondence|High|Low":0.25,     "Correspondence|High|Medium":0.20,     "Correspondence|High|High":0.15,
  },
  // ── GenAI Factors: Interface lookup (complexity → factor)
  // Raised significantly from original: Autopilot/connector tools provide strong scaffolding.
  // OOTB connectors benefit most; complex orchestration/transformation benefits least.
  intGenAIFactorByComplexity: { "OOTB": 0.35, "Low": 0.25, "Medium": 0.18, "High": 0.12, "Complex": 0.08 },
  // Dropdown lists (admin-editable) -- Project Details fields
  pegaVersions:    ["Pega 8.7","Pega 8.8","Pega 8.9","Pega 23.1","Pega 24.1","Pega 24.2"],
  archetypes:      ["Development","Enhancement","Upgrade"],
  blueprintUsageOpts: ["Yes","No","Partial"],
  autopilotUsageOpts: ["Yes","No","Partial"],
  aiToolUsageOpts:    ["Yes","No","Partial"],
  sizingTypes:     ["Scrum","Kanban","SAFe","Waterfall"],
  engagementTypes: ["Implementation","Advisory","Staff Augmentation","CoProduction","Pega Led / Partner Powered"],
  deliveryRegions: ["North America","Europe","Asia Pacific","India","Latin America","Middle East & Africa"],
  // ── Archetype Tool Matrix: factor per Archetype × Gen AI Tool combination ──
  // Stored as an array for add/delete flexibility. Key: archetype + tool (must be unique).
  // Factor is a direct modifier applied to AI Hours calculations (to be defined in next step).
  // Default rows cover all 3 archetypes × 3 tools = 9 combinations.
  archetypeToolMatrix: [
    { id:"atm_1", archetype:"Development", tool:"Blueprint", factor:0.80 },
    { id:"atm_2", archetype:"Development", tool:"Autopilot", factor:0.75 },
    { id:"atm_3", archetype:"Development", tool:"Others",    factor:0.85 },
    { id:"atm_4", archetype:"Enhancement", tool:"Blueprint", factor:1.00 },
    { id:"atm_5", archetype:"Enhancement", tool:"Autopilot", factor:1.00 },
    { id:"atm_6", archetype:"Enhancement", tool:"Others",    factor:1.00 },
    { id:"atm_7", archetype:"Upgrade",     tool:"Blueprint", factor:0.90 },
    { id:"atm_8", archetype:"Upgrade",     tool:"Autopilot", factor:0.90 },
    { id:"atm_9", archetype:"Upgrade",     tool:"Others",    factor:0.85 },
  ],
  // ── Miscellaneous settings ────────────────────────────────────────────────
  hrsPerDay: 8,   // Billable hours per working day -- used for P-Days calculation
};

// ─── STATIC DROPDOWN OPTIONS ──────────────────────────────────────────────────
const ITEM_MATURITY   = ["<Select>", "New", "Extend", "OOB (Existing)"];
const ITEM_TYPES      = ["<Select>", "Case Type", "Stage", "Epic", "User Story"];
const COMPLEXITY      = ["<Select>", "OOTB", "Low", "Medium", "High", "Complex"];
const CHANNELS        = ["Web", "Call Center", "Mobile", "Other"];
const GENAI_TOOLS     = ["", "Blueprint", "Autopilot", "Others"];
const BUSINESS_IMPACT = ["<Select>", "Low", "Medium", "High"];
const REPORT_TYPES    = ["<Select>", "Emulate Existing", "Brand New", "Out of the Box", "Correspondence"];
const DATA_SOURCE_EXISTS = ["<Select>", "Yes", "No"];
const INTERFACE_TYPES = [
  "<Select>","Connector","Connect REST","Connect SOAP","Connect HTTP","Connect SQL","Connect FTP",
  "Connect File","Connect MQ","Connect JMS","Connect SAP","Connect Java","Connect dotNet",
  "Connect EJB","Connect JCA","Connect CMIS","Connect Adobe PDF","Connect Directed Web Access",
  "Connect PegaDISTRIBUTION Manager","Connect PegaIMAGE Manager",
  "Service","Service REST","Service SOAP","Service Http","Service Email","Service File",
  "Service MQ","Service JMS","Service SAP","Service Java","Service dotNet","Service EJB",
  "Service BPEL","Service COM","Service CORBA","Service JSR94","Service Portlet",
  "Service Adobe PDF","Service Pegasystems SnapStart","Pega","Attachment","Other / Unknown"
];
const SPRINT_TASK_TYPES = ["<Select>", "Initiate Task", "Infrastructure Task", "- SECTION HEADER -"];
const YES_NO_PARTIAL = ["", "Yes", "No", "Partial"];
const COMPLEXITY_LEVELS = ["OOTB", "Low", "Medium", "High", "Complex"];
const REPORT_COMPLEXITY = ["Low", "Medium", "High"];

// ─── DEFAULT SPRINT TASKS ──────────────────────────────────────────────────────
const DEFAULT_SPRINT_TASKS = [
  { id:1,  taskName:"Agreed steering committee and governance plan for project and business as usual operations", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:2,  taskName:"Agreed risk and issue management process and escalation", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:3,  taskName:"Revision management and deployment roles & responsibilities (IT - business delegation)", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:4,  taskName:"Agreed workstreams, workstream ownership, resource estimates and concurrence on who will provide resources", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:5,  taskName:"Agreed change management plan and change control process", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:6,  taskName:"Agreed gateway points for solution and design review sign-off", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:7,  taskName:"Enablement / training plan for delivery team resources", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:8,  taskName:"Review and agreement to Pega Agile Enabled Methodology", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:9,  taskName:"2 or 3 specific, measurable, relevant, time-bound business objectives with agreed metrics", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:10, taskName:"Agreed focus, channel enablement, demonstrable capabilities and defined results for first three phases", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:11, taskName:"PREPARE Phase", taskType:"- SECTION HEADER -", inScope:"", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:12, taskName:"CASE TYPE BACKLOG REVIEW", taskType:"- SECTION HEADER -", inScope:"", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:13, taskName:"Conduct Case Type Gap analysis", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:8,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:14, taskName:"Review and map case type to OOTB", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:15, taskName:"Identify existing customer journeys for MLP", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:8,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:16, taskName:"Modify existing case types", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:4,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:17, taskName:"Add case types and requirements", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:8,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:18, taskName:"Remove unneeded case types and requirements", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:2,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:19, taskName:"Prioritize case types and features", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:4,  genAITool:"Blueprint", genAIFactor:0.3 },
  { id:20, taskName:"Investigate and refine the case types to select top three (MLP)", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:6,  genAITool:"", genAIFactor:0 },
  { id:21, taskName:"Prioritize case types and features backlog by given business scenario", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:22, taskName:"Data", taskType:"- SECTION HEADER -", inScope:"", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:23, taskName:"Required data to support the case type", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:24, taskName:"Define where the data comes from", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:25, taskName:"Define special requirements needed by persona and by channel", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:26, taskName:"Define the data format, if known", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:27, taskName:"Define integrations you need to source and update data", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:28, taskName:"Consider sizing and effort to complete integration", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:29, taskName:"Existing or new integration is needed", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:30, taskName:"Define timeline for integration availability", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:31, taskName:"Refine Scope with Integration Designer", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:32, taskName:"Expose SOR and current availability", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:33, taskName:"Persona", taskType:"- SECTION HEADER -", inScope:"", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:34, taskName:"Special requirements for persona within a channel to complete a case", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:1,  genAITool:"", genAIFactor:0 },
  { id:35, taskName:"Review/define any special hardware, offline processes or training requirements", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:1,  genAITool:"", genAIFactor:0 },
  { id:36, taskName:"Enhanced reporting specifications (i.e., 'To Be')", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:37, taskName:"Data source access and channel application integration high level diagram", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:38, taskName:"Capacity sizing inputs for Pega (agents, customers, interactions, etc.)", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:39, taskName:"High level environment & infrastructure plan with general delivery dates", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:40, taskName:"Identification of any real time data services and review of impact on performance", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:41, taskName:"General agreement on 'definition of done' for each phase", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:42, taskName:"Review of business and IT testing requirements (test cycles, performance SLA's)", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:43, taskName:"Review of test data / automated testing", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:44, taskName:"Facilities, badging, phone, network, desks", taskType:"Initiate Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:45, taskName:"Technical Application Foundational", taskType:"- SECTION HEADER -", inScope:"Yes", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:46, taskName:"Supporting the installation of the environments - Recommend 16 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:16, genAITool:"", genAIFactor:0 },
  { id:47, taskName:"Initial Data Model - Recommend 40 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:40, genAITool:"", genAIFactor:0 },
  { id:48, taskName:"Layer cake and Enterprise Class Structure - Recommend 24 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:24, genAITool:"", genAIFactor:0 },
  { id:49, taskName:"Establish Rule set strategy - Recommend 2 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:2,  genAITool:"", genAIFactor:0 },
  { id:50, taskName:"Establish Deployment Strategy - Recommend 4 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:51, taskName:"Dev Ops", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:20, genAITool:"", genAIFactor:0 },
  { id:52, taskName:"Collaborate on Unit and Integration Testing Strategy - Recommend 4 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:4,  genAITool:"", genAIFactor:0 },
  { id:53, taskName:"Ongoing Engagement Recommendations", taskType:"- SECTION HEADER -", inScope:"Yes", estimatedHrs:0, genAITool:"", genAIFactor:0 },
  { id:54, taskName:"Data Model - Recommend 40 hours (ongoing management)", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:40, genAITool:"", genAIFactor:0 },
  { id:55, taskName:"IF using Cloud, Recommend triaging connectivity issues - 32 hours", taskType:"Infrastructure Task", inScope:"Yes", estimatedHrs:32, genAITool:"", genAIFactor:0 },
];

// ─── GENAI FACTOR LOOKUPS ────────────────────────────────────────────────────
// Returns 0 if no tool selected -- factor is ONLY applied when genAITool is non-empty.
function lookupCaseGenAIFactor(row, cfg) {
  if (!row.genAITool) return 0;
  const key = `${row.itemMaturity}|${row.itemType}|${row.complexity}`;
  return cfg.caseGenAIFactors[key] ?? 0;
}
function lookupReportGenAIFactor(row, cfg) {
  if (!row.genAITool) return 0;
  const key = `${row.type}|${row.businessImpact}|${row.complexity}`;
  return cfg.reportGenAIFactors[key] ?? 0;
}
function lookupIntGenAIFactor(row, cfg) {
  if (!row.genAITool) return 0;
  // Factor is driven by complexity (and interface type pattern); dataSourceExists does not change it.
  return cfg.intGenAIFactorByComplexity[row.complexity] ?? 0;
}

// ─── ARCHETYPE FACTOR LOOKUP ─────────────────────────────────────────────────
// Returns the Archetype Factor for the given archetype+tool combination.
// Falls back to 1.0 (neutral) if archetype is unset or combination not in matrix.
function lookupArchetypeFactor(tool, archetype, cfg) {
  if (!tool || !archetype) return 1.0;
  const matrix = cfg.archetypeToolMatrix || [];
  const match  = matrix.find(r => r.archetype === archetype && r.tool === tool);
  if (!match) return 1.0;
  const f = parseFloat(match.factor);
  return isNaN(f) ? 1.0 : f;   // 0 is valid -- do NOT use || fallback
}

// ─── CALC HELPERS ─────────────────────────────────────────────────────────────
// archetype param is optional -- defaults to neutral (1.0) when not provided.
// Adj. AI Factor = MIN(Base Gen AI Factor * Archetype Factor, 1.0)
// AI Hrs         = Base Hours * (1 - Adj. AI Factor)
function calcCaseHrs(row, cfg, archetype) {
  const base     = (cfg.caseEffortHrs[row.itemMaturity]?.[row.itemType]?.[row.complexity]) || 0;
  const adj      = parseFloat(row.hrsAdjustment) || 0;
  const total    = base + adj;
  const baseGF   = lookupCaseGenAIFactor(row, cfg);
  const archF    = lookupArchetypeFactor(row.genAITool, archetype, cfg);
  const gf       = +Math.min(+(baseGF * archF).toFixed(4), 1.0).toFixed(4);
  const [d, b, t] = cfg.caseSplit;
  return { base, design: +(total*d).toFixed(2), build: +(total*b).toFixed(2), test: +(total*t).toFixed(2), subtotal: +total.toFixed(2), genAIFactor: gf, totalAI: +(total*(1-gf)).toFixed(2) };
}
function calcIntHrs(row, cfg, archetype) {
  const count  = Math.max(parseFloat(row.numInterchanges)||1, 0);
  const hrsEa  = cfg.intHrsPerInterchange[row.complexity] || 0;
  const total  = count * hrsEa + (parseFloat(row.hrsAdjustment)||0);
  const baseGF = lookupIntGenAIFactor(row, cfg);
  const archF  = lookupArchetypeFactor(row.genAITool, archetype, cfg);
  const gf     = +Math.min(+(baseGF * archF).toFixed(4), 1.0).toFixed(4);
  const [d, b, t] = cfg.intSplit;
  return { design: +(total*d).toFixed(2), build: +(total*b).toFixed(2), test: +(total*t).toFixed(2), subtotal: +total.toFixed(2), genAIFactor: gf, totalAI: +(total*(1-gf)).toFixed(2) };
}
function calcRptHrs(row, cfg, archetype) {
  const base   = (cfg.reportHrs[row.type]?.[row.businessImpact]?.[row.complexity]) || 0;
  const total  = base + (parseFloat(row.hrsAdjustment)||0);
  const baseGF = lookupReportGenAIFactor(row, cfg);
  const archF  = lookupArchetypeFactor(row.genAITool, archetype, cfg);
  const gf     = +Math.min(+(baseGF * archF).toFixed(4), 1.0).toFixed(4);
  const [d, b, t] = cfg.rptSplit;
  return { design: +(total*d).toFixed(2), build: +(total*b).toFixed(2), test: +(total*t).toFixed(2), subtotal: +total.toFixed(2), genAIFactor: gf, totalAI: +(total*(1-gf)).toFixed(2) };
}
function sprintAIHrs(task, cfg, archetype) {
  // Sprint base factor = 1.0; the Archetype Tool Matrix is the sole driver.
  // If no tool or no archetype match, archF = 1.0 (neutral = no saving).
  const archF = lookupArchetypeFactor(task.genAITool, archetype, cfg);
  const gf    = +Math.min(+(1.0 * archF).toFixed(4), 1.0).toFixed(4);
  return { gf, ai: +((parseFloat(task.estimatedHrs)||0) * (1 - gf)).toFixed(2) };
}

// ─── THEME-AWARE PRIMITIVES ───────────────────────────────────────────────────
function Inp({ value, onChange, type="text", style={}, readOnly, placeholder }) {
  const { C, dark } = useTheme();
  return <input type={type} value={value??""} onChange={e=>onChange?.(e.target.value)} readOnly={readOnly} placeholder={placeholder}
    style={{ background: readOnly ? C.surf2 : C.inp.bg, border:`1px solid ${C.inp.border}`, borderRadius:5, color: readOnly ? C.muted : C.inp.text, padding:"4px 8px", fontSize:12, width:"100%", outline:"none", minWidth:0, ...style }} />;
}
function Sel({ value, onChange, options, style={} }) {
  const { C, dark } = useTheme();
  return <select value={value??""} onChange={e=>onChange(e.target.value)}
    style={{ background:C.inp.bg, border:`1px solid ${C.inp.border}`, borderRadius:5, color:C.inp.text, padding:"4px 8px", fontSize:12, width:"100%", outline:"none", minWidth:0, ...style }}>
    {options.map(o=><option key={o} value={o}>{o||"--"}</option>)}
  </select>;
}
function Chk({ checked, onChange }) {
  const { C, dark } = useTheme();
  return <input type="checkbox" checked={!!checked} onChange={e=>onChange(e.target.checked)} style={{ width:15, height:15, cursor:"pointer", accentColor:C.blue }} />;
}

function Th({ children, w, center }) {
  const { C, dark } = useTheme();
  return <th style={{ padding:"7px 9px", textAlign:center?"center":"left", fontSize:10, fontWeight:700, letterSpacing:"0.07em", textTransform:"uppercase", color:C.muted, borderBottom:`1px solid ${C.border}`, whiteSpace:"nowrap", width:w||"auto", minWidth:w||"auto", background:C.hdr, position:"sticky", top:0, zIndex:2 }}>{children}</th>;
}
function Td({ children, style={} }) {
  const { C, dark } = useTheme();
  return <td style={{ padding:"5px 7px", borderBottom:`1px solid ${C.dim}`, verticalAlign:"middle", ...style }}>{children}</td>;
}
function N({ v, color }) {
  const { C, dark } = useTheme();
  const col = color || C.blue;
  const n = typeof v==="number" ? v : parseFloat(v)||0;
  return <span style={{ color:col, fontFamily:"'JetBrains Mono', 'JetBrains Mono','DM Mono',monospace", fontSize:11, fontWeight:600 }}>{n.toFixed(2)}</span>;
}
function Badge({ label }) {
  const { C, dark } = useTheme();
  const map = { "Yes":C.green, "New":C.blue, "Extend":C.indigo, "OOB (Existing)":C.amber, "No":C.red, "- SECTION HEADER -":"#334155", "Initiate Task":C.blue, "Infrastructure Task":C.purple, "Partial":C.amber };
  const col = map[label] || C.muted;
  return <span style={{ background:col+C.badge.bg, color:col, border:`1px solid ${col+C.badge.border}`, padding:"2px 7px", borderRadius:99, fontSize:10, fontWeight:700, whiteSpace:"nowrap" }}>{label}</span>;
}
function DelBtn({ onClick }) {
  const { C, dark } = useTheme();
  return <button onClick={onClick} style={{ background:C.red+"18", border:`1px solid ${C.red}35`, color:C.red, borderRadius:5, padding:"2px 8px", fontSize:11, cursor:"pointer" }}>✕</button>;
}
function AddBtn({ onClick, label="+ Add Row", color }) {
  const { C, dark } = useTheme();
  const bg = color || `linear-gradient(135deg, ${C.blue}, ${C.indigo})`;
  return <button onClick={onClick} style={{ background:bg, border:"none", color:"#fff", borderRadius:7, padding:"7px 16px", fontSize:12, fontWeight:700, cursor:"pointer", marginTop:10 }}>{label}</button>;
}
function Card({ title, accent, children, actions, noPad }) {
  const { C, dark } = useTheme();
  const ac = accent || C.blue;
  return (
    <div style={{ background:C.surf, borderRadius:12, border:`1px solid ${C.border}`, boxShadow:`0 0 0 1px ${ac}15, 0 4px 20px #00000028`, marginBottom:18, overflow:"hidden" }}>
      <div style={{ padding:"11px 16px", borderBottom:`1px solid ${C.border}`, display:"flex", alignItems:"center", justifyContent:"space-between", background:C.hdr }}>
        <div style={{ display:"flex", alignItems:"center", gap:9 }}>
          <div style={{ width:3, height:16, borderRadius:2, background:ac, flexShrink:0 }} />
          <span style={{ color:C.text, fontWeight:700, fontSize:13 }}>{title}</span>
        </div>
        {actions}
      </div>
      <div style={{ overflowX:"auto", ...(noPad ? {} : { padding:14 }) }}>{children}</div>
    </div>
  );
}
function MetCard({ label, value, sub, color, icon }) {
  const { C, dark } = useTheme();
  const col = color || C.blue;
  return (
    <div style={{ background:C.metCard, borderRadius:10, border:`1px solid ${col}25`, padding:"14px 16px", boxShadow: C === makeColors(false) ? `0 1px 4px rgba(0,0,0,0.08)` : `0 0 16px ${col}12` }}>
      <div style={{ fontSize:18, marginBottom:5 }}>{icon}</div>
      <div style={{ color:col, fontSize:22, fontWeight:800, fontFamily:"'JetBrains Mono','JetBrains Mono','DM Mono',monospace", lineHeight:1 }}>{value}</div>
      <div style={{ color:C.muted, fontSize:11, marginTop:3 }}>{label}</div>
      {sub && <div style={{ color:C.muted, fontSize:10, marginTop:1, opacity:0.7 }}>{sub}</div>}
    </div>
  );
}

// ─── DARK MODE SLIDER ─────────────────────────────────────────────────────────
function DarkModeToggle({ dark, setDark }) {
  return (
    <button onClick={()=>setDark(d=>!d)} style={{ display:"flex", alignItems:"center", gap:6, background:"rgba(255,255,255,0.08)", border:"1px solid rgba(255,255,255,0.15)", cursor:"pointer", padding:"5px 10px", borderRadius:7 }} title="Toggle dark/light mode">
      <span style={{ fontSize:13 }}>{dark ? "🌙" : "☀️"}</span>
      <div style={{ position:"relative", width:34, height:18, borderRadius:9, background: dark ? BRAND.orange : "rgba(255,255,255,0.3)", transition:"background 0.3s", flexShrink:0 }}>
        <div style={{ position:"absolute", top:2, left: dark ? 18 : 2, width:14, height:14, borderRadius:7, background:"#fff", transition:"left 0.22s cubic-bezier(.4,0,.2,1)", boxShadow:"0 1px 4px #0006" }} />
      </div>
      <span style={{ fontSize:10, fontWeight:600, color:"rgba(255,255,255,0.5)", minWidth:26 }}>{dark ? "Dark" : "Light"}</span>
    </button>
  );
}

// ─── TABS (shared) ────────────────────────────────────────────────────────────
function TabBar({ tabs, active, setActive, accent }) {
  const { C, dark } = useTheme();
  const ac = accent || C.blue;
  return (
    <div style={{ display:"flex", gap:2, borderBottom:`1px solid ${C.border}`, marginBottom:14, overflowX:"auto" }}>
      {tabs.map(t => (
        <button key={t.id} onClick={()=>setActive(t.id)}
          style={{ padding:"8px 14px", fontSize:12, fontWeight: active===t.id ? 700 : 500, color: active===t.id ? ac : C.muted, background:"transparent", border:"none", borderBottom: active===t.id ? `2px solid ${ac}` : "2px solid transparent", cursor:"pointer", whiteSpace:"nowrap", transition:"all 0.15s" }}>
          {t.icon && <span style={{ marginRight:5 }}>{t.icon}</span>}{t.label}
        </button>
      ))}
    </div>
  );
}

// ─── CASE FEATURES ───────────────────────────────────────────────────────────
let cfId = 100;
const mkCF = () => ({ id:cfId++, releaseTag:"", sprintNo:"", name:"", itemMaturity:"<Select>", itemType:"<Select>", complexity:"<Select>", numSteps:"", channels:{}, hrsAdjustment:0, adjJustification:"", genAITool:"", genAIFactor:0 });

function CaseFeaturesTab({ rows, setRows, cfg, archetype="" }) {
  const { C, dark } = useTheme();
  const upd=(id,k,v)=>setRows(r=>r.map(x=>x.id===id?{...x,[k]:v}:x));
  const updCh=(id,ch,v)=>setRows(r=>r.map(x=>x.id===id?{...x,channels:{...x.channels,[ch]:v}}:x));
  const del=id=>setRows(r=>r.filter(x=>x.id!==id));
  const tot=rows.reduce((a,row)=>{const c=calcCaseHrs(row,cfg,archetype);a.design+=c.design;a.build+=c.build;a.test+=c.test;a.sub+=c.subtotal;a.ai+=c.totalAI;return a;},{design:0,build:0,test:0,sub:0,ai:0});
  // Column order: Release Sprint ID Name Maturity Type Complexity Steps Channels... Design Build Test Hrs_Adj Subtotal GenAI AIFactor AIHrs Justification Del
  // Cols before Design: Release(0) Sprint(1) ID(2) Name(3) Maturity(4) Type(5) Complexity(6) Steps(7) Web(8) CallCenter(9) Mobile(10) Other(11) = 12 cols
  // Then: Design(12) Build(13) Test(14) HrsAdj(15) Subtotal(16) GenAI(17) AIFactor(18) AIHrs(19) Justification(20) Del(21) = 10 more = 22 total
  const colSpanLabel = 12; // colSpan for TOTALS label cell
  return (
    <Card title="CASE TYPE & FEATURE DETAILS" accent={C.blue}
      actions={<span style={{color:C.muted,fontSize:11}}>Subtotal: <strong style={{color:C.amber}}>{tot.sub.toFixed(2)} hrs</strong> &nbsp;|&nbsp; AI-Infused: <strong style={{color:C.green}}>{tot.ai.toFixed(2)} hrs</strong></span>}>
      <div style={{overflowX:"auto",overflowY:"visible",WebkitOverflowScrolling:"touch"}}>
      <table style={{borderCollapse:"collapse",fontSize:12,width:"max-content",minWidth:"100%"}}>
        <thead><tr>
          <Th w={70}>Release</Th><Th w={60}>Sprint</Th><Th w={36}>ID</Th>
          <Th w={200}>Case / Feature / Stage / Epic / Story</Th>
          <Th w={120}>Item Maturity</Th><Th w={110}>Item Type</Th><Th w={110}>Complexity</Th>
          <Th w={58} center>Steps</Th>
          {CHANNELS.map(c=><Th key={c} w={52} center>{c}</Th>)}
          <Th w={66} center>Design</Th><Th w={66} center>Build</Th><Th w={66} center>Test</Th>
          <Th w={72} center>Hrs Adj</Th>
          <Th w={80} center>Sub Total</Th>
          <Th w={110}>Gen AI Tool</Th>
          <Th w={88} center>Adj. AI Factor</Th>
          <Th w={76} center>AI Hrs</Th>
          <Th w={160}>Adj Justification</Th>
          <Th w={36}></Th>
        </tr></thead>
        <tbody>
          {rows.map((row,idx)=>{
            const c=calcCaseHrs(row,cfg,archetype);
            const hasParams = row.itemMaturity && row.itemMaturity!=="<Select>" && row.itemType && row.itemType!=="<Select>" && row.complexity && row.complexity!=="<Select>";
            const factorReady = row.genAITool && hasParams;
            return <tr key={row.id} style={{background:idx%2===0?C.rowEven:"transparent"}}>
              <Td><Inp value={row.releaseTag} onChange={v=>upd(row.id,"releaseTag",v)} style={{minWidth:60}}/></Td>
              <Td><Inp value={row.sprintNo} onChange={v=>upd(row.id,"sprintNo",v)} style={{minWidth:50}}/></Td>
              <Td><span style={{color:C.muted,fontFamily:"monospace",fontSize:11}}>{idx+1}</span></Td>
              <Td><Inp value={row.name} onChange={v=>upd(row.id,"name",v)} placeholder="Name..." style={{minWidth:180}}/></Td>
              <Td><Sel value={row.itemMaturity} onChange={v=>upd(row.id,"itemMaturity",v)} options={ITEM_MATURITY} style={{minWidth:110}}/></Td>
              <Td><Sel value={row.itemType} onChange={v=>upd(row.id,"itemType",v)} options={ITEM_TYPES} style={{minWidth:100}}/></Td>
              <Td><Sel value={row.complexity} onChange={v=>upd(row.id,"complexity",v)} options={COMPLEXITY} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}><Inp value={row.numSteps} onChange={v=>upd(row.id,"numSteps",v)} type="number" style={{width:50,textAlign:"center"}}/></Td>
              {CHANNELS.map(ch=><Td key={ch} style={{textAlign:"center"}}><Chk checked={row.channels[ch]} onChange={v=>updCh(row.id,ch,v)}/></Td>)}
              <Td style={{textAlign:"center"}}><N v={c.design}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.build}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.test}/></Td>
              <Td><Inp value={row.hrsAdjustment} onChange={v=>upd(row.id,"hrsAdjustment",v)} type="number" style={{width:64,textAlign:"right"}}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.subtotal} color={C.amber}/></Td>
              <Td><Sel value={row.genAITool||""} onChange={v=>upd(row.id,"genAITool",v)} options={GENAI_TOOLS} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}>
                {factorReady
                  ? <span style={{color:C.indigo,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:11,fontWeight:600}}>{c.genAIFactor.toFixed(2)}</span>
                  : <span style={{color:C.muted,fontSize:10}}>{row.genAITool ? "--select params" : "--"}</span>}
              </Td>
              <Td style={{textAlign:"center"}}>
                {factorReady ? <N v={c.totalAI} color={C.green}/> : <span style={{color:C.muted,fontSize:11}}>{c.subtotal.toFixed(2)}</span>}
              </Td>
              <Td><Inp value={row.adjJustification} onChange={v=>upd(row.id,"adjJustification",v)} style={{minWidth:140}}/></Td>
              <Td><DelBtn onClick={()=>del(row.id)}/></Td>
            </tr>;
          })}
          {rows.length===0&&<tr><td colSpan={22} style={{textAlign:"center",color:C.muted,padding:20,fontSize:12}}>No records. Click "Add Row" to begin.</td></tr>}
          {rows.length>0&&<tr style={{background:C.totRow,borderTop:`2px solid ${C.border}`}}>
            {/* label spans cols 0-11 (Release...Other = 12 cols) */}
            <td colSpan={colSpanLabel} style={{padding:"7px 9px"}}><span style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.08em"}}>TOTALS</span></td>
            {/* Design col 12 */}<Td style={{textAlign:"center"}}><N v={tot.design}/></Td>
            {/* Build  col 13 */}<Td style={{textAlign:"center"}}><N v={tot.build}/></Td>
            {/* Test   col 14 */}<Td style={{textAlign:"center"}}><N v={tot.test}/></Td>
            {/* HrsAdj col 15 -- blank */}<td style={{padding:"5px 7px"}}/>
            {/* SubTot col 16 */}<Td style={{textAlign:"center"}}><N v={tot.sub} color={C.amber}/></Td>
            {/* GenAI  col 17 -- blank */}<td style={{padding:"5px 7px"}}/>
            {/* Factor col 18 -- blank */}<td style={{padding:"5px 7px"}}/>
            {/* AIHrs  col 19 */}<Td style={{textAlign:"center"}}><N v={tot.ai} color={C.green}/></Td>
            {/* Justif col 20 -- blank */}<td style={{padding:"5px 7px"}}/>
            {/* Del    col 21 -- blank */}<td style={{padding:"5px 7px"}}/>
          </tr>}
        </tbody>
      </table>
      </div>
      <AddBtn onClick={()=>setRows(r=>[...r,mkCF()])}/>
    </Card>
  );
}

// ─── INTERFACES ──────────────────────────────────────────────────────────────
let intId = 200;
const mkInt = ()=>({id:intId++,releaseTag:"",sprintTag:"",interfaceName:"",type:"<Select>",system:"",complexity:"<Select>",dataSourceExists:"<Select>",numInterchanges:1,hrsAdjustment:0,adjJustification:"",genAITool:"",genAIFactor:0});

function InterfacesTab({ rows, setRows, cfg, archetype="" }) {
  const { C, dark } = useTheme();
  const upd=(id,k,v)=>setRows(r=>r.map(x=>x.id===id?{...x,[k]:v}:x));
  const del=id=>setRows(r=>r.filter(x=>x.id!==id));
  const tot=rows.reduce((a,row)=>{const c=calcIntHrs(row,cfg,archetype);a.design+=c.design;a.build+=c.build;a.test+=c.test;a.sub+=c.subtotal;a.ai+=c.totalAI;return a;},{design:0,build:0,test:0,sub:0,ai:0});
  // Cols: Release(0) Sprint(1) ID(2) Name(3) Type(4) System(5) Complexity(6) DataSrc(7) #Exch(8) = 9 label cols
  // Then: Design(9) Build(10) Test(11) HrsAdj(12) SubTotal(13) GenAI(14) AIFactor(15) AIHrs(16) Justification(17) Del(18) = 19 total
  return (
    <Card title="INTERFACES" accent={C.indigo}
      actions={<span style={{color:C.muted,fontSize:11}}>Subtotal: <strong style={{color:C.amber}}>{tot.sub.toFixed(2)} hrs</strong> &nbsp;|&nbsp; AI-Infused: <strong style={{color:C.green}}>{tot.ai.toFixed(2)} hrs</strong></span>}>
      <div style={{overflowX:"auto",overflowY:"visible",WebkitOverflowScrolling:"touch"}}>
      <table style={{borderCollapse:"collapse",fontSize:12,width:"max-content",minWidth:"100%"}}>
        <thead><tr>
          <Th w={70}>Release</Th><Th w={60}>Sprint</Th><Th w={36}>ID</Th>
          <Th w={180}>Interface Name</Th><Th w={200}>Type</Th><Th w={140}>System</Th>
          <Th w={110}>Complexity</Th><Th w={120}>Data Src Exists</Th><Th w={80} center># Interchanges</Th>
          <Th w={66} center>Design</Th><Th w={66} center>Build</Th><Th w={66} center>Test</Th>
          <Th w={72} center>Hrs Adj</Th>
          <Th w={80} center>Sub Total</Th>
          <Th w={110}>Gen AI Tool</Th>
          <Th w={72} center>AI Factor</Th>
          <Th w={76} center>AI Hrs</Th>
          <Th w={160}>Justification</Th><Th w={36}></Th>
        </tr></thead>
        <tbody>
          {rows.map((row,idx)=>{
            const c=calcIntHrs(row,cfg,archetype);
            const hasParams = row.complexity && row.complexity !== "<Select>";
            const factorReady = row.genAITool && hasParams;
            return <tr key={row.id} style={{background:idx%2===0?C.rowEven:"transparent"}}>
              <Td><Inp value={row.releaseTag} onChange={v=>upd(row.id,"releaseTag",v)} style={{minWidth:60}}/></Td>
              <Td><Inp value={row.sprintTag} onChange={v=>upd(row.id,"sprintTag",v)} style={{minWidth:50}}/></Td>
              <Td><span style={{color:C.muted,fontFamily:"monospace",fontSize:11}}>{idx+1}</span></Td>
              <Td><Inp value={row.interfaceName} onChange={v=>upd(row.id,"interfaceName",v)} placeholder="Name..." style={{minWidth:160}}/></Td>
              <Td><Sel value={row.type} onChange={v=>upd(row.id,"type",v)} options={INTERFACE_TYPES} style={{minWidth:180}}/></Td>
              <Td><Inp value={row.system} onChange={v=>upd(row.id,"system",v)} style={{minWidth:120}}/></Td>
              <Td><Sel value={row.complexity} onChange={v=>upd(row.id,"complexity",v)} options={COMPLEXITY} style={{minWidth:100}}/></Td>
              <Td><Sel value={row.dataSourceExists} onChange={v=>upd(row.id,"dataSourceExists",v)} options={DATA_SOURCE_EXISTS} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}><Inp value={row.numInterchanges} onChange={v=>upd(row.id,"numInterchanges",v)} type="number" style={{width:66,textAlign:"center"}}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.design}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.build}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.test}/></Td>
              <Td><Inp value={row.hrsAdjustment} onChange={v=>upd(row.id,"hrsAdjustment",v)} type="number" style={{width:64,textAlign:"right"}}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.subtotal} color={C.amber}/></Td>
              <Td><Sel value={row.genAITool||""} onChange={v=>upd(row.id,"genAITool",v)} options={GENAI_TOOLS} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}>
                {factorReady
                  ? <span style={{color:C.indigo,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:11,fontWeight:600}}>{c.genAIFactor.toFixed(2)}</span>
                  : <span style={{color:C.muted,fontSize:10}}>{row.genAITool ? "--select complexity" : "--"}</span>}
              </Td>
              <Td style={{textAlign:"center"}}>
                {factorReady ? <N v={c.totalAI} color={C.green}/> : <span style={{color:C.muted,fontSize:11}}>{c.subtotal.toFixed(2)}</span>}
              </Td>
              <Td><Inp value={row.adjJustification} onChange={v=>upd(row.id,"adjJustification",v)} style={{minWidth:140}}/></Td>
              <Td><DelBtn onClick={()=>del(row.id)}/></Td>
            </tr>;
          })}
          {rows.length===0&&<tr><td colSpan={19} style={{textAlign:"center",color:C.muted,padding:20,fontSize:12}}>No interfaces yet.</td></tr>}
          {rows.length>0&&<tr style={{background:C.totRow,borderTop:`2px solid ${C.border}`}}>
            {/* label: Release...#Exch = 9 cols */}
            <td colSpan={9} style={{padding:"7px 9px"}}><span style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.08em"}}>TOTALS</span></td>
            {/* Design(9) */}<Td style={{textAlign:"center"}}><N v={tot.design}/></Td>
            {/* Build(10) */}<Td style={{textAlign:"center"}}><N v={tot.build}/></Td>
            {/* Test(11) */}<Td style={{textAlign:"center"}}><N v={tot.test}/></Td>
            {/* HrsAdj(12) blank */}<td style={{padding:"5px 7px"}}/>
            {/* SubTot(13) */}<Td style={{textAlign:"center"}}><N v={tot.sub} color={C.amber}/></Td>
            {/* GenAI(14) blank */}<td style={{padding:"5px 7px"}}/>
            {/* Factor(15) blank */}<td style={{padding:"5px 7px"}}/>
            {/* AIHrs(16) */}<Td style={{textAlign:"center"}}><N v={tot.ai} color={C.green}/></Td>
            {/* Justif(17) Del(18) blank */}<td colSpan={2} style={{padding:"5px 7px"}}/>
          </tr>}
        </tbody>
      </table>
      </div>
      <AddBtn onClick={()=>setRows(r=>[...r,mkInt()])}/>
    </Card>
  );
}

// ─── REPORTS CORR ─────────────────────────────────────────────────────────────
let rptId = 300;
const mkRpt = ()=>({id:rptId++,releaseTag:"",sprintTag:"",name:"",type:"<Select>",businessImpact:"<Select>",complexity:"<Select>",hrsAdjustment:0,adjJustification:"",genAITool:"",genAIFactor:0});

function ReportsCorrTab({ rows, setRows, cfg, archetype="" }) {
  const { C, dark } = useTheme();
  const upd=(id,k,v)=>setRows(r=>r.map(x=>x.id===id?{...x,[k]:v}:x));
  const del=id=>setRows(r=>r.filter(x=>x.id!==id));
  const tot=rows.reduce((a,row)=>{const c=calcRptHrs(row,cfg,archetype);a.design+=c.design;a.build+=c.build;a.test+=c.test;a.sub+=c.subtotal;a.ai+=c.totalAI;return a;},{design:0,build:0,test:0,sub:0,ai:0});
  // Cols: Release(0) Sprint(1) ID(2) Name(3) Type(4) BizImpact(5) Complexity(6) = 7 label cols
  // Then: Design(7) Build(8) Test(9) HrsAdj(10) SubTotal(11) GenAI(12) AIFactor(13) AIHrs(14) Justification(15) Del(16) = 17 total
  return (
    <Card title="REPORTS AND CORRESPONDENCES" accent={C.amber}
      actions={<span style={{color:C.muted,fontSize:11}}>Subtotal: <strong style={{color:C.amber}}>{tot.sub.toFixed(2)} hrs</strong> &nbsp;|&nbsp; AI-Infused: <strong style={{color:C.green}}>{tot.ai.toFixed(2)} hrs</strong></span>}>
      <div style={{overflowX:"auto",overflowY:"visible",WebkitOverflowScrolling:"touch"}}>
      <table style={{borderCollapse:"collapse",fontSize:12,width:"max-content",minWidth:"100%"}}>
        <thead><tr>
          <Th w={70}>Release</Th><Th w={60}>Sprint</Th><Th w={36}>ID</Th>
          <Th w={220}>Report / Correspondence Name</Th>
          <Th w={160}>Type</Th><Th w={120}>Business Impact</Th><Th w={110}>Complexity</Th>
          <Th w={66} center>Design</Th><Th w={66} center>Build</Th><Th w={66} center>Test</Th>
          <Th w={72} center>Hrs Adj</Th>
          <Th w={80} center>Sub Total</Th>
          <Th w={110}>Gen AI Tool</Th>
          <Th w={72} center>AI Factor</Th>
          <Th w={76} center>AI Hrs</Th>
          <Th w={180}>Adj Justification</Th><Th w={36}></Th>
        </tr></thead>
        <tbody>
          {rows.map((row,idx)=>{
            const c=calcRptHrs(row,cfg,archetype);
            const hasParams = row.type && row.type!=="<Select>" && row.businessImpact && row.businessImpact!=="<Select>" && row.complexity && row.complexity!=="<Select>";
            const factorReady = row.genAITool && hasParams;
            return <tr key={row.id} style={{background:idx%2===0?C.rowEven:"transparent"}}>
              <Td><Inp value={row.releaseTag} onChange={v=>upd(row.id,"releaseTag",v)} style={{minWidth:60}}/></Td>
              <Td><Inp value={row.sprintTag} onChange={v=>upd(row.id,"sprintTag",v)} style={{minWidth:50}}/></Td>
              <Td><span style={{color:C.muted,fontFamily:"monospace",fontSize:11}}>{idx+1}</span></Td>
              <Td><Inp value={row.name} onChange={v=>upd(row.id,"name",v)} placeholder="Name..." style={{minWidth:200}}/></Td>
              <Td><Sel value={row.type} onChange={v=>upd(row.id,"type",v)} options={REPORT_TYPES} style={{minWidth:148}}/></Td>
              <Td><Sel value={row.businessImpact} onChange={v=>upd(row.id,"businessImpact",v)} options={BUSINESS_IMPACT} style={{minWidth:100}}/></Td>
              <Td><Sel value={row.complexity} onChange={v=>upd(row.id,"complexity",v)} options={["<Select>","Low","Medium","High"]} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.design}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.build}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.test}/></Td>
              <Td><Inp value={row.hrsAdjustment} onChange={v=>upd(row.id,"hrsAdjustment",v)} type="number" style={{width:64,textAlign:"right"}}/></Td>
              <Td style={{textAlign:"center"}}><N v={c.subtotal} color={C.amber}/></Td>
              <Td><Sel value={row.genAITool||""} onChange={v=>upd(row.id,"genAITool",v)} options={GENAI_TOOLS} style={{minWidth:100}}/></Td>
              <Td style={{textAlign:"center"}}>
                {factorReady
                  ? <span style={{color:C.indigo,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:11,fontWeight:600}}>{c.genAIFactor.toFixed(2)}</span>
                  : <span style={{color:C.muted,fontSize:10}}>{row.genAITool ? "--select params" : "--"}</span>}
              </Td>
              <Td style={{textAlign:"center"}}>
                {factorReady ? <N v={c.totalAI} color={C.green}/> : <span style={{color:C.muted,fontSize:11}}>{c.subtotal.toFixed(2)}</span>}
              </Td>
              <Td><Inp value={row.adjJustification} onChange={v=>upd(row.id,"adjJustification",v)} style={{minWidth:160}}/></Td>
              <Td><DelBtn onClick={()=>del(row.id)}/></Td>
            </tr>;
          })}
          {rows.length===0&&<tr><td colSpan={17} style={{textAlign:"center",color:C.muted,padding:20,fontSize:12}}>No reports or correspondences yet.</td></tr>}
          {rows.length>0&&<tr style={{background:C.totRow,borderTop:`2px solid ${C.border}`}}>
            {/* label: Release...Complexity = 7 cols */}
            <td colSpan={7} style={{padding:"7px 9px"}}><span style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.08em"}}>TOTALS</span></td>
            {/* Design(7) */}<Td style={{textAlign:"center"}}><N v={tot.design}/></Td>
            {/* Build(8)  */}<Td style={{textAlign:"center"}}><N v={tot.build}/></Td>
            {/* Test(9)   */}<Td style={{textAlign:"center"}}><N v={tot.test}/></Td>
            {/* HrsAdj(10) blank */}<td style={{padding:"5px 7px"}}/>
            {/* SubTot(11) */}<Td style={{textAlign:"center"}}><N v={tot.sub} color={C.amber}/></Td>
            {/* GenAI(12) blank */}<td style={{padding:"5px 7px"}}/>
            {/* Factor(13) blank */}<td style={{padding:"5px 7px"}}/>
            {/* AIHrs(14) */}<Td style={{textAlign:"center"}}><N v={tot.ai} color={C.green}/></Td>
            {/* Justif(15) Del(16) blank */}<td colSpan={2} style={{padding:"5px 7px"}}/>
          </tr>}
        </tbody>
      </table>
      </div>
      <AddBtn onClick={()=>setRows(r=>[...r,mkRpt()])}/>
    </Card>
  );
}

// ─── SPRINT PREPARE ──────────────────────────────────────────────────────────
function SprintPrepTab({ rows, setRows, cfg, archetype="" }) {
  const { C, dark } = useTheme();
  const upd=(id,k,v)=>setRows(r=>r.map(x=>x.id===id?{...x,[k]:v}:x));
  const del=id=>setRows(r=>r.filter(x=>x.id!==id));
  const inScope=rows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -");
  const totEst=inScope.reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0);
  const totAI=inScope.reduce((s,r)=>s+sprintAIHrs(r,cfg,archetype).ai,0);
  const nextId=rows.length>0?Math.max(...rows.map(r=>r.id))+1:56;
  return (
    <Card title="SPRINT-INITIATE DETAILS" accent={C.green}
      actions={<span style={{color:C.muted,fontSize:11}}>In-Scope: <strong style={{color:C.amber}}>{totEst.toFixed(0)} hrs</strong> &nbsp;|&nbsp; AI-Infused: <strong style={{color:C.green}}>{totAI.toFixed(2)} hrs</strong></span>}>
      <div style={{overflowX:"auto",overflowY:"visible",WebkitOverflowScrolling:"touch"}}>
      <table style={{borderCollapse:"collapse",fontSize:12,width:"max-content",minWidth:"100%"}}>
        <thead><tr>
          <Th w={46}>ID</Th><Th w={420}>Task Name</Th><Th w={160}>Task Type</Th>
          <Th w={96}>In Scope?</Th><Th w={88} center>Est. Hrs</Th>
          <Th w={110}>Gen AI Tool</Th><Th w={88} center>Adj. AI Factor</Th><Th w={88} center>AI Hrs</Th>
          <Th w={36}></Th>
        </tr></thead>
        <tbody>
          {rows.map((row,idx)=>{
            const isHdr=row.taskType==="- SECTION HEADER -";
            const {gf,ai}=sprintAIHrs(row,cfg,archetype);
            const factorReady=!!row.genAITool;
            return <tr key={row.id} style={{background:isHdr?C.rowHdr:idx%2===0?C.rowEven:"transparent"}}>
              <Td><span style={{color:C.muted,fontFamily:"monospace",fontSize:11}}>{row.id}</span></Td>
              <Td>{isHdr?<span style={{color:C.blue,fontWeight:700,fontSize:12}}>{row.taskName}</span>:<Inp value={row.taskName} onChange={v=>upd(row.id,"taskName",v)} style={{minWidth:380}}/>}</Td>
              <Td>{isHdr?<Badge label="- SECTION HEADER -"/>:<Sel value={row.taskType} onChange={v=>upd(row.id,"taskType",v)} options={SPRINT_TASK_TYPES} style={{minWidth:148}}/>}</Td>
              <Td>{isHdr?<span style={{color:C.muted}}>--</span>:<Sel value={row.inScope||""} onChange={v=>upd(row.id,"inScope",v)} options={["","Yes","No"]} style={{minWidth:80}}/>}</Td>
              <Td style={{textAlign:"center"}}>{!isHdr&&<Inp value={row.estimatedHrs??""} onChange={v=>upd(row.id,"estimatedHrs",v)} type="number" style={{width:70,textAlign:"center"}}/>}</Td>
              <Td>{!isHdr&&<Sel value={row.genAITool||""} onChange={v=>upd(row.id,"genAITool",v)} options={GENAI_TOOLS} style={{minWidth:100}}/>}</Td>
              <Td style={{textAlign:"center"}}>
                {!isHdr&&(factorReady
                  ?<span style={{color:C.indigo,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:11,fontWeight:600}}>{gf.toFixed(2)}</span>
                  :<span style={{color:C.muted,fontSize:10}}>--</span>)}
              </Td>
              <Td style={{textAlign:"center"}}>
                {!isHdr&&(factorReady
                  ?<N v={ai} color={C.green}/>
                  :<span style={{color:C.muted,fontSize:11}}>{(parseFloat(row.estimatedHrs)||0).toFixed(2)}</span>)}
              </Td>
              <Td><DelBtn onClick={()=>del(row.id)}/></Td>
            </tr>;
          })}
          {inScope.length>0&&<tr style={{background:C.totRow,borderTop:`2px solid ${C.border}`}}>
            <td colSpan={4} style={{padding:"7px 9px"}}><span style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.08em"}}>TOTALS (In-Scope)</span></td>
            <Td style={{textAlign:"center"}}><N v={totEst} color={C.amber}/></Td>
            <td colSpan={2}/>
            <Td style={{textAlign:"center"}}><N v={totAI} color={C.green}/></Td>
            <td/>
          </tr>}
        </tbody>
      </table>
      </div>
      <AddBtn onClick={()=>setRows(r=>[...r,{id:nextId,taskName:"",taskType:"<Select>",inScope:"Yes",estimatedHrs:0,genAITool:""}])} label="+ Add Task"/>
    </Card>
  );
}

// ─── PROJECT TAB ─────────────────────────────────────────────────────────────
// ── Hoisted helpers (must be top-level so React never recreates them) ─────────
function NumFld({ label, value, onChange, suffix="" }) {
  const { C, dark } = useTheme();
  return (
    <div style={{display:"flex",flexDirection:"column",gap:4}}>
      <label style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.07em",textTransform:"uppercase"}}>{label}</label>
      <div style={{display:"flex",alignItems:"center",gap:4}}>
        <Inp value={value} onChange={onChange} type="number" style={{flex:1}}/>
        {suffix && <span style={{color:C.muted,fontSize:11,flexShrink:0}}>{suffix}</span>}
      </div>
    </div>
  );
}

function HrsCell({ v, color }) {
  const { C, dark } = useTheme();
  return (
    <span style={{fontFamily:"'JetBrains Mono',monospace",fontSize:12,fontWeight:700,color:color||C.blue}}>
      {(typeof v === "number" ? v : 0).toFixed(2)}
    </span>
  );
}

// ── Default SDLC splits (from Cognizant Efforts sheet) ────────────────────────
const DEFAULT_SDLC = [
  { phase:"Requirements",      split:0.15 },
  { phase:"DCUT",              split:0.45 },
  { phase:"SIT Support",       split:0.13 },
  { phase:"UAT Support",       split:0.12 },
  { phase:"Enablement Support",split:0.07 },
  { phase:"Deployment Support",split:0.08 },
];

function ProjectTab({ project, setProject, cfg, caseRows, intRows, rptRows, sprintRows }) {
  const { C, dark } = useTheme();

  // ── Effort inputs state ────────────────────────────────────────────────────
  // Percentages stored & displayed as WHOLE NUMBERS (e.g. 15 = 15%, not 0.15)
  // Persist these back into project when changed
  const syncProject = (updates) => setProject(p => ({ ...p, ...updates }));

  // ── Base effort totals from all sheets ────────────────────────────────────
  // SDLC splits stored as WHOLE NUMBERS (e.g. 45 = 45%, not 0.45)
  const [sdlc, setSdlc] = useState(() => {
    const saved = project._sdlc;
    if (saved && saved.length) {
      // Migrate decimal splits → whole numbers
      return saved.map(s => ({
        ...s,
        split: (parseFloat(s.split)||0) <= 1
          ? Math.round((parseFloat(s.split)||0) * 100)
          : (parseFloat(s.split)||0)
      }));
    }
    return DEFAULT_SDLC.map(s => ({ ...s, split: Math.round(s.split * 100) }));
  });

  // ── Base effort totals (must be declared before addOns to avoid TDZ) ────────
  const caseBaseHrs  = caseRows.reduce((s,r) => s + calcCaseHrs(r,cfg,project.archetype).subtotal, 0);
  const caseAIHrs    = caseRows.reduce((s,r) => s + calcCaseHrs(r,cfg,project.archetype).totalAI,  0);
  const intBaseHrs   = intRows.reduce((s,r)  => s + calcIntHrs(r,cfg,project.archetype).subtotal,  0);
  const intAIHrs     = intRows.reduce((s,r)  => s + calcIntHrs(r,cfg,project.archetype).totalAI,   0);
  const rptBaseHrs   = rptRows.reduce((s,r)  => s + calcRptHrs(r,cfg,project.archetype).subtotal,  0);
  const rptAIHrs     = rptRows.reduce((s,r)  => s + calcRptHrs(r,cfg,project.archetype).totalAI,   0);
  const sprintHrs    = sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -")
                        .reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0);

  // ── Per-row contingency % (whole numbers, default 15) ─────────────────────
  const _toW = (v, def=15) => { const n=parseFloat(v); return (isNaN(n)||n===0) ? def : (n<=1 ? Math.round(n*100) : n); };
  const [ctgPctCase, setCtgPctCase] = useState(() => _toW(project._ctgPctCase));
  const [ctgPctCDH,  setCtgPctCDH]  = useState(() => _toW(project._ctgPctCDH));
  const [ctgPctInt,  setCtgPctInt]  = useState(() => _toW(project._ctgPctInt));
  const [ctgPctRpt,  setCtgPctRpt]  = useState(() => _toW(project._ctgPctRpt));

  // Convert whole-number % to decimal for each row
  const [riskHrsCase, setRiskHrsCase] = useState(project._riskHrsCase ?? "");
  const [riskHrsInt,  setRiskHrsInt]  = useState(project._riskHrsInt  ?? "");
  const [riskHrsRpt,  setRiskHrsRpt]  = useState(project._riskHrsRpt  ?? "");
  const addRiskCase = parseFloat(riskHrsCase) || caseAIHrs * (ctgPctCase / 100);
  const addRiskInt  = parseFloat(riskHrsInt)  || intAIHrs  * (ctgPctInt  / 100);
  const addRiskRpt  = parseFloat(riskHrsRpt)  || rptAIHrs  * (ctgPctRpt  / 100);

  const grandCaseHrs = caseAIHrs + addRiskCase;
  const grandIntHrs  = intAIHrs  + addRiskInt;
  const grandRptHrs  = rptAIHrs  + addRiskRpt;
  const grandRisk    = addRiskCase + addRiskInt + addRiskRpt;

  const workActivitiesTotal = grandCaseHrs + grandIntHrs + grandRptHrs;
  const totalGenAI  = caseAIHrs + intAIHrs + rptAIHrs;
  const avgCtgPct   = totalGenAI > 0 ? (grandRisk / totalGenAI) * 100 : 0;
  const baseTotal   = caseBaseHrs + intBaseHrs + rptBaseHrs;
  const avgAIFactor = baseTotal > 0 ? ((baseTotal - workActivitiesTotal) / baseTotal) * 100 : 0;

  // ── Default Add-On rows ──────────────────────────────────────────────────
  const DEFAULT_ADDONS = [
    { id:"ao_sprint",  label:"Sprint-Prepare",           type:"fixed",   value:"",  unit:"hrs",   readOnly:true  },
    { id:"ao_disc",    label:"Discovery",                 type:"hrs",     value:160, unit:"hrs",   readOnly:false },
    { id:"ao_perf",    label:"Performance Test Support",  type:"pct",     value:5,   unit:"%",     readOnly:false },
    { id:"ao_sec",     label:"Security Test Support",     type:"pct",     value:3,   unit:"%",     readOnly:false },
    { id:"ao_pm",      label:"Project Management",        type:"pct",     value:8,   unit:"%",     readOnly:false },
  ];

  // Migrate legacy separate fields → unified addOns array on first load
  const _migrateAddOns = () => {
    if (project._addOns && project._addOns.length) return project._addOns;
    return DEFAULT_ADDONS.map(row => {
      if (row.id === "ao_disc") return { ...row, value: project._discoveryHrs ?? 160 };
      if (row.id === "ao_perf") { const v = project._perfTestPct; return { ...row, value: v != null ? (v <= 1 ? Math.round(v*100) : v) : 5 }; }
      if (row.id === "ao_sec")  { const v = project._secTestPct;  return { ...row, value: v != null ? (v <= 1 ? Math.round(v*100) : v) : 3 }; }
      if (row.id === "ao_pm")   { const v = project._projMgmtPct; return { ...row, value: v != null ? (v <= 1 ? Math.round(v*100) : v) : 8 }; }
      return { ...row };
    });
  };

  const [addOns, setAddOns] = useState(_migrateAddOns);
  const syncAddOns = (updated) => { setAddOns(updated); syncProject({ _addOns: updated }); };

  // hrsPerDay comes from Admin Config (Miscellaneous section) -- cfg.hrsPerDay
  const hrsPerDay = parseFloat(cfg.hrsPerDay) || 8;

  // Compute hours per row -- sprintHrs is now declared above so no TDZ
  const addOnHrs = addOns.map(row => {
    if (row.readOnly) return sprintHrs;
    const v = parseFloat(row.value) || 0;
    if (row.type === "pct") return workActivitiesTotal * (v / 100);
    if (row.type === "hrs") return v;
    return 0;
  });
  const sumAddOns = addOnHrs.reduce((s, h) => s + h, 0);

  // ── SDLC Phase Breakdown ──────────────────────────────────────────────────
  // The Grand Total (workActivitiesTotal) IS the DCUT effort hours.
  // All other phases extrapolate from DCUT using:
  //   phase_hrs = (dcut_hrs / dcut_split%) × phase_split%
  // This means the implied project total = dcut_hrs / dcut_split%
  const dCutRow   = sdlc.find(p => p.phase === "DCUT");
  const dCutSplit = parseFloat(dCutRow?.split) || 45; // whole-number %
  // Implied total = DCUT hours ÷ DCUT split fraction
  const impliedTotal = dCutSplit > 0 ? workActivitiesTotal / (dCutSplit / 100) : 0;

  const sdlcTotal = sdlc.reduce((s,p) => s + (parseFloat(p.split)||0), 0); // should sum to 100
  const sdlcRows  = sdlc.map(p => {
    const pSplit = parseFloat(p.split) || 0;
    // DCUT row shows workActivitiesTotal directly
    // All other rows extrapolate: (workActivitiesTotal / dCutSplit%) × phaseSplit%
    const hrs = p.phase === "DCUT"
      ? workActivitiesTotal
      : impliedTotal * (pSplit / 100);
    return { ...p, hrs };
  });
  const sdlcHrsTotal = sdlcRows.reduce((s,r) => s + r.hrs, 0);

  // Grand totals
  // Total Efforts = SDLC Effort Hrs Total + Sum Add-Ons
  const totalEffortHrs = sdlcHrsTotal + sumAddOns;
  const totalDays      = hrsPerDay > 0 ? totalEffortHrs / hrsPerDay : 0;
  const totalMonths    = totalDays / 20;

  // Push ALL computed values into project state so export reads exact same data
  useEffect(() => {
    syncProject({
      // Summary
      _totalEffortHrs: totalEffortHrs,
      _totalMonths:    totalMonths,
      _totalDays:      totalDays,
      _sumAddOns:      sumAddOns,
      _hrsPerDayUsed:  hrsPerDay,
      // Base Efforts table rows (exact values shown in UI)
      _exportBaseEfforts: [
        { label:"Case & Feature Hrs", genAI:+caseAIHrs.toFixed(2), ctgPct:ctgPctCase, ctgHrs:+addRiskCase.toFixed(2), grand:+grandCaseHrs.toFixed(2), base:+caseBaseHrs.toFixed(2) },
        { label:"CDH Hrs",            genAI:0,              ctgPct:ctgPctCDH,  ctgHrs:0,                    grand:0,                      base:0 },
        { label:"Interfaces Hrs",     genAI:+intAIHrs.toFixed(2),  ctgPct:ctgPctInt,  ctgHrs:+addRiskInt.toFixed(2),  grand:+grandIntHrs.toFixed(2),  base:+intBaseHrs.toFixed(2) },
        { label:"Reports/Corr Hrs",   genAI:+rptAIHrs.toFixed(2),  ctgPct:ctgPctRpt,  ctgHrs:+addRiskRpt.toFixed(2),  grand:+grandRptHrs.toFixed(2),  base:+rptBaseHrs.toFixed(2) },
      ],
      _exportBaseTotal: { genAI:+totalGenAI.toFixed(2), ctgPct:+avgCtgPct.toFixed(1), ctgHrs:+grandRisk.toFixed(2), grand:+workActivitiesTotal.toFixed(2), base:+baseTotal.toFixed(2) },
      // SDLC rows (exact)
      _exportSdlcRows: sdlcRows.map(r=>({ phase:r.phase, split:r.split, hrs:+r.hrs.toFixed(2) })),
      _exportSdlcTotal: +sdlcHrsTotal.toFixed(2),
      // Add-Ons rows (exact)
      _exportAddOnRows: addOns.map((row,i)=>({ label:row.label, type:row.type, value:row.value, unit:row.unit, readOnly:row.readOnly, hrs:+addOnHrs[i].toFixed(2) })),
      _exportSumAddOns: +sumAddOns.toFixed(2),
      // Avg AI Factor
      _exportAvgAIFactor: +avgAIFactor.toFixed(1),
    });
  }, [totalEffortHrs, totalMonths, totalDays, sumAddOns, caseAIHrs, intAIHrs, rptAIHrs,
      addRiskCase, addRiskInt, addRiskRpt, grandCaseHrs, grandIntHrs, grandRptHrs,
      caseBaseHrs, intBaseHrs, rptBaseHrs, grandRisk, workActivitiesTotal, baseTotal,
      avgCtgPct, avgAIFactor, sdlcRows, addOns, addOnHrs]);  // eslint-disable-line react-hooks/exhaustive-deps

  // ── field helper ──────────────────────────────────────────────────────────
  const fld = (label, key, opts, type="text") => (
    <div style={{display:"flex",flexDirection:"column",gap:5}}>
      <label style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase"}}>{label}</label>
      {opts
        ? <Sel value={project[key]||""} onChange={v=>setProject(p=>({...p,[key]:v}))} options={["", ...opts]}/>
        : <Inp value={project[key]||""} onChange={v=>setProject(p=>({...p,[key]:v}))} type={type}/>}
    </div>
  );

  return (
    <>
      {/* ── 1. Customer & Engagement ── */}
      <Card title="Customer & Engagement Details" accent={C.blue}>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill, minmax(210px, 1fr))",gap:14}}>
          {fld("Customer Name","customerName")}
          {fld("Application Name","applicationName")}
          {fld("Estimation Owner","estimationOwner")}
          {fld("Engagement Type","engagementType",cfg.engagementTypes)}
          {fld("Delivery Region","deliveryRegion",cfg.deliveryRegions)}
          {fld("Project Start Date","startDate","","date")}
          {fld("Project End Date","endDate","","date")}
        </div>
      </Card>

      {/* ── 2. Pega Platform ── */}
      <Card title="Pega Platform Configuration" accent={C.orange}>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill, minmax(210px, 1fr))",gap:14}}>
          {fld("Pega Version","pegaVersion",cfg.pegaVersions)}
          {fld("Archetype","archetype",cfg.archetypes)}
          {fld("Sizing Type","sizingType",cfg.sizingTypes)}
          {fld("Sprint Duration (Weeks)","sprintDuration")}
          {fld("Number of Sprints","numSprints")}
        </div>
      </Card>

      {/* ── 3. AI & Tooling ── */}
      <Card title="AI & Tooling Usage" accent={C.teal}>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill, minmax(210px, 1fr))",gap:14}}>
          {fld("Blueprint Usage","blueprintUsage",cfg.blueprintUsageOpts)}
          {fld("Autopilot Usage","autopilotUsage",cfg.autopilotUsageOpts)}
          {fld("AI Tool Usage","aiToolUsage",cfg.aiToolUsageOpts)}
        </div>
      </Card>

      {/* ── 4. EFFORT DETAILS WITH GEN AI FACTORING ── */}
      <Card title="EFFORT DETAILS WITH GEN AI FACTORING" accent={BRAND.orange}
        actions={<span style={{color:C.muted,fontSize:11}}>Mirrors <em>Cognizant Efforts</em> sheet logic</span>}>

        {/* ─ Section A: Base Efforts (full width) ─ */}
        <div style={{marginBottom:18}}>
          <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:8}}>Base Efforts (from Estimation Tabs)</div>
          <div style={{overflowX:"auto"}}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr>
                {["Effort Category","Gen AI Total (hrs)","Contingency %","Contingency Hrs","Grand Total (hrs)","Base Total (hrs)"].map(h=>(
                  <th key={h} style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign: h==="Contingency %"||h==="Contingency Hrs"||h==="Gen AI Total (hrs)"||h==="Grand Total (hrs)"||h==="Base Total (hrs)" ? "center" : "left",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase",whiteSpace:"nowrap"}}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {[
                { label:"Case & Feature Hrs", aiHrs:caseAIHrs, baseHrs:caseBaseHrs, ctgPct:ctgPctCase, setCtgPct:v=>{setCtgPctCase(parseFloat(v)||0);syncProject({_ctgPctCase:parseFloat(v)||0})}, riskHrs:addRiskCase, grand:grandCaseHrs, riskInput:riskHrsCase, setRisk:v=>{setRiskHrsCase(v);syncProject({_riskHrsCase:v})} },
                { label:"CDH Hrs",            aiHrs:0,          baseHrs:0,          ctgPct:ctgPctCDH,  setCtgPct:v=>{setCtgPctCDH(parseFloat(v)||0); syncProject({_ctgPctCDH:parseFloat(v)||0})},  riskHrs:0,            grand:0,           riskInput:"",        setRisk:()=>{} },
                { label:"Interfaces Hrs",     aiHrs:intAIHrs,  baseHrs:intBaseHrs,  ctgPct:ctgPctInt,  setCtgPct:v=>{setCtgPctInt(parseFloat(v)||0); syncProject({_ctgPctInt:parseFloat(v)||0})},  riskHrs:addRiskInt,  grand:grandIntHrs,  riskInput:riskHrsInt, setRisk:v=>{setRiskHrsInt(v);syncProject({_riskHrsInt:v})} },
                { label:"Reports/Corr Hrs",   aiHrs:rptAIHrs,  baseHrs:rptBaseHrs,  ctgPct:ctgPctRpt,  setCtgPct:v=>{setCtgPctRpt(parseFloat(v)||0); syncProject({_ctgPctRpt:parseFloat(v)||0})},  riskHrs:addRiskRpt,  grand:grandRptHrs,  riskInput:riskHrsRpt, setRisk:v=>{setRiskHrsRpt(v);syncProject({_riskHrsRpt:v})} },
              ].map((r,i)=>(
                <tr key={r.label} style={{background:i%2===0?C.rowEven:"transparent"}}>
                  <td style={{padding:"6px 10px",fontSize:12,color:C.text,fontWeight:600}}>{r.label}</td>
                  <td style={{padding:"6px 10px",textAlign:"right"}}><HrsCell v={r.aiHrs}/></td>
                  <td style={{padding:"6px 10px",textAlign:"center"}}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"center",gap:3}}>
                      <Inp value={r.ctgPct} onChange={r.setCtgPct} type="number" style={{width:52,textAlign:"right"}}/>
                      <span style={{color:C.muted,fontSize:11}}>%</span>
                    </div>
                  </td>
                  <td style={{padding:"6px 10px",textAlign:"center"}}>
                    <Inp value={r.riskInput} onChange={r.setRisk} type="number"
                      placeholder={r.aiHrs>0 ? (r.aiHrs*(r.ctgPct/100)).toFixed(2) : ""}
                      style={{width:90,textAlign:"right"}}/>
                  </td>
                  <td style={{padding:"6px 10px",textAlign:"right"}}><HrsCell v={r.grand} color={BRAND.orange}/></td>
                  <td style={{padding:"6px 10px",textAlign:"right"}}><HrsCell v={r.baseHrs} color={C.muted}/></td>
                </tr>
              ))}
              {/* Total for Work Activities -- avg contingency % in Contingency % column */}
              <tr style={{background:BRAND.blue+"15",borderTop:`2px solid ${BRAND.blue}`}}>
                <td style={{padding:"7px 10px",fontSize:12,color:BRAND.blue,fontWeight:800}}>Total for Work Activities</td>
                <td style={{padding:"7px 10px",textAlign:"right"}}><HrsCell v={totalGenAI} color={C.blue}/></td>
                <td style={{padding:"7px 10px",textAlign:"center"}}>
                  <span style={{fontFamily:"'JetBrains Mono',monospace",fontSize:11,fontWeight:700,color:BRAND.orange}}>
                    {avgCtgPct.toFixed(1)}%
                  </span>
                </td>
                <td style={{padding:"7px 10px",textAlign:"right"}}><HrsCell v={grandRisk} color={C.red}/></td>
                <td style={{padding:"7px 10px",textAlign:"right"}}><HrsCell v={workActivitiesTotal} color={BRAND.orange}/></td>
                <td style={{padding:"7px 10px",textAlign:"right",color:C.muted,fontFamily:"'JetBrains Mono',monospace",fontSize:12}}>{(caseBaseHrs+intBaseHrs+rptBaseHrs).toFixed(2)}</td>
              </tr>
            </tbody>
          </table>
          </div>
        </div>

        {/* ─ Section B: SDLC Phase Breakdown (full width, below Base Efforts) ─ */}
        <div style={{marginBottom:18}}>
          <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:6}}>SDLC Phase Breakdown</div>
          <div style={{color:C.muted,fontSize:10,marginBottom:8}}>
            DCUT hours = <strong style={{color:BRAND.orange}}>{workActivitiesTotal.toFixed(2)} hrs</strong> (Grand Total from Work Activities).
            Other phases extrapolated as <em>(DCUT hrs ÷ DCUT%) × Phase%</em>.
          </div>
          <div style={{overflowX:"auto"}}>
          <table style={{width:"66%",minWidth:340,borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"left",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Phase</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"right",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Effort Split %</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"right",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Effort Hrs</th>
              </tr>
            </thead>
            <tbody>
              {sdlcRows.map((r,i)=>(
                <tr key={r.phase} style={{background:i%2===0?C.rowEven:"transparent"}}>
                  <td style={{padding:"6px 10px",color:C.text,fontWeight:600,fontSize:12}}>
                    {r.phase}
                    {r.phase==="DCUT" && (
                      <span style={{marginLeft:6,background:BRAND.orange+"20",color:BRAND.orange,fontSize:9,fontWeight:700,padding:"1px 5px",borderRadius:3}}>BASE</span>
                    )}
                  </td>
                  <td style={{padding:"6px 10px",textAlign:"right"}}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"flex-end",gap:4}}>
                      <Inp value={r.split} onChange={v=>{
                        const ns=[...sdlc]; ns[i]={...ns[i],split:parseFloat(v)||0};
                        setSdlc(ns); syncProject({_sdlc:ns});
                      }} type="number" style={{width:60,textAlign:"right"}}/>
                      <span style={{color:C.muted,fontSize:11}}>%</span>
                    </div>
                  </td>
                  <td style={{padding:"6px 10px",textAlign:"right"}}>
                    <HrsCell v={r.hrs} color={r.phase==="DCUT" ? BRAND.orange : C.indigo}/>
                  </td>
                </tr>
              ))}
              <tr style={{background:BRAND.blue+"15",borderTop:`2px solid ${BRAND.blue}`}}>
                <td style={{padding:"7px 10px",fontWeight:800,color:BRAND.blue,fontSize:12}}>Total</td>
                <td style={{padding:"7px 10px",textAlign:"right"}}>
                  <span style={{fontFamily:"'JetBrains Mono',monospace",fontSize:11,fontWeight:700,color:Math.abs(sdlcTotal-100)<0.1?C.green:C.red}}>
                    {sdlcTotal.toFixed(1)}%
                  </span>
                  {Math.abs(sdlcTotal-100)>=0.1&&<span style={{color:C.red,fontSize:10,marginLeft:4}}>≠100%</span>}
                </td>
                <td style={{padding:"7px 10px",textAlign:"right"}}><HrsCell v={sdlcHrsTotal} color={BRAND.orange}/></td>
              </tr>
            </tbody>
          </table>
          </div>
        </div>

        {/* ─ Section C: Add-Ons -- dynamic rows ─ */}
        <div style={{marginTop:0,marginBottom:18}}>
          <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:6}}>
            Add-Ons
            <span style={{color:C.muted,fontSize:9,fontWeight:400,marginLeft:8,textTransform:"none",fontStyle:"italic"}}>
              Hrs/Day: <strong style={{color:C.blue}}>{hrsPerDay}</strong> -- configure in Admin Config → Dropdown Lists → Miscellaneous
            </span>
          </div>
          <div style={{overflowX:"auto"}}>
          <table style={{width:"66%",minWidth:340,borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"left",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Add-On Item</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"center",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase",width:64}}>Type</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"right",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Input</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 10px",textAlign:"right",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Effort Hrs</th>
                <th style={{background:BRAND.blue,color:"#fff",padding:"6px 8px",width:58,textAlign:"center",fontSize:10,fontWeight:700,letterSpacing:"0.06em",textTransform:"uppercase"}}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {addOns.map((row, i) => {
                const hrs = addOnHrs[i];
                const isEven = i % 2 === 0;
                return (
                  <tr key={row.id} style={{background:isEven?C.rowEven:"transparent"}}>
                    {/* Label -- editable for non-fixed rows */}
                    <td style={{padding:"5px 10px"}}>
                      {row.readOnly
                        ? <span style={{color:C.text,fontWeight:600,fontSize:12}}>{row.label}</span>
                        : <Inp value={row.label} onChange={v=>{
                            const n=[...addOns]; n[i]={...n[i],label:v}; syncAddOns(n);
                          }} style={{minWidth:140}}/>
                      }
                    </td>
                    {/* Type selector */}
                    <td style={{padding:"5px 8px",textAlign:"center"}}>
                      {row.readOnly
                        ? <span style={{color:C.muted,fontSize:10,fontStyle:"italic"}}>auto</span>
                        : <Sel value={row.type} onChange={v=>{
                            const n=[...addOns]; n[i]={...n[i],type:v,unit:v==="pct"?"%":"hrs"}; syncAddOns(n);
                          }} options={["hrs","pct"]} style={{width:58,fontSize:11}}/>
                      }
                    </td>
                    {/* Input value */}
                    <td style={{padding:"5px 8px",textAlign:"right"}}>
                      {row.readOnly
                        ? <span style={{color:C.muted,fontSize:11,fontStyle:"italic"}}>auto</span>
                        : <div style={{display:"flex",alignItems:"center",justifyContent:"flex-end",gap:3}}>
                            <Inp value={row.value} onChange={v=>{
                              const n=[...addOns]; n[i]={...n[i],value:v}; syncAddOns(n);
                            }} type="number" style={{width:66,textAlign:"right"}}/>
                            <span style={{color:C.muted,fontSize:11,minWidth:16}}>{row.unit}</span>
                          </div>
                      }
                    </td>
                    {/* Computed hrs */}
                    <td style={{padding:"5px 10px",textAlign:"right"}}>
                      <HrsCell v={hrs} color={C.indigo}/>
                    </td>
                    {/* Actions: insert-after ➕ and delete ✕ */}
                    <td style={{padding:"5px 4px",textAlign:"center"}}>
                      <div style={{display:"flex",alignItems:"center",justifyContent:"center",gap:3}}>
                        {/* Insert row after this one */}
                        <button
                          title="Insert row below"
                          onClick={()=>{
                            const newRow = { id:`ao_${Date.now()}`, label:"New Add-On", type:"hrs", value:0, unit:"hrs", readOnly:false };
                            const n=[...addOns]; n.splice(i+1,0,newRow); syncAddOns(n);
                          }}
                          style={{background:C.blue+"20",border:`1px solid ${C.blue}40`,color:C.blue,borderRadius:5,padding:"2px 6px",fontSize:13,cursor:"pointer",lineHeight:1,fontWeight:700}}
                        >+</button>
                        {/* Delete -- only for non-fixed rows */}
                        {!row.readOnly && (
                          <DelBtn onClick={()=>syncAddOns(addOns.filter((_,j)=>j!==i))}/>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
              {/* Sum Add-Ons total row */}
              <tr style={{background:BRAND.blue+"15",borderTop:`2px solid ${BRAND.blue}`}}>
                <td style={{padding:"7px 10px",fontWeight:800,color:BRAND.blue,fontSize:12}} colSpan={3}>Sum Add-Ons</td>
                <td style={{padding:"7px 10px",textAlign:"right"}}><HrsCell v={sumAddOns} color={BRAND.orange}/></td>
                <td/>
              </tr>
            </tbody>
          </table>
          </div>
        </div>

        {/* ─ Grand Total Summary strip ─ */}
        <div style={{background:dark?"#060e1f":"#f0f4ff",border:`2px solid ${BRAND.blue}`,borderRadius:10,padding:"14px 20px",display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(160px,1fr))",gap:14}}>
          {[
            { label:"Sum Add-Ons",    v:sumAddOns,        color:C.indigo  },
            { label:"Total Efforts",  v:totalEffortHrs,   color:BRAND.orange },
            { label:"P-Days",         v:totalDays,        color:C.teal    },
            { label:"P-Months",       v:totalMonths,      color:C.purple  },
            { label:"Avg AI Factor",  v:avgAIFactor,      color:C.green, fmt:"wpct" },
          ].map(s=>(
            <div key={s.label} style={{textAlign:"center"}}>
              <div style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em",marginBottom:4}}>{s.label}</div>
              <div style={{color:s.color,fontFamily:"'JetBrains Mono',monospace",fontWeight:800,fontSize:20}}>
                {s.fmt==="pct" ? `${(s.v*100).toFixed(1)}%` : s.fmt==="wpct" ? `${s.v.toFixed(1)}%` : s.v.toFixed(2)}
              </div>
            </div>
          ))}
        </div>
      </Card>
    </>
  );
}

// ── Search highlight helper ───────────────────────────────────────────────────
// Wraps matched text in an orange highlight span; returns plain text if no match
function highlight(text, query, C) {
  if (!query || !text) return text;
  const idx = String(text).toLowerCase().indexOf(query.toLowerCase());
  if (idx === -1) return text;
  const before = String(text).slice(0, idx);
  const match  = String(text).slice(idx, idx + query.length);
  const after  = String(text).slice(idx + query.length);
  return <>{before}<mark style={{background:BRAND.orange+"30",color:BRAND.orange,borderRadius:2,padding:"0 1px",fontWeight:700}}>{match}</mark>{after}</>;
}

// ── Upload Blueprint Button -- consistent Cognizant Blue across the whole app ──
function UploadBlueprintBtn({ onClick, large }) {
  const { C, dark } = useTheme();
  return (
    <button onClick={onClick} style={{
      background:`linear-gradient(135deg, ${BRAND.blue}, ${BRAND.ltBlue})`,
      border:"none", color:"#fff", borderRadius:large?8:7,
      padding: large ? "9px 20px" : "6px 14px",
      fontSize: large ? 13 : 12, fontWeight:700, cursor:"pointer",
      display:"flex", alignItems:"center", gap:6,
      boxShadow:`0 2px 10px ${BRAND.blue}30`,
      transition:"opacity 0.15s",
    }}>
      <span style={{fontSize: large?16:13}}>📄</span> Upload Blueprint
    </button>
  );
}

// ─── DASHBOARD (Home) ─────────────────────────────────────────────────────────
function Dashboard({ project, caseRows, intRows, rptRows, sprintRows, cfg,
                     onNew, onOpenEst, onShowBlueprint, currentEstName, isDirty }) {
  const { C, dark } = useTheme();
  const [savedList, setSavedList]     = useState([]);
  const [listLoading, setListLoading] = useState(true);
  const [deleting, setDeleting]       = useState(null);
  const [viewMode, setViewMode]       = useState("tile");
  const [searchQ, setSearchQ]         = useState("");
  const [selectedId, setSelectedId]   = useState(null);   // id of card being previewed
  const [previewSnap, setPreviewSnap] = useState(null);   // loaded snapshot for preview
  const searchRef = useRef(null);

  useEffect(() => {
    listEstimations().then(l => { setSavedList(l); setListLoading(false); });
  }, [currentEstName, isDirty]);

  // Ajax-style live filter -- matches name, customerName, pegaVersion, archetype
  const filtered = savedList.filter(e => {
    if (!searchQ.trim()) return true;
    const q = searchQ.toLowerCase();
    return (e.name||"").toLowerCase().includes(q)
      || (e.customerName||"").toLowerCase().includes(q)
      || (e.pegaVersion||"").toLowerCase().includes(q)
      || (e.archetype||"").toLowerCase().includes(q);
  });

  const handleDelete = async (id, ev) => {
    ev.stopPropagation();
    setDeleting(id);
    await deleteEstimation(id);
    setSavedList(l => l.filter(x => x.id !== id));
    if (selectedId === id) { setSelectedId(null); setPreviewSnap(null); }
    setDeleting(null);
  };

  // Click on card/row body -> load preview into bottom pane (does NOT navigate)
  const handleSelectPreview = async (id) => {
    if (selectedId === id) { setSelectedId(null); setPreviewSnap(null); return; } // toggle off
    setSelectedId(id);
    const snap = await loadEstimation(id);
    setPreviewSnap(snap);
  };

  // "Open" button -> load estimation AND navigate to Project Dashboard
  const handleOpenAndNavigate = (id) => {
    onOpenEst(id);  // loads data + navigates to project tab
  };

  const fmt = iso => {
    const d = new Date(iso);
    return d.toLocaleDateString("en-GB",{day:"2-digit",month:"short",year:"numeric"})
         + " " + d.toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"});
  };

  // ── Current estimation analytics ─────────────────────────────────────────
  const hasEstimation = caseRows.length > 0 || intRows.length > 0 || rptRows.length > 0;
  const cTot = caseRows.reduce((a,r)=>{const c=calcCaseHrs(r,cfg,project.archetype); return{hrs:a.hrs+c.subtotal,ai:a.ai+c.totalAI};},{hrs:0,ai:0});
  const iTot = intRows.reduce((a,r) =>{const c=calcIntHrs(r,cfg,project.archetype);  return{hrs:a.hrs+c.subtotal,ai:a.ai+c.totalAI};},{hrs:0,ai:0});
  const rTot = rptRows.reduce((a,r) =>{const c=calcRptHrs(r,cfg,project.archetype);  return{hrs:a.hrs+c.subtotal,ai:a.ai+c.totalAI};},{hrs:0,ai:0});
  const inScopeSprint = sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -");
  const sTotHrs = inScopeSprint.reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0);
  const sTotAI  = inScopeSprint.reduce((s,r)=>s+sprintAIHrs(r,cfg,project.archetype).ai,0);
  const total   = cTot.hrs+iTot.hrs+rTot.hrs+sTotHrs;
  const totalAI = cTot.ai+iTot.ai+rTot.ai+sTotAI;
  const saving  = total - totalAI;
  const bars    = [
    {label:"Case Features",  val:cTot.hrs, color:C.blue},
    {label:"Interfaces",     val:iTot.hrs, color:C.teal},
    {label:"Reports/Corr",   val:rTot.hrs, color:C.orange},
    {label:"Sprint Prepare", val:sTotHrs,  color:C.green},
  ];
  const barMax = Math.max(...bars.map(b=>b.val),1);
  const cxMap  = caseRows.reduce((acc,r)=>{if(r.complexity&&r.complexity!=="<Select>")acc[r.complexity]=(acc[r.complexity]||0)+1;return acc;},{});
  const aiToolMap = [...caseRows,...intRows,...rptRows].reduce((acc,r)=>{if(r.genAITool)acc[r.genAITool]=(acc[r.genAITool]||0)+1;return acc;},{});

  // ── Icon button ───────────────────────────────────────────────────────────
  const ViewBtn = ({ mode, icon, label }) => (
    <button onClick={() => setViewMode(mode)} title={label}
      style={{ background: viewMode===mode ? BRAND.blue : "transparent",
               border:`1px solid ${viewMode===mode ? BRAND.blue : C.border}`,
               color: viewMode===mode ? "#fff" : C.muted,
               borderRadius:6, padding:"5px 9px", fontSize:13, cursor:"pointer",
               display:"flex", alignItems:"center", gap:4, transition:"all 0.12s" }}>
      {icon}
      <span style={{fontSize:11,fontWeight:600}}>{label}</span>
    </button>
  );

  // ── Tile card ─────────────────────────────────────────────────────────────
  const TileCard = ({ e }) => {
    const isOpen     = currentEstName === e.name;
    const isSelected = selectedId === e.id;
    return (
      <div onClick={() => handleSelectPreview(e.id)}
        style={{ background: isSelected ? C.blue+"12" : isOpen ? C.blue+"0a" : C.surf2,
                 border:`2px solid ${isSelected ? C.blue : isOpen ? C.blue+"80" : C.border}`,
                 borderRadius:12, padding:"16px 18px", cursor:"pointer",
                 transition:"all 0.13s", position:"relative",
                 boxShadow: isSelected
                   ? `0 0 0 3px ${C.blue}30, 0 4px 18px rgba(0,51,160,0.12)`
                   : isOpen ? `0 0 0 2px ${C.blue}20, 0 4px 16px rgba(0,51,160,0.08)`
                   : `0 1px 4px rgba(0,0,0,0.04)` }}>

        {isOpen && (
          <span style={{position:"absolute",top:12,right:12,background:C.blue,color:"#fff",
            fontSize:9,fontWeight:700,letterSpacing:"0.07em",padding:"3px 8px",borderRadius:5}}>
            OPEN
          </span>
        )}

        {/* Icon + name */}
        <div style={{display:"flex",alignItems:"flex-start",gap:12,marginBottom:10}}>
          <div style={{width:40,height:40,borderRadius:9,
            background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
            display:"flex",alignItems:"center",justifyContent:"center",fontSize:20,flexShrink:0}}>📋</div>
          <div style={{minWidth:0,flex:1}}>
            <div style={{color:C.text,fontWeight:800,fontSize:13,
              whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis",
              paddingRight:isOpen?60:0}}>
              {highlight(e.name, searchQ, C)}
            </div>
            {e.customerName && e.customerName !== e.name && (
              <div style={{color:C.muted,fontSize:11,marginTop:1,
                whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>
                {highlight(e.customerName, searchQ, C)}
              </div>
            )}
          </div>
        </div>

        {/* Chips */}
        <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:10}}>
          {e.pegaVersion && (
            <span style={{background:BRAND.blue+"15",color:BRAND.blue,
              border:`1px solid ${BRAND.blue}30`,borderRadius:5,
              padding:"3px 8px",fontSize:10,fontWeight:700}}>
              {highlight(e.pegaVersion, searchQ, C)}
            </span>
          )}
          {e.archetype && (
            <span style={{background:C.teal+"15",color:C.teal,
              border:`1px solid ${C.teal}30`,borderRadius:5,
              padding:"3px 8px",fontSize:10,fontWeight:600}}>
              {highlight(e.archetype, searchQ, C)}
            </span>
          )}
          {!e.pegaVersion && !e.archetype && (
            <span style={{color:C.muted,fontSize:10,fontStyle:"italic"}}>No project details</span>
          )}
        </div>

        {/* Footer: date + Open button + Delete */}
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",
          paddingTop:8,borderTop:`1px solid ${C.border}`}}>
          <span style={{color:C.muted,fontSize:10}}>🕐 {fmt(e.savedAt)}</span>
          <div style={{display:"flex",gap:6,alignItems:"center"}}>
            <button
              onClick={ev => { ev.stopPropagation(); handleOpenAndNavigate(e.id); }}
              style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
                border:"none",color:"#fff",borderRadius:5,padding:"3px 10px",
                fontSize:10,fontWeight:700,cursor:"pointer",display:"flex",alignItems:"center",gap:4}}>
              Open
            </button>
            <button onClick={ev => handleDelete(e.id, ev)}
              style={{background:"none",border:`1px solid ${C.red}30`,color:C.red,
                borderRadius:5,padding:"2px 8px",fontSize:10,cursor:"pointer",
                opacity:deleting===e.id?0.4:1}}>
              {deleting===e.id ? "..." : "🗑"}
            </button>
          </div>
        </div>
      </div>
    );
  };

  // ── List row ──────────────────────────────────────────────────────────────
  const ListRow = ({ e, idx }) => {
    const isOpen     = currentEstName === e.name;
    const isSelected = selectedId === e.id;
    return (
      <div onClick={() => handleSelectPreview(e.id)}
        style={{ display:"flex", alignItems:"center", gap:12,
                 background: isSelected ? C.blue+"12" : isOpen ? C.blue+"0a" : idx%2===0 ? C.rowEven : C.surf,
                 border:`1px solid ${isSelected ? C.blue : isOpen ? C.blue+"40" : "transparent"}`,
                 borderRadius:8, padding:"10px 14px", cursor:"pointer",
                 transition:"all 0.12s",
                 boxShadow: isSelected ? `0 0 0 2px ${C.blue}30` : isOpen ? `0 0 0 1px ${C.blue}25` : "none" }}>

        <span style={{color:C.muted,fontFamily:"'JetBrains Mono',monospace",
          fontSize:11,width:24,flexShrink:0,textAlign:"right"}}>{idx+1}</span>

        <div style={{width:32,height:32,borderRadius:7,flexShrink:0,
          background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
          display:"flex",alignItems:"center",justifyContent:"center",fontSize:16}}>📋</div>

        <div style={{flex:2,minWidth:0}}>
          <div style={{color:C.text,fontWeight:700,fontSize:13,
            whiteSpace:"nowrap",overflow:"hidden",textOverflow:"ellipsis"}}>
            {highlight(e.name, searchQ, C)}
          </div>
          {e.customerName && e.customerName !== e.name && (
            <div style={{color:C.muted,fontSize:11}}>
              {highlight(e.customerName, searchQ, C)}
            </div>
          )}
        </div>

        <div style={{flex:1,minWidth:0}}>
          {e.pegaVersion
            ? <span style={{background:BRAND.blue+"12",color:BRAND.blue,
                border:`1px solid ${BRAND.blue}25`,borderRadius:5,
                padding:"2px 8px",fontSize:11,fontWeight:700}}>
                {highlight(e.pegaVersion, searchQ, C)}
              </span>
            : <span style={{color:C.muted,fontSize:11}}>--</span>}
        </div>

        <div style={{flex:1,minWidth:0}}>
          {e.archetype
            ? <span style={{background:C.teal+"12",color:C.teal,
                border:`1px solid ${C.teal}25`,borderRadius:5,
                padding:"2px 8px",fontSize:11,fontWeight:600}}>
                {highlight(e.archetype, searchQ, C)}
              </span>
            : <span style={{color:C.muted,fontSize:11}}>--</span>}
        </div>

        <div style={{flex:1,color:C.muted,fontSize:11,whiteSpace:"nowrap"}}>
          {fmt(e.savedAt)}
        </div>

        <div style={{display:"flex",alignItems:"center",gap:6,flexShrink:0}}>
          {isOpen && (
            <span style={{background:C.blue,color:"#fff",fontSize:9,fontWeight:700,
              letterSpacing:"0.07em",padding:"2px 7px",borderRadius:4}}>OPEN</span>
          )}
          <button
            onClick={ev => { ev.stopPropagation(); handleOpenAndNavigate(e.id); }}
            style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
              border:"none",color:"#fff",borderRadius:5,padding:"4px 12px",
              fontSize:11,fontWeight:700,cursor:"pointer"}}>
            Open
          </button>
          <button onClick={ev => handleDelete(e.id, ev)}
            style={{background:"none",border:`1px solid ${C.red}28`,color:C.red,
              borderRadius:5,padding:"3px 9px",fontSize:11,cursor:"pointer",
              opacity:deleting===e.id?0.4:1,whiteSpace:"nowrap"}}>
            {deleting===e.id ? "..." : "🗑"}
          </button>
        </div>
      </div>
    );
  };

  return (
    <div style={{display:"flex",flexDirection:"column",gap:20}}>

      {/* ── SAVED ESTIMATIONS PANEL ── */}
      <Card title="All Saved Estimations" accent={C.blue}
        actions={
          <div style={{display:"flex",alignItems:"center",gap:8}}>
            <UploadBlueprintBtn onClick={onShowBlueprint}/>
            <button onClick={onNew}
              style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
                border:"none",color:"#fff",borderRadius:7,padding:"6px 14px",
                fontSize:12,fontWeight:700,cursor:"pointer",
                display:"flex",alignItems:"center",gap:6}}>
              <span>📝</span> New Estimation
            </button>
          </div>
        }>

        {/* ── Toolbar: search + view toggle ── */}
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
          {/* Search */}
          <div style={{flex:1,position:"relative",maxWidth:420}}>
            <span style={{position:"absolute",left:10,top:"50%",transform:"translateY(-50%)",
              fontSize:14,pointerEvents:"none",color:C.muted}}>🔍</span>
            <input
              ref={searchRef}
              value={searchQ}
              onChange={e => setSearchQ(e.target.value)}
              placeholder="Search by name, customer, Pega version, archetype..."
              style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.border}`,
                borderRadius:8,color:C.inp.text,padding:"8px 12px 8px 34px",
                fontSize:12,outline:"none",fontFamily:"'Inter',sans-serif",
                boxShadow: searchQ ? `0 0 0 2px ${BRAND.blue}25` : "none",
                transition:"box-shadow 0.15s"}}
            />
            {searchQ && (
              <button onClick={() => setSearchQ("")}
                style={{position:"absolute",right:8,top:"50%",transform:"translateY(-50%)",
                  background:"none",border:"none",color:C.muted,cursor:"pointer",fontSize:14,lineHeight:1}}>
                ×
              </button>
            )}
          </div>

          {/* Result count when searching */}
          {searchQ && (
            <span style={{color:C.muted,fontSize:12,flexShrink:0}}>
              {filtered.length} of {savedList.length} match{filtered.length!==1?"es":""}
            </span>
          )}

          <div style={{marginLeft:"auto",display:"flex",gap:6}}>
            <ViewBtn mode="tile" icon="⊞" label="Tiles"/>
            <ViewBtn mode="list" icon="☰" label="List"/>
          </div>
        </div>

        {/* ── Content ── */}
        {listLoading && (
          <div style={{color:C.muted,fontSize:12,padding:"20px 0",textAlign:"center"}}>
            Loading saved estimations...
          </div>
        )}

        {!listLoading && savedList.length === 0 && (
          <div style={{textAlign:"center",padding:"30px 0"}}>
            <div style={{fontSize:40,marginBottom:10}}>📭</div>
            <div style={{color:C.text,fontWeight:700,fontSize:14,marginBottom:6}}>No saved estimations yet</div>
            <div style={{color:C.muted,fontSize:12,marginBottom:18}}>
              Create a new estimation or upload a Pega Blueprint to get started.
            </div>
            <div style={{display:"flex",gap:10,justifyContent:"center"}}>
              <button onClick={onNew}
                style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
                  border:"none",color:"#fff",borderRadius:8,padding:"9px 20px",
                  fontSize:13,fontWeight:700,cursor:"pointer",
                  display:"flex",alignItems:"center",gap:8}}>
                📝 New Blank Estimation
              </button>
              <UploadBlueprintBtn onClick={onShowBlueprint} large/>
            </div>
          </div>
        )}

        {!listLoading && savedList.length > 0 && filtered.length === 0 && (
          <div style={{textAlign:"center",padding:"24px 0",color:C.muted,fontSize:13}}>
            <div style={{fontSize:32,marginBottom:8}}>🔍</div>
            No estimations match <strong>"{searchQ}"</strong>
            <div style={{marginTop:10}}>
              <button onClick={()=>setSearchQ("")}
                style={{background:"none",border:`1px solid ${C.border}`,color:C.blue,
                  borderRadius:6,padding:"4px 14px",fontSize:12,cursor:"pointer"}}>
                Clear search
              </button>
            </div>
          </div>
        )}

        {!listLoading && filtered.length > 0 && (
          <>
            {viewMode === "tile" && (
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(290px,1fr))",gap:14}}>
                {filtered.map(e => <TileCard key={e.id} e={e}/>)}
              </div>
            )}

            {viewMode === "list" && (
              <div style={{display:"flex",flexDirection:"column",gap:4}}>
                {/* List header row */}
                <div style={{display:"flex",alignItems:"center",gap:12,
                  padding:"6px 14px",borderBottom:`2px solid ${C.border}`,marginBottom:2}}>
                  <span style={{width:24,flexShrink:0}}/>
                  <span style={{width:32,flexShrink:0}}/>
                  <span style={{flex:2,color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em"}}>Estimation Name</span>
                  <span style={{flex:1,color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em"}}>Pega Version</span>
                  <span style={{flex:1,color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em"}}>Archetype</span>
                  <span style={{flex:1,color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em"}}>Last Saved</span>
                  <span style={{width:110,flexShrink:0}}/>
                </div>
                {filtered.map((e, i) => <ListRow key={e.id} e={e} idx={i}/>)}
              </div>
            )}
          </>
        )}
      </Card>

      {/* ── PROJECT SUMMARY PREVIEW (shown when a card is selected) ── */}
      {selectedId && previewSnap && (() => {
        const p  = previewSnap.project || {};
        const cr = previewSnap.caseRows    || [];
        const ir = previewSnap.intRows     || [];
        const rr = previewSnap.rptRows     || [];
        const sr = previewSnap.sprintRows  || [];

        // ── Read directly from stored Project Dashboard summaries ──────────
        // These are written by ProjectTab's useEffect into project state
        // and are exactly what the Project Dashboard displays.
        const pTotalEff  = parseFloat(p._totalEffortHrs)      || 0;
        const pTotalMo   = parseFloat(p._totalMonths)         || 0;
        const pTotalDays = parseFloat(p._totalDays)           || 0;
        const pSumAddOns = parseFloat(p._exportSumAddOns)     || 0;
        const pAvgAI     = parseFloat(p._exportAvgAIFactor)   || 0;
        const pSdlcTotal = parseFloat(p._exportSdlcTotal)     || 0;
        const pHpd       = parseFloat(p._hrsPerDayUsed || previewSnap.cfg?.hrsPerDay) || 8;

        // Base Efforts rows (exact from Project Dashboard table)
        const baseRows   = p._exportBaseEfforts || [];
        const baseTotal  = p._exportBaseTotal   || { genAI:0, ctgHrs:0, grand:0, base:0 };

        // Add-On rows
        const addOnRows  = p._exportAddOnRows   || [];

        // Item counts (from raw rows -- these are always accurate)
        const inScopeSp  = sr.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -");

        const selEntry   = savedList.find(x=>x.id===selectedId);

        // If _totalEffortHrs not yet stored (old save before export keys existed),
        // fall back gracefully with a note
        const hasStoredSummary = !!p._totalEffortHrs;

        return (
          <div style={{background:C.surf,border:`2px solid ${C.blue}`,borderRadius:12,
            overflow:"hidden",boxShadow:`0 2px 16px ${C.blue}18`}}>

            {/* Header */}
            <div style={{background:`linear-gradient(135deg,${BRAND.navy},${BRAND.blue})`,
              padding:"12px 18px",display:"flex",alignItems:"center",justifyContent:"space-between"}}>
              <div style={{display:"flex",alignItems:"center",gap:12}}>
                <div style={{fontSize:22}}>📋</div>
                <div>
                  <div style={{color:"#fff",fontWeight:800,fontSize:14}}>
                    {selEntry?.name || "Estimation"}
                  </div>
                  {p.customerName && (
                    <div style={{color:"rgba(255,255,255,0.6)",fontSize:11,marginTop:1}}>
                      {p.customerName}
                    </div>
                  )}
                </div>
              </div>
              <div style={{display:"flex",alignItems:"center",gap:8}}>
                <button onClick={() => handleOpenAndNavigate(selectedId)}
                  style={{background:`linear-gradient(135deg,${BRAND.orange},#cc5200)`,
                    border:"none",color:"#fff",borderRadius:7,padding:"8px 20px",
                    fontSize:13,fontWeight:700,cursor:"pointer",
                    boxShadow:"0 2px 10px rgba(255,102,0,0.4)"}}>
                  Open Project
                </button>
                <button onClick={() => { setSelectedId(null); setPreviewSnap(null); }}
                  style={{background:"rgba(255,255,255,0.12)",border:"1px solid rgba(255,255,255,0.2)",
                    color:"rgba(255,255,255,0.7)",borderRadius:6,padding:"6px 10px",
                    fontSize:12,cursor:"pointer"}}>
                  x
                </button>
              </div>
            </div>

            {/* Body */}
            <div style={{padding:"16px 18px"}}>

              {/* Old save warning */}
              {!hasStoredSummary && (
                <div style={{background:C.amber+"18",border:`1px solid ${C.amber}40`,borderRadius:7,
                  padding:"8px 12px",marginBottom:12,color:C.amber,fontSize:11,fontWeight:600}}>
                  This estimation was saved before summary caching was introduced.
                  Open and re-save it to enable the full preview.
                </div>
              )}

              {/* Project details */}
              <div style={{display:"flex",gap:16,flexWrap:"wrap",marginBottom:14,
                paddingBottom:12,borderBottom:`1px solid ${C.border}`}}>
                {[
                  ["Customer",    p.customerName,    C.text],
                  ["Pega Version",p.pegaVersion,     C.indigo],
                  ["Archetype",   p.archetype,       C.teal],
                  ["Engagement",  p.engagementType,  C.blue],
                  ["Sizing",      p.sizingType,      C.purple],
                  ["Region",      p.deliveryRegion,  C.muted],
                  ["Blueprint",   p.blueprintUsage,  C.green],
                  ["Autopilot",   p.autopilotUsage,  C.green],
                  ["Start",       p.startDate,       C.muted],
                  ["End",         p.endDate,         C.muted],
                ].filter(([,v])=>v).map(([label,value,color])=>(
                  <div key={label}>
                    <div style={{color:C.muted,fontSize:9,textTransform:"uppercase",
                      letterSpacing:"0.08em",marginBottom:2}}>{label}</div>
                    <div style={{color:color,fontWeight:700,fontSize:12}}>{value}</div>
                  </div>
                ))}
              </div>

              {/* Grand Total summary -- from Project Dashboard bottom strip */}
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(140px,1fr))",
                gap:10,marginBottom:14}}>
                {[
                  {label:"Total Efforts",   v:(+pTotalEff).toFixed(2)+" hrs",  color:BRAND.orange},
                  {label:"Sum Add-Ons",     v:(+pSumAddOns).toFixed(2)+" hrs", color:C.indigo},
                  {label:"P-Days",          v:(+pTotalDays).toFixed(1),         color:C.teal},
                  {label:"P-Months",        v:(+pTotalMo).toFixed(2),           color:C.purple},
                  {label:"Avg AI Factor",   v:(+pAvgAI).toFixed(1)+"%",         color:C.green},
                  {label:"SDLC Total Hrs",  v:(+pSdlcTotal).toFixed(2)+" hrs", color:C.blue},
                ].map(s=>(
                  <div key={s.label} style={{background:C.surf2,borderRadius:8,
                    padding:"10px 12px",border:`1px solid ${s.color}20`}}>
                    <div style={{color:C.muted,fontSize:10,marginBottom:3}}>{s.label}</div>
                    <div style={{color:s.color,fontWeight:800,fontSize:15,
                      fontFamily:"'JetBrains Mono',monospace"}}>{s.v}</div>
                  </div>
                ))}
              </div>

              {/* Base Efforts table -- mirrors Project Dashboard */}
              {baseRows.length > 0 && (
                <div style={{marginBottom:14}}>
                  <div style={{color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em",marginBottom:6}}>
                    Base Efforts
                  </div>
                  <table style={{width:"100%",borderCollapse:"collapse",fontSize:11}}>
                    <thead>
                      <tr>
                        {["Category","Gen AI Total","Ctg %","Ctg Hrs","Grand Total","Base Total"].map(h=>(
                          <th key={h} style={{background:BRAND.blue,color:"#fff",
                            padding:"5px 8px",textAlign:"left",fontSize:9,fontWeight:700,
                            textTransform:"uppercase",letterSpacing:"0.06em",whiteSpace:"nowrap"}}>
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {baseRows.map((r,i)=>(
                        <tr key={r.label} style={{background:i%2===0?C.rowEven:"transparent"}}>
                          <td style={{padding:"4px 8px",color:C.text,fontWeight:600}}>{r.label}</td>
                          <td style={{padding:"4px 8px",textAlign:"right",fontFamily:"monospace",color:C.blue}}>{(+r.genAI).toFixed(2)}</td>
                          <td style={{padding:"4px 8px",textAlign:"center",color:C.orange}}>{r.ctgPct}%</td>
                          <td style={{padding:"4px 8px",textAlign:"right",fontFamily:"monospace",color:C.red}}>{(+r.ctgHrs).toFixed(2)}</td>
                          <td style={{padding:"4px 8px",textAlign:"right",fontFamily:"monospace",color:BRAND.orange,fontWeight:700}}>{(+r.grand).toFixed(2)}</td>
                          <td style={{padding:"4px 8px",textAlign:"right",fontFamily:"monospace",color:C.muted}}>{(+r.base).toFixed(2)}</td>
                        </tr>
                      ))}
                      <tr style={{background:BRAND.blue+"15",borderTop:`2px solid ${BRAND.blue}`}}>
                        <td style={{padding:"5px 8px",fontWeight:700,color:BRAND.blue,fontSize:11}}>Total</td>
                        <td style={{padding:"5px 8px",textAlign:"right",fontFamily:"monospace",fontWeight:700,color:C.blue}}>{(+baseTotal.genAI).toFixed(2)}</td>
                        <td style={{padding:"5px 8px",textAlign:"center",color:C.orange,fontWeight:700}}>{baseTotal.ctgPct}%</td>
                        <td style={{padding:"5px 8px",textAlign:"right",fontFamily:"monospace",color:C.red,fontWeight:700}}>{(+baseTotal.ctgHrs).toFixed(2)}</td>
                        <td style={{padding:"5px 8px",textAlign:"right",fontFamily:"monospace",color:BRAND.orange,fontWeight:800}}>{(+baseTotal.grand).toFixed(2)}</td>
                        <td style={{padding:"5px 8px",textAlign:"right",fontFamily:"monospace",color:C.muted,fontWeight:700}}>{(+baseTotal.base).toFixed(2)}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              )}

              {/* Add-Ons -- mirrors Project Dashboard */}
              {addOnRows.length > 0 && (
                <div>
                  <div style={{color:C.muted,fontSize:10,fontWeight:700,
                    textTransform:"uppercase",letterSpacing:"0.08em",marginBottom:6}}>
                    Add-Ons
                  </div>
                  <div style={{display:"flex",flexWrap:"wrap",gap:8}}>
                    {addOnRows.map((r,i)=>(
                      <div key={i} style={{background:C.surf2,borderRadius:6,
                        padding:"6px 10px",border:`1px solid ${C.border}`,
                        display:"flex",gap:8,alignItems:"center"}}>
                        <span style={{color:C.text,fontSize:11,fontWeight:600}}>{r.label}</span>
                        <span style={{color:C.indigo,fontFamily:"monospace",fontSize:11,fontWeight:700}}>
                          {(+r.hrs).toFixed(2)} hrs
                        </span>
                        <span style={{color:C.muted,fontSize:10}}>
                          {r.readOnly ? "auto" : `${r.value} ${r.unit}`}
                        </span>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Item counts */}
              <div style={{display:"flex",gap:16,flexWrap:"wrap",marginTop:12,
                paddingTop:10,borderTop:`1px solid ${C.border}`}}>
                {[
                  ["Case Features",  cr.length,         C.blue],
                  ["Interfaces",     ir.length,         C.teal],
                  ["Reports/Corr",   rr.length,         C.orange],
                  ["Sprint Tasks",   inScopeSp.length,  C.green],
                ].map(([label,count,color])=>(
                  <div key={label} style={{display:"flex",alignItems:"center",gap:6}}>
                    <span style={{color:color,fontFamily:"monospace",fontWeight:800,fontSize:14}}>
                      {count}
                    </span>
                    <span style={{color:C.muted,fontSize:11}}>{label}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>
        );
      })()}

      {/* ── CURRENT ESTIMATION ANALYTICS (only shown when one is open) ── */}
      {hasEstimation && (
        <>
          {/* Project banner */}
          {project.customerName && (
            <div style={{background:C.banner,borderRadius:11,padding:"12px 18px",border:`1px solid ${C.blue}20`,display:"flex",gap:16,flexWrap:"wrap",alignItems:"center",boxShadow:`0 1px 6px rgba(0,51,160,0.07)`}}>
              <div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Customer</div><div style={{color:C.text,fontWeight:800,fontSize:14}}>{project.customerName}</div></div>
              {project.engagementType&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Engagement</div><div style={{color:C.blue,fontWeight:600,fontSize:12}}>{project.engagementType}</div></div>}
              {project.pegaVersion&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Pega Version</div><div style={{color:C.indigo,fontWeight:700,fontSize:13}}>{project.pegaVersion}</div></div>}
              {project.archetype&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Archetype</div><div style={{color:C.teal,fontWeight:600,fontSize:12}}>{project.archetype}</div></div>}
              {project.sizingType&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Sizing</div><Badge label={project.sizingType}/></div>}
              {project.deliveryRegion&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Region</div><Badge label={project.deliveryRegion}/></div>}
              {project.blueprintUsage&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Blueprint</div><Badge label={project.blueprintUsage}/></div>}
              {project.autopilotUsage&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Autopilot</div><Badge label={project.autopilotUsage}/></div>}
              {project.aiToolUsage&&<div><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>AI Tool</div><Badge label={project.aiToolUsage}/></div>}
              {(project.startDate||project.endDate)&&<div style={{marginLeft:"auto"}}><div style={{color:C.muted,fontSize:9,textTransform:"uppercase",letterSpacing:"0.08em"}}>Timeline</div><div style={{color:C.sub,fontSize:11}}>{project.startDate||"?"} → {project.endDate||"?"}</div></div>}
            </div>
          )}

          {/* Metric cards */}
          <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(148px,1fr))",gap:10}}>
            <MetCard label="Grand Total" value={`${total.toFixed(0)} hrs`} color={C.blue} icon="⏱️" sub="Estimated effort"/>
            <MetCard label="AI-Infused Hours" value={totalAI.toFixed(0)} color={C.green} icon="🤖" sub={`${saving.toFixed(0)} hrs saved`}/>
            <MetCard label="Case Features"    value={caseRows.length}   color={C.blue}   icon="⚙️" sub={`${cTot.hrs.toFixed(0)} hrs`}/>
            <MetCard label="Interfaces"       value={intRows.length}    color={C.teal}   icon="🔗" sub={`${iTot.hrs.toFixed(0)} hrs`}/>
            <MetCard label="Reports/Corr"     value={rptRows.length}    color={C.orange} icon="📊" sub={`${rTot.hrs.toFixed(0)} hrs`}/>
            <MetCard label="Sprint Tasks"     value={inScopeSprint.length} color={C.green} icon="🏃" sub={`${sTotHrs.toFixed(0)} hrs`}/>
          </div>

          {/* Effort breakdown + mix panels */}
          <div style={{display:"grid",gridTemplateColumns:"2fr 1fr",gap:14}}>
            <Card title="Effort Breakdown -- Current Estimation" accent={C.blue}>
              <div style={{display:"flex",flexDirection:"column",gap:12}}>
                {bars.map(b=>(
                  <div key={b.label}>
                    <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
                      <span style={{color:C.sub,fontSize:12}}>{b.label}</span>
                      <span style={{color:b.color,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:12,fontWeight:700}}>{b.val.toFixed(2)} hrs</span>
                    </div>
                    <div style={{background:C.dim,borderRadius:5,height:8}}>
                      <div style={{width:`${(b.val/barMax)*100}%`,background:b.color,height:"100%",borderRadius:5,minWidth:b.val>0?3:0,transition:"width 0.6s ease"}}/>
                    </div>
                  </div>
                ))}
              </div>
              <div style={{marginTop:14,paddingTop:12,borderTop:`1px solid ${C.border}`,display:"grid",gridTemplateColumns:"1fr 1fr",gap:8}}>
                <div style={{background:C.surf2,borderRadius:7,padding:"8px 12px"}}>
                  <div style={{color:C.muted,fontSize:10,marginBottom:3}}>Standard Total</div>
                  <div style={{color:C.orange,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:15,fontWeight:800}}>{total.toFixed(2)} hrs</div>
                </div>
                <div style={{background:C.surf2,borderRadius:7,padding:"8px 12px"}}>
                  <div style={{color:C.muted,fontSize:10,marginBottom:3}}>AI-Infused Total</div>
                  <div style={{color:C.green,fontFamily:"'JetBrains Mono','DM Mono',monospace",fontSize:15,fontWeight:800}}>{totalAI.toFixed(2)} hrs</div>
                </div>
              </div>
            </Card>
            <div style={{display:"flex",flexDirection:"column",gap:12}}>
              <Card title="Case Complexity Mix" accent={C.indigo}>
                {Object.keys(cxMap).length===0
                  ? <div style={{color:C.muted,fontSize:12}}>No case features added.</div>
                  : COMPLEXITY.filter(cx=>cxMap[cx]).map(cx=>(
                    <div key={cx} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:`1px solid ${C.border}`}}>
                      <Badge label={cx}/><span style={{color:C.muted,fontSize:11}}>{cxMap[cx]} item(s)</span>
                    </div>
                  ))}
              </Card>
              <Card title="Gen AI Tool Usage" accent={C.purple}>
                {Object.keys(aiToolMap).length===0
                  ? <div style={{color:C.muted,fontSize:12}}>No AI tools assigned.</div>
                  : Object.entries(aiToolMap).map(([k,v])=>(
                    <div key={k} style={{display:"flex",justifyContent:"space-between",padding:"5px 0",borderBottom:`1px solid ${C.border}`}}>
                      <span style={{color:C.purple,fontSize:12,fontWeight:600}}>{k}</span>
                      <span style={{color:C.muted,fontSize:11}}>{v} item(s)</span>
                    </div>
                  ))}
              </Card>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

// ─── NEW ESTIMATION SCREEN ────────────────────────────────────────────────────
function NewEstimationScreen({ onStartManual, onShowBlueprint, onNavigate }) {
  const { C, dark } = useTheme();
  return (
    <div style={{maxWidth:700,margin:"0 auto",padding:"40px 20px"}}>
      {/* Welcome heading */}
      <div style={{textAlign:"center",marginBottom:36}}>
        <div style={{width:60,height:60,borderRadius:14,background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:28,margin:"0 auto 14px"}}>⚡</div>
        <h1 style={{color:C.text,fontSize:22,fontWeight:800,marginBottom:6}}>New Estimation</h1>
        <p style={{color:C.muted,fontSize:13}}>Start from scratch or upload a Pega Blueprint to auto-populate all sheets.</p>
      </div>

      {/* Two primary options */}
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:28}}>
        {/* Blueprint */}
        <div onClick={onShowBlueprint}
          style={{background:C.surf,border:`2px solid ${BRAND.blue}28`,borderRadius:14,padding:"24px 20px",cursor:"pointer",transition:"all 0.15s",textAlign:"center",boxShadow:`0 2px 12px ${BRAND.blue}10`}}>
          <div style={{fontSize:36,marginBottom:10}}>📄</div>
          <div style={{color:C.text,fontWeight:800,fontSize:14,marginBottom:6}}>Upload Pega Blueprint</div>
          <div style={{color:C.muted,fontSize:11,lineHeight:1.5}}>Upload a Blueprint PDF. Claude AI will read it and automatically populate Case Features, Interfaces, Reports and Sprint tasks.</div>
          <div style={{marginTop:14,display:"inline-flex",alignItems:"center",gap:6,background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,color:"#fff",borderRadius:7,padding:"7px 18px",fontSize:12,fontWeight:700}}>
            📄 Upload Blueprint
          </div>
        </div>

        {/* Manual */}
        <div onClick={onStartManual}
          style={{background:C.surf,border:`2px solid ${BRAND.blue}25`,borderRadius:14,padding:"24px 20px",cursor:"pointer",transition:"all 0.15s",textAlign:"center",boxShadow:`0 2px 12px ${BRAND.blue}08`}}>
          <div style={{fontSize:36,marginBottom:10}}>✏️</div>
          <div style={{color:C.text,fontWeight:800,fontSize:14,marginBottom:6}}>Manual Entry</div>
          <div style={{color:C.muted,fontSize:11,lineHeight:1.5}}>Start with a blank estimation and manually add Case Features, Interfaces, Reports and Sprint tasks sheet by sheet.</div>
          <div style={{marginTop:14,display:"inline-flex",alignItems:"center",gap:6,background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,color:"#fff",borderRadius:7,padding:"7px 18px",fontSize:12,fontWeight:700}}>
            ✏️ Start Manually
          </div>
        </div>
      </div>

      {/* Quick-nav to sections */}
      <div style={{background:C.surf,border:`1px solid ${C.border}`,borderRadius:12,padding:"16px 20px"}}>
        <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.1em",textTransform:"uppercase",marginBottom:12}}>Jump to a section</div>
        <div style={{display:"flex",gap:10,flexWrap:"wrap"}}>
          {[
            {icon:"📋",label:"Project Details",tab:"project"},
            {icon:"⚙️",label:"Case Features",  tab:"cases"},
            {icon:"🔗",label:"Interfaces",      tab:"interfaces"},
            {icon:"📊",label:"Reports/Corr",    tab:"reports"},
            {icon:"🏃",label:"Sprint Prepare",  tab:"sprint"},
          ].map(s=>(
            <button key={s.tab} onClick={()=>onNavigate(s.tab)}
              style={{display:"flex",alignItems:"center",gap:7,background:C.surf2,border:`1px solid ${C.border}`,borderRadius:8,padding:"8px 14px",fontSize:12,fontWeight:600,cursor:"pointer",color:C.text,transition:"all 0.12s"}}>
              <span>{s.icon}</span>{s.label}
            </button>
          ))}
        </div>
      </div>
    </div>
  );
}

function InfoBox({ children }) {
  const { C, dark } = useTheme();
  return <div style={{background:C.blue+"12",border:`1px solid ${C.blue}28`,borderRadius:7,padding:"8px 12px",marginBottom:14,color:C.sub,fontSize:11,lineHeight:1.6}}>{children}</div>;
}

function SplitEditor({ label, value, onChange, color }) {
  const { C, dark } = useTheme();
  const [d, b, t] = value;
  const total = +(d + b + t).toFixed(4);
  const ok = Math.abs(total - 1) < 0.001;
  const upd = (idx, v) => {
    const arr = [...value];
    arr[idx] = parseFloat(v) || 0;
    onChange(arr);
  };
  return (
    <div style={{background:C.surf2,borderRadius:8,border:`1px solid ${C.border}`,padding:14,marginBottom:10}}>
      <div style={{fontWeight:700,fontSize:12,color:C.text,marginBottom:10}}>{label}</div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr auto",gap:10,alignItems:"end"}}>
        {[["Design %", 0], ["Build %", 1], ["Test %", 2]].map(([lbl, idx]) => (
          <div key={lbl}>
            <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.07em",textTransform:"uppercase",marginBottom:4}}>{lbl}</div>
            <Inp value={value[idx]} onChange={v=>upd(idx,v)} type="number" style={{width:"100%"}}/>
          </div>
        ))}
        <div style={{paddingBottom:2}}>
          <div style={{fontSize:10,color:C.muted,marginBottom:4}}>Sum</div>
          <span style={{fontFamily:"monospace",fontSize:13,fontWeight:700,color:ok?C.green:C.red}}>{total.toFixed(2)}</span>
          {!ok && <div style={{fontSize:10,color:C.red,marginTop:2}}>Must equal 1.00</div>}
        </div>
      </div>
      {ok && (
        <div style={{display:"flex",gap:6,marginTop:10}}>
          {["Design","Build","Test"].map((l,i)=>(
            <div key={l} style={{flex:value[i],height:6,borderRadius:3,background:[C.blue,C.indigo,C.purple][i],transition:"flex 0.3s"}}/>
          ))}
        </div>
      )}
    </div>
  );
}

// Config subtab: Case Feature Effort Matrix
function CaseEffortConfig({ cfg, setCfg }) {
  const { C, dark } = useTheme();
  const maturities = ["New", "Extend", "OOB (Existing)"];
  const types = ["Case Type", "Stage", "Epic", "User Story"];
  const complexities = ["OOTB", "Low", "Medium", "High", "Complex"];
  const updCell = (mat, typ, cplx, val) => {
    const v = parseFloat(val) || 0;
    setCfg(c => ({
      ...c,
      caseEffortHrs: {
        ...c.caseEffortHrs,
        [mat]: {
          ...c.caseEffortHrs[mat],
          [typ]: { ...c.caseEffortHrs[mat][typ], [cplx]: v },
        },
      },
    }));
  };
  return (
    <>
      <InfoBox>Base hours used to auto-calculate Design / Build / Test effort for each Case Feature row. These values are applied when Item Maturity, Item Type, and Complexity are all selected.</InfoBox>
      {maturities.map(mat => (
        <Card key={mat} title={`Maturity: ${mat}`} accent={C.blue}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead>
              <tr>
                <Th w={140}>Item Type</Th>
                {complexities.map(cx => <Th key={cx} w={80} center>{cx}</Th>)}
              </tr>
            </thead>
            <tbody>
              {types.map((typ, i) => (
                <tr key={typ} style={{background:i%2===0?C.rowEven:"transparent"}}>
                  <Td><span style={{color:C.text,fontWeight:600,fontSize:12}}>{typ}</span></Td>
                  {complexities.map(cx => (
                    <Td key={cx} style={{textAlign:"center"}}>
                      <Inp value={cfg.caseEffortHrs[mat]?.[typ]?.[cx] ?? 0}
                        onChange={v => updCell(mat, typ, cx, v)} type="number"
                        style={{width:70,textAlign:"center"}}/>
                    </Td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      ))}
      <SplitEditor label="Case Feature Effort Split (Design / Build / Test)" value={cfg.caseSplit} onChange={v=>setCfg(c=>({...c,caseSplit:v}))} />
    </>
  );
}

// Config subtab: Interface Config
function InterfaceConfig({ cfg, setCfg }) {
  const { C, dark } = useTheme();
  const complexities = ["OOTB", "Low", "Medium", "High", "Complex"];
  return (
    <>
      <InfoBox>Hours per interchange drive interface estimates. Multiply by the number of interchanges entered on each row to get the base estimate before adjustments.</InfoBox>
      <Card title="Hours Per Interchange by Complexity" accent={C.indigo}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
          <thead><tr>
            {complexities.map(cx=><Th key={cx} w={120} center>{cx}</Th>)}
          </tr></thead>
          <tbody>
            <tr>
              {complexities.map((cx,i)=>(
                <Td key={cx} style={{textAlign:"center",background:i%2===0?C.rowEven:"transparent"}}>
                  <Inp value={cfg.intHrsPerInterchange[cx]??0}
                    onChange={v=>setCfg(c=>({...c,intHrsPerInterchange:{...c.intHrsPerInterchange,[cx]:parseFloat(v)||0}}))}
                    type="number" style={{width:80,textAlign:"center"}}/>
                </Td>
              ))}
            </tr>
          </tbody>
        </table>
      </Card>
      <SplitEditor label="Interface Effort Split (Design / Build / Test)" value={cfg.intSplit} onChange={v=>setCfg(c=>({...c,intSplit:v}))} />
    </>
  );
}

// Config subtab: Report Hrs
function ReportConfig({ cfg, setCfg }) {
  const { C, dark } = useTheme();
  const types = ["Emulate Existing", "Brand New", "Out of the Box", "Correspondence"];
  const impacts = ["Low", "Medium", "High"];
  const complexities = ["Low", "Medium", "High"];
  const updCell = (type, impact, cplx, val) => {
    const v = parseFloat(val) || 0;
    setCfg(c => ({
      ...c,
      reportHrs: {
        ...c.reportHrs,
        [type]: {
          ...c.reportHrs[type],
          [impact]: { ...c.reportHrs[type]?.[impact], [cplx]: v },
        },
      },
    }));
  };
  return (
    <>
      <InfoBox>Base hours for each Report / Correspondence combination of Type × Business Impact × Complexity. These feed Design/Build/Test splits automatically.</InfoBox>
      {types.map(type => (
        <Card key={type} title={`Type: ${type}`} accent={C.amber}>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <Th w={120}>Business Impact</Th>
              {complexities.map(cx=><Th key={cx} w={100} center>Complexity: {cx}</Th>)}
            </tr></thead>
            <tbody>
              {impacts.map((impact,i)=>(
                <tr key={impact} style={{background:i%2===0?C.rowEven:"transparent"}}>
                  <Td><span style={{color:C.text,fontWeight:600}}>{impact}</span></Td>
                  {complexities.map(cx=>(
                    <Td key={cx} style={{textAlign:"center"}}>
                      <Inp value={cfg.reportHrs[type]?.[impact]?.[cx]??0}
                        onChange={v=>updCell(type,impact,cx,v)} type="number"
                        style={{width:80,textAlign:"center"}}/>
                    </Td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      ))}
      <SplitEditor label="Report/Corr Effort Split (Design / Build / Test)" value={cfg.rptSplit} onChange={v=>setCfg(c=>({...c,rptSplit:v}))} />
    </>
  );
}

// Config subtab: GenAI Factors
function GenAIConfig({ cfg, setCfg }) {
  const { C, dark } = useTheme();
  const [subTab, setSubTab] = useState("case");
  const subTabs = [
    { id:"case",      label:"Case Feature Matrix"    },
    { id:"report",    label:"Report Matrix"          },
    { id:"interface", label:"Interface Complexity"   },
    { id:"archetype", label:"Archetype Tool Matrix"  },
  ];

  // ── Archetype Tool Matrix helpers ─────────────────────────────────────────
  const atMatrix   = cfg.archetypeToolMatrix || [];
  const TOOLS_ONLY = ["Blueprint", "Autopilot", "Others"];

  // New-row local state for the add form
  const [newArch,   setNewArch]   = useState("");
  const [newTool,   setNewTool]   = useState("");
  const [newFactor, setNewFactor] = useState(1.00);
  const [addErr,    setAddErr]    = useState("");

  const isDuplicate = (arch, tool, excludeId) =>
    atMatrix.some(r => r.archetype === arch && r.tool === tool && r.id !== excludeId);

  const handleAddRow = () => {
    if (!newArch || !newTool) { setAddErr("Please select both Archetype and Tool."); return; }
    if (isDuplicate(newArch, newTool, null)) {
      setAddErr(`Combination "${newArch} x ${newTool}" already exists.`); return;
    }
    const fParsed = parseFloat(newFactor);
    const f = Math.min(2, Math.max(0, isNaN(fParsed) ? 1.0 : fParsed));
    const id = "atm_" + Date.now();
    setCfg(c => ({ ...c, archetypeToolMatrix: [...(c.archetypeToolMatrix||[]), { id, archetype:newArch, tool:newTool, factor:f }] }));
    setNewArch(""); setNewTool(""); setNewFactor(1.00); setAddErr("");
  };

  const handleDelete = (id) =>
    setCfg(c => ({ ...c, archetypeToolMatrix: (c.archetypeToolMatrix||[]).filter(r => r.id !== id) }));

  const handleUpdateFactor = (id, val) => {
    const f = Math.min(2, Math.max(0, parseFloat(val) || 0));
    setCfg(c => ({
      ...c,
      archetypeToolMatrix: (c.archetypeToolMatrix||[]).map(r => r.id === id ? { ...r, factor: f } : r),
    }));
  };

  const handleUpdateField = (id, field, val) => {
    // Validate uniqueness before allowing archetype/tool change
    const current = atMatrix.find(r => r.id === id);
    const newArch2  = field === "archetype" ? val : current.archetype;
    const newTool2  = field === "tool"      ? val : current.tool;
    if (isDuplicate(newArch2, newTool2, id)) return; // silently block duplicate
    setCfg(c => ({
      ...c,
      archetypeToolMatrix: (c.archetypeToolMatrix||[]).map(r => r.id === id ? { ...r, [field]: val } : r),
    }));
  };

  // Color coding for 0-2 range:
  // 0.0       = no AI benefit (tool not applicable)
  // 0.01-0.99 = reduces AI saving
  // 1.00      = neutral (no archetype adjustment)
  // 1.01-2.00 = amplifies AI saving
  const factorColor = (f) => {
    if (f === 0) return C.red;
    if (f < 1.0) return C.amber;
    if (f === 1.0) return C.green;
    return C.blue; // > 1.0 = amplified
  };
  const factorLabel = (f) => {
    if (f === 0)    return "Not applicable";
    if (f < 0.50)   return "Strong reduction";
    if (f < 1.0)    return "Reduction";
    if (f === 1.0)  return "Neutral";
    if (f <= 1.50)  return "Amplified";
    return "Strongly amplified";
  };

  return (
    <>
      <InfoBox>
        Gen AI Factors reduce the AI-Infused Hours column. <strong>Factors are only applied when a Gen AI Tool is selected on a row.</strong> Each section uses a different lookup key:<br/>
        • <strong>Case Features</strong>: Item Maturity x Item Type x Complexity<br/>
        • <strong>Reports/Corr</strong>: Type x Business Impact x Complexity<br/>
        • <strong>Interfaces</strong>: Complexity only (all interface types share the same factor per complexity level)<br/>
        • <strong>Archetype Tool Matrix</strong>: Archetype x Gen AI Tool -- defines the effective factor for sprint tasks and all work items
      </InfoBox>
      <TabBar tabs={subTabs} active={subTab} setActive={setSubTab} accent={C.purple}/>

      {/* Case feature GenAI factor matrix */}
      {subTab==="case" && (
        <Card title="Case Feature Gen AI Factors (Maturity x Item Type x Complexity)" accent={C.blue}>
          <div style={{color:C.muted,fontSize:11,marginBottom:12}}>Key pattern: factor decreases as complexity increases (OOTB=highest savings, Complex=lowest). Same across all maturities.</div>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <Th w={160}>Maturity | Item Type</Th>
              {["OOTB","Low","Medium","High","Complex"].map(cx=><Th key={cx} w={90} center>{cx}</Th>)}
            </tr></thead>
            <tbody>
              {["New","Extend","OOB (Existing)"].flatMap(mat=>
                ["Case Type","Stage","Epic","User Story"].map((typ,ti)=>{
                  const rowIdx = ["New","Extend","OOB (Existing)"].indexOf(mat)*4+ti;
                  return <tr key={`${mat}|${typ}`} style={{background:rowIdx%2===0?C.rowEven:"transparent"}}>
                    <Td><span style={{color:C.text,fontSize:11}}><span style={{color:C.muted,fontWeight:600}}>{mat}</span> / {typ}</span></Td>
                    {["OOTB","Low","Medium","High","Complex"].map(cx=>{
                      const k=`${mat}|${typ}|${cx}`;
                      return <Td key={cx} style={{textAlign:"center"}}>
                        <Inp value={cfg.caseGenAIFactors[k]??0}
                          onChange={v=>setCfg(c=>({...c,caseGenAIFactors:{...c.caseGenAIFactors,[k]:Math.min(1,Math.max(0,parseFloat(v)||0))}}))}
                          type="number" style={{width:70,textAlign:"center"}}/>
                      </Td>;
                    })}
                  </tr>;
                })
              )}
            </tbody>
          </table>
        </Card>
      )}

      {/* Report GenAI factor matrix */}
      {subTab==="report" && (
        <Card title="Report Gen AI Factors (Type x Business Impact x Complexity)" accent={C.amber}>
          {["Emulate Existing","Brand New","Out of the Box","Correspondence"].map(type=>(
            <div key={type} style={{marginBottom:16}}>
              <div style={{fontWeight:700,fontSize:12,color:C.text,marginBottom:8,padding:"6px 0",borderBottom:`1px solid ${C.border}`}}>{type}</div>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead><tr>
                  <Th w={130}>Business Impact</Th>
                  {["Low","Medium","High"].map(cx=><Th key={cx} w={100} center>Complexity: {cx}</Th>)}
                </tr></thead>
                <tbody>
                  {["Low","Medium","High"].map((impact,i)=>(
                    <tr key={impact} style={{background:i%2===0?C.rowEven:"transparent"}}>
                      <Td><span style={{color:C.text,fontWeight:600}}>{impact}</span></Td>
                      {["Low","Medium","High"].map(cx=>{
                        const k=`${type}|${impact}|${cx}`;
                        return <Td key={cx} style={{textAlign:"center"}}>
                          <Inp value={cfg.reportGenAIFactors[k]??0}
                            onChange={v=>setCfg(c=>({...c,reportGenAIFactors:{...c.reportGenAIFactors,[k]:Math.min(1,Math.max(0,parseFloat(v)||0))}}))}
                            type="number" style={{width:80,textAlign:"center"}}/>
                        </Td>;
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ))}
        </Card>
      )}

      {/* Interface complexity factors */}
      {subTab==="interface" && (
        <Card title="Interface Gen AI Factors by Complexity" accent={C.indigo}>
          <InfoBox>All interface types share the same factor per complexity level. Data Source Exists does not affect the factor.</InfoBox>
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              {["OOTB","Low","Medium","High","Complex"].map(cx=><Th key={cx} w={120} center>{cx}</Th>)}
            </tr></thead>
            <tbody>
              <tr>
                {["OOTB","Low","Medium","High","Complex"].map((cx,i)=>(
                  <Td key={cx} style={{textAlign:"center",background:i%2===0?C.rowEven:"transparent"}}>
                    <Inp value={cfg.intGenAIFactorByComplexity[cx]??0}
                      onChange={v=>setCfg(c=>({...c,intGenAIFactorByComplexity:{...c.intGenAIFactorByComplexity,[cx]:Math.min(1,Math.max(0,parseFloat(v)||0))}}))}
                      type="number" style={{width:80,textAlign:"center"}}/>
                  </Td>
                ))}
              </tr>
              <tr>
                {["OOTB","Low","Medium","High","Complex"].map((cx,i)=>(
                  <td key={cx} style={{padding:"8px 7px",textAlign:"center",background:i%2===0?C.rowEven:"transparent"}}>
                    <div style={{background:C.dim,borderRadius:3,height:6,margin:"0 auto",width:80,overflow:"hidden"}}>
                      <div style={{width:`${(cfg.intGenAIFactorByComplexity[cx]||0)*100}%`,background:`linear-gradient(90deg,${C.green},${C.blue})`,height:"100%",transition:"width 0.3s"}}/>
                    </div>
                    <span style={{color:C.green,fontFamily:"monospace",fontSize:11,fontWeight:700}}>{((cfg.intGenAIFactorByComplexity[cx]||0)*100).toFixed(0)}%</span>
                  </td>
                ))}
              </tr>
            </tbody>
          </table>
        </Card>
      )}

      {/* Archetype Tool Matrix */}
      {subTab==="archetype" && (
        <>
          <InfoBox>
            Define an <strong>Archetype Factor</strong> for each unique Archetype x Gen AI Tool combination.
            Each combination must be unique. The factor range is <strong>0.0 to 2.0</strong>.<br/><br/>
            Formula: <strong>Adj. AI Factor = MIN(Base Gen AI Factor x Archetype Factor, 1.0)</strong><br/>
            AI Hrs = Base Hours x (1 - Adj. AI Factor)<br/><br/>
            <strong>0.0</strong> = Tool not applicable for this archetype (no AI saving)<br/>
            <strong>1.0</strong> = Neutral -- base factor applies unchanged (use for Enhancement as baseline)<br/>
            <strong>&lt; 1.0</strong> = Reduces AI saving (e.g. Development has less AI-amenable work)<br/>
            <strong>&gt; 1.0</strong> = Amplifies AI saving (e.g. Enhancement with strong AI tooling)
          </InfoBox>

          <Card title="Archetype x Gen AI Tool Factor Matrix" accent={C.purple}>
            <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,marginBottom:14}}>
              <thead>
                <tr>
                  <Th w={180}>Archetype</Th>
                  <Th w={140}>Gen AI Tool</Th>
                  <Th w={160}>Archetype Factor (0.0-2.0)</Th>
                  <Th w={120} center>Effect</Th>
                  <Th w={180}>Adjustment</Th>
                  <Th w={36}></Th>
                </tr>
              </thead>
              <tbody>
                {atMatrix.length === 0 && (
                  <tr>
                    <td colSpan={6} style={{textAlign:"center",color:C.muted,padding:20,fontSize:12}}>
                      No combinations defined. Use the form below to add rows.
                    </td>
                  </tr>
                )}
                {atMatrix.map((row, i) => {
                  const f = parseFloat(row.factor) || 0;
                  const col = factorColor(f);
                  return (
                    <tr key={row.id} style={{background:i%2===0?C.rowEven:"transparent"}}>
                      {/* Archetype -- editable dropdown */}
                      <Td>
                        <Sel
                          value={row.archetype}
                          onChange={v => handleUpdateField(row.id, "archetype", v)}
                          options={cfg.archetypes || ["Development","Enhancement","Upgrade"]}
                        />
                      </Td>
                      {/* Tool -- editable dropdown */}
                      <Td>
                        <Sel
                          value={row.tool}
                          onChange={v => handleUpdateField(row.id, "tool", v)}
                          options={TOOLS_ONLY}
                        />
                      </Td>
                      {/* Factor input */}
                      <Td>
                        <div style={{display:"flex",alignItems:"center",gap:6}}>
                          <Inp
                            value={f}
                            onChange={v => handleUpdateFactor(row.id, v)}
                            type="number"
                            style={{width:80,textAlign:"right"}}
                          />
                          <span style={{color:col,fontFamily:"monospace",fontSize:11,fontWeight:700,minWidth:38}}>
                            x{f.toFixed(2)}
                          </span>
                        </div>
                      </Td>
                      {/* Effect badge */}
                      <Td style={{textAlign:"center"}}>
                        <span style={{
                          background:col+"18",
                          color:col,
                          border:`1px solid ${col}35`,
                          borderRadius:5,
                          fontSize:9,
                          fontWeight:700,
                          padding:"2px 6px",
                          whiteSpace:"nowrap"
                        }}>
                          {factorLabel(f)}
                        </span>
                      </Td>
                      {/* Visual bar -- scaled 0 to 2.0 (midpoint = 1.0 = neutral) */}
                      <Td>
                        <div style={{display:"flex",alignItems:"center",gap:4}}>
                          <div style={{flex:1,background:C.dim,borderRadius:4,height:8,overflow:"hidden",position:"relative"}}>
                            {/* Midpoint marker at 50% = 1.0 */}
                            <div style={{position:"absolute",left:"50%",top:0,width:1,height:"100%",background:C.muted,opacity:0.5}}/>
                            <div style={{
                              width:`${Math.min(f/2*100,100)}%`,
                              background: f < 1.0
                                ? `linear-gradient(90deg,${C.red},${C.amber})`
                                : `linear-gradient(90deg,${C.green},${C.blue})`,
                              height:"100%",
                              transition:"width 0.3s"
                            }}/>
                          </div>
                          <span style={{color:C.muted,fontSize:9,minWidth:18,textAlign:"right"}}>
                            {f >= 1.0 ? "+" : ""}{((f-1)*100).toFixed(0)}%
                          </span>
                        </div>
                      </Td>
                      {/* Delete */}
                      <Td>
                        <DelBtn onClick={() => handleDelete(row.id)}/>
                      </Td>
                    </tr>
                  );
                })}
              </tbody>
            </table>

            {/* Add new row form */}
            <div style={{
              background:C.surf2,
              border:`1px solid ${C.border}`,
              borderRadius:8,
              padding:"14px 16px",
              marginTop:8
            }}>
              <div style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase",marginBottom:10}}>
                Add New Combination
              </div>
              <div style={{display:"flex",alignItems:"flex-end",gap:10,flexWrap:"wrap"}}>
                {/* Archetype selector */}
                <div style={{display:"flex",flexDirection:"column",gap:4,minWidth:180}}>
                  <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em"}}>Archetype</label>
                  <Sel
                    value={newArch}
                    onChange={v => { setNewArch(v); setAddErr(""); }}
                    options={["<Select>", ...(cfg.archetypes || ["Development","Enhancement","Upgrade"])]}
                  />
                </div>
                {/* Tool selector */}
                <div style={{display:"flex",flexDirection:"column",gap:4,minWidth:150}}>
                  <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em"}}>Gen AI Tool</label>
                  <Sel
                    value={newTool}
                    onChange={v => { setNewTool(v); setAddErr(""); }}
                    options={["<Select>", ...TOOLS_ONLY]}
                  />
                </div>
                {/* Factor input */}
                <div style={{display:"flex",flexDirection:"column",gap:4,minWidth:120}}>
                  <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",letterSpacing:"0.07em"}}>Archetype Factor</label>
                  <Inp
                    value={newFactor}
                    onChange={v => setNewFactor(v)}
                    type="number"
                    style={{textAlign:"right"}}
                  />
                </div>
                {/* Add button */}
                <button
                  onClick={handleAddRow}
                  style={{
                    background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
                    border:"none",
                    color:"#fff",
                    borderRadius:7,
                    padding:"7px 18px",
                    fontSize:12,
                    fontWeight:700,
                    cursor:"pointer",
                    alignSelf:"flex-end",
                    marginBottom:1
                  }}>
                  + Add
                </button>
              </div>
              {/* Error message */}
              {addErr && (
                <div style={{
                  marginTop:8,
                  background:C.red+"15",
                  border:`1px solid ${C.red}35`,
                  borderRadius:6,
                  padding:"6px 10px",
                  color:C.red,
                  fontSize:11,
                  fontWeight:600
                }}>
                  {addErr}
                </div>
              )}
              {/* Duplicate warning indicator */}
              {newArch && newArch !== "<Select>" && newTool && newTool !== "<Select>" && isDuplicate(newArch, newTool, null) && (
                <div style={{
                  marginTop:8,
                  background:C.amber+"15",
                  border:`1px solid ${C.amber}40`,
                  borderRadius:6,
                  padding:"6px 10px",
                  color:C.amber,
                  fontSize:11,
                  fontWeight:600
                }}>
                  Combination "{newArch} x {newTool}" already exists -- edit the existing row instead.
                </div>
              )}
            </div>

            {/* Summary counts */}
            <div style={{display:"flex",gap:16,marginTop:12,paddingTop:10,borderTop:`1px solid ${C.border}`}}>
              {(cfg.archetypes || ["Development","Enhancement","Upgrade"]).map(arch => {
                const count = atMatrix.filter(r => r.archetype === arch).length;
                const total = TOOLS_ONLY.length;
                const complete = count === total;
                return (
                  <div key={arch} style={{display:"flex",alignItems:"center",gap:6}}>
                    <span style={{
                      width:8,height:8,borderRadius:"50%",
                      background:complete ? C.green : C.amber,
                      flexShrink:0
                    }}/>
                    <span style={{color:C.sub,fontSize:11}}>{arch}</span>
                    <span style={{
                      color:complete ? C.green : C.amber,
                      fontFamily:"monospace",
                      fontSize:11,
                      fontWeight:700
                    }}>{count}/{total}</span>
                  </div>
                );
              })}
              <span style={{color:C.muted,fontSize:10,marginLeft:"auto",alignSelf:"center"}}>
                {atMatrix.length} total combinations
              </span>
            </div>
          </Card>
        </>
      )}
    </>
  );
}

// Config subtab: Dropdown Lists
// ── DDSection: hoisted out of DropdownConfig so React never recreates it ──────
function DDSection({ title, cfgKey, accent, description, cfg, setCfg, newVal, setNv, addItem, moveUp, moveDn, delItem }) {
  const { C, dark } = useTheme();
  return (
    <Card title={title} accent={accent}>
      {description && <div style={{color:C.muted,fontSize:11,marginBottom:12}}>{description}</div>}
      <div style={{display:"flex",flexDirection:"column",gap:4,marginBottom:12,maxHeight:200,overflowY:"auto"}}>
        {cfg[cfgKey].map((item,i)=>(
          <div key={`${cfgKey}-${i}`} style={{display:"flex",alignItems:"center",gap:6,background:C.surf2,border:`1px solid ${C.border}`,borderRadius:6,padding:"5px 10px"}}>
            <span style={{flex:1,color:C.text,fontSize:12}}>{item}</span>
            <button onClick={()=>moveUp(cfgKey,i)} title="Move up" style={{background:"none",border:"none",color:C.muted,cursor:"pointer",fontSize:11,padding:"0 3px",lineHeight:1}}>▲</button>
            <button onClick={()=>moveDn(cfgKey,i)} title="Move down" style={{background:"none",border:"none",color:C.muted,cursor:"pointer",fontSize:11,padding:"0 3px",lineHeight:1}}>▼</button>
            <button onClick={()=>delItem(cfgKey,i)} title="Remove" style={{background:C.red+"15",border:`1px solid ${C.red}30`,color:C.red,cursor:"pointer",fontSize:11,borderRadius:4,padding:"1px 6px",lineHeight:1.4}}>✕</button>
          </div>
        ))}
        {cfg[cfgKey].length===0 && <div style={{color:C.muted,fontSize:11,padding:"8px 0"}}>No options defined.</div>}
      </div>
      <div style={{display:"flex",gap:8}}>
        <Inp
          value={newVal}
          onChange={v=>setNv(cfgKey,v)}
          placeholder="Type new option and click Add..."
          style={{flex:1}}
        />
        <button onClick={()=>addItem(cfgKey)} style={{
          background:accent, border:"none", color:"#fff",
          borderRadius:6, padding:"6px 14px", fontSize:12, fontWeight:700, cursor:"pointer", whiteSpace:"nowrap",
        }}>+ Add</button>
      </div>
    </Card>
  );
}

function DropdownConfig({ cfg, setCfg }) {
  const { C, dark } = useTheme();

  const [newVals, setNewVals] = useState({
    pegaVersions:"", archetypes:"", blueprintUsageOpts:"", autopilotUsageOpts:"",
    aiToolUsageOpts:"", sizingTypes:"", engagementTypes:"", deliveryRegions:"",
  });
  const setNv     = (key, val) => setNewVals(s=>({...s,[key]:val}));
  const addItem   = (key) => { const v=newVals[key].trim(); if(!v) return; setCfg(c=>({...c,[key]:[...c[key],v]})); setNv(key,""); };
  const delItem   = (key, i) => setCfg(c=>({...c,[key]:c[key].filter((_,j)=>j!==i)}));
  const moveUp    = (key, i) => { if(i===0) return; setCfg(c=>{ const a=[...c[key]]; [a[i-1],a[i]]=[a[i],a[i-1]]; return{...c,[key]:a}; }); };
  const moveDn    = (key, i) => setCfg(c=>{ const a=[...c[key]]; if(i>=a.length-1) return c; [a[i],a[i+1]]=[a[i+1],a[i]]; return{...c,[key]:a}; });

  const shared = { cfg, setCfg, addItem, moveUp, moveDn, delItem };

  return (
    <>
      <InfoBox>
        Configure the selectable values for all Project Details dropdown fields. Use ▲▼ to reorder options. Changes apply immediately. Click <strong>Save Config</strong> in the banner to persist across sessions.
      </InfoBox>

      {/* ── Miscellaneous settings ── */}
      <Card title="Miscellaneous" accent={C.teal}>
        <div style={{display:"flex",flexDirection:"column",gap:10}}>
          <InfoBox>Miscellaneous configuration values used across the estimator calculations.</InfoBox>
          <div style={{display:"flex",alignItems:"center",gap:16}}>
            <div style={{display:"flex",flexDirection:"column",gap:5,minWidth:220}}>
              <label style={{color:C.muted,fontSize:10,fontWeight:700,letterSpacing:"0.08em",textTransform:"uppercase"}}>
                Billable Hrs Per Day
              </label>
              <div style={{display:"flex",alignItems:"center",gap:8}}>
                <Inp
                  value={cfg.hrsPerDay ?? 8}
                  onChange={v=>setCfg(c=>({...c,hrsPerDay:Math.max(1,parseFloat(v)||8)}))}
                  type="number"
                  style={{width:80,textAlign:"right"}}
                />
                <span style={{color:C.muted,fontSize:12}}>hrs / working day</span>
              </div>
              <div style={{color:C.muted,fontSize:10,marginTop:2}}>
                Used to convert Total Effort Hours → P-Days in the Project Dashboard.
              </div>
            </div>
          </div>
        </div>
      </Card>

      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:14}}>
        <DDSection title="Pega Versions"           cfgKey="pegaVersions"      accent={C.blue}   description="Available Pega platform versions."          {...shared} newVal={newVals.pegaVersions}      setNv={setNv}/>
        <DDSection title="Project Archetypes"      cfgKey="archetypes"        accent={C.indigo} description="Industry and use-case archetypes."           {...shared} newVal={newVals.archetypes}        setNv={setNv}/>
        <DDSection title="Sizing Types"            cfgKey="sizingTypes"       accent={C.teal}   description="Delivery methodology / sizing approach."     {...shared} newVal={newVals.sizingTypes}       setNv={setNv}/>
        <DDSection title="Engagement Types"        cfgKey="engagementTypes"   accent={C.orange} description="Pega delivery engagement model."             {...shared} newVal={newVals.engagementTypes}   setNv={setNv}/>
        <DDSection title="Delivery Regions"        cfgKey="deliveryRegions"   accent={C.purple} description="Geographic delivery region options."         {...shared} newVal={newVals.deliveryRegions}   setNv={setNv}/>
        <DDSection title="Blueprint Usage Options" cfgKey="blueprintUsageOpts" accent={C.green} description="Valid values for Blueprint Usage field."      {...shared} newVal={newVals.blueprintUsageOpts} setNv={setNv}/>
        <DDSection title="Autopilot Usage Options" cfgKey="autopilotUsageOpts" accent={C.amber} description="Valid values for Autopilot Usage field."      {...shared} newVal={newVals.autopilotUsageOpts} setNv={setNv}/>
        <DDSection title="AI Tool Usage Options"   cfgKey="aiToolUsageOpts"   accent={C.red}   description="Valid values for AI Tool Usage field."        {...shared} newVal={newVals.aiToolUsageOpts}   setNv={setNv}/>
      </div>
    </>
  );
}

// Config subtab: Reset
function ResetConfig({ onReset }) {
  const { C, dark } = useTheme();
  const [confirm, setConfirm] = useState(false);
  return (
    <Card title="Reset Configuration to Defaults" accent={C.red}>
      <InfoBox>This will restore all effort matrices, GenAI factors, effort splits, and dropdown values to the original Excel-derived defaults. This action cannot be undone.</InfoBox>
      {!confirm
        ? <button onClick={()=>setConfirm(true)} style={{background:`linear-gradient(135deg,${C.red},#b91c1c)`,border:"none",color:"#fff",borderRadius:8,padding:"9px 20px",fontSize:13,fontWeight:700,cursor:"pointer"}}>
            ⚠️ Reset All Configuration to Defaults
          </button>
        : <div style={{display:"flex",alignItems:"center",gap:12,background:C.red+"12",border:`1px solid ${C.red}30`,borderRadius:8,padding:"12px 16px"}}>
            <span style={{color:C.red,fontWeight:600,fontSize:13}}>Are you sure? All custom configuration will be lost.</span>
            <button onClick={()=>{onReset();setConfirm(false);}} style={{background:C.red,border:"none",color:"#fff",borderRadius:6,padding:"6px 14px",fontSize:12,fontWeight:700,cursor:"pointer"}}>Confirm Reset</button>
            <button onClick={()=>setConfirm(false)} style={{background:C.surf2,border:`1px solid ${C.border}`,color:C.text,borderRadius:6,padding:"6px 14px",fontSize:12,cursor:"pointer"}}>Cancel</button>
          </div>
      }
    </Card>
  );
}

// ─── LOGIN SCREEN ─────────────────────────────────────────────────────────────
function LoginScreen({ onLogin }) {
  const { C, dark } = useTheme();
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [error,    setError]    = useState("");
  const [loading,  setLoading]  = useState(false);

  const handleSubmit = async () => {
    if (!username.trim() || !password) { setError("Please enter username and password."); return; }
    setLoading(true); setError("");
    const users = await initUsers();
    const user  = await authenticateUser(username.trim(), password, users);
    setLoading(false);
    if (user) { onLogin(user); }
    else { setError("Invalid username or password."); }
  };

  return (
    <div style={{
      minHeight:"100vh", background: dark ? "#05091a" : "#f4f6fb",
      display:"flex", alignItems:"center", justifyContent:"center",
      fontFamily:"'Inter','Segoe UI',sans-serif"
    }}>
      <div style={{
        background: C.surf, borderRadius:16, border:`1px solid ${C.border}`,
        padding:"40px 44px", width:"100%", maxWidth:420,
        boxShadow:`0 8px 40px rgba(0,51,160,0.12), 0 0 0 1px ${BRAND.blue}10`
      }}>
        {/* Logo */}
        <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:32}}>
          <div style={{position:"relative",width:46,height:46,flexShrink:0}}>
            <div style={{width:46,height:46,borderRadius:"50%",
              background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
              display:"flex",alignItems:"center",justifyContent:"center"}}>
              <span style={{color:"#fff",fontWeight:900,fontSize:22}}>C</span>
            </div>
            <div style={{position:"absolute",bottom:0,right:0,width:13,height:13,
              borderRadius:"50%",background:BRAND.orange,border:"2px solid white"}}/>
          </div>
          <div>
            <div style={{color:BRAND.blue,fontWeight:800,fontSize:13,letterSpacing:"0.06em",textTransform:"uppercase"}}>Cognizant</div>
            <div style={{color:C.text,fontWeight:800,fontSize:18,lineHeight:1.1}}>Pega Estimator</div>
            <div style={{color:C.muted,fontSize:10,letterSpacing:"0.08em",textTransform:"uppercase"}}>Sizing & Estimation Tool</div>
          </div>
        </div>

        <div style={{color:C.text,fontWeight:700,fontSize:16,marginBottom:6}}>Sign in</div>
        <div style={{color:C.muted,fontSize:12,marginBottom:24}}>Enter your credentials to access the estimator.</div>

        {/* Username */}
        <div style={{marginBottom:14}}>
          <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
            letterSpacing:"0.08em",display:"block",marginBottom:5}}>Username</label>
          <input
            value={username}
            onChange={e=>{setUsername(e.target.value);setError("");}}
            onKeyDown={e=>e.key==="Enter"&&handleSubmit()}
            placeholder="Enter username"
            style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
              borderRadius:8,color:C.inp.text,padding:"10px 12px",fontSize:13,
              outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}
          />
        </div>

        {/* Password */}
        <div style={{marginBottom:20}}>
          <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
            letterSpacing:"0.08em",display:"block",marginBottom:5}}>Password</label>
          <input
            type="password"
            value={password}
            onChange={e=>{setPassword(e.target.value);setError("");}}
            onKeyDown={e=>e.key==="Enter"&&handleSubmit()}
            placeholder="Enter password"
            style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
              borderRadius:8,color:C.inp.text,padding:"10px 12px",fontSize:13,
              outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}
          />
        </div>

        {/* Error */}
        {error && (
          <div style={{background:C.red+"15",border:`1px solid ${C.red}30`,borderRadius:7,
            padding:"8px 12px",marginBottom:16,color:C.red,fontSize:12,fontWeight:600}}>
            {error}
          </div>
        )}

        {/* Submit */}
        <button
          onClick={handleSubmit}
          disabled={loading}
          style={{width:"100%",background:loading?"#ccc":`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
            border:"none",color:"#fff",borderRadius:8,padding:"12px",fontSize:14,
            fontWeight:700,cursor:loading?"not-allowed":"pointer",
            boxShadow:`0 3px 12px ${BRAND.blue}40`}}>
          {loading ? "Signing in..." : "Sign In"}
        </button>

        <div style={{color:C.muted,fontSize:10,textAlign:"center",marginTop:16}}>
          Contact your administrator if you need access.
        </div>
      </div>
    </div>
  );
}

// ─── USER MANAGEMENT (Admin Config subtab) ────────────────────────────────────
function UserManagement({ currentUser }) {
  const { C } = useTheme();
  const [users,     setUsers]     = useState([]);
  const [loading,   setLoading]   = useState(true);
  const [editId,    setEditId]    = useState(null);  // user being edited
  const [showAdd,   setShowAdd]   = useState(false);
  const [toast,     setToast]     = useState("");

  // New/Edit form state
  const [fUsername, setFUsername] = useState("");
  const [fDisplay,  setFDisplay]  = useState("");
  const [fEmail,    setFEmail]    = useState("");
  const [fRole,     setFRole]     = useState("User");
  const [fPassword, setFPassword] = useState("");
  const [fConfirm,  setFConfirm]  = useState("");
  const [fErr,      setFErr]      = useState("");

  const ROLES = ["User","Admin"];

  useEffect(() => {
    initUsers().then(u => { setUsers(u); setLoading(false); });
  }, []);

  const showToastMsg = (msg) => {
    setToast(msg);
    setTimeout(() => setToast(""), 3000);
  };

  const resetForm = () => {
    setFUsername(""); setFDisplay(""); setFEmail(""); setFRole("User");
    setFPassword(""); setFConfirm(""); setFErr(""); setEditId(null); setShowAdd(false);
  };

  const handleEdit = (u) => {
    setEditId(u.id); setFUsername(u.username); setFDisplay(u.displayName||u.username);
    setFEmail(u.email||""); setFRole(u.role); setFPassword(""); setFConfirm(""); setFErr("");
    setShowAdd(false);
  };

  const handleSaveEdit = async () => {
    if (!fUsername.trim()) { setFErr("Username is required."); return; }
    // Check uniqueness (excluding self)
    if (users.some(u => u.id !== editId && u.username.toLowerCase() === fUsername.trim().toLowerCase())) {
      setFErr("Username already exists."); return;
    }
    if (fPassword && fPassword !== fConfirm) { setFErr("Passwords do not match."); return; }
    if (fPassword && fPassword.length < 6) { setFErr("Password must be at least 6 characters."); return; }

    const updated = await Promise.all(users.map(async u => {
      if (u.id !== editId) return u;
      const base = { ...u, username:fUsername.trim(), displayName:fDisplay.trim()||fUsername.trim(), email:fEmail.trim().toLowerCase(), role:fRole };
      if (fPassword) base.password = fPassword;   // plain text — backend will bcrypt-hash
      return base;
    }));
    await saveUsers(updated);
    setUsers(updated);
    resetForm();
    showToastMsg("User updated successfully.");
  };

  const handleAddUser = async () => {
    if (!fUsername.trim()) { setFErr("Username is required."); return; }
    if (users.some(u => u.username.toLowerCase() === fUsername.trim().toLowerCase())) {
      setFErr("Username already exists."); return;
    }
    if (!fPassword) { setFErr("Password is required."); return; }
    if (fPassword !== fConfirm) { setFErr("Passwords do not match."); return; }
    if (fPassword.length < 6) { setFErr("Password must be at least 6 characters."); return; }

    if (!fEmail.trim()) { setFErr("Email is required."); return; }
    const newUser = {
      id:          fEmail.trim().toLowerCase(),
      username:    fUsername.trim(),
      displayName: fDisplay.trim() || fUsername.trim(),
      email:       fEmail.trim().toLowerCase(),
      role:        fRole,
      password:    fPassword,   // plain text — backend will bcrypt-hash
    };
    const updated = [...users, newUser];
    await saveUsers(updated);
    setUsers(updated);
    resetForm();
    showToastMsg("User added successfully.");
  };

  const handleDelete = async (id) => {
    if (id === currentUser?.id) { alert("You cannot delete your own account."); return; }
    if (!window.confirm("Delete this user? This cannot be undone.")) return;
    const updated = users.filter(u => u.id !== id);
    await saveUsers(updated);
    setUsers(updated);
    showToastMsg("User deleted.");
  };

  const handleResetPassword = async (id) => {
    const updated = users.map(u => u.id === id ? {...u, password:"password"} : u);
    await saveUsers(updated);
    setUsers(updated);
    showToastMsg("Password reset to 'password'.");
  };

  const FormPanel = ({ isEdit }) => (
    <div style={{background:C.surf2,border:`1px solid ${C.border}`,borderRadius:10,padding:"18px 20px",marginTop:14}}>
      <div style={{color:C.text,fontWeight:700,fontSize:13,marginBottom:14}}>
        {isEdit ? "Edit User" : "Add New User"}
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:12}}>
        {[
          ["Username *",    fUsername, setFUsername, "text",     "e.g. JohnDoe"],
          ["Display Name",  fDisplay,  setFDisplay,  "text",     "Full name"],
          ["Email",         fEmail,    setFEmail,    "email",    "user@company.com"],
        ].map(([label,val,setter,type,ph])=>(
          <div key={label}>
            <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
              letterSpacing:"0.07em",display:"block",marginBottom:4}}>{label}</label>
            <input value={val} onChange={e=>{setter(e.target.value);setFErr("");}} type={type}
              placeholder={ph}
              style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
                borderRadius:6,color:C.inp.text,padding:"7px 10px",fontSize:12,
                outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}/>
          </div>
        ))}
        <div>
          <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
            letterSpacing:"0.07em",display:"block",marginBottom:4}}>Role *</label>
          <select value={fRole} onChange={e=>setFRole(e.target.value)}
            style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
              borderRadius:6,color:C.inp.text,padding:"7px 10px",fontSize:12,outline:"none"}}>
            {ROLES.map(r=><option key={r} value={r}>{r}</option>)}
          </select>
        </div>
      </div>
      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:14}}>
        {[
          [isEdit?"New Password (leave blank to keep)":"Password *", fPassword, setFPassword],
          ["Confirm Password", fConfirm, setFConfirm],
        ].map(([label,val,setter])=>(
          <div key={label}>
            <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
              letterSpacing:"0.07em",display:"block",marginBottom:4}}>{label}</label>
            <input type="password" value={val} onChange={e=>{setter(e.target.value);setFErr("");}}
              placeholder="Min 6 characters"
              style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
                borderRadius:6,color:C.inp.text,padding:"7px 10px",fontSize:12,
                outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}/>
          </div>
        ))}
      </div>
      {fErr && (
        <div style={{background:C.red+"15",border:`1px solid ${C.red}30`,borderRadius:6,
          padding:"7px 10px",marginBottom:12,color:C.red,fontSize:11,fontWeight:600}}>
          {fErr}
        </div>
      )}
      <div style={{display:"flex",gap:8}}>
        <button onClick={isEdit?handleSaveEdit:handleAddUser}
          style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
            border:"none",color:"#fff",borderRadius:7,padding:"8px 20px",
            fontSize:12,fontWeight:700,cursor:"pointer"}}>
          {isEdit ? "Save Changes" : "Add User"}
        </button>
        <button onClick={resetForm}
          style={{background:C.surf,border:`1px solid ${C.border}`,color:C.text,
            borderRadius:7,padding:"8px 16px",fontSize:12,cursor:"pointer"}}>
          Cancel
        </button>
      </div>
    </div>
  );

  return (
    <div>
      {/* Toast */}
      {toast && (
        <div style={{background:C.green+"20",border:`1px solid ${C.green}35`,borderRadius:7,
          padding:"8px 14px",marginBottom:12,color:C.green,fontSize:12,fontWeight:600}}>
          {toast}
        </div>
      )}

      <InfoBox>
        Manage user accounts and roles. <strong>Admin</strong> role has full access including Admin Config.
        <strong> User</strong> role has access to all estimation tabs but cannot access Admin Config.
        Passwords are hashed with SHA-256 before storage.
      </InfoBox>

      {/* User table */}
      <Card title="Users" accent={C.purple}
        actions={
          <button onClick={()=>{setShowAdd(true);setEditId(null);resetForm();setShowAdd(true);}}
            style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
              border:"none",color:"#fff",borderRadius:6,padding:"5px 14px",
              fontSize:12,fontWeight:700,cursor:"pointer"}}>
            + Add User
          </button>
        }>
        {loading ? (
          <div style={{color:C.muted,padding:20,textAlign:"center"}}>Loading users...</div>
        ) : (
          <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
            <thead><tr>
              <Th w={150}>Username</Th>
              <Th w={160}>Display Name</Th>
              <Th w={200}>Email</Th>
              <Th w={90} center>Role</Th>
              <Th w={90} center>You</Th>
              <Th w={180} center>Actions</Th>
            </tr></thead>
            <tbody>
              {users.map((u,i)=>{
                const isYou = u.id === currentUser?.id;
                const roleColor = u.role==="Admin" ? C.purple : C.blue;
                return (
                  <tr key={u.id} style={{background:i%2===0?C.rowEven:"transparent"}}>
                    <Td><span style={{fontWeight:700,color:C.text}}>{u.username}</span></Td>
                    <Td><span style={{color:C.sub}}>{u.displayName||u.username}</span></Td>
                    <Td><span style={{color:C.muted,fontSize:11}}>{u.email||"--"}</span></Td>
                    <Td style={{textAlign:"center"}}>
                      <span style={{background:roleColor+"18",color:roleColor,
                        border:`1px solid ${roleColor}30`,borderRadius:5,
                        padding:"2px 8px",fontSize:10,fontWeight:700}}>
                        {u.role}
                      </span>
                    </Td>
                    <Td style={{textAlign:"center"}}>
                      {isYou && <span style={{background:C.green+"18",color:C.green,
                        border:`1px solid ${C.green}30`,borderRadius:5,
                        padding:"2px 6px",fontSize:9,fontWeight:700}}>YOU</span>}
                    </Td>
                    <Td style={{textAlign:"center"}}>
                      <div style={{display:"flex",gap:5,justifyContent:"center"}}>
                        <button onClick={()=>handleEdit(u)}
                          style={{background:C.blue+"18",border:`1px solid ${C.blue}30`,
                            color:C.blue,borderRadius:5,padding:"3px 8px",fontSize:10,
                            fontWeight:600,cursor:"pointer"}}>
                          Edit
                        </button>
                        <button onClick={()=>handleResetPassword(u.id)}
                          style={{background:C.amber+"18",border:`1px solid ${C.amber}30`,
                            color:C.amber,borderRadius:5,padding:"3px 8px",fontSize:10,
                            fontWeight:600,cursor:"pointer"}}>
                          Reset Pwd
                        </button>
                        {!isYou && (
                          <button onClick={()=>handleDelete(u.id)}
                            style={{background:C.red+"18",border:`1px solid ${C.red}30`,
                              color:C.red,borderRadius:5,padding:"3px 8px",fontSize:10,
                              fontWeight:600,cursor:"pointer"}}>
                            Delete
                          </button>
                        )}
                      </div>
                    </Td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}

        {/* Add or Edit form */}
        {showAdd  && !editId && <FormPanel isEdit={false}/>}
        {editId   && <FormPanel isEdit={true}/>}
      </Card>
    </div>
  );
}

// ─── MY PROFILE MODAL ─────────────────────────────────────────────────────────
function MyProfileModal({ user, onClose, onUpdate }) {
  const { C } = useTheme();
  const [dName, setDName]   = useState(user.displayName||user.username);
  const [email, setEmail]   = useState(user.email||"");
  const [oldPw, setOldPw]   = useState("");
  const [newPw, setNewPw]   = useState("");
  const [confPw,setConfPw]  = useState("");
  const [err,   setErr]     = useState("");
  const [saved, setSaved]   = useState(false);

  const handleSave = async () => {
    setErr("");
    // Validate password change if attempted
    if (newPw || oldPw) {
      if (!oldPw) { setErr("Enter your current password to change it."); return; }
      try {
        await _apiFetch("/auth/verify-password", { method:"POST", body:{ password:oldPw } });
      } catch { setErr("Current password is incorrect."); return; }
      if (newPw !== confPw) { setErr("New passwords do not match."); return; }
      if (newPw.length < 6) { setErr("New password must be at least 6 characters."); return; }
    }

    const users = await initUsers();
    const updated = users.map(u => {
      if (u.id !== user.id) return u;
      const upd = { ...u, displayName:dName.trim()||u.username, email:email.trim() };
      if (newPw) upd.password = newPw;   // plain text — backend will bcrypt-hash
      return upd;
    });
    await saveUsers(updated);
    const updatedUser = updated.find(u=>u.id===user.id);
    onUpdate(updatedUser);
    setSaved(true);
    setTimeout(()=>setSaved(false),2500);
    setOldPw(""); setNewPw(""); setConfPw("");
  };

  return (
    <Overlay onClose={onClose}>
      <ModalShell title="My Profile" icon="👤" onClose={onClose} width={480}>
        <div style={{padding:"20px 22px"}}>
          {/* User badge */}
          <div style={{display:"flex",alignItems:"center",gap:14,marginBottom:20,
            background:C.surf2,borderRadius:10,padding:"14px 16px",
            border:`1px solid ${C.border}`}}>
            <div style={{width:46,height:46,borderRadius:"50%",flexShrink:0,
              background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
              display:"flex",alignItems:"center",justifyContent:"center",
              color:"#fff",fontWeight:800,fontSize:20}}>
              {(user.displayName||user.username).charAt(0).toUpperCase()}
            </div>
            <div>
              <div style={{color:C.text,fontWeight:800,fontSize:15}}>{user.displayName||user.username}</div>
              <div style={{color:C.muted,fontSize:12}}>@{user.username}</div>
              <span style={{background:user.role==="Admin"?C.purple+"18":C.blue+"18",
                color:user.role==="Admin"?C.purple:C.blue,
                border:`1px solid ${user.role==="Admin"?C.purple:C.blue}30`,
                borderRadius:5,fontSize:10,fontWeight:700,padding:"1px 7px"}}>
                {user.role}
              </span>
            </div>
          </div>

          {/* Fields */}
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12,marginBottom:16}}>
            {[
              ["Display Name", dName, setDName, "text"],
              ["Email",        email, setEmail, "email"],
            ].map(([label,val,setter,type])=>(
              <div key={label}>
                <label style={{color:C.muted,fontSize:10,fontWeight:700,textTransform:"uppercase",
                  letterSpacing:"0.07em",display:"block",marginBottom:4}}>{label}</label>
                <input value={val} onChange={e=>setter(e.target.value)} type={type}
                  style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
                    borderRadius:6,color:C.inp.text,padding:"8px 10px",fontSize:12,
                    outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}/>
              </div>
            ))}
          </div>

          <div style={{color:C.muted,fontSize:11,fontWeight:600,marginBottom:8,
            paddingTop:12,borderTop:`1px solid ${C.border}`}}>
            Change Password (optional)
          </div>
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10,marginBottom:14}}>
            {[
              ["Current Password", oldPw, setOldPw],
              ["New Password",     newPw, setNewPw],
              ["Confirm New",      confPw,setConfPw],
            ].map(([label,val,setter])=>(
              <div key={label}>
                <label style={{color:C.muted,fontSize:9,fontWeight:700,textTransform:"uppercase",
                  letterSpacing:"0.06em",display:"block",marginBottom:4}}>{label}</label>
                <input type="password" value={val} onChange={e=>{setter(e.target.value);setErr("");}}
                  style={{width:"100%",background:C.inp.bg,border:`1px solid ${C.inp.border}`,
                    borderRadius:6,color:C.inp.text,padding:"7px 8px",fontSize:12,
                    outline:"none",fontFamily:"inherit",boxSizing:"border-box"}}/>
              </div>
            ))}
          </div>

          {err && (
            <div style={{background:C.red+"15",border:`1px solid ${C.red}30`,borderRadius:6,
              padding:"7px 10px",marginBottom:12,color:C.red,fontSize:11,fontWeight:600}}>
              {err}
            </div>
          )}
          {saved && (
            <div style={{background:C.green+"15",border:`1px solid ${C.green}30`,borderRadius:6,
              padding:"7px 10px",marginBottom:12,color:C.green,fontSize:11,fontWeight:600}}>
              Profile saved successfully.
            </div>
          )}

          <div style={{display:"flex",justifyContent:"flex-end",gap:8}}>
            <button onClick={onClose}
              style={{background:C.surf2,border:`1px solid ${C.border}`,color:C.text,
                borderRadius:7,padding:"8px 18px",fontSize:12,cursor:"pointer"}}>
              Close
            </button>
            <button onClick={handleSave}
              style={{background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,
                border:"none",color:"#fff",borderRadius:7,padding:"8px 20px",
                fontSize:12,fontWeight:700,cursor:"pointer"}}>
              Save Profile
            </button>
          </div>
        </div>
      </ModalShell>
    </Overlay>
  );
}

// Master admin panel
function AdminPanel({ cfg, setCfg, onReset, currentUser }) {
  const { C, dark } = useTheme();
  const [sub, setSub]         = useState("case-effort");
  const [saving, setSaving]   = useState(false);
  const [saved,  setSaved]    = useState(false);

  const handleSaveCfg = async () => {
    setSaving(true);
    await persistAdminCfg(cfg);
    setSaving(false);
    setSaved(true);
    setTimeout(() => setSaved(false), 2500);
  };

  const subtabs = [
    { id:"case-effort",  label:"Case Feature Matrix", icon:"⚙️" },
    { id:"interface",    label:"Interface Hrs",        icon:"🔗" },
    { id:"report",       label:"Report Matrix",        icon:"📊" },
    { id:"genai",        label:"Gen AI Factors",       icon:"🤖" },
    { id:"dropdowns",    label:"Dropdown Lists",       icon:"📋" },
    { id:"users",        label:"User Management",      icon:"👥" },
    { id:"reset",        label:"Reset Defaults",       icon:"🔄" },
  ];

  return (
    <div>
      {/* Admin banner + Save Config button */}
      <div style={{background:C.red+"12",border:`1px solid ${C.red}30`,borderRadius:8,padding:"10px 14px",marginBottom:16,display:"flex",alignItems:"center",gap:10}}>
        <span style={{fontSize:16}}>🔐</span>
        <div style={{flex:1}}>
          <span style={{color:C.red,fontWeight:700,fontSize:13}}>Senior Administrator Configuration</span>
          <div style={{color:C.muted,fontSize:11,marginTop:1}}>
            All changes are <strong>auto-saved</strong> to local storage and applied immediately to all new estimations and dropdown lists.
            Use <strong>Save Config</strong> to force-save now, or <strong>Reset Defaults</strong> to restore original values.
          </div>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center",flexShrink:0}}>
          {saved && (
            <span style={{color:C.green,fontSize:12,fontWeight:700,animation:"fadeIn 0.2s ease"}}>✓ Saved</span>
          )}
          <button onClick={handleSaveCfg} disabled={saving}
            style={{background:saving?C.muted+"44":`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`,border:"none",color:saving?"#999":"#fff",borderRadius:7,padding:"8px 18px",fontSize:12,fontWeight:700,cursor:saving?"not-allowed":"pointer",display:"flex",alignItems:"center",gap:6}}>
            {saving ? "⏳ Saving..." : "💾 Save Config"}
          </button>
        </div>
      </div>
      <TabBar tabs={subtabs} active={sub} setActive={setSub} accent={C.purple}/>
      {sub==="case-effort"&&<CaseEffortConfig cfg={cfg} setCfg={setCfg}/>}
      {sub==="interface"  &&<InterfaceConfig  cfg={cfg} setCfg={setCfg}/>}
      {sub==="report"     &&<ReportConfig     cfg={cfg} setCfg={setCfg}/>}
      {sub==="genai"      &&<GenAIConfig      cfg={cfg} setCfg={setCfg}/>}
      {sub==="dropdowns"  &&<DropdownConfig   cfg={cfg} setCfg={setCfg}/>}
      {sub==="users"      &&<UserManagement   currentUser={currentUser}/>}
      {sub==="reset"      &&<ResetConfig onReset={onReset}/>}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
// LOAD PEGA BLUEPRINT
// ═══════════════════════════════════════════════════════════════════════════════

// Row ID counters for blueprint-generated rows
let bpCfId = 5000, bpIntId = 6000, bpRptId = 7000;

const BLUEPRINT_SYSTEM_PROMPT = `You are a Pega project estimation expert. Analyze the provided Pega Blueprint PDF and extract structured estimation data.

Return ONLY a valid JSON object with exactly this structure (no markdown, no explanation, no code fences):
{
  "projectName": "string",
  "caseFeatures": [
    {
      "name": "string (case type, stage, epic, or user story name)",
      "itemMaturity": "New | Extend | OOB (Existing)",
      "itemType": "Case Type | Stage | Epic | User Story",
      "complexity": "OOTB | Low | Medium | High | Complex",
      "channels": { "Web": bool, "Call Center": bool, "Mobile": bool, "Other": bool },
      "numSteps": number_or_null,
      "notes": "brief rationale"
    }
  ],
  "interfaces": [
    {
      "interfaceName": "string",
      "type": "Connect REST | Connect SOAP | Connect SQL | Connect HTTP | Connect FTP | Connect MQ | Connect SAP | Service REST | Service SOAP | Pega | Other / Unknown",
      "system": "string (source/target system name)",
      "complexity": "OOTB | Low | Medium | High | Complex",
      "dataSourceExists": "Yes | No | <Select>",
      "numInterchanges": number,
      "notes": "brief rationale"
    }
  ],
  "reports": [
    {
      "name": "string",
      "type": "Emulate Existing | Brand New | Out of the Box | Correspondence",
      "businessImpact": "Low | Medium | High",
      "complexity": "Low | Medium | High",
      "notes": "brief rationale"
    }
  ],
  "sprintTasks": [
    {
      "taskName": "string",
      "taskType": "Initiate Task | Infrastructure Task",
      "inScope": "Yes | No",
      "estimatedHrs": number,
      "notes": "brief rationale"
    }
  ]
}

Guidelines:
- Extract ALL case types, stages, features, epics, user stories from the blueprint
- Infer interfaces from integration diagrams, data sources, system connections
- Identify reports, correspondence templates, dashboards
- Add relevant sprint initiation and preparation tasks based on the project scope
- Assign complexity based on: OOTB=configured from template, Low=simple config, Medium=moderate customisation, High=significant build, Complex=heavy custom logic
- Default itemMaturity to "New" unless explicitly described as extending or reusing existing
- Keep sprint task estimatedHrs realistic (typically 2-8 hrs each)
- Infer numInterchanges as 1 unless multiple data operations are described
- If information is ambiguous, make the most reasonable estimation`;

function BlueprintLoader({ onImport, onClose }) {
  const { C, dark } = useTheme();
  const [file, setFile]         = useState(null);
  const [fileType, setFileType] = useState(null); // "pdf" | "json"
  const [status, setStatus]     = useState("idle"); // idle | reading | parsing | done | error
  const [progress, setProgress] = useState("");
  const [preview, setPreview]   = useState(null);
  const [error, setError]       = useState("");

  const resolveType = (f) => {
    if (!f) return null;
    if (f.type === "application/pdf"  || f.name.toLowerCase().endsWith(".pdf"))  return "pdf";
    if (f.type === "application/json" || f.name.toLowerCase().endsWith(".json")) return "json";
    return null;
  };

  const handleFile = (e) => {
    const f = e.target.files?.[0];
    const t = resolveType(f);
    if (f && t) { setFile(f); setFileType(t); setError(""); setPreview(null); setStatus("idle"); }
    else setError("Please select a valid Blueprint PDF or JSON file.");
  };

  const handleDrop = (e) => {
    e.preventDefault();
    const f = e.dataTransfer.files?.[0];
    const t = resolveType(f);
    if (f && t) { setFile(f); setFileType(t); setError(""); setPreview(null); setStatus("idle"); }
    else setError("Please drop a valid Blueprint PDF or JSON file.");
  };

  const toBase64 = (f) => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result.split(",")[1]);
    r.onerror = rej;
    r.readAsDataURL(f);
  });

  const readText = (f) => new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = rej;
    r.readAsText(f);
  });

  const handleSubmit = async () => {
    if (!file) return;
    setError("");

    // JSON path -- parse directly, no API call
    if (fileType === "json") {
      setStatus("reading");
      setProgress("Reading JSON file...");
      try {
        const text  = await readText(file);
        setStatus("parsing");
        setProgress("Validating JSON structure...");
        const clean  = text.replace(/^```[a-z]*\n?/gm, "").replace(/```$/gm, "").trim();
        const parsed = JSON.parse(clean);
        const hasKeys = ["caseFeatures","interfaces","reports","sprintTasks"]
          .some(k => Array.isArray(parsed[k]));
        if (!hasKeys) throw new Error(
          "JSON does not appear to be a Blueprint estimation file. " +
          "Expected keys: caseFeatures, interfaces, reports, sprintTasks."
        );
        setPreview(parsed);
        setStatus("done");
        setProgress("");
      } catch (e) {
        setStatus("error");
        setError(`Failed to parse JSON: ${e.message}`);
        setProgress("");
      }
      return;
    }

    // PDF path -- send to backend /api/blueprint/extract (which calls Claude)
    setStatus("parsing");
    setProgress("Sending to Claude AI for analysis... this may take 20-40 seconds.");
    setError("");
    try {
      const token = isLocalAuth ? getLocalToken() : "";
      const form  = new FormData();
      form.append("file", file);

      const response = await fetch("/api/blueprint/extract", {
        method: "POST",
        headers: token ? { Authorization: `Bearer ${token}` } : {},
        body: form,
      });

      const data = await response.json().catch(() => ({}));
      if (!response.ok) throw new Error(data.message || `API error ${response.status}`);

      if (data.mode === "manual") {
        // No LLM configured on server — show the manual prompt
        setStatus("error");
        setError(`No AI configured on the server. Use this prompt with M365 Copilot:\n\n${data.prompt}`);
        setProgress("");
        return;
      }

      const { mode: _m, ...parsed } = data;
      setPreview(parsed);
      setStatus("done");
      setProgress("");
    } catch (e) {
      setStatus("error");
      setError(`Failed to parse blueprint: ${e.message}`);
      setProgress("");
    }
  };

  const handleImport = () => {
    if (!preview) return;
    const newCases = (preview.caseFeatures || []).map(cf => ({
      id: bpCfId++, releaseTag: "", sprintNo: "",
      name: cf.name || "", itemMaturity: cf.itemMaturity || "New",
      itemType: cf.itemType || "Case Type", complexity: cf.complexity || "Medium",
      numSteps: cf.numSteps || "", channels: cf.channels || {},
      hrsAdjustment: 0,
      adjJustification: cf.notes || (fileType === "json" ? "Imported from JSON" : "Imported from Blueprint"),
      genAITool: "",
    }));
    const newInts = (preview.interfaces || []).map(it => ({
      id: bpIntId++, releaseTag: "", sprintTag: "",
      interfaceName: it.interfaceName || "", type: it.type || "Connect REST",
      system: it.system || "", complexity: it.complexity || "Medium",
      dataSourceExists: it.dataSourceExists || "<Select>",
      numInterchanges: it.numInterchanges || 1, hrsAdjustment: 0,
      adjJustification: it.notes || (fileType === "json" ? "Imported from JSON" : "Imported from Blueprint"),
      genAITool: "",
    }));
    const newRpts = (preview.reports || []).map(rp => ({
      id: bpRptId++, releaseTag: "", sprintTag: "",
      name: rp.name || "", type: rp.type || "Brand New",
      businessImpact: rp.businessImpact || "Medium", complexity: rp.complexity || "Medium",
      hrsAdjustment: 0,
      adjJustification: rp.notes || (fileType === "json" ? "Imported from JSON" : "Imported from Blueprint"),
      genAITool: "",
    }));
    const maxExisting = 1000;
    const newSprint = (preview.sprintTasks || []).map((st, i) => ({
      id: maxExisting + i + 1, taskName: st.taskName || "",
      taskType: st.taskType || "Initiate Task", inScope: st.inScope || "Yes",
      estimatedHrs: st.estimatedHrs || 4, genAITool: "",
    }));
    onImport({ newCases, newInts, newRpts, newSprint });
    onClose();
  };

  const accentGrad = `linear-gradient(135deg, #0ea5e9, #6366f1)`;
  const spinning   = status === "reading" || status === "parsing";
  const isJson     = fileType === "json";

  return (
    <div onClick={e => { if (e.target === e.currentTarget) onClose(); }}
      style={{ position:"fixed", inset:0, background:"#00000088", zIndex:500, display:"flex", alignItems:"center", justifyContent:"center", padding:20 }}>
      <div style={{ background:C.surf, borderRadius:16, border:`1px solid ${C.border}`, width:"100%", maxWidth:760, maxHeight:"90vh", overflow:"auto",
        boxShadow:`0 0 0 1px #0ea5e920, 0 24px 60px #00000080` }}>

        {/* Modal header */}
        <div style={{ padding:"16px 22px", borderBottom:`1px solid ${C.border}`, display:"flex", alignItems:"center", justifyContent:"space-between", background:C.hdr, borderRadius:"16px 16px 0 0" }}>
          <div style={{ display:"flex", alignItems:"center", gap:12 }}>
            <div style={{ background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`, borderRadius:9, width:34, height:34, display:"flex", alignItems:"center", justifyContent:"center", fontSize:16 }}>📄</div>
            <div>
              <div style={{ color:C.text, fontWeight:800, fontSize:15 }}>Upload Pega Blueprint</div>
              <div style={{ color:C.muted, fontSize:11, marginTop:1 }}>
                Upload a <strong>Blueprint PDF</strong> (processed by Claude AI) or a <strong>pre-extracted JSON</strong> (imported directly, no API call)
              </div>
            </div>
          </div>
          <button onClick={onClose} style={{ background:"none", border:"none", color:C.muted, fontSize:20, cursor:"pointer", lineHeight:1 }}>x</button>
        </div>

        <div style={{ padding:22 }}>

          {/* File type pills */}
          {!file && status === "idle" && (
            <div style={{ display:"flex", gap:10, marginBottom:14 }}>
              {[
                { icon:"📄", label:"Blueprint PDF", desc:"Claude AI extracts data automatically", color:BRAND.blue, badge:null },
                { icon:"{ }", label:"JSON File", desc:"Pre-extracted via M365 Copilot or manually prepared", color:C.teal, badge:"No API call" },
              ].map(opt => (
                <div key={opt.label} style={{ flex:1, background:C.surf2, border:`1px solid ${opt.color}30`,
                  borderRadius:10, padding:"12px 14px", display:"flex", alignItems:"center", gap:10 }}>
                  <span style={{ fontSize:16, color:opt.color, fontFamily:"monospace", fontWeight:800, minWidth:22, textAlign:"center" }}>{opt.icon}</span>
                  <div style={{ flex:1 }}>
                    <div style={{ display:"flex", alignItems:"center", gap:6 }}>
                      <span style={{ color:C.text, fontWeight:700, fontSize:12 }}>{opt.label}</span>
                      {opt.badge && <span style={{ background:C.green+"18", color:C.green, border:`1px solid ${C.green}30`,
                        borderRadius:4, fontSize:9, fontWeight:700, padding:"1px 5px" }}>{opt.badge}</span>}
                    </div>
                    <div style={{ color:C.muted, fontSize:11, marginTop:1 }}>{opt.desc}</div>
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* Drop zone */}
          {status !== "done" && (
            <div onDragOver={e=>e.preventDefault()} onDrop={handleDrop}
              style={{ border:`2px dashed ${file ? (isJson ? C.teal : C.blue) : C.border}`,
                borderRadius:12, padding:"28px 20px", textAlign:"center",
                background: file ? (isJson ? C.teal+"08" : C.blue+"08") : C.surf2,
                transition:"all 0.2s", marginBottom:16, cursor:"pointer" }}
              onClick={() => document.getElementById("bp-file-input").click()}>
              <input id="bp-file-input" type="file" accept=".pdf,.json,application/pdf,application/json"
                onChange={handleFile} style={{ display:"none" }} />
              <div style={{ fontSize: isJson ? 20 : 32, fontFamily: isJson ? "monospace" : "inherit",
                fontWeight: isJson ? 800 : 400, color: file ? (isJson ? C.teal : C.blue) : C.muted, marginBottom:8 }}>
                {!file ? "📂" : isJson ? "{ }" : "📄"}
              </div>
              {file ? (
                <div>
                  <div style={{ color: isJson ? C.teal : C.blue, fontWeight:700, fontSize:14 }}>{file.name}</div>
                  <div style={{ color:C.muted, fontSize:12, marginTop:4 }}>
                    {(file.size/1024).toFixed(0)} KB
                    {isJson ? " -- JSON -- imported directly (no API call)" : " -- PDF -- analysed by Claude AI"}
                    {" . click to change"}
                  </div>
                </div>
              ) : (
                <div>
                  <div style={{ color:C.text, fontWeight:600, fontSize:13 }}>Drop your Blueprint PDF or JSON here</div>
                  <div style={{ color:C.muted, fontSize:12, marginTop:4 }}>or click to browse -- accepts .pdf and .json</div>
                </div>
              )}
            </div>
          )}

          {/* What will be extracted (before file selected) */}
          {!preview && !file && status === "idle" && (
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, marginBottom:16 }}>
              {[
                { icon:"⚙️", label:"Case Features", desc:"Case types, stages, epics, user stories" },
                { icon:"🔗", label:"Interfaces",    desc:"System connections, APIs, data sources"  },
                { icon:"📊", label:"Reports/Corr",  desc:"Reports, dashboards, correspondence"     },
                { icon:"🏃", label:"Sprint Tasks",  desc:"Initiate & infrastructure prep tasks"    },
              ].map(item => (
                <div key={item.label} style={{ background:C.surf2, borderRadius:8, padding:"10px 14px", border:`1px solid ${C.border}`, display:"flex", alignItems:"center", gap:10 }}>
                  <span style={{ fontSize:18 }}>{item.icon}</span>
                  <div>
                    <div style={{ color:C.text, fontWeight:600, fontSize:12 }}>{item.label}</div>
                    <div style={{ color:C.muted, fontSize:11 }}>{item.desc}</div>
                  </div>
                </div>
              ))}
            </div>
          )}

          {/* JSON hint */}
          {file && isJson && status === "idle" && (
            <div style={{ background:C.teal+"12", border:`1px solid ${C.teal}30`, borderRadius:8,
              padding:"10px 14px", marginBottom:14, fontSize:11, color:C.teal }}>
              JSON files are imported directly -- no API call, instant. The file must contain the keys
              <strong> caseFeatures</strong>, <strong>interfaces</strong>, <strong>reports</strong>, and/or <strong>sprintTasks</strong>.
              Use the M365 Copilot extraction prompt to generate a compatible JSON from a Blueprint PDF.
            </div>
          )}

          {/* Progress */}
          {spinning && (
            <div style={{ background:C.blue+"12", border:`1px solid ${C.blue}30`, borderRadius:10, padding:"18px 20px", marginBottom:16, textAlign:"center" }}>
              <div style={{ display:"inline-block", width:28, height:28, border:`3px solid ${C.blue}40`, borderTop:`3px solid ${C.blue}`, borderRadius:"50%", animation:"spin 0.8s linear infinite", marginBottom:10 }} />
              <style>{"@keyframes spin{to{transform:rotate(360deg)}}"}</style>
              <div style={{ color:C.blue, fontWeight:600, fontSize:13 }}>{progress}</div>
              {!isJson && <div style={{ color:C.muted, fontSize:11, marginTop:4 }}>Claude is reading your blueprint and identifying all Pega artefacts...</div>}
            </div>
          )}

          {/* Error */}
          {error && (
            <div style={{ background:C.red+"12", border:`1px solid ${C.red}30`, borderRadius:8, padding:"12px 16px", marginBottom:16, color:C.red, fontSize:12 }}>
              {error}
            </div>
          )}

          {/* Preview */}
          {preview && status === "done" && (
            <div style={{ marginBottom:16 }}>
              <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:14 }}>
                <div style={{ width:20, height:20, borderRadius:"50%", background:C.green, display:"flex", alignItems:"center", justifyContent:"center", fontSize:11, color:"#fff", fontWeight:700 }}>v</div>
                <span style={{ color:C.green, fontWeight:700, fontSize:14 }}>
                  {isJson ? "JSON parsed successfully" : "Blueprint analysed successfully"}
                  {preview.projectName ? ` -- ${preview.projectName}` : ""}
                </span>
                <span style={{ background: isJson ? C.teal+"18" : C.blue+"18",
                  color: isJson ? C.teal : C.blue,
                  border:`1px solid ${isJson ? C.teal : C.blue}30`,
                  borderRadius:4, fontSize:9, fontWeight:700, padding:"1px 7px" }}>
                  {isJson ? "JSON" : "PDF via Claude AI"}
                </span>
              </div>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:10, marginBottom:14 }}>
                {[
                  { label:"Case Features", count:(preview.caseFeatures||[]).length, color:C.blue,   icon:"⚙️" },
                  { label:"Interfaces",    count:(preview.interfaces||[]).length,    color:C.indigo, icon:"🔗" },
                  { label:"Reports/Corr", count:(preview.reports||[]).length,        color:C.amber,  icon:"📊" },
                  { label:"Sprint Tasks", count:(preview.sprintTasks||[]).length,    color:C.green,  icon:"🏃" },
                ].map(s => (
                  <div key={s.label} style={{ background:C.surf2, borderRadius:8, padding:"10px 14px", border:`1px solid ${s.color}28`, textAlign:"center" }}>
                    <div style={{ fontSize:16, marginBottom:4 }}>{s.icon}</div>
                    <div style={{ color:s.color, fontWeight:800, fontSize:20, fontFamily:"monospace" }}>{s.count}</div>
                    <div style={{ color:C.muted, fontSize:10, marginTop:2 }}>{s.label}</div>
                  </div>
                ))}
              </div>
              {[
                { key:"caseFeatures", label:"Case Features", color:C.blue,
                  cols:["Name","Maturity","Item Type","Complexity"],
                  rows:(preview.caseFeatures||[]).map(r=>[r.name,r.itemMaturity,r.itemType,r.complexity]) },
                { key:"interfaces", label:"Interfaces", color:C.indigo,
                  cols:["Name","Type","System","Complexity","Interchanges"],
                  rows:(preview.interfaces||[]).map(r=>[r.interfaceName,r.type,r.system,r.complexity,r.numInterchanges]) },
                { key:"reports", label:"Reports / Correspondences", color:C.amber,
                  cols:["Name","Type","Business Impact","Complexity"],
                  rows:(preview.reports||[]).map(r=>[r.name,r.type,r.businessImpact,r.complexity]) },
                { key:"sprintTasks", label:"Sprint Prepare Tasks", color:C.green,
                  cols:["Task Name","Type","In Scope","Est. Hrs"],
                  rows:(preview.sprintTasks||[]).map(r=>[r.taskName,r.taskType,r.inScope,r.estimatedHrs]) },
              ].map(section => section.rows.length > 0 && (
                <PreviewSection key={section.key} section={section} C={C} />
              ))}
            </div>
          )}

          {/* Buttons */}
          <div style={{ display:"flex", gap:10, justifyContent:"flex-end", paddingTop:14, borderTop:`1px solid ${C.border}` }}>
            <button onClick={onClose} style={{ background:C.surf2, border:`1px solid ${C.border}`, color:C.text, borderRadius:8, padding:"9px 20px", fontSize:13, cursor:"pointer" }}>Cancel</button>
            {status !== "done"
              ? <button onClick={handleSubmit} disabled={!file||spinning}
                  style={{ background: (!file||spinning) ? C.muted+"44" : isJson
                      ? `linear-gradient(135deg,${C.teal},#0891b2)` : accentGrad,
                    border:"none", color: (!file||spinning) ? C.muted : "#fff",
                    borderRadius:8, padding:"9px 22px", fontSize:13, fontWeight:700,
                    cursor: (!file||spinning) ? "not-allowed" : "pointer",
                    display:"flex", alignItems:"center", gap:8 }}>
                  {spinning && <div style={{ width:14, height:14, border:`2px solid #ffffff60`, borderTop:"2px solid #fff", borderRadius:"50%", animation:"spin 0.8s linear infinite" }}/>}
                  {spinning ? (isJson ? "Importing..." : "Analysing...") : (isJson ? "Import JSON" : "Analyse PDF")}
                </button>
              : <button onClick={handleImport}
                  style={{ background:`linear-gradient(135deg,${C.green},#059669)`, border:"none", color:"#fff", borderRadius:8, padding:"9px 22px", fontSize:13, fontWeight:700, cursor:"pointer" }}>
                  Import {((preview?.caseFeatures||[]).length+(preview?.interfaces||[]).length+(preview?.reports||[]).length+(preview?.sprintTasks||[]).length)} Records
                </button>}
          </div>
        </div>
      </div>
    </div>
  );
}

function PreviewSection({ section, C }) {
  const [open, setOpen] = useState(false);
  return (
    <div style={{ marginBottom:10, border:`1px solid ${section.color}22`, borderRadius:8, overflow:"hidden" }}>
      <button onClick={()=>setOpen(o=>!o)}
        style={{ width:"100%", background:section.color+"12", border:"none", cursor:"pointer", padding:"9px 14px", display:"flex", justifyContent:"space-between", alignItems:"center" }}>
        <span style={{ color:section.color, fontWeight:700, fontSize:12 }}>{section.label} ({section.rows.length})</span>
        <span style={{ color:section.color, fontSize:12 }}>{open ? "▲ hide" : "▼ show"}</span>
      </button>
      {open && (
        <div style={{ overflowX:"auto", maxHeight:220, overflowY:"auto" }}>
          <table style={{ width:"100%", borderCollapse:"collapse", fontSize:11 }}>
            <thead>
              <tr>{section.cols.map(c=><th key={c} style={{ padding:"6px 10px", textAlign:"left", color:C.muted, fontSize:10, fontWeight:700, textTransform:"uppercase", letterSpacing:"0.06em", background:C.hdr, borderBottom:`1px solid ${C.border}`, whiteSpace:"nowrap" }}>{c}</th>)}</tr>
            </thead>
            <tbody>
              {section.rows.map((row,i)=>(
                <tr key={i} style={{ background: i%2===0 ? C.rowEven : "transparent" }}>
                  {row.map((cell,j)=><td key={j} style={{ padding:"5px 10px", color:C.text, borderBottom:`1px solid ${C.dim}`, maxWidth:240, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{String(cell??"")}</td>)}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ═══════════════════════════════════════════════════════════════════════════════
//  SAVE / OPEN / EXPORT  SYSTEM
// ═══════════════════════════════════════════════════════════════════════════════

// ── Azure REST API storage helpers ───────────────────────────────────────────
// Replaces all window.storage calls.  Auth token acquired silently via MSAL.
// /api/* routes are served by Azure Functions; proxied by Vite in local dev.

async function _apiFetch(path, opts = {}) {
  let token = "";

  if (isLocalAuth) {
    // Local auth mode: use stored JWT from /api/auth/login
    token = getLocalToken();
  } else {
    // Azure AD mode: acquire token silently via MSAL
    try {
      const { getMsalInstance, apiScopes } = await import("./msalConfig.js");
      const msalInstance = await getMsalInstance();
      const accts = msalInstance.getAllAccounts();
      if (accts.length) {
        const r = await msalInstance.acquireTokenSilent({ ...apiScopes, account: accts[0] });
        token = r.accessToken;
      }
    } catch { /* non-fatal: request will get a 401 that triggers re-login */ }
  }

  const res = await fetch(`/api${path}`, {
    ...opts,
    headers: {
      "Content-Type": "application/json",
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
      ...(opts.headers || {}),
    },
    body: opts.body !== undefined
      ? (typeof opts.body === "string" ? opts.body : JSON.stringify(opts.body))
      : undefined,
  });
  if (res.status === 204) return null;
  if (!res.ok) {
    const e = await res.json().catch(() => ({}));
    throw new Error(e.message || `API error ${res.status} at ${path}`);
  }
  return res.json();
}


async function loadUsers()          { try { return await _apiFetch("/users"); } catch { return []; } }
async function saveUsers(u)         { try { await _apiFetch("/users", { method:"PUT", body:u }); } catch(e) { console.warn("saveUsers",e); } }
async function initUsers()          { return loadUsers(); }
async function authenticateUser()   { return null; }  // Azure AD handles auth

async function loadAdminCfg()       { try { return await _apiFetch("/admin/config"); } catch { return null; } }
async function persistAdminCfg(c)   { try { await _apiFetch("/admin/config", { method:"PUT", body:c }); } catch(e) { console.warn("persistAdminCfg",e); } }

async function listEstimations()    { try { return await _apiFetch("/estimations"); } catch { return []; } }
async function loadEstimation(id)   { try { return await _apiFetch(`/estimations/${id}`); } catch { return null; } }
async function saveEstimation(id, name, snapshot) {
  const r = await _apiFetch(`/estimations/${id}`, { method:"PUT", body:{ id, name, snapshot } });
  return r || { id, name, savedAt: new Date().toISOString() };
}
async function deleteEstimation(id) { try { await _apiFetch(`/estimations/${id}`, { method:"DELETE" }); } catch(e) { console.warn("deleteEstimation",e); } }

function makeSnapshot(project, caseRows, intRows, rptRows, sprintRows, cfg) {
  return { project, caseRows, intRows, rptRows, sprintRows, cfg, version: "1.0" };
}

// ── Save-As Modal ─────────────────────────────────────────────────────────────
function SaveAsModal({ defaultName, onSave, onClose }) {
  const { C, dark } = useTheme();
  const [name, setName] = useState(defaultName || "");
  const [saving, setSaving] = useState(false);
  const doSave = async () => {
    if (!name.trim()) return;
    setSaving(true);
    await onSave(name.trim());
    setSaving(false);
    onClose();
  };
  return (
    <Overlay onClose={onClose}>
      <ModalShell title="Save Estimation As..." icon="💾" onClose={onClose} width={420}>
        <div style={{ padding:"20px 22px" }}>
          <label style={{ color:C.muted, fontSize:10, fontWeight:700, letterSpacing:"0.08em", textTransform:"uppercase", display:"block", marginBottom:6 }}>Estimation Name</label>
          <Inp value={name} onChange={setName} placeholder="e.g. Acme Corp - Phase 1 Estimate" style={{ fontSize:14 }}
            onKeyDown={e => e.key==="Enter" && doSave()}/>
          <div style={{ display:"flex", justifyContent:"flex-end", gap:10, marginTop:20 }}>
            <ModalBtn label="Cancel" onClick={onClose} ghost/>
            <ModalBtn label={saving ? "Saving..." : "💾 Save"} onClick={doSave} disabled={!name.trim()||saving} primary/>
          </div>
        </div>
      </ModalShell>
    </Overlay>
  );
}

// ── Open Estimations Modal ────────────────────────────────────────────────────
function OpenModal({ onOpen, onClose }) {
  const { C, dark } = useTheme();
  const [list, setList]       = useState([]);
  const [loading, setLoading] = useState(true);
  const [deleting, setDeleting] = useState(null);

  useEffect(() => {
    listEstimations().then(l => { setList(l); setLoading(false); });
  }, []);

  const handleOpen = async (id) => {
    const snap = await loadEstimation(id);
    if (snap) { onOpen(id, snap); onClose(); }
  };
  const handleDelete = async (id) => {
    setDeleting(id);
    await deleteEstimation(id);
    setList(l => l.filter(e => e.id !== id));
    setDeleting(null);
  };
  const fmt = iso => { const d=new Date(iso); return d.toLocaleDateString()+" "+d.toLocaleTimeString([], {hour:"2-digit",minute:"2-digit"}); };

  return (
    <Overlay onClose={onClose}>
      <ModalShell title="Open Estimation" icon="📂" onClose={onClose} width={620}>
        <div style={{ padding:"16px 22px 22px" }}>
          {loading && <div style={{ color:C.muted, textAlign:"center", padding:30, fontSize:13 }}>Loading saved estimations...</div>}
          {!loading && list.length === 0 && (
            <div style={{ textAlign:"center", padding:30 }}>
              <div style={{ fontSize:36, marginBottom:10 }}>📭</div>
              <div style={{ color:C.muted, fontSize:13 }}>No saved estimations yet.</div>
              <div style={{ color:C.muted, fontSize:11, marginTop:4 }}>Use Save or Save As to store your work.</div>
            </div>
          )}
          {!loading && list.length > 0 && (
            <div style={{ display:"flex", flexDirection:"column", gap:8, maxHeight:420, overflowY:"auto" }}>
              {list.map(e => (
                <div key={e.id} style={{ display:"flex", alignItems:"center", gap:12, background:C.surf2, border:`1px solid ${C.border}`, borderRadius:10, padding:"12px 16px", cursor:"pointer", transition:"all 0.12s" }}
                  onClick={() => handleDelete !== deleting && handleOpen(e.id)}>
                  <div style={{ fontSize:24 }}>📋</div>
                  <div style={{ flex:1, minWidth:0 }}>
                    <div style={{ color:C.text, fontWeight:700, fontSize:13, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>{e.name}</div>
                    <div style={{ color:C.muted, fontSize:11, marginTop:2 }}>Last saved: {fmt(e.savedAt)}</div>
                  </div>
                  <button onClick={ev => { ev.stopPropagation(); handleOpen(e.id); }}
                    style={{ background:BRAND.blue, border:"none", color:"#fff", borderRadius:6, padding:"6px 14px", fontSize:12, fontWeight:600, cursor:"pointer", flexShrink:0 }}>
                    Open
                  </button>
                  <button onClick={ev => { ev.stopPropagation(); handleDelete(e.id); }}
                    style={{ background:"none", border:`1px solid ${C.red}40`, color:C.red, borderRadius:6, padding:"6px 10px", fontSize:12, cursor:"pointer", flexShrink:0, opacity: deleting===e.id ? 0.5 : 1 }}>
                    {deleting===e.id ? "..." : "🗑"}
                  </button>
                </div>
              ))}
            </div>
          )}
          <div style={{ display:"flex", justifyContent:"flex-end", marginTop:16 }}>
            <ModalBtn label="Close" onClick={onClose} ghost/>
          </div>
        </div>
      </ModalShell>
    </Overlay>
  );
}

// ── Cognizant logo SVGs -- defined at module level to avoid deep template nesting ──
const COG_LOGO_SM = "data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='48' height='48' viewBox='0 0 48 48'><circle cx='24' cy='24' r='22' fill='%230033A0' stroke='rgba(255,255,255,0.3)' stroke-width='1.5'/><text x='24' y='31' text-anchor='middle' font-family='Arial' font-weight='800' font-size='22' fill='white'>C</text><circle cx='38' cy='38' r='7' fill='%23FF6600'/></svg>";
const COG_LOGO_LG = "data:image/svg+xml;charset=utf-8,<svg xmlns='http://www.w3.org/2000/svg' width='54' height='54' viewBox='0 0 54 54'><circle cx='27' cy='27' r='25' fill='%230033A0' stroke='rgba(255,255,255,0.35)' stroke-width='1.5'/><text x='27' y='35' text-anchor='middle' font-family='Arial,sans-serif' font-weight='900' font-size='26' fill='white'>C</text><circle cx='41' cy='41' r='8.5' fill='%23FF6600' stroke='white' stroke-width='2'/></svg>";

// ── buildAndOpenPDF -- top-level function, no nesting, avoids parser issues ──
function buildAndOpenPDF(snapshot, fileName, estimTitle, genDate, setDone, setErrMsg, setExporting) {
  var project = snapshot.project;
  var caseRows = snapshot.caseRows;
  var intRows = snapshot.intRows;
  var rptRows = snapshot.rptRows;
  var sprintRows = snapshot.sprintRows;
  var cfg = snapshot.cfg;
  var logoUri = COG_LOGO_LG;

  function TH(t, a) { a = a || "left"; return "<th style=\"background:#0033A0;color:#fff;padding:6px 9px;font-size:9px;font-weight:700;text-transform:uppercase;letter-spacing:.07em;white-space:nowrap;text-align:" + a + ";border:1px solid #1a4ab8;\">" + t + "</th>"; }
  function TD(v, x) { x = x || ""; return "<td style=\"padding:5px 9px;font-size:10px;border:1px solid #dce8f6;" + x + "\">" + (v != null ? v : "") + "</td>"; }
  function TDN(v, col, x) { col = col || "#0033A0"; x = x || ""; return "<td style=\"padding:5px 9px;font-size:10px;border:1px solid #dce8f6;text-align:right;font-family:Consolas,'Courier New',monospace;font-weight:600;color:" + col + ";" + x + "\">" + (typeof v === "number" ? v.toFixed(2) : (v != null ? v : "")) + "</td>"; }
  function ROW(cells, even, tot, secH) {
    if (secH) return "<tr><td colspan=\"20\" style=\"background:#D4E4FF;color:#001F5B;font-weight:700;font-size:9.5px;padding:5px 9px;border-bottom:2px solid #0033A0;\">" + cells + "</td></tr>";
    var bg = tot ? "#E8F0FE" : (even ? "#F4F7FF" : "#fff");
    return "<tr style=\"background:" + bg + "\">" + cells + "</tr>";
  }
  function SEC(title, hrs) {
    return "<div style=\"display:flex;justify-content:space-between;align-items:center;background:linear-gradient(135deg,#001F5B 0%,#0033A0 100%);color:#fff;padding:8px 14px;border-radius:5px 5px 0 0;margin-top:16px;\"><span style=\"font-weight:800;font-size:11.5px;letter-spacing:.04em;\">" + title + "</span>" + (hrs ? "<span style=\"font-family:Consolas,monospace;font-size:12px;color:#FF9933;font-weight:700;\">" + hrs + "&nbsp;hrs</span>" : "") + "</div>";
  }
  function TBL(hdrs, body) {
    return "<div style=\"border:1px solid #c8d8f0;border-top:none;border-radius:0 0 5px 5px;overflow:hidden;margin-bottom:2px;\"><table style=\"width:100%;border-collapse:collapse;\"><thead><tr>" + hdrs + "</tr></thead><tbody>" + body + "</tbody></table></div>";
  }
  function CARD(title, rows) {
    var rowsHtml = rows.map(function(pair, i) {
      return "<tr style=\"background:" + (i % 2 === 0 ? "#EEF3FF" : "#fff") + "\"><td style=\"padding:4px 10px;font-size:10px;font-weight:600;color:#374868;width:48%;\">" + pair[0] + "</td><td style=\"padding:4px 10px;font-size:10px;color:#0d1429;\">" + (pair[1] || "--") + "</td></tr>";
    }).join("");
    return "<div style=\"background:#F4F7FF;border:1px solid #C5D4F0;border-radius:6px;overflow:hidden;\"><div style=\"background:linear-gradient(135deg,#001F5B,#0033A0);color:#fff;padding:6px 12px;font-weight:700;font-size:9.5px;text-transform:uppercase;letter-spacing:.08em;\">" + title + "</div><table style=\"width:100%;border-collapse:collapse;\">" + rowsHtml + "</table></div>";
  }

  // Case features rows
  var cD=0, cB=0, cT=0, cS=0, cA=0;
  var cfBody = caseRows.map(function(r, i) {
    var c = calcCaseHrs(r, cfg); cD+=c.design; cB+=c.build; cT+=c.test; cS+=c.subtotal; cA+=c.totalAI;
    return ROW(TD(i+1)+TD(r.name||"--")+TD(r.releaseTag||"")+TD(r.sprintNo||"")+TD(r.itemMaturity||"")+TD(r.itemType||"")+TD(r.complexity||"")+TDN(c.design)+TDN(c.build)+TDN(c.test)+TDN(c.subtotal,"#001F5B","font-weight:700;")+TDN(r.genAITool?c.totalAI:"--","#00875A")+TD(r.genAITool||"--"), i%2===0);
  }).join("") + ROW(TD("")+TD("<b>TOTALS</b>")+TD("")+TD("")+TD("")+TD("")+TD("")+TDN(cD,"#0033A0","font-weight:700;")+TDN(cB,"#0033A0","font-weight:700;")+TDN(cT,"#0033A0","font-weight:700;")+TDN(cS,"#001F5B","font-weight:800;font-size:11px;")+TDN(cA,"#00875A","font-weight:800;")+TD(""), false, true);

  // Interface rows
  var iD=0, iB=0, iT=0, iS=0, iA=0;
  var intBody = intRows.map(function(r, i) {
    var c = calcIntHrs(r, cfg); iD+=c.design; iB+=c.build; iT+=c.test; iS+=c.subtotal; iA+=c.totalAI;
    return ROW(TD(i+1)+TD(r.interfaceName||"--")+TD(r.releaseTag||"")+TD(r.sprintTag||"")+TD(r.type||"")+TD(r.system||"")+TD(r.complexity||"")+TD(r.dataSourceExists||"")+TDN(parseFloat(r.numInterchanges)||1,"#374868")+TDN(c.design)+TDN(c.build)+TDN(c.test)+TDN(c.subtotal,"#001F5B","font-weight:700;")+TDN(r.genAITool?c.totalAI:"--","#00875A"), i%2===0);
  }).join("") + ROW(TD("")+TD("<b>TOTALS</b>")+TD("")+TD("")+TD("")+TD("")+TD("")+TD("")+TD("")+TDN(iD,"#0033A0","font-weight:700;")+TDN(iB,"#0033A0","font-weight:700;")+TDN(iT,"#0033A0","font-weight:700;")+TDN(iS,"#001F5B","font-weight:800;")+TDN(iA,"#00875A","font-weight:800;"), false, true);

  // Report rows
  var rD=0, rB=0, rT=0, rS=0, rA=0;
  var rptBody = rptRows.map(function(r, i) {
    var c = calcRptHrs(r, cfg); rD+=c.design; rB+=c.build; rT+=c.test; rS+=c.subtotal; rA+=c.totalAI;
    return ROW(TD(i+1)+TD(r.name||"--")+TD(r.releaseTag||"")+TD(r.sprintTag||"")+TD(r.type||"")+TD(r.businessImpact||"")+TD(r.complexity||"")+TDN(c.design)+TDN(c.build)+TDN(c.test)+TDN(c.subtotal,"#001F5B","font-weight:700;")+TDN(r.genAITool?c.totalAI:"--","#00875A"), i%2===0);
  }).join("") + ROW(TD("")+TD("<b>TOTALS</b>")+TD("")+TD("")+TD("")+TD("")+TD("")+TDN(rD,"#0033A0","font-weight:700;")+TDN(rB,"#0033A0","font-weight:700;")+TDN(rT,"#0033A0","font-weight:700;")+TDN(rS,"#001F5B","font-weight:800;")+TDN(rA,"#00875A","font-weight:800;"), false, true);

  // Sprint rows
  var sTE=0, sTA=0;
  var spRows = [];
  sprintRows.forEach(function(row, i) {
    if (row.taskType === "- SECTION HEADER -") { spRows.push(ROW(row.taskName, false, false, true)); return; }
    var ai = sprintAIHrs(row, cfg).ai;
    var est = parseFloat(row.estimatedHrs) || 0;
    if (row.inScope === "Yes") { sTE += est; sTA += ai; }
    spRows.push(ROW(TD(row.releaseTag||"")+TD(row.taskName||"--")+TD(row.taskType||"")+TD(row.inScope||"")+TDN(est,"#374868")+TDN(row.genAITool?ai:est,"#00875A"), i%2===0));
  });
  spRows.push(ROW(TD("")+TD("<b>TOTALS (In-Scope)</b>")+TD("")+TD("")+TDN(sTE,"#0033A0","font-weight:800;")+TDN(sTA,"#00875A","font-weight:800;"), false, true));
  var spBody = spRows.join("");

  // Read stored export values
  var baseEffortRows = project._exportBaseEfforts || [];
  var baseTotal_exp  = project._exportBaseTotal   || { genAI:0, ctgPct:0, ctgHrs:0, grand:0, base:0 };
  var sdlcWithHrs    = project._exportSdlcRows    || [];
  var addOnRows      = project._exportAddOnRows   || [];
  var sumAddOns      = parseFloat(project._exportSumAddOns)    || 0;
  var totalEff       = parseFloat(project._totalEffortHrs)     || 0;
  var totalDaysPD    = parseFloat(project._totalDays)          || 0;
  var totalMo        = parseFloat(project._totalMonths)        || 0;
  var avgAIFact      = parseFloat(project._exportAvgAIFactor)  || 0;
  var hpd            = parseFloat(cfg && cfg.hrsPerDay)        || 8;
  var sdlcHrsTotal   = parseFloat(project._exportSdlcTotal)    || 0;

  // Build base efforts table HTML
  var beRows = baseEffortRows.map(function(r, i) {
    return ROW(TD(r.label)+TDN(r.genAI)+TD(r.ctgPct+"%","text-align:center;font-weight:600;color:#FF6600;")+TDN(r.ctgHrs)+TDN(r.grand,"#0033A0","font-weight:700;")+TDN(r.base,"#7a8db0"), i%2===0);
  }).join("") + ROW(TD("<b>TOTAL FOR WORK ACTIVITIES</b>")+TDN(baseTotal_exp.genAI,"#0033A0","font-weight:800;")+TD("<b>"+baseTotal_exp.ctgPct+"%</b>","text-align:center;color:#FF6600;font-weight:800;")+TDN(baseTotal_exp.ctgHrs,"#D93025","font-weight:700;")+TDN(baseTotal_exp.grand,"#001F5B","font-weight:800;font-size:11px;")+TDN(baseTotal_exp.base,"#7a8db0"), false, true);

  // SDLC table HTML
  var sdlcRows2 = sdlcWithHrs.map(function(p, i) {
    return "<tr style=\"background:" + (i%2===0?"#F4F7FF":"#fff") + "\"><td style=\"padding:4px 9px;font-size:10px;\">" + p.phase + "</td><td style=\"padding:4px 9px;text-align:right;font-size:10px;\">" + p.split + "%</td><td style=\"padding:4px 9px;text-align:right;font-family:Consolas,monospace;font-size:10px;font-weight:600;color:#0033A0;\">" + (+p.hrs).toFixed(2) + "</td></tr>";
  }).join("") + "<tr style=\"background:#E8F0FE;border-top:2px solid #0033A0;\"><td style=\"padding:5px 9px;font-size:10px;font-weight:800;color:#001F5B;\">Total SDLC</td><td style=\"padding:5px 9px;text-align:right;font-size:10px;font-weight:700;color:#0033A0;\">" + sdlcWithHrs.reduce(function(s,p){return s+(parseFloat(p.split)||0);},0).toFixed(1) + "%</td><td style=\"padding:5px 9px;text-align:right;font-family:Consolas,monospace;font-size:11px;font-weight:800;color:#FF6600;\">" + (+sdlcHrsTotal).toFixed(2) + "</td></tr>";

  // Add-ons table HTML
  var aoRows = addOnRows.map(function(r, i) {
    return "<tr style=\"background:" + (i%2===0?"#F4F7FF":"#fff") + "\"><td style=\"padding:4px 9px;font-size:10px;\">" + r.label + "</td><td style=\"padding:4px 9px;text-align:center;font-size:10px;color:#374868;\">" + (r.readOnly?"auto":r.value+" "+r.unit) + "</td><td style=\"padding:4px 9px;text-align:right;font-family:Consolas,monospace;font-size:10px;font-weight:600;color:#0033A0;\">" + (+r.hrs).toFixed(2) + "</td></tr>";
  }).join("") + "<tr style=\"background:#E8F0FE;border-top:2px solid #0033A0;\"><td style=\"padding:5px 9px;font-size:10.5px;font-weight:800;color:#001F5B;\" colspan=\"2\">Sum Add-Ons</td><td style=\"padding:5px 9px;text-align:right;font-family:Consolas,monospace;font-size:12px;font-weight:800;color:#FF6600;\">" + (+sumAddOns).toFixed(2) + "</td></tr>" + "<tr style=\"background:#001F5B;\"><td style=\"padding:6px 9px;font-size:11px;font-weight:800;color:#fff;\" colspan=\"2\">TOTAL EFFORTS</td><td style=\"padding:6px 9px;text-align:right;font-family:Consolas,monospace;font-size:14px;font-weight:800;color:#FF9933;\">" + (+totalEff).toFixed(2) + "</td></tr>" + "<tr style=\"background:#E8F0FE;\"><td style=\"padding:4px 9px;font-size:10px;color:#374868;\">P-Days (" + hpd + "h/day)</td><td></td><td style=\"padding:4px 9px;text-align:right;font-family:Consolas,monospace;font-size:10px;font-weight:600;color:#0066CC;\">" + (+totalDaysPD).toFixed(1) + "</td></tr>" + "<tr style=\"background:#E8F0FE;\"><td style=\"padding:4px 9px;font-size:10px;color:#374868;\">P-Months</td><td></td><td style=\"padding:4px 9px;text-align:right;font-family:Consolas,monospace;font-size:10px;font-weight:600;color:#6B21A8;\">" + (+totalMo).toFixed(2) + "</td></tr>" + "<tr style=\"background:#E8F0FE;\"><td style=\"padding:4px 9px;font-size:10px;color:#374868;\">Avg AI Factor</td><td></td><td style=\"padding:4px 9px;text-align:right;font-family:Consolas,monospace;font-size:10px;font-weight:600;color:#00875A;\">" + avgAIFact.toFixed(1) + "%</td></tr>";

  var html = "<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"UTF-8\"><title>" + estimTitle + "</title><style>@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');*{box-sizing:border-box;margin:0;padding:0;}body{font-family:'Inter','Helvetica Neue',Arial,sans-serif;color:#0d1429;background:#fff;font-size:11px;-webkit-print-color-adjust:exact;print-color-adjust:exact;}@page{size:A4 landscape;margin:9mm 8mm;}@media print{.np{display:none!important;}.pb{page-break-before:always!important;margin-top:0;}}.pb{margin-top:12px;}table{border-collapse:collapse;width:100%;}</style></head><body>";

  // Header
  html += "<div style=\"background:linear-gradient(135deg,#001F5B 0%,#0033A0 65%,#0055CC 100%);padding:13px 18px;border-bottom:4px solid #FF6600;margin-bottom:14px;display:flex;justify-content:space-between;align-items:center;border-radius:5px;\"><div style=\"display:flex;align-items:center;gap:14px;\"><img src=\"" + logoUri + "\" width=\"50\" height=\"50\" alt=\"C\" style=\"border-radius:50%;flex-shrink:0;\"/><div><div style=\"color:rgba(255,255,255,0.55);font-size:8px;letter-spacing:.18em;text-transform:uppercase;\">Technology Solutions</div><div style=\"color:#fff;font-weight:800;font-size:19px;letter-spacing:.06em;text-transform:uppercase;\">COGNIZANT</div></div><div style=\"width:1px;height:36px;background:rgba(255,255,255,0.22);margin:0 12px;\"></div><div><div style=\"color:rgba(255,255,255,0.45);font-size:8px;text-transform:uppercase;\">Estimation Tool</div><div style=\"color:#FF9933;font-weight:700;font-size:15px;\">Pega Estimator</div></div></div><div style=\"text-align:right;\"><div style=\"color:rgba(255,255,255,0.45);font-size:8.5px;text-transform:uppercase;\">Estimation Report</div><div style=\"color:#fff;font-weight:700;font-size:14px;\">" + estimTitle + "</div><div style=\"color:rgba(255,255,255,0.45);font-size:9px;\">Generated: " + genDate + "</div></div></div>";

  // Project cards
  html += "<div style=\"display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;margin-bottom:14px;\">";
  html += CARD("Customer &amp; Engagement", [["Customer",project.customerName],["Application",project.applicationName],["Engagement",project.engagementType],["Region",project.deliveryRegion],["Start",project.startDate],["End",project.endDate]]);
  html += CARD("Pega Platform", [["Pega Version",project.pegaVersion],["Archetype",project.archetype],["Sizing",project.sizingType],["Sprint Duration",project.sprintDuration],["# Sprints",project.numSprints],["Owner",project.estimationOwner]]);
  html += CARD("AI &amp; Tooling", [["Blueprint",project.blueprintUsage],["Autopilot",project.autopilotUsage],["AI Tool",project.aiToolUsage]]);
  html += "</div>";

  // Base Efforts
  html += SEC("Base Efforts (from Estimation Tabs)");
  html += TBL(TH("Effort Category")+TH("Gen AI Total (hrs)","right")+TH("Contingency %","center")+TH("Contingency Hrs","right")+TH("Grand Total (hrs)","right")+TH("Base Total (hrs)","right"), beRows);

  // SDLC
  html += "<div style=\"margin-top:10px;\">" + SEC("SDLC Phase Breakdown") + "<div style=\"border:1px solid #c8d8f0;border-top:none;border-radius:0 0 5px 5px;overflow:hidden;\"><table style=\"width:100%;border-collapse:collapse;\"><thead><tr>" + TH("Phase") + TH("Split %","right") + TH("Hours","right") + "</tr></thead><tbody>" + sdlcRows2 + "</tbody></table></div></div>";

  // Add-Ons
  html += "<div style=\"margin-top:10px;\">" + SEC("Add-Ons &amp; Final Total") + "<div style=\"border:1px solid #c8d8f0;border-top:none;border-radius:0 0 5px 5px;overflow:hidden;\"><table style=\"width:100%;border-collapse:collapse;\"><thead><tr>" + TH("Add-On Item") + TH("Type / Input","center") + TH("Effort Hrs","right") + "</tr></thead><tbody>" + aoRows + "</tbody></table></div></div>";

  // Data sections
  if (caseRows.length > 0) {
    html += "<div class=\"pb\">" + SEC("Case Type &amp; Feature Details", cS.toFixed(2)) + TBL(TH("#","center")+TH("Name")+TH("Release")+TH("Sprint")+TH("Item Maturity")+TH("Item Type")+TH("Complexity")+TH("Design","right")+TH("Build","right")+TH("Test","right")+TH("Subtotal","right")+TH("AI Hrs","right")+TH("Gen AI Tool"), cfBody) + "</div>";
  }
  if (intRows.length > 0) {
    html += SEC("Interfaces", iS.toFixed(2)) + TBL(TH("#","center")+TH("Interface Name")+TH("Release")+TH("Sprint")+TH("Type")+TH("System")+TH("Complexity")+TH("Data Src")+TH("# Exch","right")+TH("Design","right")+TH("Build","right")+TH("Test","right")+TH("Subtotal","right")+TH("AI Hrs","right"), intBody);
  }
  if (rptRows.length > 0) {
    html += "<div class=\"pb\">" + SEC("Reports and Correspondences", rS.toFixed(2)) + TBL(TH("#","center")+TH("Name")+TH("Release")+TH("Sprint")+TH("Type")+TH("Business Impact")+TH("Complexity")+TH("Design","right")+TH("Build","right")+TH("Test","right")+TH("Subtotal","right")+TH("AI Hrs","right"), rptBody) + "</div>";
  }
  if (sprintRows.length > 0) {
    html += "<div class=\"pb\">" + SEC("Sprint-Initiate Details", sTE.toFixed(2)) + TBL(TH("Release")+TH("Task Name")+TH("Task Type")+TH("In Scope?")+TH("Est. Hrs","right")+TH("AI Hrs","right"), spBody) + "</div>";
  }

  // Footer
  html += "<div style=\"margin-top:16px;padding-top:8px;border-top:2px solid #0033A0;display:flex;justify-content:space-between;align-items:center;font-size:8.5px;color:#a0aec0;\"><span>Cognizant Technology Solutions - Pega Estimator v1.0</span><span style=\"color:#FF6600;font-weight:600;\">CONFIDENTIAL - For internal use only</span><span>Generated " + new Date().toISOString().slice(0,10) + "</span></div>";
  html += "<div class=\"np\" style=\"position:fixed;bottom:20px;right:20px;display:flex;gap:10px;z-index:999;\"><button onclick=\"window.print()\" style=\"background:#0033A0;color:#fff;border:none;border-radius:8px;padding:11px 22px;font-size:14px;font-weight:700;cursor:pointer;\">Print / Save as PDF</button><button onclick=\"window.close()\" style=\"background:#e2e8f0;color:#374151;border:none;border-radius:8px;padding:11px 18px;font-size:14px;cursor:pointer;\">Close</button></div>";
  html += "<script>window.addEventListener('load',function(){setTimeout(function(){window.print();},800);});<\/script>";
  html += "</body></html>";

  try {
    var blob = new Blob([html], { type: "text/html;charset=utf-8" });
    var url  = URL.createObjectURL(blob);
    var win  = window.open(url, "_blank");
    if (win) {
      setTimeout(function() { URL.revokeObjectURL(url); }, 120000);
    } else {
      var a = document.createElement("a");
      a.href = url;
      a.download = fileName + ".html";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function() { URL.revokeObjectURL(url); }, 10000);
    }
    setDone("pdf");
  } catch(e) {
    setErrMsg("PDF failed: " + e.message);
  }
  setExporting(null);
}

// ── Export Modal ──────────────────────────────────────────────────────────────
function ExportModal({ snapshot, onClose }) {
  const { C, dark } = useTheme();
  const [exporting, setExporting] = useState(null);
  const [done, setDone]           = useState(null);
  const [errMsg, setErrMsg]       = useState("");

  const { project, caseRows, intRows, rptRows, sprintRows, cfg } = snapshot;
  const customerName = project?.customerName || "";
  const estimTitle   = customerName ? `Pega Estimation \u2013 ${customerName}` : "Pega Estimation";
  const genDate      = new Date().toLocaleDateString("en-GB",{day:"2-digit",month:"short",year:"numeric"});

  // yyyymmdd suffix for filenames
  const now       = new Date();
  const dateSuffix = `${now.getFullYear()}${String(now.getMonth()+1).padStart(2,"0")}${String(now.getDate()).padStart(2,"0")}`;
  const safeBase   = (customerName || "Pega_Estimation").replace(/[^a-z0-9]/gi,"_").replace(/_+/g,"_").replace(/^_|_$/g,"");
  const fileName   = `${safeBase}_${dateSuffix}`;

  // ── Read ALL values directly from project state (written by ProjectTab useEffect) ──
  // This guarantees exports show exactly what the Project Dashboard displays -- no re-computation.
  const hpd          = parseFloat(project?._hrsPerDayUsed || cfg?.hrsPerDay) || 8;
  const totalEff     = parseFloat(project?._totalEffortHrs) || 0;
  const totalMo      = parseFloat(project?._totalMonths)    || 0;
  const totalDaysPD  = parseFloat(project?._totalDays)      || 0;
  const sumAddOns    = parseFloat(project?._exportSumAddOns) || 0;
  const avgAIFact    = parseFloat(project?._exportAvgAIFactor) || 0;
  const sdlcHrsTotal = parseFloat(project?._exportSdlcTotal) || 0;

  // Base Efforts rows (exact from UI)
  const baseEffortRows = project?._exportBaseEfforts || [];
  const baseTotal_exp  = project?._exportBaseTotal   || { genAI:0, ctgPct:0, ctgHrs:0, grand:0, base:0 };

  // SDLC rows
  const sdlcWithHrs = project?._exportSdlcRows || [];

  // Add-On rows
  const addOnRows = project?._exportAddOnRows || [];

  // Per-tab totals (computed from row data -- used for sheet summaries)
  const caseBase = caseRows.reduce((s,r)=>s+calcCaseHrs(r,cfg,project.archetype).subtotal,0);
  const caseAI   = caseRows.reduce((s,r)=>s+calcCaseHrs(r,cfg,project.archetype).totalAI,0);
  const intBase  = intRows.reduce((s,r)=>s+calcIntHrs(r,cfg,project.archetype).subtotal,0);
  const intAI    = intRows.reduce((s,r)=>s+calcIntHrs(r,cfg,project.archetype).totalAI,0);
  const rptBase  = rptRows.reduce((s,r)=>s+calcRptHrs(r,cfg,project.archetype).subtotal,0);
  const rptAI    = rptRows.reduce((s,r)=>s+calcRptHrs(r,cfg,project.archetype).totalAI,0);
  const inScopeSp = sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -");
  const spHrs    = inScopeSp.reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0);
  const spAI     = inScopeSp.reduce((s,r)=>s+sprintAIHrs(r,cfg,project.archetype).ai,0);
  const grandTotal = caseBase+intBase+rptBase+spHrs;

  // ── Cognizant logo as inline SVG data URI ─────────────────────────────────
  // Simple "C" circle logo with orange dot -- no external dependencies
  const cogLogo = COG_LOGO_SM;

  // ══════════════════════════════════════════════════════════════════════════
  // XLSX EXPORT  ─  5 sheets matching .xlsm structure with rich styling
  // ══════════════════════════════════════════════════════════════════════════
  const exportXLSX = async () => {
    setExporting("xlsx"); setErrMsg("");
    try {

      // ── Shared style helpers ───────────────────────────────────────────────
      // SheetJS CE doesn't render cell .s styles -- use HTML Excel format instead
      // Build a full HTML workbook that Excel opens with all formatting intact

      const NAVY = "#001F5B", BLUE="#0033A0", LTBLUE="#0066CC", ORANGE="#FF6600";
      const GREEN="#00875A", WHITE="#FFFFFF", ROW_A="#EEF3FF", ROW_B="#FFFFFF";
      const TOT="#E8F0FE", SEC="#D4E4FF", GOLD="#FFF3CD", MUTED="#7a8db0";

      const css = `
        body{font-family:Calibri,Arial,sans-serif;font-size:10pt;}
        .brand{background:${NAVY};color:${WHITE};font-weight:700;font-size:12pt;padding:6px 10px;}
        .brand-or{background:${NAVY};color:${ORANGE};font-weight:700;font-size:11pt;padding:6px 10px;}
        .sheet-title{background:${BLUE};color:${WHITE};font-weight:700;font-size:13pt;padding:6px 10px;}
        .gen-date{background:${NAVY};color:rgba(255,255,255,0.7);font-size:9pt;padding:6px 10px;text-align:right;}
        .sec-hdr{background:${SEC};color:${NAVY};font-weight:700;font-size:10pt;padding:5px 10px;border-bottom:2px solid ${BLUE};}
        .col-hdr{background:${BLUE};color:${WHITE};font-weight:700;font-size:9pt;padding:5px 10px;text-align:center;white-space:nowrap;}
        .col-hdr-l{background:${BLUE};color:${WHITE};font-weight:700;font-size:9pt;padding:5px 10px;text-align:left;white-space:nowrap;}
        .lbl{background:${ROW_A};color:#374868;font-weight:600;font-size:10pt;padding:4px 10px;}
        .val{background:${ROW_B};color:#0D1429;font-size:10pt;padding:4px 10px;}
        .cell-a{background:${ROW_A};color:#0D1429;font-size:10pt;padding:4px 10px;}
        .cell-b{background:${ROW_B};color:#0D1429;font-size:10pt;padding:4px 10px;}
        .num-a{background:${ROW_A};color:${LTBLUE};font-size:10pt;padding:4px 10px;text-align:right;font-family:Consolas,monospace;}
        .num-b{background:${ROW_B};color:${LTBLUE};font-size:10pt;padding:4px 10px;text-align:right;font-family:Consolas,monospace;}
        .ai-a{background:${ROW_A};color:${GREEN};font-weight:700;font-size:10pt;padding:4px 10px;text-align:right;font-family:Consolas,monospace;}
        .ai-b{background:${ROW_B};color:${GREEN};font-weight:700;font-size:10pt;padding:4px 10px;text-align:right;font-family:Consolas,monospace;}
        .tot{background:${TOT};color:${NAVY};font-weight:700;font-size:10pt;padding:5px 10px;text-align:right;border-top:2px solid ${BLUE};border-bottom:2px solid ${BLUE};font-family:Consolas,monospace;}
        .tot-l{background:${TOT};color:${NAVY};font-weight:700;font-size:10pt;padding:5px 10px;border-top:2px solid ${BLUE};border-bottom:2px solid ${BLUE};}
        .grand{background:${NAVY};color:${ORANGE};font-weight:800;font-size:12pt;padding:6px 10px;text-align:right;font-family:Consolas,monospace;}
        .grand-l{background:${NAVY};color:${WHITE};font-weight:800;font-size:11pt;padding:6px 10px;}
        table{border-collapse:collapse;width:100%;margin-bottom:12pt;}
        td,th{border:1px solid #C8D8EE;}
        .blank{background:${NAVY};padding:6px 10px;}
      `;

      const b = (v) => v??(""); // safe value
      const n = (v) => (typeof v==="number"?v.toFixed(2):(v??"0.00")); // number format

      // Brand header row builder
      const brandRow = (sheetName, colCount) => {
        const cols = Array(colCount).fill(`<td class="blank"></td>`);
        cols[0] = `<td class="brand">COGNIZANT</td>`;
        cols[1] = `<td class="brand">Technology Solutions</td>`;
        cols[2] = `<td class="brand-or">Pega Estimator v1.0</td>`;
        cols[3] = `<td class="sheet-title">${sheetName}</td>`;
        cols[colCount-1] = `<td class="gen-date">Generated: ${genDate}</td>`;
        return `<tr>${cols.join("")}</tr>`;
      };
      const secRow = (label, colCount) =>
        `<tr><td class="sec-hdr" colspan="${colCount}">${label}</td></tr>`;
      const colHdrRow = (hdrs) =>
        `<tr>${hdrs.map((h,i)=>`<th class="${i===0?"col-hdr-l":"col-hdr"}">${h}</th>`).join("")}</tr>`;
      const dataRow = (cells, even, aiCols=[]) =>
        `<tr>${cells.map((v,i)=>{
          const isNum=typeof v==="number"; const isAI=aiCols.includes(i);
          const cls=isAI?(even?"ai-a":"ai-b"):isNum?(even?"num-a":"num-b"):(even?"cell-a":"cell-b");
          return `<td class="${cls}">${isNum||isAI?n(v):b(v)}</td>`;
        }).join("")}</tr>`;
      const totRow = (cells) =>
        `<tr>${cells.map((v,i)=>{
          const isNum=typeof v==="number";
          return `<td class="${i===0?"tot-l":"tot"}">${isNum?n(v):b(v)}</td>`;
        }).join("")}</tr>`;
      const grandRow = (label, value) =>
        `<tr><td class="grand-l">${label}</td><td class="grand">${n(value)}</td></tr>`;
      const lRow = (label, value, even) =>
        `<tr><td class="lbl">${label}</td><td class="${even?"cell-a":"cell-b"}">${b(value)}</td></tr>`;

      // ── Sheet 1: Project Dashboard ─────────────────────────────────────────
      let pdHtml = `<table>${brandRow("Project Dashboard",5)}`;
      pdHtml += `<tr><td colspan="5" class="blank"></td></tr>`;
      pdHtml += secRow("CUSTOMER & ENGAGEMENT DETAILS",5);
      [["Customer Name",project?.customerName],["Application",project?.applicationName],
       ["Estimation Owner",project?.estimationOwner],["Engagement Type",project?.engagementType],
       ["Delivery Region",project?.deliveryRegion],["Start Date",project?.startDate],["End Date",project?.endDate]
      ].forEach(([l,v],i)=>{ pdHtml+=`<tr><td class="lbl">${l}</td><td class="${i%2===0?"cell-a":"cell-b"}">${b(v)}</td><td colspan="3" class="${i%2===0?"cell-a":"cell-b"}"></td></tr>`; });

      pdHtml += `<tr><td colspan="5" class="blank"></td></tr>`;
      pdHtml += secRow("PEGA PLATFORM CONFIGURATION",5);
      [["Pega Version",project?.pegaVersion],["Archetype",project?.archetype],
       ["Sizing Type",project?.sizingType],["Sprint Duration",project?.sprintDuration],
       ["# Sprints",project?.numSprints],["Blueprint Usage",project?.blueprintUsage],
       ["Autopilot Usage",project?.autopilotUsage],["AI Tool Usage",project?.aiToolUsage]
      ].forEach(([l,v],i)=>{ pdHtml+=`<tr><td class="lbl">${l}</td><td class="${i%2===0?"cell-a":"cell-b"}">${b(v)}</td><td colspan="3" class="${i%2===0?"cell-a":"cell-b"}"></td></tr>`; });

      pdHtml += `<tr><td colspan="6" class="blank"></td></tr>`;
      pdHtml += secRow("BASE EFFORTS (FROM ESTIMATION TABS)",6);
      pdHtml += colHdrRow(["Effort Category","Gen AI Total (hrs)","Contingency %","Contingency Hrs","Grand Total (hrs)","Base Total (hrs)"]);
      baseEffortRows.forEach((r,i)=>{ pdHtml+=dataRow([r.label,+r.genAI,`${r.ctgPct}%`,+r.ctgHrs,+r.grand,+r.base],i%2===0); });
      pdHtml+=totRow(["TOTAL FOR WORK ACTIVITIES",+baseTotal_exp.genAI,`${baseTotal_exp.ctgPct}%`,+baseTotal_exp.ctgHrs,+baseTotal_exp.grand,+baseTotal_exp.base]);

      pdHtml += `<tr><td colspan="5" class="blank"></td></tr>`;
      pdHtml += secRow("SDLC PHASE BREAKDOWN",5);
      pdHtml += colHdrRow(["SDLC Phase","Split %","Effort Hours","",""]);
      sdlcWithHrs.forEach((p,i)=>{ pdHtml+=dataRow([p.phase,`${p.split}%`,+p.hrs,"",""],i%2===0); });
      pdHtml+=totRow(["TOTAL SDLC","",(sdlcWithHrs.reduce((s,p)=>s+(parseFloat(p.split)||0),0)).toFixed(1)+"%",+sdlcHrsTotal,"",""]);

      pdHtml += `<tr><td colspan="5" class="blank"></td></tr>`;
      pdHtml += secRow("ADD-ONS & GRAND TOTAL",5);
      pdHtml += colHdrRow(["Add-On Item","Type / Input","Effort Hrs","",""]);
      addOnRows.forEach((r,i)=>{ pdHtml+=dataRow([r.label, r.readOnly?"auto":`${r.value} ${r.unit}`,+r.hrs,"",""],i%2===0); });
      pdHtml+=totRow(["Sum Add-Ons","",+sumAddOns,"",""]);
      pdHtml+=grandRow("TOTAL EFFORTS",+totalEff);
      pdHtml+=dataRow([`P-Days (${hpd}h/day)`,"",+totalDaysPD.toFixed(1),"",""],false);
      pdHtml+=dataRow(["P-Months","",+totalMo.toFixed(2),"",""],true);
      pdHtml+=dataRow(["Avg AI Factor","",`${avgAIFact.toFixed(1)}%`,"",""],false);
      pdHtml += `</table>`;

      // ── Sheet 2: Sprint Prepare ────────────────────────────────────────────
      let spHtml = `<table>${brandRow("Sprint-Initiate Details",7)}`;
      spHtml += secRow("SPRINT-INITIATE DETAILS",7);
      spHtml += colHdrRow(["Release Tag","ID","Task Name","Task Type","In Scope?","Est. Hours","AI Hours"]);
      let spTE=0, spTA=0;
      sprintRows.forEach((row,i)=>{
        if(row.taskType==="- SECTION HEADER -"){ spHtml+=secRow(row.taskName,7); return; }
        const{ai}=sprintAIHrs(row,cfg,project.archetype);
        const est=parseFloat(row.estimatedHrs)||0;
        if(row.inScope==="Yes"){spTE+=est;spTA+=ai;}
        spHtml+=dataRow([row.releaseTag||"",i+1,row.taskName||"",row.taskType||"",row.inScope||"",+est.toFixed(2),row.genAITool?+ai.toFixed(2):+est.toFixed(2)],i%2===0,[6]);
      });
      spHtml+=totRow(["","","TOTALS (In-Scope)","","",+spTE.toFixed(2),+spTA.toFixed(2)]);
      spHtml+=`</table>`;

      // ── Sheet 3: Case Features ─────────────────────────────────────────────
      let cfHtml = `<table>${brandRow("Case Type & Feature Details",16)}`;
      cfHtml += secRow("CASE TYPE & FEATURE DETAILS",16);
      cfHtml += colHdrRow(["Release","Sprint","ID","Case / Feature / Stage / Epic / Story","Item Maturity","Item Type","Complexity","Web","Call Center","Mobile","Other","Design Hrs","Build Hrs","Test Hrs","Subtotal Hrs","AI Hrs"]);
      let cfD=0,cfB=0,cfT=0,cfS=0,cfA=0;
      caseRows.forEach((row,i)=>{
        const c=calcCaseHrs(row,cfg,project.archetype);cfD+=c.design;cfB+=c.build;cfT+=c.test;cfS+=c.subtotal;cfA+=c.totalAI;
        cfHtml+=dataRow([row.releaseTag||"",row.sprintNo||"",i+1,row.name||"",row.itemMaturity||"",row.itemType||"",row.complexity||"",
          row.channels?.Web?1:0,row.channels?.["Call Center"]?1:0,row.channels?.Mobile?1:0,row.channels?.Other?1:0,
          +c.design.toFixed(2),+c.build.toFixed(2),+c.test.toFixed(2),+c.subtotal.toFixed(2),+c.totalAI.toFixed(2)
        ],i%2===0,[15]);
      });
      cfHtml+=totRow(["","","","TOTALS","","","","","","","",+cfD.toFixed(2),+cfB.toFixed(2),+cfT.toFixed(2),+cfS.toFixed(2),+cfA.toFixed(2)]);
      cfHtml+=`</table>`;

      // ── Sheet 4: ReportsCorr ───────────────────────────────────────────────
      let rcHtml = `<table>${brandRow("Reports and Correspondences",14)}`;
      rcHtml += secRow("REPORTS AND CORRESPONDENCES",14);
      rcHtml += colHdrRow(["Release","Sprint","ID","Report / Correspondence Name","Type","Business Impact","Complexity","Design Hrs","Build Hrs","Test Hrs","Auto Est Hrs","Hrs Adj","Total Effort","AI Hrs"]);
      let rcD=0,rcB=0,rcT=0,rcS=0,rcA=0;
      rptRows.forEach((row,i)=>{
        const c=calcRptHrs(row,cfg,project.archetype);rcD+=c.design;rcB+=c.build;rcT+=c.test;rcS+=c.subtotal;rcA+=c.totalAI;
        rcHtml+=dataRow([row.releaseTag||"",row.sprintTag||"",i+1,row.name||"",row.type||"",row.businessImpact||"",row.complexity||"",
          +c.design.toFixed(2),+c.build.toFixed(2),+c.test.toFixed(2),+c.subtotal.toFixed(2),+(parseFloat(row.hrsAdjustment)||0).toFixed(2),+c.subtotal.toFixed(2),+c.totalAI.toFixed(2)
        ],i%2===0,[13]);
      });
      rcHtml+=totRow(["","","","TOTALS","","","",+rcD.toFixed(2),+rcB.toFixed(2),+rcT.toFixed(2),+rcS.toFixed(2),"",+rcS.toFixed(2),+rcA.toFixed(2)]);
      rcHtml+=`</table>`;

      // ── Sheet 5: Interfaces ────────────────────────────────────────────────
      let ifHtml = `<table>${brandRow("Interfaces",16)}`;
      ifHtml += secRow("INTERFACES",16);
      ifHtml += colHdrRow(["Release","Sprint","ID","Interface Name","Type","System","Complexity","Data Source","# Exch","Design Hrs","Build Hrs","Test Hrs","Subtotal","Auto Est Hrs","Hrs Adj","AI Hrs"]);
      let ifD=0,ifB=0,ifT=0,ifS=0,ifA=0;
      intRows.forEach((row,i)=>{
        const c=calcIntHrs(row,cfg,project.archetype);ifD+=c.design;ifB+=c.build;ifT+=c.test;ifS+=c.subtotal;ifA+=c.totalAI;
        ifHtml+=dataRow([row.releaseTag||"",row.sprintTag||"",i+1,row.interfaceName||"",row.type||"",row.system||"",
          row.complexity||"",row.dataSourceExists||"",+(parseFloat(row.numInterchanges)||1),
          +c.design.toFixed(2),+c.build.toFixed(2),+c.test.toFixed(2),+c.subtotal.toFixed(2),+c.subtotal.toFixed(2),+(parseFloat(row.hrsAdjustment)||0).toFixed(2),+c.totalAI.toFixed(2)
        ],i%2===0,[15]);
      });
      ifHtml+=totRow(["","","","TOTALS","","","","","",+ifD.toFixed(2),+ifB.toFixed(2),+ifT.toFixed(2),+ifS.toFixed(2),+ifS.toFixed(2),"",+ifA.toFixed(2)]);
      ifHtml+=`</table>`;

      // ── Build multi-sheet HTML workbook ────────────────────────────────────
      const xlsHtml = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head>
  <meta charset="UTF-8">
  <style>${css}</style>
  <!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets>
    <x:ExcelWorksheet><x:Name>Project Dashboard</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet>
    <x:ExcelWorksheet><x:Name>Sprint Prepare</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet>
    <x:ExcelWorksheet><x:Name>Case Features</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet>
    <x:ExcelWorksheet><x:Name>ReportsCorr</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet>
    <x:ExcelWorksheet><x:Name>Interfaces</x:Name><x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet>
  </x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]-->
</head>
<body>
  <div style="mso-data-placement:same-cell;">
    ${pdHtml}
    <br style="mso-ignore:vglayout" clear="all">
  </div>
  <div style="mso-data-placement:same-cell;" class="Section2">
    ${spHtml}
    <br style="mso-ignore:vglayout" clear="all">
  </div>
  <div style="mso-data-placement:same-cell;" class="Section3">
    ${cfHtml}
    <br style="mso-ignore:vglayout" clear="all">
  </div>
  <div style="mso-data-placement:same-cell;" class="Section4">
    ${rcHtml}
    <br style="mso-ignore:vglayout" clear="all">
  </div>
  <div style="mso-data-placement:same-cell;" class="Section5">
    ${ifHtml}
  </div>
</body></html>`;

      // Download as .xls (HTML format -- Excel opens natively with full styling)
      const blob = new Blob([xlsHtml], { type:"application/vnd.ms-excel;charset=utf-8" });
      const url  = URL.createObjectURL(blob);
      const a    = document.createElement("a");
      a.href = url;
      a.download = `${fileName}.xls`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(()=>URL.revokeObjectURL(url), 5000);

      setDone("xlsx");
    } catch(e) {
      console.error(e); setErrMsg("Export failed: "+e.message);
    }
    setExporting(null);
  };

  const exportPDF = () => {
    setExporting("pdf");
    setErrMsg("");
    buildAndOpenPDF(snapshot, fileName, estimTitle, genDate, setDone, setErrMsg, setExporting);
  };

  return (
    <Overlay onClose={onClose}>
      <ModalShell title="Export Estimation" icon="📤" onClose={onClose} width={540}>
        <div style={{ padding:"22px 24px" }}>

          {/* Header */}
          <div style={{ marginBottom:18 }}>
            <div style={{ color:C.text, fontWeight:700, fontSize:14, marginBottom:4 }}>{estimTitle}</div>
            <div style={{ color:C.muted, fontSize:11 }}>Choose export format -- Cognizant branding included in both outputs.</div>
          </div>

          <div style={{ display:"flex", flexDirection:"column", gap:12 }}>
            {/* PDF card */}
            <div style={{ display:"flex", alignItems:"center", gap:16, background:dark?"#060e28":`linear-gradient(135deg,#f0f5ff,#e8f0fe)`, border:`1.5px solid ${C.blue}30`, borderRadius:12, padding:"16px 18px", boxShadow:`0 2px 12px ${BRAND.blue}12` }}>
              <div style={{ width:52, height:52, borderRadius:10, background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:26, flexShrink:0, boxShadow:`0 3px 10px ${BRAND.blue}40` }}>📄</div>
              <div style={{ flex:1 }}>
                <div style={{ color:C.text, fontWeight:700, fontSize:13, marginBottom:3 }}>Export as PDF</div>
                <div style={{ color:C.muted, fontSize:11, lineHeight:1.5 }}>Opens a fully branded report with Cognizant logo, all 5 sections, SDLC breakdown, and effort totals. Print or save as PDF from the browser.</div>
              </div>
              <button onClick={exportPDF} disabled={!!exporting}
                style={{ background:exporting?"#ccc":`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`, border:"none", color:"#fff", borderRadius:8, padding:"10px 20px", fontSize:12, fontWeight:700, cursor:exporting?"not-allowed":"pointer", whiteSpace:"nowrap", boxShadow:`0 3px 12px ${BRAND.blue}40`, flexShrink:0 }}>
                {exporting==="pdf" ? "⏳ Opening..." : "📄 Export PDF"}
              </button>
            </div>

            {/* XLSX card */}
            <div style={{ display:"flex", alignItems:"center", gap:16, background:dark?"#061a12":`linear-gradient(135deg,#f0fff8,#e8f8f0)`, border:`1.5px solid #00875A30`, borderRadius:12, padding:"16px 18px", boxShadow:`0 2px 12px #00875A12` }}>
              <div style={{ width:52, height:52, borderRadius:10, background:`linear-gradient(135deg,#00875A,#059669)`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:26, flexShrink:0, boxShadow:`0 3px 10px #00875A40` }}>📊</div>
              <div style={{ flex:1 }}>
                <div style={{ color:C.text, fontWeight:700, fontSize:13, marginBottom:3 }}>Export as Excel (.xlsx)</div>
                <div style={{ color:C.muted, fontSize:11, lineHeight:1.5 }}>5 colour-coded sheets: <em>Project Dashboard, Sprint Prepare, Case Features, ReportsCorr, Interfaces</em>. Cognizant branding in row 1, styled headers, alternating rows.</div>
              </div>
              <button onClick={exportXLSX} disabled={!!exporting}
                style={{ background:exporting?"#ccc":"linear-gradient(135deg,#00875A,#059669)", border:"none", color:"#fff", borderRadius:8, padding:"10px 20px", fontSize:12, fontWeight:700, cursor:exporting?"not-allowed":"pointer", whiteSpace:"nowrap", boxShadow:`0 3px 12px #00875A40`, flexShrink:0 }}>
                {exporting==="xlsx" ? "⏳ Building..." : "📊 Export XLSX"}
              </button>
            </div>
          </div>

          {errMsg && (
            <div style={{ marginTop:14, background:C.red+"15", border:`1px solid ${C.red}35`, borderRadius:8, padding:"10px 14px", color:C.red, fontSize:12, fontWeight:500, display:"flex", gap:8, alignItems:"flex-start" }}>
              <span style={{ flexShrink:0 }}>⚠️</span><span>{errMsg}</span>
            </div>
          )}
          {done && !errMsg && (
            <div style={{ marginTop:14, background:"#e8f8f0", border:"1px solid #a3e0c0", borderRadius:8, padding:"10px 14px", color:"#00875A", fontSize:12, fontWeight:600, display:"flex", gap:8, alignItems:"center" }}>
              <span>✓</span>
              <span>{done==="pdf" ? "Report opened -- use 🖨 Print → Save as PDF in the new tab" : "Excel downloaded with 5 colour-coded sheets and Cognizant branding"}</span>
            </div>
          )}

          <div style={{ display:"flex", justifyContent:"flex-end", marginTop:20, paddingTop:14, borderTop:`1px solid ${C.border}` }}>
            <button onClick={onClose} style={{ background:C.surf2, border:`1px solid ${C.border}`, color:C.text, borderRadius:7, padding:"8px 20px", fontSize:12, cursor:"pointer" }}>Close</button>
          </div>
        </div>
      </ModalShell>
    </Overlay>
  );
}


// ── Shared modal primitives ───────────────────────────────────────────────────
function Overlay({ children, onClose }) {
  return (
    <div onClick={e => e.target===e.currentTarget && onClose()}
      style={{ position:"fixed",inset:0,background:"rgba(0,0,0,0.55)",zIndex:600,display:"flex",alignItems:"center",justifyContent:"center",padding:20,backdropFilter:"blur(2px)" }}>
      {children}
    </div>
  );
}
function ModalShell({ title, icon, onClose, width=520, children }) {
  const { C, dark } = useTheme();
  return (
    <div style={{ background:C.surf, borderRadius:14, border:`1px solid ${C.border}`, width:"100%", maxWidth:width, maxHeight:"90vh", overflow:"auto",
      boxShadow:"0 24px 60px rgba(0,0,0,0.22), 0 0 0 1px rgba(0,51,160,0.08)", animation:"fadeIn 0.15s ease" }}>
      <div style={{ padding:"14px 20px", borderBottom:`1px solid ${C.border}`, display:"flex", alignItems:"center", justifyContent:"space-between", background:C.hdr, borderRadius:"14px 14px 0 0" }}>
        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
          <div style={{ width:32, height:32, borderRadius:8, background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`, display:"flex", alignItems:"center", justifyContent:"center", fontSize:16 }}>{icon}</div>
          <span style={{ color:C.text, fontWeight:700, fontSize:14 }}>{title}</span>
        </div>
        <button onClick={onClose} style={{ background:"none",border:"none",color:C.muted,fontSize:20,cursor:"pointer",lineHeight:1 }}>×</button>
      </div>
      {children}
    </div>
  );
}
function ModalBtn({ label, onClick, primary, ghost, disabled, color }) {
  const { C, dark } = useTheme();
  const bg = disabled ? C.muted+"44" : primary ? (color||`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`) : ghost ? "transparent" : C.surf2;
  const col = disabled ? C.muted : primary ? "#fff" : C.text;
  const bdr = ghost ? `1px solid ${C.border}` : primary ? "none" : `1px solid ${C.border}`;
  return (
    <button onClick={disabled ? undefined : onClick} style={{ background:bg, border:bdr, color:col, borderRadius:7, padding:"8px 18px", fontSize:12, fontWeight:primary?700:500, cursor:disabled?"not-allowed":"pointer", whiteSpace:"nowrap" }}>
      {label}
    </button>
  );
}

// ── Header toolbar button ────────────────────────────────────────────────────
function HdrBtn({ icon, label, onClick, title, highlight, color }) {
  const bg = color ? color : highlight ? "rgba(255,102,0,0.25)" : "rgba(255,255,255,0.1)";
  const border = highlight ? `1px solid ${color||"rgba(255,102,0,0.5)"}` : "1px solid rgba(255,255,255,0.15)";
  const col = color ? "#fff" : highlight ? BRAND.orange : "rgba(255,255,255,0.82)";
  return (
    <button onClick={onClick} title={title} style={{ background:bg, border, color:col, borderRadius:6, padding:"5px 10px", fontSize:11, fontWeight:600, cursor:"pointer", display:"flex", alignItems:"center", gap:5, whiteSpace:"nowrap", transition:"all 0.12s" }}>
      <span style={{ fontSize:12 }}>{icon}</span>{label}
    </button>
  );
}

// ─── APP ROOT ─────────────────────────────────────────────────────────────────
const MAIN_TABS = [
  { id:"dashboard",  label:"Dashboard",      icon:"🏠" },
  { id:"project",    label:"Project Dashboard", icon:"📋" },
  { id:"cases",      label:"Case Features",  icon:"⚙️" },
  { id:"interfaces", label:"Interfaces",     icon:"🔗" },
  { id:"reports",    label:"ReportsCorr",    icon:"📊" },
  { id:"sprint",     label:"Sprint Prepare", icon:"🏃" },
  { id:"admin",      label:"Admin Config",   icon:"🔧" },
];

export default function App() {
  const [dark, setDark] = useState(false);
  const C = useMemo(() => makeColors(dark), [dark]);

  // ── Auth state ─────────────────────────────────────────────────────────────
  const [currentUser,   setCurrentUser]   = useState(null);  // null = not logged in
  const [showProfile,   setShowProfile]   = useState(false);
  const [userMenuOpen,  setUserMenuOpen]  = useState(false);
  const userMenuRef = useRef(null);

  const [tab, setTab]           = useState("dashboard");
  const [project, setProject]   = useState({});
  const [caseRows, setCaseRows] = useState([]);
  const [intRows, setIntRows]   = useState([]);
  const [rptRows, setRptRows]   = useState([]);
  const [sprintRows, setSprintRows] = useState(DEFAULT_SPRINT_TASKS.map(t=>({...t})));
  const [cfg, setCfg] = useState({ ...DEFAULT_CONFIG });
  const cfgReady = useRef(false);   // prevents auto-persist firing before startup load completes

  // ── Load persisted admin config on startup ─────────────────────────────────
  useEffect(() => {
    loadAdminCfg().then(saved => {
      if (saved) setCfg(() => ({ ...DEFAULT_CONFIG, ...saved }));
      cfgReady.current = true;  // now safe to auto-persist on future changes
    });
  }, []);

  // ── Auto-persist admin cfg whenever it changes (after startup load) ─────────
  // Use a small debounce so rapid keystrokes don't flood storage
  useEffect(() => {
    if (!cfgReady.current) return;  // skip until startup load has completed
    const t = setTimeout(() => { persistAdminCfg(cfg); }, 600);
    return () => clearTimeout(t);
  }, [cfg]);

  // ── Auto-save current estimation whenever data changes ─────────────────────
  // Debounced 1.5s -- only fires when an estimation is already named/saved
  useEffect(() => {
    if (!currentEstId || !currentEstName) return;
    const t = setTimeout(async () => {
      try {
        await saveEstimation(currentEstId, currentEstName,
          makeSnapshot(project, caseRows, intRows, rptRows, sprintRows, cfg));
        setIsDirty(false);
      } catch {}
    }, 1500);
    return () => clearTimeout(t);
  }, [project, caseRows, intRows, rptRows, sprintRows]);
  const [showBlueprint, setShowBlueprint] = useState(false);
  const [sidebarOpen, setSidebarOpen]     = useState(true);   // collapsible sidebar

  // ── Persistence state ──────────────────────────────────────────────────────
  const [currentEstId,   setCurrentEstId]   = useState(null);   // active save slot ID
  const [currentEstName, setCurrentEstName] = useState(null);   // active save slot name
  const [isDirty,        setIsDirty]        = useState(false);  // unsaved changes flag
  const [showSaveAs,     setShowSaveAs]     = useState(false);
  const [showOpen,       setShowOpen]       = useState(false);
  const [showExport,     setShowExport]     = useState(false);
  const [saveToast,      setSaveToast]      = useState(null);   // { msg, ok }

  // Mark dirty on any data change
  useEffect(() => { setIsDirty(true); }, [project, caseRows, intRows, rptRows, sprintRows]);

  const currentSnapshot = () => makeSnapshot(project, caseRows, intRows, rptRows, sprintRows, cfg);

  const showToast = (msg, ok=true) => {
    setSaveToast({ msg, ok });
    setTimeout(() => setSaveToast(null), 3000);
  };

  // Save (overwrite current slot, or trigger Save As if no slot)
  const handleSave = async () => {
    if (!currentEstId) { setShowSaveAs(true); return; }
    try {
      await saveEstimation(currentEstId, currentEstName, currentSnapshot());
      setIsDirty(false);
      showToast(`Saved "${currentEstName}"`);
    } catch(e) { showToast("Save failed: "+e.message, false); }
  };

  // Save As (new name / new slot)
  const handleSaveAs = async (name) => {
    const id = `est_${Date.now()}`;
    try {
      await saveEstimation(id, name, currentSnapshot());
      setCurrentEstId(id);
      setCurrentEstName(name);
      setIsDirty(false);
      showToast(`Saved as "${name}"`);
    } catch(e) { showToast("Save failed: "+e.message, false); }
  };

  // Open an existing estimation
  const handleOpen = async (id, snap) => {
    if (snap.project)    setProject(snap.project);
    if (snap.caseRows)   setCaseRows(snap.caseRows);
    if (snap.intRows)    setIntRows(snap.intRows);
    if (snap.rptRows)    setRptRows(snap.rptRows);
    if (snap.sprintRows) setSprintRows(snap.sprintRows);

    // Always load the current admin config from storage so that
    // dropdown lists and matrices reflect the latest admin settings,
    // not whatever was frozen in the snapshot at save time.
    const adminCfg = await loadAdminCfg();
    if (adminCfg) {
      // Admin config wins for dropdowns & matrices.
      // Estimation-level overrides (risk %, SDLC splits etc.) come from snap.cfg
      // but admin dropdowns / factors / effort matrices always take precedence.
      const ADMIN_KEYS = [
        "pegaVersions","archetypes","blueprintUsageOpts","autopilotUsageOpts",
        "aiToolUsageOpts","sizingTypes","engagementTypes","deliveryRegions",
        "caseEffortHrs","intHrsPerInterchange","reportHrs",
        "caseSplit","intSplit","rptSplit",
        "caseGenAIFactors","reportGenAIFactors","intGenAIFactorByComplexity",
        "archetypeToolMatrix","hrsPerDay",
      ];
      const adminOverrides = {};
      ADMIN_KEYS.forEach(k => { if (adminCfg[k] !== undefined) adminOverrides[k] = adminCfg[k]; });
      setCfg({ ...DEFAULT_CONFIG, ...(snap.cfg || {}), ...adminOverrides });
    } else if (snap.cfg) {
      setCfg({ ...DEFAULT_CONFIG, ...snap.cfg });
    }

    // Get the saved name from index
    const idx = await listEstimations();
    const entry = idx.find(e => e.id === id);
    const name = entry?.name || snap.project?.customerName || id;
    setCurrentEstId(id);
    setCurrentEstName(name);
    setIsDirty(false);
    setTab("project");   // ← Navigate directly to Project Dashboard
    showToast(`Opened "${name}"`);
  };

  // New (clear everything, go to welcome/new screen)
  const handleNew = () => {
    if (isDirty && currentEstId && !window.confirm("You have unsaved changes. Start a new estimation anyway?")) return;
    setProject({});
    setCaseRows([]);
    setIntRows([]);
    setRptRows([]);
    setSprintRows(DEFAULT_SPRINT_TASKS.map(t=>({...t})));
    // Reload admin config from store so dropdowns reflect latest admin settings
    loadAdminCfg().then(saved => {
      setCfg(saved ? { ...DEFAULT_CONFIG, ...saved } : { ...DEFAULT_CONFIG });
    });
    setCurrentEstId(null);
    setCurrentEstName(null);
    setIsDirty(false);
    setTab("new");
  };

  const resetCfg = () => {
    setCfg({ ...DEFAULT_CONFIG });
    // Also wipe the stored config so defaults reload next session
    persistAdminCfg({}).catch(() => {});
  };

  const handleBlueprintImport = ({ newCases, newInts, newRpts, newSprint }) => {
    if (newCases.length)  setCaseRows(r => [...r, ...newCases]);
    if (newInts.length)   setIntRows(r  => [...r, ...newInts]);
    if (newRpts.length)   setRptRows(r  => [...r, ...newRpts]);
    if (newSprint.length) setSprintRows(r => [...r, ...newSprint]);
    // After importing a blueprint, go to Project tab so user fills in details
    setTab("project");
  };

  const totHrs = useMemo(() => {
    const c  = caseRows.reduce((s,r) => s + calcCaseHrs(r,cfg,project.archetype).subtotal, 0);
    const i  = intRows.reduce((s,r)  => s + calcIntHrs(r,cfg,project.archetype).subtotal,  0);
    const rp = rptRows.reduce((s,r)  => s + calcRptHrs(r,cfg,project.archetype).subtotal,  0);
    const sp = sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -").reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0);
    return c+i+rp+sp;
  }, [caseRows,intRows,rptRows,sprintRows,cfg]);

  // Sidebar project-level metrics derived from persisted project state
  // Sidebar reads the values ProjectTab writes back into project state --
  // guarantees exact parity with the primary pane display.
  const sidebarMetrics = useMemo(() => ({
    totalEff: parseFloat(project._totalEffortHrs) || 0,
    pMonths:  parseFloat(project._totalMonths)    || 0,
  }), [project._totalEffortHrs, project._totalMonths]);

  const sidebarCounts = useMemo(() => ({
    cases:  { n:caseRows.length,  hrs:caseRows.reduce((s,r)=>s+calcCaseHrs(r,cfg,project.archetype).subtotal,0) },
    ints:   { n:intRows.length,   hrs:intRows.reduce((s,r) =>s+calcIntHrs(r,cfg,project.archetype).subtotal, 0) },
    rpts:   { n:rptRows.length,   hrs:rptRows.reduce((s,r) =>s+calcRptHrs(r,cfg,project.archetype).subtotal, 0) },
    sprint: { n:sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -").length,
              hrs:sprintRows.filter(r=>r.inScope==="Yes"&&r.taskType!=="- SECTION HEADER -").reduce((s,r)=>s+(parseFloat(r.estimatedHrs)||0),0) },
  }), [caseRows,intRows,rptRows,sprintRows,cfg]);

  // ── Close user menu when clicking outside ─────────────────────────────────
  useEffect(() => {
    const handler = (e) => {
      if (userMenuRef.current && !userMenuRef.current.contains(e.target))
        setUserMenuOpen(false);
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, []);

  // ── Role helpers ───────────────────────────────────────────────────────────
  const isAdmin = currentUser?.role === "Admin";
  // Tabs visible to current role
  const visibleTabs = MAIN_TABS.filter(t => t.id !== "admin" || isAdmin);

  // ── Login gate — Azure AD SSO or Local auth ────────────────────────────────
  if (!currentUser) {
    return (
      <ThemeCtx.Provider value={{ dark, C }}>
        {isLocalAuth
          ? <LocalSignInScreen onUserResolved={setCurrentUser} />
          : (
            <Suspense fallback={
              <div style={{ minHeight:"100vh", display:"flex", alignItems:"center", justifyContent:"center", background:"#f4f6fb" }}>
                <div style={{ color:"#7a8db0", fontSize:13 }}>Loading sign-in…</div>
              </div>
            }>
              <AzureSignInScreen onUserResolved={setCurrentUser} />
            </Suspense>
          )}
      </ThemeCtx.Provider>
    );
  }

  return (
    <ThemeCtx.Provider value={{ dark, C }}>
      <div style={{ minHeight:"100vh", background:C.bg, fontFamily:"'Inter', 'Segoe UI', sans-serif", color:C.text, transition:"background 0.25s, color 0.25s", display:"flex", flexDirection:"column", overflow:"hidden" }}>
        <style>{`
          @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;500;600&display=swap');
          * { box-sizing:border-box; margin:0; padding:0; }
          html, body { overflow:hidden; height:100%; }
          ::-webkit-scrollbar { width:6px; height:6px; }
          ::-webkit-scrollbar-track { background:transparent; }
          ::-webkit-scrollbar-thumb { background:${dark?"#2a3a5c":"#c0cde0"}; border-radius:3px; }
          ::-webkit-scrollbar-thumb:hover { background:${dark?"#3d5280":"#a0b0cc"}; }
          ::-webkit-scrollbar-corner { background:transparent; }
          input[type=number] { -moz-appearance:textfield; }
          input[type=number]::-webkit-inner-spin-button { -webkit-appearance:none; }
          select option { background:${dark?"#0b1330":"#ffffff"}; color:${dark?"#e8edf8":"#0d1429"}; }
          @keyframes spin { to { transform:rotate(360deg) } }
          @keyframes fadeIn { from{opacity:0;transform:translateY(-6px)} to{opacity:1;transform:translateY(0)} }
          .scrollable-table { overflow-x:auto; overflow-y:visible; -webkit-overflow-scrolling:touch; }
          .scrollable-table::-webkit-scrollbar { height:5px; }
        `}</style>

        {/* ══ HEADER ROW 1 -- Cognizant Branding ═══════════════════════════════ */}
        <div style={{
          background: dark ? "#03061a" : BRAND.navy,
          padding:"0 24px", display:"flex", alignItems:"center", height:48,
          borderBottom:`1px solid ${dark?"#1a2b5a":"rgba(255,255,255,0.12)"}`,
        }}>
          {/* Cognizant wordmark */}
          <div style={{ display:"flex", alignItems:"center", gap:0, paddingRight:20, borderRight:`1px solid rgba(255,255,255,0.18)`, marginRight:20, flexShrink:0 }}>
            <div style={{ position:"relative", width:30, height:30, marginRight:8, flexShrink:0 }}>
              <div style={{ width:30, height:30, borderRadius:"50%", background:`linear-gradient(135deg,${BRAND.blue},${BRAND.ltBlue})`, border:"2px solid rgba(255,255,255,0.3)", display:"flex", alignItems:"center", justifyContent:"center" }}>
                <span style={{ color:"#fff", fontWeight:800, fontSize:14, fontFamily:"'Inter',sans-serif", letterSpacing:"-0.05em" }}>C</span>
              </div>
              <div style={{ position:"absolute", bottom:0, right:0, width:9, height:9, borderRadius:"50%", background:BRAND.orange, border:"2px solid white" }}/>
            </div>
            <div>
              <div style={{ color:"#fff", fontWeight:800, fontSize:12, letterSpacing:"0.06em", textTransform:"uppercase", lineHeight:1.1 }}>Cognizant</div>
              <div style={{ color:"rgba(255,255,255,0.5)", fontWeight:400, fontSize:8, letterSpacing:"0.14em", textTransform:"uppercase" }}>Technology Solutions</div>
            </div>
          </div>
          {/* App identity */}
          <div style={{ display:"flex", alignItems:"center", gap:9 }}>
            <div style={{ width:26, height:26, borderRadius:6, background:`linear-gradient(135deg,${BRAND.orange},#cc5200)`, display:"flex", alignItems:"center", justifyContent:"center", flexShrink:0 }}>
              <span style={{ fontSize:13 }}>⚡</span>
            </div>
            <div>
              <div style={{ color:"#fff", fontWeight:800, fontSize:15, lineHeight:1, letterSpacing:"-0.02em" }}>Pega Estimator</div>
              <div style={{ color:"rgba(255,255,255,0.4)", fontSize:8, letterSpacing:"0.1em", textTransform:"uppercase" }}>Sizing & Estimation Tool</div>
            </div>
            <span style={{ background:"rgba(255,102,0,0.22)", color:BRAND.orange, border:"1px solid rgba(255,102,0,0.38)", borderRadius:4, fontSize:8, padding:"1px 6px", fontWeight:700, letterSpacing:"0.07em", marginLeft:2 }}>v1.0</span>
          </div>
          {/* Dark mode + User icon */}
          <div style={{ marginLeft:"auto", display:"flex", alignItems:"center", gap:10 }}>
            <DarkModeToggle dark={dark} setDark={setDark} />
            {/* User icon */}
            <div ref={userMenuRef} style={{ position:"relative" }}>
              <button
                onClick={() => setUserMenuOpen(o => !o)}
                title={`${currentUser.displayName||currentUser.username} (${currentUser.role})`}
                style={{ display:"flex", alignItems:"center", gap:7,
                  background:"rgba(255,255,255,0.10)", border:"1px solid rgba(255,255,255,0.2)",
                  borderRadius:8, padding:"4px 10px 4px 6px", cursor:"pointer" }}>
                <div style={{ width:26, height:26, borderRadius:"50%", flexShrink:0,
                  background:`linear-gradient(135deg,${BRAND.orange},#cc5200)`,
                  display:"flex", alignItems:"center", justifyContent:"center",
                  color:"#fff", fontWeight:800, fontSize:13 }}>
                  {(currentUser.displayName||currentUser.username).charAt(0).toUpperCase()}
                </div>
                <div style={{ textAlign:"left" }}>
                  <div style={{ color:"#fff", fontSize:11, fontWeight:700, lineHeight:1.2 }}>
                    {currentUser.displayName||currentUser.username}
                  </div>
                  <div style={{ color:"rgba(255,255,255,0.5)", fontSize:9, letterSpacing:"0.05em" }}>
                    {currentUser.role}
                  </div>
                </div>
                <span style={{ color:"rgba(255,255,255,0.4)", fontSize:10, marginLeft:2 }}>▾</span>
              </button>
              {/* Dropdown menu */}
              {userMenuOpen && (
                <div style={{ position:"absolute", top:"calc(100% + 6px)", right:0, zIndex:900,
                  background:C.surf, border:`1px solid ${C.border}`, borderRadius:10,
                  boxShadow:"0 8px 28px rgba(0,0,0,0.18)", minWidth:170, overflow:"hidden" }}>
                  <div style={{ padding:"10px 14px 8px", borderBottom:`1px solid ${C.border}` }}>
                    <div style={{ color:C.text, fontWeight:700, fontSize:13 }}>
                      {currentUser.displayName||currentUser.username}
                    </div>
                    <div style={{ color:C.muted, fontSize:11 }}>@{currentUser.username}</div>
                    <span style={{ background:currentUser.role==="Admin"?C.purple+"18":C.blue+"18",
                      color:currentUser.role==="Admin"?C.purple:C.blue,
                      border:`1px solid ${currentUser.role==="Admin"?C.purple:C.blue}30`,
                      borderRadius:4, fontSize:9, fontWeight:700, padding:"1px 6px" }}>
                      {currentUser.role}
                    </span>
                  </div>
                  <button onClick={() => { setShowProfile(true); setUserMenuOpen(false); }}
                    style={{ width:"100%", background:"none", border:"none", cursor:"pointer",
                      padding:"10px 14px", textAlign:"left", color:C.text, fontSize:12,
                      display:"flex", alignItems:"center", gap:8, borderBottom:`1px solid ${C.border}` }}>
                    <span>👤</span> My Profile
                  </button>
                  <button onClick={() => {
                      if (isLocalAuth) clearLocalToken();
                      setCurrentUser(null);
                      setUserMenuOpen(false);
                    }}
                    style={{ width:"100%", background:"none", border:"none", cursor:"pointer",
                      padding:"10px 14px", textAlign:"left", color:C.red, fontSize:12, fontWeight:600,
                      display:"flex", alignItems:"center", gap:8 }}>
                    <span>🚪</span> Logout
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>

        {/* ══ HEADER ROW 2 -- Actions & Context ════════════════════════════════ */}
        <div style={{
          background: dark ? "#060c22" : "#0d2580",
          padding:"0 24px", display:"flex", alignItems:"center", gap:10, height:42,
          borderBottom:`3px solid ${dark?"#ff6600":"#FF6600"}`,
          position:"sticky", top:0, zIndex:200,
        }}>
          {/* Active estimation breadcrumb */}
          <div style={{ display:"flex", alignItems:"center", gap:8, paddingRight:14, borderRight:"1px solid rgba(255,255,255,0.15)", flexShrink:0 }}>
            {currentEstName ? (
              <>
                <span style={{ color:"rgba(255,255,255,0.4)", fontSize:11 }}>Editing:</span>
                <span style={{ color:"#fff", fontSize:12, fontWeight:700, maxWidth:200, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{currentEstName}</span>
                {isDirty && <span style={{ color:BRAND.orange, fontSize:10, fontWeight:700 }}>●</span>}
              </>
            ) : (
              <span style={{ color:"rgba(255,255,255,0.35)", fontSize:11, fontStyle:"italic" }}>No estimation open</span>
            )}
            {project.customerName && (
              <span style={{ background:"rgba(255,255,255,0.1)", color:"rgba(255,255,255,0.7)", borderRadius:4, fontSize:10, padding:"1px 7px" }}>
                {project.customerName}{project.pegaVersion ? ` · ${project.pegaVersion}` : ""}
              </span>
            )}
          </div>

          {/* Action buttons */}
          <HdrBtn icon="📝" label="New"     onClick={handleNew}              title="New estimation"/>
          <HdrBtn icon="📂" label="Open"    onClick={() => setShowOpen(true)} title="Open saved estimation"/>
          <HdrBtn icon="💾" label={isDirty ? "Save*" : "Save"} onClick={handleSave}
            highlight={isDirty} title="Save (Ctrl+S)"/>
          <HdrBtn icon="📋" label="Save As" onClick={() => setShowSaveAs(true)} title="Save as new estimation"/>
          <div style={{ width:1, height:22, background:"rgba(255,255,255,0.15)", margin:"0 4px" }}/>
          <HdrBtn icon="📤" label="Export"  onClick={() => setShowExport(true)}   title="Export PDF or Excel" color={BRAND.orange}/>
          <HdrBtn icon="📄" label="Upload Blueprint" onClick={() => setShowBlueprint(true)} title="Upload Pega Blueprint" color={BRAND.blue}/>
        </div>

        {/* ── SAVE TOAST ── */}
        {saveToast && (
          <div style={{ position:"fixed", bottom:24, left:"50%", transform:"translateX(-50%)", zIndex:800,
            background: saveToast.ok ? BRAND.green : BRAND.red,
            color:"#fff", borderRadius:8, padding:"10px 22px", fontSize:13, fontWeight:600,
            boxShadow:"0 4px 20px rgba(0,0,0,0.25)", animation:"fadeIn 0.2s ease",
            display:"flex", alignItems:"center", gap:8
          }}>
            <span>{saveToast.ok ? "✓" : "✕"}</span> {saveToast.msg}
          </div>
        )}

        <div style={{ display:"flex", height:"calc(100vh - 90px)", overflow:"hidden" }}>
          {/* ── SIDEBAR ── */}
          <nav style={{
            width: sidebarOpen ? 200 : 52,
            flexShrink: 0,
            overflowY: "auto",
            overflowX: "hidden",
            background: dark ? "#06091e" : "#ffffff",
            borderRight: `1px solid ${C.border}`,
            display: "flex",
            flexDirection: "column",
            gap: 2,
            padding: sidebarOpen ? "10px 8px" : "10px 6px",
            transition: "width 0.22s cubic-bezier(.4,0,.2,1), padding 0.22s",
            position: "relative",
          }}>
            {/* ── Collapse toggle button ── */}
            <button
              onClick={() => setSidebarOpen(o => !o)}
              title={sidebarOpen ? "Collapse sidebar" : "Expand sidebar"}
              style={{
                display:"flex", alignItems:"center", justifyContent: sidebarOpen ? "flex-end" : "center",
                background:"none", border:"none", cursor:"pointer",
                color:C.muted, fontSize:14, padding:"4px 4px 8px",
                marginBottom:2, flexShrink:0,
              }}>
              {sidebarOpen ? "◀" : "▶"}
            </button>

            {/* Nav group label -- only when expanded */}
            {sidebarOpen && (
              <div style={{ color:C.muted, fontSize:9, fontWeight:700, letterSpacing:"0.12em", textTransform:"uppercase", padding:"0 6px 6px", marginBottom:2 }}>Navigation</div>
            )}

            {/* Nav items */}
            {visibleTabs.map(t => {
              const isActive = tab===t.id;
              const isAdmin  = t.id==="admin";
              return (
                <button key={t.id} onClick={()=>setTab(t.id)}
                  title={!sidebarOpen ? t.label : ""}
                  style={{
                    background: isActive ? (dark ? `${BRAND.blue}22` : `${BRAND.blue}10`) : "transparent",
                    border: isActive ? `1px solid ${isAdmin?C.purple:BRAND.blue}22` : "1px solid transparent",
                    borderLeft: isActive ? `3px solid ${isAdmin ? C.purple : BRAND.blue}` : "3px solid transparent",
                    color: isActive ? (isAdmin ? C.purple : (dark ? "#a8c4f8" : BRAND.blue)) : C.muted,
                    borderRadius: sidebarOpen ? "0 7px 7px 0" : 7,
                    padding: sidebarOpen ? "8px 11px 8px 10px" : "9px 0",
                    fontSize:12, fontWeight:isActive?700:500, cursor:"pointer",
                    textAlign: sidebarOpen ? "left" : "center",
                    display:"flex", alignItems:"center",
                    gap: sidebarOpen ? 8 : 0,
                    justifyContent: sidebarOpen ? "flex-start" : "center",
                    transition:"all 0.12s",
                    overflow:"hidden",
                    whiteSpace:"nowrap",
                  }}>
                  <span style={{ fontSize:15, flexShrink:0, width:18, textAlign:"center" }}>{t.icon}</span>
                  {sidebarOpen && (
                    <>
                      <span style={{ flex:1, overflow:"hidden", textOverflow:"ellipsis" }}>{t.label}</span>
                      {isAdmin && <span style={{ background:`${C.purple}20`, color:C.purple, fontSize:8, padding:"1px 5px", borderRadius:4, fontWeight:700, letterSpacing:"0.06em", flexShrink:0 }}>ADMIN</span>}
                    </>
                  )}
                </button>
              );
            })}

            {/* ── Effort Summary ── */}
            <div style={{ marginTop:"auto", paddingTop:10, borderTop:`1px solid ${C.border}` }}>
              {sidebarOpen && (
                <>
                  <div style={{ color:C.muted, fontSize:9, fontWeight:700, letterSpacing:"0.1em", textTransform:"uppercase", padding:"0 4px 5px" }}>Effort Summary</div>
                  {currentEstName && (
                    <div style={{ color:C.blue, fontSize:9, fontWeight:600, padding:"0 4px 6px", whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis", borderBottom:`1px solid ${C.dim}`, marginBottom:4 }}>
                      📋 {currentEstName}
                    </div>
                  )}
                </>
              )}
              {[
                { label:"Total Efforts", short:"E", value: sidebarMetrics.totalEff.toFixed(0)+" h",  color:BRAND.orange  },
                { label:"P-Months",      short:"M", value: sidebarMetrics.pMonths.toFixed(1)+" mo",  color:dark?C.purple:BRAND.purple||"#6B21A8" },
              ].map(s => (
                <div key={s.label}
                  title={!sidebarOpen ? `${s.label}: ${s.value}` : ""}
                  style={{ display:"flex", justifyContent: sidebarOpen ? "space-between" : "center", alignItems:"center", padding: sidebarOpen ? "4px 6px" : "3px 0", fontSize:11 }}>
                  {sidebarOpen
                    ? <><span style={{ color:C.sub, fontSize:11 }}>{s.label}</span>
                        <span style={{ color:s.color, fontFamily:"'JetBrains Mono',monospace", fontWeight:700, fontSize:11 }}>{s.value}</span></>
                    : <span style={{ color:s.color, fontFamily:"'JetBrains Mono',monospace", fontWeight:700, fontSize:10 }}>{s.short}</span>
                  }
                </div>
              ))}
            </div>
          </nav>

          {/* ── MAIN CONTENT ── */}
          <main style={{ flex:1, minWidth:0, overflowY:"auto", overflowX:"hidden", padding:"18px 22px", background:C.bg, transition:"background 0.25s" }}>
            {tab==="dashboard"   && <Dashboard project={project} caseRows={caseRows} intRows={intRows} rptRows={rptRows} sprintRows={sprintRows} cfg={cfg}
                                     onNew={handleNew} onOpenEst={id => { loadEstimation(id).then(snap=>snap&&handleOpen(id,snap)); }}
                                     onShowBlueprint={()=>setShowBlueprint(true)}
                                     currentEstName={currentEstName} isDirty={isDirty}/>}
            {tab==="new"         && <NewEstimationScreen
                                     onStartManual={()=>setTab("project")}
                                     onShowBlueprint={()=>setShowBlueprint(true)}
                                     onNavigate={setTab}/>}
            {tab==="project"     && <ProjectTab project={project} setProject={setProject} cfg={cfg}
                                     caseRows={caseRows} intRows={intRows} rptRows={rptRows} sprintRows={sprintRows}/>}
            {tab==="cases"       && <CaseFeaturesTab rows={caseRows} setRows={setCaseRows} cfg={cfg} archetype={project.archetype}/>}
            {tab==="interfaces"  && <InterfacesTab   rows={intRows}  setRows={setIntRows}  cfg={cfg} archetype={project.archetype}/>}
            {tab==="reports"     && <ReportsCorrTab  rows={rptRows}  setRows={setRptRows}  cfg={cfg} archetype={project.archetype}/>}
            {tab==="sprint"      && <SprintPrepTab   rows={sprintRows} setRows={setSprintRows} cfg={cfg} archetype={project.archetype}/>}
            {tab==="admin"       && <AdminPanel cfg={cfg} setCfg={setCfg} onReset={resetCfg} currentUser={currentUser}/>}
          </main>
        </div>

        {/* Blueprint Modal */}
        {showBlueprint && (
          <BlueprintLoader onImport={handleBlueprintImport} onClose={() => setShowBlueprint(false)}/>
        )}

        {/* Save As Modal */}
        {showSaveAs && (
          <SaveAsModal
            defaultName={currentEstName || (project?.customerName ? `${project.customerName} - ${new Date().toLocaleDateString()}` : "")}
            onSave={handleSaveAs}
            onClose={() => setShowSaveAs(false)}
          />
        )}

        {/* Open Modal */}
        {showOpen && (
          <OpenModal
            onOpen={handleOpen}
            onClose={() => setShowOpen(false)}
          />
        )}

        {/* Export Modal */}
        {showExport && (
          <ExportModal
            snapshot={currentSnapshot()}
            onClose={() => setShowExport(false)}
          />
        )}
        {/* My Profile Modal */}
        {showProfile && (
          <MyProfileModal
            user={currentUser}
            onClose={() => setShowProfile(false)}
            onUpdate={updatedUser => setCurrentUser(updatedUser)}
          />
        )}
      </div>
    </ThemeCtx.Provider>
  );
}
