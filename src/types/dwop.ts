export type DocCategory =
  | 'well_design'
  | 'well_plan'
  | 'bha_bit'
  | 'a4_plot'
  | 'engineering_analysis'
  | 'pre_well_plan'
  | 'collision_magnetic';

export interface UploadedEngineeringDoc {
  id: string;
  name: string;
  category: DocCategory;
  mimeType: string;
  size: number;
  isImage: boolean;
  isPdf: boolean;
  base64Data?: string;
  previewUrl?: string;
  textContent?: string;
  isSnip?: boolean;
  sourceDocName?: string;
  sourcePage?: number;
}

export type UnitSystem = 'api_field' | 'si_metric' | 'mixed_offshore';

export type DeckTheme =
  | 'executive_navy'
  | 'technical_blueprint'
  | 'offshore_charcoal'
  | 'company_template';

export type AudienceMode =
  | 'baker_hughes_dwop'
  | 'full_dwop'
  | 'executive_review'
  | 'directional_bha_focus';

export type TemplateLogoPosition = 'auto' | 'top_right' | 'top_left' | 'bottom_right' | 'none';

export interface TemplateMediaAsset {
  path: string;
  name: string;
  dataUrl: string;
  widthPx: number;
  heightPx: number;
}

export interface TemplateLayoutBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface TemplateLayoutZones {
  titleBox?: TemplateLayoutBox;
  contentBox?: TemplateLayoutBox;
  coverTitleBox?: TemplateLayoutBox;
  titleColor?: string;
  coverTextColor?: string;
  sectionTextColor?: string;
  isDarkCover?: boolean;
  isDarkSection?: boolean;
  isDarkContent?: boolean;
  hasNativeMasterLogo?: boolean;
  hasNativeHeaderBanner?: boolean;
  hasNativeFooterBanner?: boolean;
  headerClearY?: number;
  footerClearY?: number;
}

export interface CompanyPptxTemplate {
  fileName: string;
  uploadedAt: string;
  slideWidthIn: number;
  slideHeightIn: number;
  colors: {
    dk1: string;
    lt1: string;
    dk2: string;
    lt2: string;
    accent1: string;
    accent2: string;
    accent3: string;
    accent4: string;
    coverBg: string;
    contentBg: string;
    headerBarBg: string;
  };
  fonts: {
    heading: string;
    body: string;
  };
  parserVersion?: number;
  rawTemplateBase64?: string;
  layoutSelection?: {
    coverLayoutPath?: string;
    sectionLayoutPath?: string;
    contentLayoutPath?: string;
    closingLayoutPath?: string;
    copySlide1ChromeToContent?: boolean;
  };
  coverBackgroundDataUrl?: string;
  contentBackgroundDataUrl?: string;
  coverBackdropDataUrl?: string;
  sectionBackdropDataUrl?: string;
  contentBackdropDataUrl?: string;
  closingBackdropDataUrl?: string;
  layoutZones?: TemplateLayoutZones;
  logoDataUrl?: string;
  logoPlacement?: { x: number; y: number; w: number; h: number };
  logoPositionMode: TemplateLogoPosition;
  footerText?: string;
  extractedMedia: TemplateMediaAsset[];
}

export interface DwopProjectSettings {
  wellName: string;
  fieldBlock: string;
  operator: string;
  rigName: string;
  wellType: string;
  unitSystem: UnitSystem;
  audience: AudienceMode;
  theme: DeckTheme;
  footerClassification: string;
  wellPlanSummary?: string;
  additionalEngineerNotes: string;
  companyTemplate?: CompanyPptxTemplate | null;
}

export type SlideLayoutType =
  | 'title'
  | 'doc_control'
  | 'agenda'
  | 'approach_grid'
  | 'executive_risks'
  | 'casing_schematic'
  | 'directional_a4'
  | 'anti_collision_mag'
  | 'acr_clearance'
  | 'ppfg_mud_window'
  | 'section_divider'
  | 'section_operations'
  | 'bha_run_plan'
  | 'bha_params_offsets'
  | 'bha_hydraulics'
  | 'section_risk_assessment'
  | 'torque_drag'
  | 'fluids_stability'
  | 'cement_well_control'
  | 'time_depth_contingencies'
  | 'mobilization_plan'
  | 'actions_raci'
  | 'closing';

export interface SlideMetric {
  label: string;
  value: string;
  unit?: string;
  status?: 'nominal' | 'caution' | 'critical';
}

export interface SlideBulletGroup {
  heading: string;
  points: string[];
}

export interface SlideTable {
  title?: string;
  headers: string[];
  rows: string[][];
}

export interface ChartSeriesPoint {
  x: string;
  y: number;
}

export interface ChartSeries {
  name: string;
  points: ChartSeriesPoint[];
}

export interface SlideChartData {
  type: 'time_depth' | 'mud_window' | 'hookload';
  title: string;
  xLabel: string;
  yLabel: string;
  series: ChartSeries[];
}

export interface ApproachGridItem {
  category: string;
  detail: string;
}

export interface MobilizationStepItem {
  step: string;
  sublabel?: string;
}

export interface DwopSlide {
  id: string;
  slideNumber: number;
  sectionKicker: string;
  title: string;
  layout: SlideLayoutType;
  keyTakeaway: string;
  bulletGroups: SlideBulletGroup[];
  metrics: SlideMetric[];
  table?: SlideTable;
  secondaryTable?: SlideTable;
  tertiaryTable?: SlideTable;
  approachItems?: ApproachGridItem[];
  mobilizationSteps?: MobilizationStepItem[];
  chartData?: SlideChartData;
  visualAssetId?: string;
  visualCaption?: string;
  speakerNotes: string;
}

export interface EngineeringAuditFlag {
  severity: 'critical' | 'warning' | 'info';
  discipline: string;
  finding: string;
  recommendation: string;
}

export interface DwopMetadata {
  wellName: string;
  fieldBlock: string;
  rigName: string;
  operator: string;
  spudDate: string;
  targetTD: string;
  waterDepthOrElevation: string;
  wellType: string;
  unitSystem: string;
}

export interface DwopPresentation {
  wellTitle: string;
  subtitle: string;
  metadata: DwopMetadata;
  engineeringAuditFlags: EngineeringAuditFlag[];
  slides: DwopSlide[];
}

export type DwopStatus = 'draft' | 'in_review' | 'approved' | 'archived';

export interface RegisterVisualAsset {
  id: string;
  name: string;
  category: DocCategory;
  mimeType: string;
  previewUrl?: string;
  isSnip?: boolean;
  sourceDocName?: string;
  sourcePage?: number;
}

export interface DwopRegisterEntry {
  id: string;
  createdAt: string;
  updatedAt: string;
  status: DwopStatus;
  wellName: string;
  operator: string;
  fieldBlock: string;
  rigName: string;
  wellType: string;
  targetTD: string;
  audience: AudienceMode;
  unitSystem: UnitSystem;
  theme: DeckTheme;
  footerClassification: string;
  slideCount: number;
  criticalFlagsCount: number;
  warningFlagsCount: number;
  sourceDocNames: string[];
  presentation: DwopPresentation;
  visualAssets: RegisterVisualAsset[];
}

export const DOC_CATEGORY_META: Record<
  DocCategory,
  { label: string; shortLabel: string; examples: string; acceptedHint: string }
> = {
  well_design: {
    label: 'Well Design & Casing',
    shortLabel: 'Design Files',
    examples: 'Casing schematic, StressCheck/WellCat, Wellhead/BOP, Hole section depths',
    acceptedHint: 'PDF, PNG, JPG, CSV, TXT, XML',
  },
  well_plan: {
    label: 'Well Plan',
    shortLabel: 'Well Plan',
    examples: 'Directional well plan, survey stations, KOP/build/turn schedule, Compass/Landmark plan',
    acceptedHint: 'PDF, CSV, TXT, LAS, XML',
  },
  bha_bit: {
    label: 'BHA Run Plans & Bits',
    shortLabel: 'BHAs & Bits',
    examples: 'Run Plan Simulations (PDM/AutoTrak/OnTrak/LithoTrak), Sensor Offsets, Bit TFA',
    acceptedHint: 'PDF, PNG, JPG, CSV, TXT',
  },
  a4_plot: {
    label: 'A4 Directional Plot & Plan',
    shortLabel: 'A4 Plot',
    examples: 'A4 trajectory plot (Vertical Section & Plan), Well Profile Data, Survey tables',
    acceptedHint: 'PDF, PNG, JPG, CSV, LAS',
  },
  engineering_analysis: {
    label: 'Engineering Analysis',
    shortLabel: 'Eng. Analysis',
    examples: 'Torque & Drag (Broomstick), Hydraulics/ECD, PPFG, Vibration & Risk Matrix',
    acceptedHint: 'PDF, CSV, TXT, JSON, HTML',
  },
  pre_well_plan: {
    label: 'Pre-Well Plan & Mobilization',
    shortLabel: 'Pre-Well Plan',
    examples: 'Basis of Design, Drilling Program, Equipment Mobilization & Lessons Learned',
    acceptedHint: 'PDF, TXT, MD, CSV, HTML',
  },
  collision_magnetic: {
    label: 'ACR & Magnetic Reports',
    shortLabel: 'ACR & Mag',
    examples: 'Anti-Collision Reports (SPE WPTS / BH rules), Magnetic Interference, Spider Plot',
    acceptedHint: 'PDF, PNG, CSV, TXT, XML, HTML',
  },
};
