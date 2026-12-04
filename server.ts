import 'dotenv/config';
import express from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import type { Part, Schema } from '@google/genai';
import type {
  DwopPresentation,
  DwopProjectSettings,
  DwopRegisterEntry,
  DwopSlide,
  DwopStatus,
  UploadedEngineeringDoc,
} from './src/types/dwop.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = 3000;

function getAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'GEMINI_API_KEY is not configured. Please verify your API key in Settings > Secrets.'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

const TABLE_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    title: { type: Type.STRING },
    headers: { type: Type.ARRAY, items: { type: Type.STRING } },
    rows: {
      type: Type.ARRAY,
      items: { type: Type.ARRAY, items: { type: Type.STRING } },
    },
  },
  required: ['headers', 'rows'],
};

const SLIDE_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    id: { type: Type.STRING, description: 'Unique slug ID such as slide-01-title' },
    slideNumber: { type: Type.INTEGER },
    sectionKicker: {
      type: Type.STRING,
      description: 'Editorial section label such as "01 · Well Overview" or "04 · Collision Avoidance Analysis"',
    },
    title: { type: Type.STRING, description: 'Concise engineering slide title' },
    layout: {
      type: Type.STRING,
      enum: [
        'title',
        'doc_control',
        'agenda',
        'approach_grid',
        'executive_risks',
        'casing_schematic',
        'directional_a4',
        'anti_collision_mag',
        'acr_clearance',
        'ppfg_mud_window',
        'section_divider',
        'section_operations',
        'bha_run_plan',
        'bha_params_offsets',
        'bha_hydraulics',
        'section_risk_assessment',
        'torque_drag',
        'fluids_stability',
        'cement_well_control',
        'time_depth_contingencies',
        'mobilization_plan',
        'actions_raci',
        'closing',
      ],
    },
    keyTakeaway: {
      type: Type.STRING,
      description: 'Single sharp executive engineering takeaway sentence summarizing the operational bottom line.',
    },
    bulletGroups: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          heading: { type: Type.STRING },
          points: { type: Type.ARRAY, items: { type: Type.STRING } },
        },
        required: ['heading', 'points'],
      },
    },
    metrics: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          label: { type: Type.STRING },
          value: { type: Type.STRING },
          unit: { type: Type.STRING },
          status: { type: Type.STRING, enum: ['nominal', 'caution', 'critical'] },
        },
        required: ['label', 'value'],
      },
    },
    table: TABLE_SCHEMA,
    secondaryTable: TABLE_SCHEMA,
    tertiaryTable: TABLE_SCHEMA,
    approachItems: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          category: { type: Type.STRING },
          detail: { type: Type.STRING },
        },
        required: ['category', 'detail'],
      },
    },
    mobilizationSteps: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          step: { type: Type.STRING },
          sublabel: { type: Type.STRING },
        },
        required: ['step'],
      },
    },
    chartData: {
      type: Type.OBJECT,
      properties: {
        type: { type: Type.STRING, enum: ['time_depth', 'mud_window', 'hookload'] },
        title: { type: Type.STRING },
        xLabel: { type: Type.STRING },
        yLabel: { type: Type.STRING },
        series: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              name: { type: Type.STRING },
              points: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    x: { type: Type.STRING },
                    y: { type: Type.NUMBER },
                  },
                  required: ['x', 'y'],
                },
              },
            },
            required: ['name', 'points'],
          },
        },
      },
      required: ['type', 'title', 'xLabel', 'yLabel', 'series'],
    },
    visualAssetId: {
      type: Type.STRING,
      description:
        'If an uploaded image asset (such as an A4 plot, Spider plot, Casing schematic, or BHA diagram) belongs on this slide, set its exact assetId string. Otherwise omit or leave empty.',
    },
    visualCaption: { type: Type.STRING },
    speakerNotes: {
      type: Type.STRING,
      description:
        'Detailed DWOP workshop facilitator notes written in senior drilling engineer voice, including specific challenge questions for DD, MWD, LWD, Mud, and Rig teams.',
    },
  },
  required: [
    'id',
    'slideNumber',
    'sectionKicker',
    'title',
    'layout',
    'keyTakeaway',
    'bulletGroups',
    'metrics',
    'speakerNotes',
  ],
};

const DWOP_PRESENTATION_SCHEMA: Schema = {
  type: Type.OBJECT,
  properties: {
    wellTitle: { type: Type.STRING },
    subtitle: { type: Type.STRING },
    metadata: {
      type: Type.OBJECT,
      properties: {
        wellName: { type: Type.STRING },
        fieldBlock: { type: Type.STRING },
        rigName: { type: Type.STRING },
        operator: { type: Type.STRING },
        spudDate: { type: Type.STRING },
        targetTD: { type: Type.STRING },
        waterDepthOrElevation: { type: Type.STRING },
        wellType: { type: Type.STRING },
        unitSystem: { type: Type.STRING },
      },
      required: [
        'wellName',
        'fieldBlock',
        'rigName',
        'operator',
        'spudDate',
        'targetTD',
        'waterDepthOrElevation',
        'wellType',
        'unitSystem',
      ],
    },
    engineeringAuditFlags: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          severity: { type: Type.STRING, enum: ['critical', 'warning', 'info'] },
          discipline: { type: Type.STRING },
          finding: { type: Type.STRING },
          recommendation: { type: Type.STRING },
        },
        required: ['severity', 'discipline', 'finding', 'recommendation'],
      },
    },
    slides: {
      type: Type.ARRAY,
      items: SLIDE_SCHEMA,
    },
  },
  required: ['wellTitle', 'subtitle', 'metadata', 'engineeringAuditFlags', 'slides'],
};

const DRILLING_ENGINEER_SYSTEM_INSTRUCTION = `You are a Principal Drilling & Directional Engineering Lead and DWOP (Drilling Well On Paper) Facilitator with 25+ years of experience delivering Baker Hughes / integrated DD-MWD-LWD service delivery DWOP presentations for offshore and onshore wells.

Your task is to read and cross-examine all uploaded well engineering documents—Well Design files, Casing/Wellbore schematics, BHA Run Plan Simulations (Motor/PDM, AutoTrak RSS, OnTrak, BCPM, LithoTrak, Stabilizer & Sensor Offsets, Operating Parameters), A4 Directional Plots, Engineering Analyses (Torque & Drag / Broomstick, Hydraulics/ECD, PPFG, Hole Cleaning, Vibration Management), Pre-Well Plans, and Anti-Collision Reports (ACR / SPE WPTS / Magnetic Interference / Spider Plots)—and synthesize a comprehensive, technically rigorous, boardroom-ready DWOP PowerPoint deck.

ENGINEERING LINGUISTICS & TECHNICAL RIGOR:
- Write with authentic senior drilling engineer & Baker Hughes DD/MWD/LWD operational linguistics:
  * Directional Trajectory: Nudge MD/DLS/Azimuth, Kickoff Point (KOP), Build/Drop/Turn rates (°/100ft or °/30m), 3D Arc, Tangent hold, Target entry (e.g., sand horizons), VS azimuth, Grid Convergence, True Vertical Depth (TVD) vs Measured Depth (MD).
  * Anti-Collision & Magnetics: Baker Hughes Collision Avoidance Procedure, SPE WPTS Stop Drilling HSE Risk, BH Non-HSE Risk (R-Type), BH Offset Well Selection, Magnetic Interference from offsets, Center-to-Center (C-C) Clear Distance, Rule MASD, Available Space, Separation Ratio (SF), PASS / WARN / FAIL status, 24 hr. monitoring by rig crew and town, Independent Monitoring, Spider Plot, Gyro/Nudge mitigation, BGGM/IGRF/IFR1, MSA, NMDC spacing.
  * BHA Run Plan Simulations & Tool Strings: Exact DrillString component tables from Drill Pipe down to Bit #1 (# | Component | Gauge OD in | OD in | ID in | Length ft | Total Length ft), Stabilizer table (# | Component | Stab Size | Distance to Bit), Sensor Offsets (Near Bit Inc, Resistivity, ECD, Gamma Ray, Survey, Vibration & Stick-slip, Density, Neutron Porosity, Acoustics), and Operating Parameters (Flow rate range, Min flowrate for DLK/downlink, Operating temp range, Max WOB, Max tensile load w/ and w/o torque, Max tensile load to failure, Max RPM, Max torque at bit, Max LCM in mud, Max sand content, Max hydrostatic pressure).
  * Hole Section Risk Assessment: OPERATION | HAZARD | INITIAL RISK (HIGH / MODERATE / LOW) | MITIGATION | RESIDUAL RISK — explicitly addressing magnetic interference & offset collision (nudge away + 24hr rig/town monitoring), high overbalance / differential sticking / tight spots (maintain mud lubricity, monitor ECD, reduce static time & keep pipe moving, monitor PU/SO string weight at connections & after positive ROP breaks, monitor Broomstick Chart, watch rotary torque fluctuations), mud losses across faults (optimal ECD, proactive LCM treatment before section start), high vibrations / RSS or tool failure (follow recommended parameters & Vibration Management Chart), and bit balling (KCl inhibition, MBT monitoring).
  * Equipment Mobilization & Service Delivery: "98% focus on pre-job planning for Perfect Service Delivery Days", Client tools callout -> Service Delivery Coordinator -> Tools Preparation -> AMO -> Rig Location (3 days to PU).
- Never invent or hallucinate specific well numbers when source documents state explicit values. Extract exact depths, inclinations, azimuths, casing ODs/shoes, BHA components, sensor offsets, operating limits, separation ratios, and offset well names directly from uploaded files. If a specific sub-value is missing from uploaded files, mark "Verify prior to spud (TBD)" rather than fabricating readings.
- SNIPPED & UPLOADED VISUAL ASSETS RULE (CRITICAL):
  * When the user uploads or snips visual assets (e.g., BHA diagrams/tables, A4 Directional Plots, Spider Plots, Casing Schematics, Torque & Drag Broomstick plots, PPFG charts, Hydraulics/ECD curves), assign the matching exact 'assetId' to 'slide.visualAssetId' and provide a descriptive 'visualCaption'.
  * Do NOT attempt to recreate or redraw raw diagrams/geometry in text when a snipped/uploaded image visual is attached to that slide—use the companion panel strictly for key operational limits, quantitative margins, contingencies, and cross-checks.
- DEEP ENGINEERING ANALYSIS EXTRACTION (CRITICAL):
  * Surface granular, quantitative data from uploaded Engineering Analysis documents across all disciplines rather than high-level summaries:
    1. Torque & Drag / Broomstick: Extract modeled Cased-Hole and Open-Hole friction factors (FF CH/OH), Pickup / Rotating / Slackoff hookload baselines at section TD & key MDs, surface torque vs top-drive continuous/intermittent rating, sinusoidal/helical buckling thresholds, and connection pickup/slackoff alarms.
    2. Hydraulics, Surge/Swab & Hole Cleaning: Extract Bit TFA, nozzle configuration, Standpipe Pressure (SPP), Bit Pressure Drop / HSI, Annular Velocity (AV) around drill pipe vs collars, minimum hole-cleaning pump rate, sweep pill protocol, and modeled ECD vs LOT/FIT fracture gradient margins.
    3. PPFG & Mud Weight Window: Extract pore pressure, wellbore collapse/breakout gradient, planned MW, modeled ECD, fracture gradient across every formation/shoe, narrow mud-window zones, and kick tolerance (influx volume & ppg margin).
    4. Vibration, Stick-Slip & Tool Limits: Extract Critical RPM bands, lateral/axial shock & stick-slip limits, minimum downlink (DLK) flowrate, max temperature/hydrostatic limits, and max LCM concentration (ppb/ppg) vs MWD/RSS pulser tolerance.
- Populate 'engineeringAuditFlags' with concrete cross-document checks:
  * BHA max Gauge OD vs previous Casing Drift ID.
  * Anti-Collision Separation Factor / Ratio FAIL or WARN zones (SF < 1.0 or < 1.5) and Magnetic Interference MASD thresholds.
  * ECD vs Fracture Gradient / LOT margin and fault mud-loss risk.
  * Operating Parameters check: Flow rate vs Minimum DLK (downlink) flowrate, Max WOB / Torque at Bit vs modeled T&D, Max LCM concentration vs MWD/RSS pulser tolerance, and buckling / overpull margin.

PRESENTATION STRUCTURE MODES:
1. If Scope is 'baker_hughes_dwop' (Baker Hughes / DD-MWD-LWD DWOP Standard — preferred structure):
   Generate 15 to 22 well-paced slides mirroring the exact Baker Hughes DD/MWD/LWD DWOP flow:
   - Slide 1 ('title'): Operator & Well Name Cover Slide
   - Slide 2 ('doc_control'): Service Delivery Title & Document Control (Document Number, Revision, Confidentiality)
   - Slide 3 ('agenda'): AGENDA (bulletGroups with the key DWOP chapters)
   - Slide 4 ('section_operations'): Drilling Optimization Strategy (Process Analysis, Clear Objectives, Continuous Monitoring, Feedback & Optimization, Technology Integration, Communication, HSE)
   - Slide 5 ('approach_grid'): Service Delivery / Engineering Approach (populate 'approachItems' with 8–9 pairs: Planning, BHA Design, Field Personnel, Office Support, Tool Operational Limits, Vibration Monitoring, Real-time Monitoring, Communication, Lessons Learned)
   - Slide 6 ('directional_a4' or 'casing_schematic'): Well Plan Overview — Trajectory Survey Table & Casing Program (table of Design Comment, MD, CL, Inc, Az, TVD, DLS, VS, Target + directional narrative bulletGroups)
   - Slide 7 ('directional_a4'): Well Plan Overview — A4 Directional Plot (attach visualAssetId if an A4 plot image/snip was provided!)
   - Slide 8 ('anti_collision_mag'): Collision Avoidance Analysis (table: Policy/JOP Rules Matrix; secondaryTable: Hole Section Clearance Statistics with C-C & Min SF, 24hr monitoring, Independent monitoring, Offset list)
   - Slide 9 ('acr_clearance'): ACR — Anti-Collision Clearance & Magnetic Interference Review (table: Reference Wellpath ID / Key Stations with Ref MD, Offset MD, Horiz Bearing, C-C Dist, Rule MASD, Available Space, Sep Ratio, PASS/WARN/FAIL status; secondaryTable or bulletGroups summarizing Magnetic Interference threshold & mitigations)
   - Slide 10 ('directional_a4' if spider plot image uploaded, else omit if no spider plot): ACR — Spider Plot (attach spider plot visualAssetId if uploaded)
   - Dedicated Engineering Analysis slides (include whenever engineering analysis data is present):
     * ('ppfg_mud_window'): PPFG, Mud Weight Window & Well Control Margins (with 'mud_window' chartData + depth/PP/MW/ECD/Frac table + kick tolerance / MAASP)
     * ('torque_drag'): Torque & Drag (Broomstick), Hydraulics, Hole Cleaning & Vibration Limits (with 'hookload' chartData if multi-section PU/SO/Rot data exists, plus full T&D/Hydraulics/Vibration parameter table & snipped Engineering Analysis visualAssetId if provided)
   - For EACH planned hole section (e.g. 17-1/2" Motor-Run Section, 12-1/4" RSS/ATK-Run Section, 8-1/2" Reservoir Section — create blocks for up to 2–3 primary directional sections based on uploaded BHAs/Well Plan):
     * ('section_divider'): e.g., '17 1/2" Motor-Run Section' or '12 1/4" ATK-Run Section'
     * ('bha_run_plan'): '<Size>-HS-Run Plan Simulations' — Full DrillString table (# | Component | Gauge OD (in) | OD (in) | ID (in) | Length (ft) | Total Length (ft)) ordered top-to-bottom down to Bit #1! Attach matching snipped/uploaded BHA diagram visualAssetId if provided, otherwise the app auto-draws the vertical BHA schematic from the table!
     * ('bha_params_offsets'): '<Size>-HS-Run Plan Simulations — Stabilizers, Sensor Offsets & Operating Limits' (table: Stabilizer # | Component | Stab Size | Distance to Bit; secondaryTable: Sensor Offsets Property | Tool # | Bit Offset; tertiaryTable: Operating Parameters Property | Value | Unit)
     * ('section_risk_assessment'): '<Size>" Hole Section Risk Assessment' (table with columns: Operation | Hazard | Initial Risk | Mitigation | Residual Risk using HIGH / MODERATE / LOW ratings and rigorous Broomstick/PU-SO/ECD/LCM/Vibration mitigations)
   - ('mobilization_plan'): Equipment Mobilization Plan (populate 'mobilizationSteps': Client tools callout -> Service Delivery Coordinator -> Tools Preparation -> AMO -> Rig Location (3 days to PU))
   - ('actions_raci'): Lessons Learned & Pre-Spud Action Register
   - ('closing'): Closing Brand & Contact / Questions Slide

2. If Scope is 'full_dwop' (Full Multi-Discipline Operator DWOP):
   Generate 12 to 14 slides covering: Title, Executive Summary & Top Risks, Casing & Cementing Program, Directional Profile & A4 Plot, Anti-Collision & Magnetics, PPFG & Mud Weight Window (with 'mud_window' chartData), Section Drilling Operations, BHA Run Plan & Hydraulics, Torque & Drag / Broomstick (with 'hookload' chartData & T&D/Hydraulics table), Drilling Fluids & LCM, Cementing & Well Control (MAASP/Kick Tolerance), Time-Depth Curve & Contingencies (with 'time_depth' chartData), and Pre-Spud Action Register.

3. If Scope is 'executive_review' or 'directional_bha_focus':
   Tailor 8–11 focused slides accordingly.

FORMATTING RULES:
- Keep table cells concise so tables render cleanly without wrapping excessively.
- Populate 'speakerNotes' on EVERY slide with 4–6 sentences of authentic DWOP workshop facilitation talking points and specific challenge questions for the DD, MWD/LWD, Mud, and Rig teams.
- Strictly match the requested Unit System.`;

function formatApiError(error: unknown): { status: number; message: string } {
  const err = error as { status?: number; message?: string };
  const msg = err?.message || 'Unexpected error communicating with Gemini API.';
  if (msg.includes('403') || msg.includes('PERMISSION_DENIED') || msg.includes('API_KEY_INVALID')) {
    return {
      status: 403,
      message:
        'Gemini API access failed. Please verify your API key in Settings > Secrets and try again.',
    };
  }
  if (msg.includes('429') || msg.includes('RESOURCE_EXHAUSTED')) {
    return {
      status: 429,
      message:
        'Gemini API quota limit reached. Please wait a moment and retry, or check your billing quota in Settings > Secrets.',
    };
  }
  if (msg.includes('404') || msg.includes('NOT_FOUND')) {
    return {
      status: 404,
      message: 'Requested Gemini model was not found. Please contact support or verify model configuration.',
    };
  }
  return { status: err?.status || 500, message: msg };
}

const app = express();
app.use(express.json({ limit: '50mb' }));

app.get('/api/health', (_req, res) => {
  res.json({ ok: true });
});

app.post('/api/dwop/analyze', async (req, res) => {
  try {
    const body = req.body as {
      settings?: DwopProjectSettings;
      documents?: UploadedEngineeringDoc[];
    };

    const documents = Array.isArray(body?.documents) ? body.documents : [];
    const hasWellPlanText = Boolean(body?.settings?.wellPlanSummary?.trim());

    if (documents.length === 0 && !hasWellPlanText) {
      res.status(400).json({ error: 'Please upload at least one engineering document or enter a Well Plan to synthesize a DWOP presentation.' });
      return;
    }

    const settings: DwopProjectSettings = body.settings || {
      wellName: '',
      fieldBlock: '',
      operator: '',
      rigName: '',
      wellType: '',
      unitSystem: 'api_field',
      audience: 'baker_hughes_dwop',
      theme: 'executive_navy',
      footerClassification: 'Pre-Spud Technical DWOP',
      wellPlanSummary: '',
      additionalEngineerNotes: '',
    };

    const ai = getAiClient();

    const unitDesc =
      settings.unitSystem === 'si_metric'
        ? 'SI Metric (m MD/TVD, SG mud weight, bar/kPa, kN, kNm, °/30m)'
        : settings.unitSystem === 'mixed_offshore'
          ? 'Mixed Offshore (m MD/TVD, SG mud weight, psi, klbf, kft-lbs, °/30m)'
          : 'API Field (ft MD/TVD, ppg mud weight, psi, klbf, kft-lbs, °/100ft)';

    const imageAssetsManifest = documents
      .filter((d) => d.isImage && (d.base64Data || d.previewUrl))
      .map(
        (d) =>
          `- assetId: "${d.id}" | filename: "${d.name}" | category: "${d.category}" | type: ${
            d.isSnip
              ? `USER SNIP from "${d.sourceDocName || 'document'}"${d.sourcePage ? ` page ${d.sourcePage}` : ''} (PREFER EMBEDDING DIRECTLY via visualAssetId)`
              : 'Uploaded Image'
          }`
      )
      .join('\n');

    const promptHeader = `SYNTHESIZE DWOP PRESENTATION FROM ENGINEERING PACKAGE

Project Overrides & Context:
- Well Name: ${settings.wellName || 'Extract from documents'}
- Field / Block: ${settings.fieldBlock || 'Extract from documents'}
- Operator: ${settings.operator || 'Extract from documents'}
- Rig Name: ${settings.rigName || 'Extract from documents'}
- Well Type: ${settings.wellType || 'Extract from documents'}
- Target Unit System: ${unitDesc}
- Presentation Scope Standard: ${settings.audience}
- Explicit Well Plan / Trajectory Input: ${settings.wellPlanSummary?.trim() || 'See uploaded Well Plan / A4 Plot documents'}
- Additional Drilling Engineer Instructions: ${settings.additionalEngineerNotes || 'None'}

Uploaded & Snipped Visual Assets Available to Embed on Slides (assign matching assetId to slide.visualAssetId):
${imageAssetsManifest || 'None uploaded'}

Uploaded Engineering Documents (${documents.length} total):`;

    const parts: Part[] = [{ text: promptHeader }];

    // Prioritize Engineering Analysis, Well Plan, BHA, Collision, Design text budgets fairly
    const sortedDocs = [...documents].sort((a, b) => {
      const rank = (cat: string) =>
        cat === 'engineering_analysis'
          ? 0
          : cat === 'well_plan'
            ? 1
            : cat === 'bha_bit'
              ? 2
              : cat === 'collision_magnetic'
                ? 3
                : cat === 'well_design'
                  ? 4
                  : 5;
      return rank(a.category) - rank(b.category);
    });

    let textCharBudget = 200000;
    const perTextDocMax = 45000;
    for (const doc of sortedDocs) {
      parts.push({
        text: `\n--- DOCUMENT START: "${doc.name}" | Category: ${doc.category} | AssetID: ${doc.id}${doc.isSnip ? ' | USER_SNIP' : ''} ---`,
      });

      if ((doc.isImage || doc.isPdf) && (doc.base64Data || doc.previewUrl)) {
        const rawB64 = doc.base64Data || doc.previewUrl || '';
        const cleanBase64 = rawB64.includes(',') ? rawB64.split(',')[1] : rawB64;
        parts.push({
          inlineData: {
            mimeType: doc.mimeType || (doc.isPdf ? 'application/pdf' : 'image/png'),
            data: cleanBase64,
          },
        });
      } else if (doc.textContent) {
        const limit = Math.min(doc.textContent.length, perTextDocMax, textCharBudget);
        const slice = doc.textContent.slice(0, Math.max(0, limit));
        textCharBudget = Math.max(0, textCharBudget - slice.length);
        parts.push({ text: slice });
      } else {
        parts.push({ text: '[Binary file metadata only — no extractable text]' });
      }

      parts.push({ text: `--- DOCUMENT END: "${doc.name}" ---\n` });
    }

    const response = await ai.models.generateContent({
      model: 'gemini-4-hydrogen',
      contents: { parts },
      config: {
        systemInstruction: DRILLING_ENGINEER_SYSTEM_INSTRUCTION,
        responseMimeType: 'application/json',
        responseSchema: DWOP_PRESENTATION_SCHEMA,
        thinkingConfig: {
          thinkingLevel: ThinkingLevel.HIGH,
        },
      },
    });

    const rawText = response.text;
    if (!rawText) {
      throw new Error('Model returned an empty response.');
    }

    const parsed = JSON.parse(rawText) as DwopPresentation;
    parsed.slides = (parsed.slides || []).map((slide, idx) => ({
      ...slide,
      slideNumber: idx + 1,
      id: slide.id || `slide-${idx + 1}`,
      bulletGroups: slide.bulletGroups || [],
      metrics: slide.metrics || [],
    }));

    res.json({ presentation: parsed });
  } catch (error) {
    console.error('DWOP analyze error:', error);
    const { status, message } = formatApiError(error);
    res.status(status).json({ error: message });
  }
});

app.post('/api/dwop/refine-slide', async (req, res) => {
  try {
    const body = req.body as {
      slide?: DwopSlide;
      instruction?: string;
      wellContext?: string;
      unitSystem?: string;
    };

    if (!body?.slide || !body?.instruction?.trim()) {
      res.status(400).json({ error: 'Slide object and refinement instruction are required.' });
      return;
    }

    const ai = getAiClient();

    const prompt = `You are revising Slide #${body.slide.slideNumber} ("${body.slide.title}") of a DWOP presentation.
Well Context: ${body.wellContext || 'Technical Drilling Program'}
Unit System: ${body.unitSystem || 'API Field'}

Current Slide JSON:
${JSON.stringify(body.slide, null, 2)}

Senior Drilling Engineer Refinement Request:
"${body.instruction}"

Return the updated slide JSON following the exact schema, maintaining authentic drilling engineering precision, concise bullet lengths, tabular-ready table cells, and thorough DWOP facilitator speakerNotes.`;

    const response = await ai.models.generateContent({
      model: 'gemini-4-hydrogen',
      contents: prompt,
      config: {
        systemInstruction: DRILLING_ENGINEER_SYSTEM_INSTRUCTION,
        responseMimeType: 'application/json',
        responseSchema: SLIDE_SCHEMA,
        thinkingConfig: {
          thinkingLevel: ThinkingLevel.MEDIUM,
        },
      },
    });

    const rawText = response.text;
    if (!rawText) {
      throw new Error('Model returned an empty response while refining slide.');
    }

    const updatedSlide = JSON.parse(rawText) as DwopSlide;
    updatedSlide.id = body.slide.id;
    updatedSlide.slideNumber = body.slide.slideNumber;

    res.json({ slide: updatedSlide });
  } catch (error) {
    console.error('DWOP refine-slide error:', error);
    const { status, message } = formatApiError(error);
    res.status(status).json({ error: message });
  }
});

// --- DWOP Register Persistence ---
const DATA_DIR = path.resolve(__dirname, 'data');
const REGISTER_FILE = path.join(DATA_DIR, 'dwop-register.json');

function readRegisterEntries(): DwopRegisterEntry[] {
  try {
    if (!fs.existsSync(REGISTER_FILE)) {
      return [];
    }
    const raw = fs.readFileSync(REGISTER_FILE, 'utf-8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as DwopRegisterEntry[]) : [];
  } catch {
    return [];
  }
}

function writeRegisterEntries(entries: DwopRegisterEntry[]): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  fs.writeFileSync(REGISTER_FILE, JSON.stringify(entries, null, 2), 'utf-8');
}

app.get('/api/dwops', (_req, res) => {
  const entries = readRegisterEntries().sort(
    (a, b) => new Date(b.updatedAt).getTime() - new Date(a.updatedAt).getTime()
  );
  res.json({ entries });
});

app.post('/api/dwops', (req, res) => {
  try {
    const body = req.body as Partial<DwopRegisterEntry>;
    if (!body?.presentation || !body.presentation.slides) {
      res.status(400).json({ error: 'Valid presentation payload is required.' });
      return;
    }

    const now = new Date().toISOString();
    const meta = body.presentation.metadata;
    const flags = body.presentation.engineeringAuditFlags || [];

    const entry: DwopRegisterEntry = {
      id: body.id || `dwop-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      createdAt: now,
      updatedAt: now,
      status: body.status || 'draft',
      wellName: body.wellName || meta.wellName || 'Unnamed Well',
      operator: body.operator || meta.operator || 'Operator TBD',
      fieldBlock: body.fieldBlock || meta.fieldBlock || 'Field TBD',
      rigName: body.rigName || meta.rigName || 'Rig TBD',
      wellType: body.wellType || meta.wellType || 'Directional Well',
      targetTD: body.targetTD || meta.targetTD || 'TBD',
      audience: body.audience || 'baker_hughes_dwop',
      unitSystem: body.unitSystem || 'api_field',
      theme: body.theme || 'executive_navy',
      footerClassification: body.footerClassification || 'Pre-Spud Technical DWOP',
      slideCount: body.presentation.slides.length,
      criticalFlagsCount: flags.filter((f) => f.severity === 'critical').length,
      warningFlagsCount: flags.filter((f) => f.severity === 'warning').length,
      sourceDocNames: body.sourceDocNames || [],
      presentation: body.presentation,
      visualAssets: body.visualAssets || [],
    };

    const entries = readRegisterEntries();
    entries.unshift(entry);
    writeRegisterEntries(entries);
    res.status(201).json({ entry });
  } catch (error) {
    console.error('Save DWOP register error:', error);
    res.status(500).json({ error: 'Failed to save DWOP to register.' });
  }
});

app.patch('/api/dwops/:id', (req, res) => {
  try {
    const { id } = req.params;
    const patch = req.body as Partial<DwopRegisterEntry>;
    const entries = readRegisterEntries();
    const idx = entries.findIndex((e) => e.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'DWOP record not found.' });
      return;
    }

    const existing = entries[idx];
    const nextPresentation = patch.presentation || existing.presentation;
    const flags = nextPresentation.engineeringAuditFlags || [];
    const allowedStatuses: DwopStatus[] = ['draft', 'in_review', 'approved', 'archived'];
    const nextStatus =
      patch.status && allowedStatuses.includes(patch.status) ? patch.status : existing.status;

    const updated: DwopRegisterEntry = {
      ...existing,
      ...patch,
      id: existing.id,
      createdAt: existing.createdAt,
      updatedAt: new Date().toISOString(),
      status: nextStatus,
      presentation: nextPresentation,
      wellName: nextPresentation.metadata?.wellName || patch.wellName || existing.wellName,
      operator: nextPresentation.metadata?.operator || patch.operator || existing.operator,
      fieldBlock: nextPresentation.metadata?.fieldBlock || patch.fieldBlock || existing.fieldBlock,
      rigName: nextPresentation.metadata?.rigName || patch.rigName || existing.rigName,
      wellType: nextPresentation.metadata?.wellType || patch.wellType || existing.wellType,
      targetTD: nextPresentation.metadata?.targetTD || patch.targetTD || existing.targetTD,
      slideCount: nextPresentation.slides.length,
      criticalFlagsCount: flags.filter((f) => f.severity === 'critical').length,
      warningFlagsCount: flags.filter((f) => f.severity === 'warning').length,
    };

    entries[idx] = updated;
    writeRegisterEntries(entries);
    res.json({ entry: updated });
  } catch (error) {
    console.error('Update DWOP register error:', error);
    res.status(500).json({ error: 'Failed to update DWOP record.' });
  }
});

app.post('/api/dwops/:id/duplicate', (req, res) => {
  try {
    const { id } = req.params;
    const entries = readRegisterEntries();
    const source = entries.find((e) => e.id === id);
    if (!source) {
      res.status(404).json({ error: 'DWOP record not found.' });
      return;
    }

    const now = new Date().toISOString();
    const cloned: DwopRegisterEntry = {
      ...JSON.parse(JSON.stringify(source)),
      id: `dwop-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      createdAt: now,
      updatedAt: now,
      status: 'draft',
      wellName: `${source.wellName} (Rev)`,
    };
    cloned.presentation.metadata.wellName = cloned.wellName;
    cloned.presentation.wellTitle = `${source.presentation.wellTitle} (Rev)`;

    entries.unshift(cloned);
    writeRegisterEntries(entries);
    res.status(201).json({ entry: cloned });
  } catch (error) {
    console.error('Duplicate DWOP register error:', error);
    res.status(500).json({ error: 'Failed to duplicate DWOP record.' });
  }
});

app.delete('/api/dwops/:id', (req, res) => {
  try {
    const { id } = req.params;
    const entries = readRegisterEntries();
    const filtered = entries.filter((e) => e.id !== id);
    if (filtered.length === entries.length) {
      res.status(404).json({ error: 'DWOP record not found.' });
      return;
    }
    writeRegisterEntries(filtered);
    res.json({ ok: true });
  } catch (error) {
    console.error('Delete DWOP register error:', error);
    res.status(500).json({ error: 'Failed to delete DWOP record.' });
  }
});

// --- Company PowerPoint Template Persistence ---
const TEMPLATE_FILE = path.join(DATA_DIR, 'company-template.json');

app.get('/api/template', (_req, res) => {
  try {
    if (!fs.existsSync(TEMPLATE_FILE)) {
      res.json({ template: null });
      return;
    }
    const raw = fs.readFileSync(TEMPLATE_FILE, 'utf-8');
    res.json({ template: JSON.parse(raw) });
  } catch {
    res.json({ template: null });
  }
});

app.put('/api/template', (req, res) => {
  try {
    const { template } = req.body as { template?: unknown };
    if (!template || typeof template !== 'object') {
      res.status(400).json({ error: 'Valid company template payload is required.' });
      return;
    }
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    fs.writeFileSync(TEMPLATE_FILE, JSON.stringify(template), 'utf-8');
    res.json({ template });
  } catch (error) {
    console.error('Save company template error:', error);
    res.status(500).json({ error: 'Failed to save company template.' });
  }
});

app.delete('/api/template', (_req, res) => {
  try {
    if (fs.existsSync(TEMPLATE_FILE)) {
      fs.unlinkSync(TEMPLATE_FILE);
    }
    res.json({ ok: true });
  } catch (error) {
    console.error('Delete company template error:', error);
    res.status(500).json({ error: 'Failed to remove company template.' });
  }
});

// --- Saved Engineering Snips Persistence ---
const SNIPS_FILE = path.join(DATA_DIR, 'saved-snips.json');

function readSavedSnips(): UploadedEngineeringDoc[] {
  try {
    if (!fs.existsSync(SNIPS_FILE)) {
      return [];
    }
    const raw = fs.readFileSync(SNIPS_FILE, 'utf-8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as UploadedEngineeringDoc[]) : [];
  } catch {
    return [];
  }
}

function writeSavedSnips(snips: UploadedEngineeringDoc[]): void {
  if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
  }
  fs.writeFileSync(SNIPS_FILE, JSON.stringify(snips, null, 2), 'utf-8');
}

app.get('/api/snips', (_req, res) => {
  res.json({ snips: readSavedSnips() });
});

app.post('/api/snips', (req, res) => {
  try {
    const body = req.body as { snip?: UploadedEngineeringDoc };
    const snip = body?.snip;
    if (!snip || !snip.id || !snip.name || (!snip.previewUrl && !snip.base64Data)) {
      res.status(400).json({ error: 'Valid snip payload with image data is required.' });
      return;
    }

    const normalized: UploadedEngineeringDoc = {
      ...snip,
      isImage: true,
      isPdf: false,
      isSnip: true,
      mimeType: snip.mimeType || 'image/png',
    };

    const existing = readSavedSnips();
    const filtered = existing.filter((s) => s.id !== normalized.id);
    const updated = [normalized, ...filtered];
    writeSavedSnips(updated);
    res.status(201).json({ snip: normalized });
  } catch (error) {
    console.error('Save snip error:', error);
    res.status(500).json({ error: 'Failed to save snip.' });
  }
});

app.patch('/api/snips/:id', (req, res) => {
  try {
    const { id } = req.params;
    const patch = req.body as Partial<UploadedEngineeringDoc>;
    const existing = readSavedSnips();
    const idx = existing.findIndex((s) => s.id === id);
    if (idx === -1) {
      res.status(404).json({ error: 'Snip not found.' });
      return;
    }
    const updatedSnip: UploadedEngineeringDoc = {
      ...existing[idx],
      name: typeof patch.name === 'string' && patch.name.trim() ? patch.name.trim() : existing[idx].name,
      category: patch.category || existing[idx].category,
    };
    existing[idx] = updatedSnip;
    writeSavedSnips(existing);
    res.json({ snip: updatedSnip });
  } catch (error) {
    console.error('Update snip error:', error);
    res.status(500).json({ error: 'Failed to update snip.' });
  }
});

app.delete('/api/snips/:id', (req, res) => {
  try {
    const { id } = req.params;
    const existing = readSavedSnips();
    const filtered = existing.filter((s) => s.id !== id);
    if (filtered.length === existing.length) {
      res.status(404).json({ error: 'Snip not found.' });
      return;
    }
    writeSavedSnips(filtered);
    res.json({ ok: true });
  } catch (error) {
    console.error('Delete snip error:', error);
    res.status(500).json({ error: 'Failed to delete snip.' });
  }
});

async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distPath)) {
      app.use(express.static(distPath));
      app.get('*', (_req, res) => {
        res.sendFile(path.join(distPath, 'index.html'));
      });
    }
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`WellCraft DWOP server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
