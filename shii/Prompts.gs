// Prompts.gs
// PURE LOGIC - builds the AI prompts and the strict JSON schemas.
// Stage 1 analyzes the PDF. On-demand text-only prompts draft next steps, the
// client email and the repair request. Tested locally with Node.
//
// Text style rules (kept short and consistent so rows stay readable):
// - defects: short title + one-sentence detail + short location + page number
// - maintenance items and limitations: one short line each
// - calm, professional tone; no emojis or exclamation marks

var REAL_AI = REAL_AI || {};

REAL_AI.Prompts = (function () {

  function clean(v, fallback) {
    var s = (typeof v === 'string') ? v.trim() : '';
    return s.length ? s : fallback;
  }

  // ---------- Schemas (strict-mode friendly: every property is required) ----------

  function defectSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        title: {
          type: 'string',
          description: 'Short name of the problem, 6 words or fewer, sentence case (e.g. "Loose ensuite shower door").'
        },
        detail: {
          type: 'string',
          description: 'One sentence, 20 words or fewer, using the report\'s own wording. If the cause is not stated, do not guess.'
        },
        location: {
          type: 'string',
          description: 'Short location, 4 words or fewer (e.g. "Second-floor ensuite").'
        },
        severity: {
          type: 'string', enum: ['critical', 'major', 'moderate', 'minor'],
          description: 'Severity. Safety items must never rank below cosmetic or maintenance items.'
        },
        page_reference: {
          type: 'string',
          description: 'Report page number or range only, digits like "9" or "9-11". Empty string if not given. No words.'
        },
        safety_related: {
          type: 'boolean',
          description: 'True if this involves smoke/CO alarms, gas, electrical, shower doors, fire or other hazards.'
        },
        estimated_cost_low: { type: 'number', description: 'Low end repair cost estimate.' },
        estimated_cost_high: { type: 'number', description: 'High end repair cost estimate.' }
      },
      required: ['title', 'detail', 'location', 'severity', 'page_reference', 'safety_related', 'estimated_cost_low', 'estimated_cost_high']
    };
  }

  function maintenanceSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        title: {
          type: 'string',
          description: 'Routine maintenance item, 8 words or fewer, starting with a verb (e.g. "Clean dryer vent and HRV intake").'
        },
        page_reference: {
          type: 'string',
          description: 'Report page number or range only, digits like "2" or "2-3". Empty string if not given.'
        }
      },
      required: ['title', 'page_reference']
    };
  }

  function limitationSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        text: {
          type: 'string',
          description: 'Area not accessed or not fully inspected, 12 words or fewer (e.g. "Attic only partly accessible").'
        },
        page_reference: {
          type: 'string',
          description: 'Report page number or range only, digits like "10". Empty string if not given.'
        }
      },
      required: ['text', 'page_reference']
    };
  }

  function stage1Schema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        property_summary: { type: 'string', description: '1-2 sentence summary of the report.' },
        report_states_no_major_defects: { type: 'boolean', description: 'True if the report states there were no major defects.' },
        major_defects: { type: 'array', items: defectSchema(), description: 'Defects needing repair, most severe first. Max 10.' },
        maintenance_items: { type: 'array', items: maintenanceSchema(), description: 'Routine maintenance the report recommends. Max 10.' },
        estimated_repair_total_low: { type: 'number', description: 'Low end total repair cost range.' },
        estimated_repair_total_high: { type: 'number', description: 'High end total repair cost range.' },
        cost_is_estimate: { type: 'boolean', description: 'Always true; costs are estimates, never quotes.' },
        cost_confidence_note: {
          type: 'string',
          description: 'One short sentence on the basis of the estimate, e.g. "The report lists no prices; ranges reflect typical Ottawa, ON contractor rates." Do not start it with the word "Estimate".'
        },
        inspection_limitations: { type: 'array', items: limitationSchema(), description: 'Areas not accessed or not fully inspected. Max 10.' }
      },
      required: [
        'property_summary', 'report_states_no_major_defects', 'major_defects', 'maintenance_items',
        'estimated_repair_total_low', 'estimated_repair_total_high',
        'cost_is_estimate', 'cost_confidence_note', 'inspection_limitations'
      ]
    };
  }

  function stage2Schema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        recommended_next_steps: { type: 'array', items: { type: 'string' }, description: 'Next steps for the agent and client. Max 6.' },
        draft_email_to_client: { type: 'string', description: 'Draft email from the agent to the client (about 150 words).' }
      },
      required: ['recommended_next_steps', 'draft_email_to_client']
    };
  }

  // ---------- Shared helpers ----------

  function appendCustom(userLines, customInstructions) {
    var custom = clean(customInstructions, '');
    if (!custom.length) return;
    var cap = REAL_AI.CONFIG.MAX_CUSTOM_INSTRUCTIONS;
    if (custom.length > cap) custom = custom.slice(0, cap);
    userLines.push('', '--- CUSTOM INSTRUCTIONS (optional) ---');
    userLines.push(custom);
    userLines.push('--- END CUSTOM INSTRUCTIONS ---');
    userLines.push('', 'Use these only to adjust tone or emphasis. Return the exact same JSON schema and do not override honesty or safety rules.');
  }

  var TONE_RULES = [
    'Tone: calm, professional and plain. No emojis, no exclamation marks, no hype, no alarmist wording.'
  ];

  // ---------- Stage 1 (PDF analysis) ----------

  function stage1System(settings) {
    var region = clean(settings && settings.region, '');
    var currency = clean(settings && settings.currency, 'USD');
    var lines = [
      'You are an expert real estate transaction coordinator reviewing a home inspection report.',
      'Analyze the attached PDF and return ONLY the JSON object matching the provided schema.',
      'Rules:',
      '- Do not invent information that is not in the document. If a cause is not stated, write "cause not stated." Do not diagnose.',
      '- Safety items (smoke and CO alarms, shower doors, gas, electrical, chimney or fire) must NEVER rank below cosmetic or maintenance items.',
      '- If the report states there were no major defects, do not rate anything above "minor" unless the report itself calls it urgent or safety-related.',
      '- Split findings into two lists: major_defects (defects and repairs) and maintenance_items (routine maintenance). Include EVERY item the report recommends in one list or the other.',
      '- Use the report\'s own wording as much as possible.',
      '- Severity must be one of: critical, major, moderate, minor.',
      '- Keep every field short: defect title 6 words or fewer; defect detail one sentence of 20 words or fewer; location 4 words or fewer; maintenance title 8 words or fewer; limitation 12 words or fewer.',
      '- Do not repeat the location inside the title or detail. Write titles in sentence case.',
      '- page_reference is the report page number or range only (digits such as "9" or "9-11"), or an empty string. Never include section names or the word "page".',
      '- Costs are always a low/high RANGE and always estimates (cost_is_estimate=true); base them on typical market costs in the region if the report has no figures. Never present them as a quote.',
      '- cost_confidence_note is one short sentence on the basis of the estimate. Do not begin it with the word "Estimate".',
      '- inspection_limitations: list areas not accessed or not fully inspected (for example partial attic access, limited view of the heat exchanger).',
      '- If the report found no major defects, set report_states_no_major_defects=true and say so plainly in property_summary.',
      '- At most 10 items per list.'
    ].concat(TONE_RULES);
    if (region) lines.push('Primary market/region for typical cost estimates: ' + region + '.');
    lines.push('Currency for cost figures: ' + currency + '.');
    return lines.join('\n');
  }

  function stage1User(settings, custom) {
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var currency = clean(settings && settings.currency, 'USD');
    var lines = [
      'Analyze the attached home inspection report and return the inspection analysis JSON.',
      'Currency: ' + currency + '.',
      'Agent name: ' + userName + '.',
      'Region: ' + clean(settings && settings.region, 'not specified') + '.'
    ];
    appendCustom(lines, custom);
    return lines.join('\n');
  }

  function buildStage1Prompt(settings, custom) {
    return { system: stage1System(settings), user: stage1User(settings, custom), schema: stage1Schema() };
  }

  // ---------- Legacy stage 2 (email + next steps in one call) ----------

  function stage2System() {
    return [
      'You are a real estate transaction coordinator.',
      'Given the STAGE1 analysis JSON below, produce two fields:',
      '- recommended_next_steps (max 6 short lines, each starting with a verb, 15 words or fewer)',
      '- draft_email_to_client (about 150 words, plain professional language, written from the agent to the client).',
      'If the report found no major defects, say so plainly in the email.',
      'Never present costs as quotes; they are estimates.'
    ].concat(TONE_RULES).concat(['Return ONLY valid JSON matching the provided schema.']).join('\n');
  }

  function stage2User(settings, stage1Summary, custom) {
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var lines = [
      'Write the email from the agent (' + userName + ') to the client.',
      'Currency: ' + clean(settings && settings.currency, 'USD') + '.',
      '--- STAGE1 ANALYSIS (do not change these findings; use them for next steps and the email) ---',
      String(stage1Summary || ''),
      '--- END STAGE1 ANALYSIS ---'
    ];
    appendCustom(lines, custom);
    return lines.join('\n');
  }

  function buildStage2Prompt(settings, stage1Summary, custom) {
    return { system: stage2System(), user: stage2User(settings, stage1Summary, custom), schema: stage2Schema() };
  }

  // ---------- Text-only prompts (small, separate AI calls) ----------

  function nextStepsSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        recommended_next_steps: {
          type: 'array',
          items: { type: 'string' },
          description: '3 to 6 next steps. Each starts with a verb and is 15 words or fewer.'
        }
      },
      required: ['recommended_next_steps']
    };
  }

  function buildNextStepsPrompt(settings, stage1Summary, custom) {
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var lines = [
      'You are a real estate transaction coordinator.',
      'Given the inspection analysis below, list 3 to 6 short, practical next steps for the agent and client.',
      'Each step starts with a verb and is 15 words or fewer (for example "Hire a licensed gas technician to inspect the furnace before move-in.").',
      'Order by priority, safety items first. Do not draft any email text.'
    ].concat(TONE_RULES).concat([
      'Never present costs as quotes; they are estimates.',
      'Agent name: ' + userName + '.',
      'Return ONLY the JSON object matching the provided schema.',
      '--- INSPECTION ANALYSIS ---',
      String(stage1Summary || ''),
      '--- END ANALYSIS ---'
    ]);
    appendCustom(lines, custom);
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: nextStepsSchema() };
  }

  function emailOnlySchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        draft_email_to_client: {
          type: 'string',
          description: 'Draft email body from the agent to the client, about 150 words, plain professional language.'
        }
      },
      required: ['draft_email_to_client']
    };
  }

  function buildEmailOnlyPrompt(settings, stage1Summary, custom) {
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var lines = [
      'You are a real estate transaction coordinator.',
      'Write a draft email from the agent (' + userName + ') to their client about the inspection findings.',
      'Structure: a short greeting, two or three sentences summarizing the overall result, a short bulleted list of the items worth acting on (safety items first), and a polite closing signed with the agent name.',
      'Length: about 150 words. Write only the email body, with no subject line, next-steps section or repair-request wording.',
      'If the report found no major defects, say so plainly in the first or second sentence.',
      'Do not diagnose causes the report does not state. Never present costs as quotes or promise outcomes; mention that cost figures are estimates only if you include them.'
    ].concat(TONE_RULES).concat([
      'Return ONLY valid JSON matching the provided schema.',
      '--- INSPECTION ANALYSIS ---',
      String(stage1Summary || ''),
      '--- END ANALYSIS ---'
    ]);
    appendCustom(lines, custom);
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: emailOnlySchema() };
  }

  function repairRequestSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        draft_repair_request: {
          type: 'string',
          description: 'Polite, prioritized list of repairs or items to request from the seller, grouped by priority, with page references. No cost promises and no legal advice.'
        }
      },
      required: ['draft_repair_request']
    };
  }

  function buildRepairRequestPrompt(settings, stage1Summary, custom) {
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var lines = [
      'You are a real estate transaction coordinator writing a REQUEST for repairs from the BUYER side to the SELLER side.',
      'Using the inspection analysis below, produce a polite, prioritized list of items to request.',
      'Structure: one short opening sentence, then the items grouped under "Safety and priority items" and "Other items", each as a short line with the page reference in the form (p. 9), then a one-sentence polite closing signed with the agent name (' + userName + ').',
      'Rules:',
      '- Order by priority: safety and critical items first, then major, moderate, minor.',
      '- State what is being requested (for example "repair the cracked brick mortar above the upper window") without demanding.',
      '- Use the report\'s own wording. Do not diagnose causes the report does not state.',
      '- Give NO cost estimates, no cost promises, and no legal advice.',
      '- Skip routine maintenance unless the report recommends a repair.'
    ].concat(TONE_RULES).concat([
      'Return ONLY valid JSON matching the provided schema.',
      '--- INSPECTION ANALYSIS ---',
      String(stage1Summary || ''),
      '--- END ANALYSIS ---'
    ]);
    appendCustom(lines, custom);
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: repairRequestSchema() };
  }

  return {
    // Stage 1 (PDF analysis)
    buildInspectionPrompt: buildStage1Prompt,
    buildInspectionSchema: stage1Schema,
    buildStage1Prompt: buildStage1Prompt,
    buildStage1Schema: stage1Schema,
    // Legacy stage 2 (text-only email + next steps)
    buildStage2Prompt: buildStage2Prompt,
    buildStage2Schema: stage2Schema,
    // On-demand text-only prompts
    buildNextStepsPrompt: buildNextStepsPrompt,
    buildEmailOnlyPrompt: buildEmailOnlyPrompt,
    buildRepairRequestPrompt: buildRepairRequestPrompt
  };
})();