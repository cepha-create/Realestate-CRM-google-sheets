// PromptsAi.gs
// PURE LOGIC - no Apps Script services. Prompts and strict JSON schemas for the extra
// AI features (contract deadlines, follow-up message, daily brief), plus the date
// maths and validation for contract deadlines. The AI only READS dates from the
// contract; this file works out relative dates such as "10 days after acceptance".

var REAL_AI = REAL_AI || {};

REAL_AI.PromptsAi = (function () {

  // Keep this list identical to the Milestone dropdown in Crm.gs.
  var MILESTONES = ['Deposit Due', 'Inspection Period', 'Financing', 'Appraisal', 'Title / Survey',
    'Insurance', 'Walk-through', 'Closing', 'Possession', 'Other'];
  var UNITS = ['calendar_days', 'business_days', 'none'];
  var FROMS = ['acceptance', 'closing', 'possession', 'none'];
  var DIRS = ['after', 'before', 'none'];
  var TONE = 'Tone: calm, professional and plain. No emojis, no exclamation marks, no hype.';
  var DAY = 86400000;

  function clean(v, fallback) {
    var s = (typeof v === 'string') ? v.trim() : '';
    return s.length ? s : fallback;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  // ---------- date maths (strings are YYYY-MM-DD) ----------
  function ymdToUtc(s) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
    return m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
  }

  function utcToYmd(t) {
    var d = new Date(t);
    return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
  }

  // Returns the string if it is a real calendar date, otherwise ''.
  function okYmd(s) {
    var v = clean(s, '');
    var t = ymdToUtc(v);
    return (t !== null && utcToYmd(t) === v) ? v : '';
  }

  function addCalendarDays(ymd, n) { return utcToYmd(ymdToUtc(ymd) + n * DAY); }

  // n may be negative. Skips Saturdays and Sundays only (holidays are not known).
  function addBusinessDays(ymd, n) {
    var step = n < 0 ? -1 : 1;
    var left = Math.abs(n);
    var t = ymdToUtc(ymd);
    while (left > 0) {
      t += step * DAY;
      var dow = new Date(t).getUTCDay();
      if (dow !== 0 && dow !== 6) left--;
    }
    return utcToYmd(t);
  }

  // ---------- contract deadlines ----------
  function deadlineSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        milestone: { type: 'string', enum: MILESTONES.slice(), description: 'Closest category. Use "Other" if none fits.' },
        description: { type: 'string', description: 'What is due, 10 words or fewer (e.g. "Home inspection condition").' },
        date: { type: 'string', description: 'Only if the contract writes an explicit calendar date for this item: YYYY-MM-DD. Otherwise an empty string. Never calculate a date.' },
        offset_days: { type: 'number', description: 'For a relative deadline, the number of days (e.g. 10). 0 if not relative.' },
        offset_unit: { type: 'string', enum: UNITS.slice(), description: 'business_days only if the contract says business days; otherwise calendar_days. "none" if not relative.' },
        offset_from: { type: 'string', enum: FROMS.slice(), description: 'Which date the days count from. "none" if not relative.' },
        offset_direction: { type: 'string', enum: DIRS.slice(), description: '"after" or "before" the date above. "none" if not relative.' },
        page_reference: { type: 'string', description: 'Page number or range only, digits like "7" or "7-8". Empty string if not known.' },
        clause_text: { type: 'string', description: 'The deadline wording from the contract, 15 words or fewer.' }
      },
      required: ['milestone', 'description', 'date', 'offset_days', 'offset_unit', 'offset_from', 'offset_direction', 'page_reference', 'clause_text']
    };
  }

  function contractSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        summary: { type: 'string', description: 'One sentence: the property address and the key dates found. Do not include names of people.' },
        property_address: { type: 'string', description: 'Property address as written. Empty string if not found.' },
        acceptance_date: { type: 'string', description: 'Date the offer was accepted by all parties (also called effective date or binding agreement date), YYYY-MM-DD. Empty string if it is not written in the contract.' },
        closing_date: { type: 'string', description: 'Closing or completion date, YYYY-MM-DD. Empty string if not written.' },
        possession_date: { type: 'string', description: 'Possession date, YYYY-MM-DD. Empty string if not written.' },
        deadlines: { type: 'array', items: deadlineSchema(), description: 'Deposit, condition/contingency, inspection, financing, appraisal, title, insurance, walk-through, closing and possession deadlines. Max 20.' }
      },
      required: ['summary', 'property_address', 'acceptance_date', 'closing_date', 'possession_date', 'deadlines']
    };
  }

  function buildContractPrompt(settings) {
    var region = clean(settings && settings.region, 'not specified');
    var system = [
      'You are a real estate transaction coordinator reading a purchase and sale agreement.',
      'Extract the key dates and deadlines and return ONLY the JSON object matching the provided schema.',
      'Rules:',
      '- Do not invent anything. If something is not written in the document, leave it as an empty string (or "none" / 0).',
      '- Treat "conditions" (Canada) and "contingencies" (US) the same way.',
      '- Put a value in "date" ONLY when the contract writes an explicit calendar date for that item, as YYYY-MM-DD.',
      '- When a deadline is relative (for example "10 days after acceptance" or "5 business days before closing"), do NOT calculate the date. Fill offset_days, offset_unit, offset_from and offset_direction instead. The app does the calculation.',
      '- Use business_days only if the contract says business days. Otherwise use calendar_days.',
      '- acceptance_date is the date the offer became a binding agreement. If the contract only shows a signing date and it is unclear that it is the acceptance date, leave it empty.',
      '- milestone must be one of the allowed values. Use "Other" for anything else.',
      '- page_reference is digits only (for example "7" or "7-8"), or an empty string.',
      '- Keep description to 10 words or fewer and clause_text to 15 words or fewer, in the contract\'s own words.',
      '- At most 20 deadlines. Do not give legal advice or comment on whether terms are fair.',
      TONE
    ].join('\n');
    var user = [
      'Read the attached purchase agreement and return the dates and deadlines JSON.',
      'Region: ' + region + '.'
    ].join('\n');
    return { system: system, user: user, schema: contractSchema() };
  }

  // Turn the AI response into a clean object. Dates that are not real calendar dates become ''.
  function validateContract(obj) {
    if (!obj || typeof obj !== 'object') return { ok: false, error: 'The AI did not return an object.' };
    if (!Array.isArray(obj.deadlines)) return { ok: false, error: 'Missing deadlines list.' };
    var out = {
      summary: clean(obj.summary, ''),
      address: clean(obj.property_address, ''),
      acceptance: okYmd(obj.acceptance_date),
      closing: okYmd(obj.closing_date),
      possession: okYmd(obj.possession_date),
      deadlines: []
    };
    for (var i = 0; i < obj.deadlines.length && out.deadlines.length < 20; i++) {
      var d = obj.deadlines[i];
      if (!d || typeof d !== 'object') continue;
      var milestone = MILESTONES.indexOf(d.milestone) !== -1 ? d.milestone : 'Other';
      var description = clean(d.description, '').slice(0, 90);
      if (!description && milestone === 'Other') continue;
      var days = Math.round(Number(d.offset_days));
      if (!isFinite(days) || days < 0) days = 0;
      if (days > 400) days = 400;
      out.deadlines.push({
        milestone: milestone,
        description: description,
        date: okYmd(d.date),
        offset_days: days,
        offset_unit: UNITS.indexOf(d.offset_unit) !== -1 ? d.offset_unit : 'none',
        offset_from: FROMS.indexOf(d.offset_from) !== -1 ? d.offset_from : 'none',
        offset_direction: DIRS.indexOf(d.offset_direction) !== -1 ? d.offset_direction : 'none',
        page: REAL_AI.Validate.normalizePageRef(d.page_reference),
        clause: clean(d.clause_text, '').slice(0, 120)
      });
    }
    return { ok: true, data: out };
  }

  // Work out every date. Returns rows { milestone, description, page, ymd, how, basis }.
  // how = 'stated' | 'calculated' | 'missing'.
  function resolveDeadlines(data, todayYmdStr) {
    var bases = { acceptance: data.acceptance, closing: data.closing, possession: data.possession };
    var out = [];
    data.deadlines.forEach(function (d) {
      var r = { milestone: d.milestone, description: d.description, page: d.page, ymd: '', how: 'missing', basis: 'no date found' };
      if (d.date) {
        r.ymd = d.date; r.how = 'stated'; r.basis = 'date stated in the contract';
      } else if (d.offset_unit !== 'none' && d.offset_from !== 'none' && d.offset_direction !== 'none') {
        var business = d.offset_unit === 'business_days';
        var label = d.offset_days + (business ? ' business' : ' calendar') + ' day' + (d.offset_days === 1 ? '' : 's') +
          ' ' + d.offset_direction + ' ' + d.offset_from;
        var base = bases[d.offset_from];
        if (base) {
          var n = d.offset_direction === 'before' ? -d.offset_days : d.offset_days;
          r.ymd = business ? addBusinessDays(base, n) : addCalendarDays(base, n);
          r.how = 'calculated';
          r.basis = label + ' (' + base + ')' + (business ? '; weekends skipped, holidays not' : '');
        } else {
          r.basis = label + '; the ' + d.offset_from + ' date was not found';
        }
      }
      // Sanity check: far in the past or future usually means a misread.
      if (r.ymd && todayYmdStr) {
        var diff = (ymdToUtc(r.ymd) - ymdToUtc(todayYmdStr)) / DAY;
        if (diff < -400 || diff > 1830) {
          r.basis = 'date looks wrong (' + r.ymd + '); check the contract';
          r.ymd = ''; r.how = 'missing';
        }
      }
      out.push(r);
    });
    function has(m) { return out.some(function (r) { return r.milestone === m; }); }
    if (bases.closing && !has('Closing')) {
      out.push({ milestone: 'Closing', description: 'Closing date', page: '', ymd: bases.closing, how: 'stated', basis: 'closing date stated in the contract' });
    }
    if (bases.possession && !has('Possession')) {
      out.push({ milestone: 'Possession', description: 'Possession date', page: '', ymd: bases.possession, how: 'stated', basis: 'possession date stated in the contract' });
    }
    return out;
  }

  // ---------- follow-up message ----------
  function followUpSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        subject: { type: 'string', description: 'Email subject line, 8 words or fewer. Empty string for a text message.' },
        message: { type: 'string', description: 'The message body.' }
      },
      required: ['subject', 'message']
    };
  }

  function buildFollowUpPrompt(settings, ctx, channel) {
    var email = channel === 'email';
    var userName = clean(settings && settings.userName, REAL_AI.CONFIG.DEFAULT_USER_NAME_PLACEHOLDER);
    var lines = [
      'You write short follow-up messages from a real estate agent (' + userName + ') to a client or prospect.',
      email
        ? 'Write an EMAIL: a subject line of 8 words or fewer, then a body of about 90 words with a short greeting and a sign-off using the agent name.'
        : 'Write a TEXT MESSAGE: 1 to 3 short sentences, 50 words or fewer, conversational, no sign-off. The subject must be an empty string.',
      'Rules:',
      '- Use ONLY the facts in the context. Do not invent listings, prices, market statistics, offers, promises or appointments.',
      '- If recent conversations are given, refer to them naturally in your own words. Do not copy the log wording and do not mention that records are kept.',
      '- If upcoming deadlines are given and relevant, mention at most one, plainly.',
      '- End with one clear, low-pressure next step or question.',
      '- If it has been 30 or more days since the last contact, acknowledge the gap briefly without apologising at length.',
      '- Address the person by first name.',
      TONE,
      'Return ONLY valid JSON matching the provided schema.',
      '',
      '--- CONTEXT ---',
      JSON.stringify(ctx),
      '--- END CONTEXT ---'
    ];
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: followUpSchema() };
  }

  // ---------- daily brief ----------
  function briefSchema() {
    return {
      type: 'object',
      additionalProperties: false,
      properties: {
        headline: { type: 'string', description: 'One sentence summing up the day, 25 words or fewer.' },
        actions: {
          type: 'array',
          description: 'Up to 8 actions, most urgent first.',
          items: {
            type: 'object',
            additionalProperties: false,
            properties: {
              priority: { type: 'string', enum: ['high', 'medium', 'low'] },
              who_or_what: { type: 'string', description: 'Contact name or property address, 8 words or fewer.' },
              why: { type: 'string', description: 'Reason in 15 words or fewer, using only the data given.' },
              action: { type: 'string', description: 'Suggested action starting with a verb, 15 words or fewer.' }
            },
            required: ['priority', 'who_or_what', 'why', 'action']
          }
        },
        heads_up: { type: 'string', description: 'One optional sentence about the next few days. Empty string if none.' }
      },
      required: ['headline', 'actions', 'heads_up']
    };
  }

  function buildBriefPrompt(settings, data, todayLong) {
    var lines = [
      'You are a real estate agent\'s assistant preparing a short morning brief for ' + todayLong + '.',
      'Use ONLY the items in the data below. Do not invent contacts, properties, dates or numbers.',
      'The numbers named daysAway (negative means overdue) and daysSince... are already worked out. Use them as given and never calculate dates yourself.',
      'Order the actions: overdue deadlines, deadlines within 3 days, closings soon, overdue follow-ups (hot or active contacts first), showings today, then hot contacts who have gone quiet.',
      'Combine several items about the same person or deal into one action. At most 8 actions.',
      'Priority: high = overdue or due within 2 days; medium = within a week, or a follow-up due today; low = everything else.',
      'Each "why" and "action" is 15 words or fewer, and each action starts with a verb.',
      TONE,
      'Return ONLY valid JSON matching the provided schema.',
      '',
      '--- DATA ---',
      JSON.stringify(data),
      '--- END DATA ---'
    ];
    return { system: 'Return ONLY valid JSON matching the provided schema.', user: lines.join('\n'), schema: briefSchema() };
  }

  function validateBrief(obj) {
    if (!obj || typeof obj !== 'object') return { ok: false, error: 'The AI did not return an object.' };
    if (!Array.isArray(obj.actions)) return { ok: false, error: 'Missing actions list.' };
    var actions = [];
    for (var i = 0; i < obj.actions.length && actions.length < 8; i++) {
      var a = obj.actions[i];
      if (!a || typeof a !== 'object') continue;
      var act = clean(a.action, '');
      if (!act) continue;
      var pr = String(a.priority || '').toLowerCase();
      actions.push({
        priority: (pr === 'high' || pr === 'medium' || pr === 'low') ? pr : 'medium',
        who_or_what: clean(a.who_or_what, '').slice(0, 80),
        why: clean(a.why, '').slice(0, 160),
        action: act.slice(0, 160)
      });
    }
    return { ok: true, data: { headline: clean(obj.headline, ''), actions: actions, heads_up: clean(obj.heads_up, '') } };
  }

  return {
    MILESTONES: MILESTONES,
    ymdToUtc: ymdToUtc,
    utcToYmd: utcToYmd,
    okYmd: okYmd,
    addCalendarDays: addCalendarDays,
    addBusinessDays: addBusinessDays,
    buildContractPrompt: buildContractPrompt,
    validateContract: validateContract,
    resolveDeadlines: resolveDeadlines,
    buildFollowUpPrompt: buildFollowUpPrompt,
    buildBriefPrompt: buildBriefPrompt,
    validateBrief: validateBrief
  };
})();