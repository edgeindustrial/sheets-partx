const OPENAI_ENDPOINT = 'https://api.openai.com/v1/chat/completions';
const OPENAI_MODEL = 'gpt-4o-mini';
const CACHE_TTL_SECONDS = 21600; // 6 hours (max allowed by CacheService)

// ---- Bulk / batch tuning ----
const TITLES_PER_REQUEST = 100;   // titles sent to OpenAI in ONE API call
const REQUESTS_PER_ROUND = 2;     // API calls sent in parallel per round (set to 1 if you hit 429s or timeouts)
const MAX_RETRIES = 3;            // attempts per request (429 / 5xx / network / malformed response)
const MAX_RUNTIME_MS = 150000;    // stop starting new rounds after 2.5 min (hard limit is 6 min;
                                  // a round can take up to ~60s per attempt, so keep headroom)
const RESUME_DELAY_MS = 60000;    // auto-resume this long after a run pauses
const RESUME_STATE_KEY = 'BATCH_RESUME_STATE';
const RESUME_HANDLER = 'resumeBatchJob';

/**
 * Adds a custom menu to run batch extraction with flexible boolean options.
 * NOTE: Requires the V8 runtime (Project Settings > Enable Chrome V8).
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Part Extractor')
    .addItem('Extract Both (Manufacturer & Part #)', 'runBatchBoth')
    .addItem('Extract Manufacturer Only', 'runBatchManufacturerOnly')
    .addItem('Extract Part Number(s) Only', 'runBatchPartNumberOnly')
    .addSeparator()
    .addItem('Stop Auto-Resume', 'stopAutoResume')
    .addItem('Set OpenAI API Key', 'promptForApiKey')
    .addToUi();
}

function runBatchBoth() {
  processTitleColumnBatch(true, true);
}

function runBatchManufacturerOnly() {
  processTitleColumnBatch(true, false);
}

function runBatchPartNumberOnly() {
  processTitleColumnBatch(false, true);
}

/**
 * Prompts the user to save their OpenAI API key securely in Script Properties.
 * Running any menu item once also triggers the authorization dialog that
 * custom functions (=EXTRACTPARTINFO) need in order to call UrlFetchApp.
 */
function promptForApiKey() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'OpenAI API Key',
    'Enter your OpenAI API key (sk-...):',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() === ui.Button.OK) {
    const key = response.getResponseText().trim();
    if (!key) {
      ui.alert('API key cannot be empty.');
      return;
    }
    PropertiesService.getScriptProperties().setProperty('OPENAI_API_KEY', key);
    ui.alert('OpenAI API key saved.');
  }
}

/**
 * Parses a boolean flag robustly. Handles real booleans, the strings
 * "TRUE"/"FALSE", numbers, and empty/missing values (-> default).
 */
function parseBool_(value, defaultValue) {
  if (value === undefined || value === null || value === '') return defaultValue;
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  const s = String(value).trim().toLowerCase();
  if (s === 'true' || s === 'yes' || s === '1') return true;
  if (s === 'false' || s === 'no' || s === '0') return false;
  return defaultValue;
}

/**
 * Custom function for use directly inside spreadsheet cells:
 *   =EXTRACTPARTINFO(A2)
 *   =EXTRACTPARTINFO(A2, TRUE, TRUE)
 *   =EXTRACTPARTINFO(A2, TRUE, FALSE)
 *   =EXTRACTPARTINFO(A2, FALSE, TRUE)
 *   =EXTRACTPARTINFO(A2:A50)   (a range is sent in bulk, up to 100 titles per API call)
 *
 * Tip: for large sheets, use the "Part Extractor" menu instead. Custom functions
 * time out after 30 seconds.
 *
 * @param {string|string[][]} title The listing title text (or a range of titles).
 * @param {boolean=} manufacturer Whether to include manufacturer (default: true).
 * @param {boolean=} part_number Whether to include part number(s) (default: true).
 * @return {string|string[][]} Formatted output.
 * @customfunction
 */
function EXTRACTPARTINFO(title, manufacturer, part_number) {
  const includeMfg = parseBool_(manufacturer, true);
  const includePart = parseBool_(part_number, true);

  if (!includeMfg && !includePart) {
    return Array.isArray(title) ? title.map(row => row.map(() => '')) : '';
  }

  // Range input: process all non-empty titles in bulk.
  if (Array.isArray(title)) {
    const out = title.map(row => row.map(() => ''));
    const positions = [];
    const titles = [];
    title.forEach((row, r) => row.forEach((cell, c) => {
      const t = String(cell === null || cell === undefined ? '' : cell).trim();
      if (t) {
        positions.push([r, c]);
        titles.push(t);
      }
    }));
    if (titles.length === 0) return out;

    let results;
    try {
      results = extractTitles_(titles);
    } catch (e) {
      const msg = 'ERROR: ' + String(e.message).slice(0, 150);
      positions.forEach(p => { out[p[0]][p[1]] = msg; });
      return out;
    }
    positions.forEach((p, i) => {
      const res = results[i];
      out[p[0]][p[1]] = (res && res.parsed)
        ? formatPartInfoOutput_(res.parsed, includeMfg, includePart)
        : 'ERROR: ' + String((res && res.error) || 'Unknown error').slice(0, 150);
    });
    return out;
  }

  // Single cell.
  if (!title || String(title).trim() === '') {
    return '';
  }

  try {
    const res = extractTitles_([String(title).trim()])[0];
    if (res && res.parsed) {
      return formatPartInfoOutput_(res.parsed, includeMfg, includePart);
    }
    return 'ERROR: ' + String((res && res.error) || 'Unknown error').slice(0, 150);
  } catch (e) {
    return 'ERROR: ' + String(e.message).slice(0, 150);
  }
}

// =====================================================================
// Batch processing (bulk requests + auto-resume)
// =====================================================================

/**
 * Entry point from the menu. Starts a new batch job on the active sheet.
 * If the job can't finish within the time limit, it saves progress and
 * schedules itself to continue automatically until every row is done.
 */
function processTitleColumnBatch(manufacturer, part_number) {
  const ui = SpreadsheetApp.getUi();
  const includeMfg = parseBool_(manufacturer, true);
  const includePart = parseBool_(part_number, true);

  if (!includeMfg && !includePart) {
    ui.alert('At least one of manufacturer or part_number must be TRUE.');
    return;
  }

  // A fresh manual start replaces any earlier auto-resume job.
  clearResumeTriggers_();

  const state = {
    sheetName: SpreadsheetApp.getActiveSheet().getName(),
    includeMfg: includeMfg,
    includePart: includePart,
    updated: 0,
    failed: 0
  };
  runBatchJob_(state, true);
}

/**
 * Trigger handler: continues a paused batch job. Must be a global function
 * with no trailing underscore so the trigger can find it.
 */
function resumeBatchJob() {
  clearResumeTriggers_();
  const raw = PropertiesService.getScriptProperties().getProperty(RESUME_STATE_KEY);
  if (!raw) return;
  let state;
  try {
    state = JSON.parse(raw);
  } catch (e) {
    PropertiesService.getScriptProperties().deleteProperty(RESUME_STATE_KEY);
    return;
  }
  runBatchJob_(state, false);
}

/**
 * Menu item: cancels a scheduled auto-resume.
 */
function stopAutoResume() {
  clearResumeTriggers_();
  PropertiesService.getScriptProperties().deleteProperty(RESUME_STATE_KEY);
  notify_('Part Extractor', 'Auto-resume cancelled. Rows already processed are saved.', true);
}

function runBatchJob_(state, interactive) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(state.sheetName);
  if (!sheet) {
    finishJob_('Sheet "' + state.sheetName + '" not found.', interactive);
    return;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    finishJob_('No data rows found.', interactive);
    return;
  }

  const headers = data[0].map(h => String(h).trim());
  const titleColIdx = headers.findIndex(h => h.toLowerCase() === 'title');
  if (titleColIdx === -1) {
    finishJob_('Could not find a column named "title".', interactive);
    return;
  }

  const targetHeaderName = getTargetColumnHeader_(state.includeMfg, state.includePart);
  let outColIdx = headers.findIndex(h => h.toLowerCase() === targetHeaderName.toLowerCase());
  if (outColIdx === -1) {
    outColIdx = headers.length;
    const needed = outColIdx + 1;
    if (sheet.getMaxColumns() < needed) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), needed - sheet.getMaxColumns());
    }
    sheet.getRange(1, needed).setValue(targetHeaderName);
  }

  const numRows = data.length - 1;
  const outRange = sheet.getRange(2, outColIdx + 1, numRows, 1);
  const outValues = outRange.getValues();

  // Collect rows that still need processing.
  const pending = [];
  for (let r = 1; r < data.length; r++) {
    const titleVal = String(data[r][titleColIdx] || '').trim();
    const existingVal = String(outValues[r - 1][0] || '').trim();
    if (titleVal && existingVal === '') {
      pending.push({ idx: r - 1, title: titleVal });
    }
  }

  if (pending.length === 0) {
    finishJob_('Nothing left to process in "' + targetHeaderName + '".', interactive);
    return;
  }

  const ROUND_SIZE = TITLES_PER_REQUEST * REQUESTS_PER_ROUND;
  const startTime = Date.now();
  let runUpdated = 0;
  let runFailed = 0;
  let lastError = '';
  let timedOut = false;
  let fatal = false;

  try {
    for (let i = 0; i < pending.length; i += ROUND_SIZE) {
      if (Date.now() - startTime > MAX_RUNTIME_MS) {
        timedOut = true;
        break;
      }

      const round = pending.slice(i, i + ROUND_SIZE);
      const results = extractTitles_(round.map(c => c.title));

      round.forEach((item, k) => {
        const res = results[k];
        if (res && res.parsed) {
          outValues[item.idx][0] = formatPartInfoOutput_(res.parsed, state.includeMfg, state.includePart);
          runUpdated++;
        } else {
          runFailed++; // cell stays empty so a re-run will retry it
          lastError = (res && res.error) ? String(res.error) : 'Unknown error';
          if (res && res.fatal) fatal = true;
        }
      });

      outRange.setValues(outValues); // save progress after every round
      if (fatal) break;
    }
  } finally {
    outRange.setValues(outValues);
  }

  state.updated += runUpdated;
  state.failed += runFailed;

  const remainingMsg = timedOut ? ' (more rows remain)' : '';
  const summary =
    'Column: "' + targetHeaderName + '"\n' +
    'This run: ' + runUpdated + ' updated, ' + runFailed + ' failed' + remainingMsg + '\n' +
    'Total so far: ' + state.updated + ' updated, ' + state.failed + ' failed' +
    (lastError ? '\nLast error: ' + lastError.slice(0, 200) : '') +
    (!timedOut && runFailed > 0 ? '\n\nFailed rows were left empty. Run the same menu item again to retry them.' : '');

  if (timedOut && !fatal && runUpdated > 0) {
    // Save state and schedule the next run.
    PropertiesService.getScriptProperties().setProperty(RESUME_STATE_KEY, JSON.stringify(state));
    ScriptApp.newTrigger(RESUME_HANDLER).timeBased().after(RESUME_DELAY_MS).create();
    notify_('Part Extractor - paused',
      summary + '\n\nAuto-resume scheduled in about 1 minute. You can close the sheet.\n' +
      'Use "Part Extractor > Stop Auto-Resume" to cancel.', interactive);
  } else {
    PropertiesService.getScriptProperties().deleteProperty(RESUME_STATE_KEY);
    notify_(fatal ? 'Part Extractor - stopped' : 'Part Extractor - done',
      summary + (fatal ? '\n\nStopped because of an authentication/configuration error.' : ''),
      interactive);
  }
}

function finishJob_(message, interactive) {
  PropertiesService.getScriptProperties().deleteProperty(RESUME_STATE_KEY);
  notify_('Part Extractor', message, interactive);
}

/**
 * Shows a dialog when run from the menu, or a toast when run from a trigger
 * (triggers have no UI context). Always logs.
 */
function notify_(title, message, interactive) {
  Logger.log(title + ': ' + message);
  try {
    if (interactive) {
      SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      SpreadsheetApp.getActive().toast(message.replace(/\n/g, ' | ').slice(0, 250), title, 15);
    }
  } catch (e) {
    // No UI available; the log entry above is enough.
  }
}

function clearResumeTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === RESUME_HANDLER) {
      ScriptApp.deleteTrigger(t);
    }
  });
}

// =====================================================================
// Extraction core: cache -> dedupe -> bulk requests (100 titles each)
// =====================================================================

/**
 * Extracts part info for a list of titles.
 * Returns an array aligned with `titles`, each item either
 *   { parsed: {manufacturer, part_numbers} } or { error, status, fatal }.
 * Uses the cache first, de-duplicates identical titles, packs the remaining
 * unique titles into requests of TITLES_PER_REQUEST, and sends up to
 * REQUESTS_PER_ROUND requests in parallel.
 */
function extractTitles_(titles) {
  const results = new Array(titles.length);
  const cache = CacheService.getScriptCache();
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!apiKey) {
    return titles.map(() => ({
      error: 'Missing OPENAI_API_KEY. Run "Part Extractor > Set OpenAI API Key" first.',
      fatal: true
    }));
  }

  // 1) Cache hits and de-duplication.
  const uniqueTitles = [];       // unique uncached titles that need an API call
  const keyToUniquePos = {};     // cacheKey -> position in uniqueTitles
  const itemKeys = titles.map(t => buildCacheKey_(t));

  titles.forEach((t, i) => {
    const key = itemKeys[i];
    const cached = cache.get(key);
    if (cached) {
      try {
        results[i] = { parsed: JSON.parse(cached) };
        return;
      } catch (e) { /* corrupt cache entry: fall through */ }
    }
    if (!(key in keyToUniquePos)) {
      keyToUniquePos[key] = uniqueTitles.length;
      uniqueTitles.push(t);
    }
  });

  // 2) Bulk fetch for unique uncached titles.
  const fetched = fetchBulkWithRetry_(uniqueTitles, apiKey);

  // 3) Distribute results and write to cache.
  titles.forEach((t, i) => {
    if (results[i]) return;
    const res = fetched[keyToUniquePos[itemKeys[i]]];
    results[i] = res;
    if (res && res.parsed) {
      try {
        cache.put(itemKeys[i], JSON.stringify(res.parsed), CACHE_TTL_SECONDS);
      } catch (e) { /* best-effort */ }
    }
  });

  return results;
}

/**
 * Splits `titles` into groups of TITLES_PER_REQUEST, sends them (in parallel
 * rounds of REQUESTS_PER_ROUND), and retries failed groups.
 * A group fails as a whole if the response is an HTTP error or malformed.
 * If the response is valid but omits some ids, only those titles fail.
 */
function fetchBulkWithRetry_(titles, apiKey) {
  const results = new Array(titles.length);
  if (titles.length === 0) return results;

  // Build groups of {id, title}. The id is the title's position in `titles`.
  const groups = [];
  for (let i = 0; i < titles.length; i += TITLES_PER_REQUEST) {
    const items = [];
    for (let j = i; j < Math.min(i + TITLES_PER_REQUEST, titles.length); j++) {
      items.push({ id: j, title: titles[j] });
    }
    groups.push(items);
  }

  let pendingGroups = groups.map((_, g) => g);

  for (let attempt = 0; attempt < MAX_RETRIES && pendingGroups.length > 0; attempt++) {
    const nextPending = [];

    // Send pending groups in parallel waves of REQUESTS_PER_ROUND.
    for (let w = 0; w < pendingGroups.length; w += REQUESTS_PER_ROUND) {
      const wave = pendingGroups.slice(w, w + REQUESTS_PER_ROUND);
      const requests = wave.map(g => buildRequest_(groups[g], apiKey));

      let responses = null;
      let networkError = '';
      try {
        responses = UrlFetchApp.fetchAll(requests);
      } catch (e) {
        networkError = String(e.message || e);
      }

      wave.forEach((g, k) => {
        const items = groups[g];

        if (!responses) {
          setGroupError_(results, items, { error: 'Network error: ' + networkError });
          nextPending.push(g);
          return;
        }

        const code = responses[k].getResponseCode();
        const body = responses[k].getContentText();

        if (code >= 200 && code < 300) {
          const map = parseBulkBody_(body);
          if (map === null) {
            setGroupError_(results, items, { error: 'Malformed response for a group of ' + items.length + ' titles' });
            nextPending.push(g);
          } else {
            items.forEach(item => {
              const parsed = map[String(item.id)];
              results[item.id] = parsed
                ? { parsed: parsed }
                : { error: 'Title missing from API response' };
            });
          }
        } else if (code === 429 || code >= 500) {
          setGroupError_(results, items, { error: 'OpenAI API error (' + code + '): ' + body.slice(0, 300), status: code });
          nextPending.push(g);
        } else {
          setGroupError_(results, items, {
            error: 'OpenAI API error (' + code + '): ' + body.slice(0, 300),
            status: code,
            fatal: code === 401 || code === 403
          });
        }
      });
    }

    pendingGroups = nextPending;
    if (pendingGroups.length > 0 && attempt < MAX_RETRIES - 1) {
      Utilities.sleep(Math.pow(2, attempt) * 1000 + Math.floor(Math.random() * 500));
    }
  }

  return results;
}

function setGroupError_(results, items, err) {
  items.forEach(item => {
    results[item.id] = err;
  });
}

function getSystemPrompt_() {
  return [
    'You extract industrial equipment metadata from e-commerce/Terapeak listing titles.',
    'The user message is a JSON array of objects: [{"id": <number>, "title": "<listing title>"}, ...].',
    'Return ONLY a valid JSON object of this exact shape:',
    '{"results": [{"id": <same id>, "manufacturer": "<string>", "part_numbers": ["<string>", ...]}, ...]}',
    'Return exactly one result object per input object, using the same "id" values. Never skip, merge, or add items.',
    'Process every title independently; information from one title must never be used for another.',
    'Rules for each title:',
    '- "manufacturer": Canonical brand/manufacturer name (e.g., "Allen-Bradley", "Siemens", "Omron"). Use "n/a" if missing or uncertain.',
    '- "part_numbers": Array of primary catalog/model/part numbers only. Include multiple part numbers if the title lists both a drive/unit and an internal/option/accessory module.',
    '- Exclude series names (e.g., "KINETIX 6000", "PowerFlex"), series designations ("SER. C", "Series A"), electrical/mechanical ratings ("230V", "5000 RPM", "1.58Nm"), condition words ("Tested"), and short internal seller bin codes (e.g., "S-311", "AC-804").',
    '- If no part number is present or cannot be determined confidently, return an empty array [].'
  ].join('\n');
}

function buildRequest_(items, apiKey) {
  return {
    url: OPENAI_ENDPOINT,
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify({
      model: OPENAI_MODEL,
      temperature: 0,
      max_tokens: 12000,
      response_format: { type: 'json_object' },
      messages: [
        { role: 'system', content: getSystemPrompt_() },
        { role: 'user', content: JSON.stringify(items) }
      ]
    }),
    muteHttpExceptions: true
  };
}

/**
 * Parses a bulk response body into a map: String(id) -> {manufacturer, part_numbers}.
 * Returns null if the body is malformed (bad JSON, missing "results" array,
 * or truncated output), so the caller can treat the whole group as failed.
 */
function parseBulkBody_(bodyText) {
  try {
    const apiJson = JSON.parse(bodyText);
    const choice = apiJson?.choices?.[0];
    if (!choice || choice.finish_reason === 'length') return null;

    const obj = JSON.parse(choice.message?.content || '{}');
    if (!obj || !Array.isArray(obj.results)) return null;

    const map = {};
    obj.results.forEach(item => {
      if (item && item.id !== undefined && item.id !== null) {
        map[String(item.id)] = {
          manufacturer: normalizeManufacturer_(item.manufacturer),
          part_numbers: normalizePartNumbers_(item.part_numbers)
        };
      }
    });
    return map;
  } catch (e) {
    return null;
  }
}

/**
 * Builds a collision-resistant cache key by hashing the full title.
 */
function buildCacheKey_(title) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5,
    title,
    Utilities.Charset.UTF_8
  );
  return 'part_v4_' + Utilities.base64EncodeWebSafe(digest);
}

// =====================================================================
// Formatting helpers
// =====================================================================

function getTargetColumnHeader_(includeMfg, includePart) {
  if (includeMfg && includePart) return 'extracted_part_info';
  if (includeMfg) return 'manufacturer';
  return 'part_number';
}

function formatPartInfoOutput_(parsed, includeMfg, includePart) {
  const mfgClean = normalizeManufacturer_(parsed.manufacturer);
  const partClean = normalizePartNumbers_(parsed.part_numbers);

  if (includeMfg && includePart) {
    return `${mfgClean} | ${partClean}`;
  }
  if (includeMfg) {
    return mfgClean;
  }
  return partClean;
}

function normalizeManufacturer_(rawMfg) {
  if (typeof rawMfg !== 'string') return 'n/a';
  const trimmed = rawMfg.trim();
  if (!trimmed || trimmed.toLowerCase() === 'n/a' || trimmed.toLowerCase() === 'na') {
    return 'n/a';
  }
  return trimmed;
}

function normalizePartNumbers_(rawParts) {
  let partsList = [];

  if (Array.isArray(rawParts)) {
    partsList = rawParts
      .flatMap(item => String(item || '').split(','))
      .map(p => p.trim())
      .filter(p => p && p.toLowerCase() !== 'n/a' && p.toLowerCase() !== 'na');
  } else if (typeof rawParts === 'string') {
    partsList = rawParts
      .split(',')
      .map(p => p.trim())
      .filter(p => p && p.toLowerCase() !== 'n/a' && p.toLowerCase() !== 'na');
  }

  if (partsList.length === 0) {
    return 'n/a';
  }

  // Deduplicate while preserving order
  return Array.from(new Set(partsList)).join(', ');
}
