
/**
 * Prompt Library — Google Apps Script backend
 *
 * Columns:
 * A Title | B Description | C Prompt | D Status | E Topic | F Created
 */

const SHEET_ID = '1HwLkLRsvUBCweMZn8CQDmhRclXUno20OnvLVQcExVB0';
const ACCESS_KEY = 'tgfPrompts34';

const HEADERS = ['Title', 'Description', 'Prompt', 'Status', 'Topic', 'Created'];

const MAX_CHARS = 45000;
const DEFAULT_LIMIT = 50;
const MAX_LIMIT = 100;


/* HELPERS */

function sheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];

  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }

  return sh;
}

function clean_(value) {
  return String(value == null ? '' : value).trim().slice(0, MAX_CHARS);
}

function safeString_(value) {
  return value == null ? '' : String(value);
}

function normalize_(value) {
  return clean_(value).toLocaleLowerCase();
}

/**
 * Groups statuses without considering letter case.
 * Example: Draft, draft and DRAFT become one option.
 * Keeps the first non-empty spelling encountered.
 */
function uniqueStatuses_(values) {
  const seen = new Map();

  values.forEach(value => {
    const displayValue = clean_(value);
    const normalizedValue = normalize_(displayValue);

    if (normalizedValue && !seen.has(normalizedValue)) {
      seen.set(normalizedValue, displayValue);
    }
  });

  return Array.from(seen.values()).sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: 'base' })
  );
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


/* GET PROMPTS */
function doGet(e) {
  try {
    const params = e && e.parameter ? e.parameter : {};

    if (params.key !== ACCESS_KEY) {
      return json_({
        ok: false,
        error: 'unauthorized'
      });
    }

    const page = Math.max(1, parseInt(params.page, 10) || 1);

    const limit = Math.min(
      MAX_LIMIT,
      Math.max(1, parseInt(params.limit, 10) || DEFAULT_LIMIT)
    );

    // Normalize the selected status and search query.
    const statusFilter = normalize_(params.status || '');
    const searchQuery = normalize_(params.q || '');

    const sh = sheet_();
    const lastRow = sh.getLastRow();

    if (lastRow < 2) {
      return json_({
        ok: true,
        rows: [],
        statuses: [],
        total: 0,
        page: page,
        hasMore: false
      });
    }

    // Read all records once.
    const values = sh
      .getRange(2, 1, lastRow - 1, 6)
      .getDisplayValues();

    // Build the complete status list.
    const statuses = uniqueStatuses_(
      values.map(row => row[3])
    );

    // Convert sheet rows into objects.
    let rows = values.map((r, index) => ({
      row: index + 2,
      title: safeString_(r[0]),
      description: safeString_(r[1]),
      prompt: safeString_(r[2]),
      status: safeString_(r[3]).trim(),
      topic: safeString_(r[4]),
      created: safeString_(r[5])
    }));

    // Ignore completely empty records.
    rows = rows.filter(r => r.title.trim() !== '');

    // Show newest records first.
    rows.reverse();

    // Apply status filter, ignoring capitalization and extra spaces.
    if (statusFilter) {
      rows = rows.filter(r =>
        normalize_(r.status) === statusFilter
      );
    }

    // Apply search filter.
    if (searchQuery) {
      rows = rows.filter(r => {
        const searchableText = normalize_([
          r.title,
          r.description,
          r.prompt,
          r.status,
          r.topic
        ].join(' '));

        return searchableText.includes(searchQuery);
      });
    }

    // Total after applying filters.
    const total = rows.length;

    // Pagination.
    const startIndex = (page - 1) * limit;

    const pageRows = rows.slice(
      startIndex,
      startIndex + limit
    );

    return json_({
      ok: true,
      debug: {
        receivedStatus: params.status || '',
        normalizedStatus: statusFilter,
        recordsAfterFiltering: total,
        deploymentCheck: 'STATUS_FILTER_TEST_2026'
      },
      rows: pageRows,
      statuses: statuses,
      total: total,
      page: page,
      hasMore: startIndex + limit < total
    });
  } catch (err) {
    return json_({
      ok: false,
      error: String(err)
    });
  }
}



/* SAVE PROMPT */

function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    const p = JSON.parse(e.postData.contents || '{}');

    if (p.key !== ACCESS_KEY) {
      return json_({
        ok: false,
        error: 'unauthorized'
      });
    }

    const title = clean_(p.title);
    const prompt = clean_(p.prompt);

    if (!title || !prompt) {
      return json_({
        ok: false,
        error: 'title and prompt are required'
      });
    }

    lock.waitLock(10000);

    const sh = sheet_();
    const newRow = sh.getLastRow() + 1;

    const range = sh.getRange(newRow, 1, 1, 6);

    range.setNumberFormat('@');

    range.setValues([[
      title,
      clean_(p.description),
      prompt,
      clean_(p.status),
      clean_(p.topic),
      new Date().toISOString()
    ]]);

    return json_({
      ok: true
    });

  } catch (err) {
    return json_({
      ok: false,
      error: String(err)
    });

  } finally {
    try {
      lock.releaseLock();
    } catch (x) {}
  }
}