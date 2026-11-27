/**
 * Intake / Routing Tracker — demo
 * -------------------------------------------------------------------
 * Takes incoming items (rows in a Sheet), applies routing rules to tag
 * and assign each one, flags items that are waiting too long, and can
 * optionally use an AI step to classify free-text requests.
 *
 * Clean, generic demo. No company data, no proprietary logic — a
 * reusable technique written from scratch.
 *
 * What it shows:
 *   - a small rule engine for routing / tagging work
 *   - an SLA / ageing flag for items sitting too long
 *   - an OPTIONAL AI classification step, with the API key read from
 *     Script Properties (never hardcoded) and a safe fallback if the
 *     key is absent
 *
 * Setup:
 *   1. Create a Sheet with one tab "Intake".
 *   2. Script Properties: SHEET_ID = the Sheet's ID.
 *      (Optional, for the AI step) AI_API_KEY = your model API key.
 *   3. Run setup() once to add headers.
 *   4. Run demoSeed() to add sample rows, then processIntake().
 * -------------------------------------------------------------------
 */

// ---- Config ---------------------------------------------------------

function sheetId_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID not set (Project Settings → Script Properties).');
  return id;
}

var TAB = 'Intake';
var SLA_HOURS = 24;              // flag items older than this and still open

// Simple keyword routing rules. First match wins.
var ROUTING_RULES = [
  { match: /urgent|asap|rush/i,         category: 'Rush',     owner: 'lead' },
  { match: /invoice|billing|payment/i,  category: 'Finance',  owner: 'finance-queue' },
  { match: /bug|error|broken|fault/i,   category: 'Support',  owner: 'support-queue' },
  { match: /image|photo|asset|retouch/i,category: 'Studio',   owner: 'studio-queue' }
];
var DEFAULT_ROUTE = { category: 'General', owner: 'general-queue' };

// ---- Setup ----------------------------------------------------------

function setup() {
  var ss = SpreadsheetApp.openById(sheetId_());
  var sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Received', 'Item ID', 'Request Text', 'Category', 'Owner', 'Status', 'Flag']);
  }
  Logger.log('Setup complete.');
}

// ---- Main pass ------------------------------------------------------

/** Route any unrouted rows and flag anything ageing past the SLA. */
function processIntake() {
  var ss = SpreadsheetApp.openById(sheetId_());
  var sh = ss.getSheetByName(TAB);
  var data = sh.getDataRange().getValues();
  var now = new Date();

  for (var i = 1; i < data.length; i++) {       // skip header
    var row = data[i];
    var received = row[0];
    var text = String(row[2] || '');
    var category = row[3];
    var owner = row[4];
    var status = String(row[5] || 'Open');
    var flag = '';

    // Route if not yet routed.
    if (!category) {
      var route = routeItem_(text);
      category = route.category;
      owner = route.owner;
    }

    // SLA / ageing flag.
    if (status.toLowerCase() === 'open' && received instanceof Date) {
      var ageHours = (now - received) / (1000 * 60 * 60);
      if (ageHours > SLA_HOURS) flag = 'OVERDUE';
    }

    sh.getRange(i + 1, 4, 1, 4).setValues([[category, owner, status, flag]]);
  }
  Logger.log('Intake processed.');
}

// ---- Routing --------------------------------------------------------

/**
 * Decide category + owner for one item.
 * Tries keyword rules first; if none match and the AI step is
 * configured, asks the model to classify. Falls back to default.
 */
function routeItem_(text) {
  for (var i = 0; i < ROUTING_RULES.length; i++) {
    if (ROUTING_RULES[i].match.test(text)) {
      return { category: ROUTING_RULES[i].category, owner: ROUTING_RULES[i].owner };
    }
  }
  var aiCategory = classifyWithAI_(text);   // null if AI not configured / fails
  if (aiCategory) {
    return { category: aiCategory, owner: aiCategory.toLowerCase() + '-queue' };
  }
  return { category: DEFAULT_ROUTE.category, owner: DEFAULT_ROUTE.owner };
}

// ---- Optional AI classification ------------------------------------

/**
 * Classify free text into one of the known categories using an AI model.
 * Returns a category string, or null if the key is absent or the call fails
 * (so routing always degrades gracefully to the rule-based default).
 *
 * The API key is read from Script Properties — never hardcoded. The exact
 * endpoint/payload below is a placeholder shape: adjust it to the provider
 * you actually use, per their official docs.
 */
function classifyWithAI_(text) {
  var key = PropertiesService.getScriptProperties().getProperty('AI_API_KEY');
  if (!key) return null;                      // AI step is optional

  var categories = ['Rush', 'Finance', 'Support', 'Studio', 'General'];
  var prompt = 'Classify this request into exactly one of these categories: ' +
    categories.join(', ') + '. Reply with only the category word.\n\nRequest: ' + text;

  try {
    // Placeholder request. Replace URL, headers and body to match your
    // provider's API. Keep the key in the header, from Script Properties.
    var response = UrlFetchApp.fetch('https://api.example-model-provider.com/v1/classify', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'Authorization': 'Bearer ' + key },
      payload: JSON.stringify({ input: prompt }),
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) return null;

    var result = JSON.parse(response.getContentText());
    var answer = String(result.output || '').trim();

    // Only accept a known category; otherwise fall back.
    return categories.indexOf(answer) !== -1 ? answer : null;
  } catch (err) {
    Logger.log('AI classify failed, falling back: %s', err);
    return null;
  }
}

// ---- Demo -----------------------------------------------------------

function demoSeed() {
  var ss = SpreadsheetApp.openById(sheetId_());
  var sh = ss.getSheetByName(TAB);
  var now = new Date();
  var old = new Date(now.getTime() - 30 * 60 * 60 * 1000); // 30h ago

  sh.appendRow([now, 'REQ-001', 'Please rush this, needed ASAP', '', '', 'Open', '']);
  sh.appendRow([now, 'REQ-002', 'Question about an invoice', '', '', 'Open', '']);
  sh.appendRow([old, 'REQ-003', 'The export is broken', '', '', 'Open', '']);
  sh.appendRow([now, 'REQ-004', 'Need product images retouched', '', '', 'Open', '']);
  sh.appendRow([now, 'REQ-005', 'General enquiry about the process', '', '', 'Open', '']);

  processIntake();
}
