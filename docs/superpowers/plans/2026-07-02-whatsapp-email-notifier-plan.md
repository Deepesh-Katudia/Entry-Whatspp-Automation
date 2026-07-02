# WhatsApp Email Notifier Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a Google Apps Script project that watches labeled Gmail threads, extracts content (PDF via OCR or plain text), matches it against user-managed sender templates to pull structured fields, sends a WhatsApp message via WaSender's API with retry/alerting, and exposes a web dashboard for managing watched labels and templates without editing code.

**Architecture:** One Apps Script project split into (1) pure, Jest-testable logic modules (text truncation, retry/backoff math, template matching, field extraction, message formatting, sheet-row parsing) and (2) thin Apps Script glue modules (Gmail, Drive/OCR, Sheets, UrlFetchApp, HtmlService) that call the pure modules. Configuration (watched labels, sender templates) lives in a Google Sheet, managed either directly or via an Apps Script Web App dashboard.

**Tech Stack:** Google Apps Script (V8 runtime), `clasp` for local development/push, Jest for unit testing pure logic, plain HTML/CSS/vanilla JS for the dashboard (served via `HtmlService`), WaSender HTTP API.

## Global Constraints

- No paid services or hosting — Apps Script free tier only, WaSender subscription is already active and out of scope to change.
- WaSender API retry policy: 3 attempts, exponential backoff 2000ms / 4000ms / 8000ms.
- WhatsApp message truncation limit: 3500 characters.
- Dedup label name: `WA-Processed`.
- Config Google Sheet tabs: `Labels` and `Templates` (exact schema in spec).
- Dashboard deployed as Apps Script Web App with "Execute as: Me" / "Who has access: Only myself" — single-user, no separate auth system.
- WaSender API key and group ID live only in Script Properties (`PropertiesService`), never in source, never exposed on the dashboard.
- Time-driven trigger interval: every 5 minutes.
- Spec reference: `docs/superpowers/specs/2026-07-02-whatsapp-email-notifier-design.md`

---

## File Structure

```
entry-whatsapp/
├── package.json
├── jest.config.js
├── .gitignore
├── .clasp.json                  (created in Task 12, contains real scriptId)
├── src/
│   ├── appsscript.json          (Apps Script manifest)
│   ├── textUtils.js             (pure, tested)
│   ├── retryPolicy.js           (pure, tested)
│   ├── templateMatcher.js       (pure, tested)
│   ├── fieldExtractor.js        (pure, tested)
│   ├── messageFormatter.js      (pure, tested)
│   ├── sheetParsing.js          (pure, tested)
│   ├── sheetStore.js            (Apps Script glue, manual verification)
│   ├── pdfExtractor.js          (Apps Script glue, manual verification)
│   ├── wasenderClient.js        (Apps Script glue, manual verification)
│   ├── Code.js                  (main orchestration, manual verification)
│   ├── WebApp.js                (dashboard server functions)
│   └── Dashboard.html           (dashboard UI)
├── tests/
│   ├── textUtils.test.js
│   ├── retryPolicy.test.js
│   ├── templateMatcher.test.js
│   ├── fieldExtractor.test.js
│   ├── messageFormatter.test.js
│   └── sheetParsing.test.js
└── docs/
    ├── SETUP.md
    └── superpowers/
        ├── specs/2026-07-02-whatsapp-email-notifier-design.md
        └── plans/2026-07-02-whatsapp-email-notifier-plan.md
```

**Node/Apps Script dual-compatibility pattern:** every pure logic file ends with a guarded export block:

```javascript
if (typeof module !== 'undefined') {
  module.exports = { /* exported functions */ };
}
```

`module` is undefined inside the Apps Script V8 runtime, so `typeof module !== 'undefined'` is `false` there and the block is skipped — the functions remain plain global declarations, callable from any other `.js` file in the same Apps Script project. Under Node/Jest, `module` exists, so the block runs and the functions become `require()`-able.

---

### Task 1: Project scaffolding + `textUtils.js`

**Files:**
- Create: `package.json`
- Create: `jest.config.js`
- Create: `.gitignore`
- Create: `src/textUtils.js`
- Test: `tests/textUtils.test.js`

**Interfaces:**
- Produces: `truncateText(text: string, maxLength: number): string` — returns `text` unchanged if `text.length <= maxLength`; otherwise returns the first `maxLength - 1` characters plus `'…'` (so the result's length is exactly `maxLength`).

- [ ] **Step 1: Create `package.json`**

```json
{
  "name": "entry-whatsapp-automation",
  "version": "1.0.0",
  "private": true,
  "scripts": {
    "test": "jest"
  },
  "devDependencies": {
    "jest": "^29.7.0"
  }
}
```

- [ ] **Step 2: Create `jest.config.js`**

```javascript
module.exports = {
  testEnvironment: 'node',
  rootDir: '.',
  testMatch: ['**/tests/**/*.test.js']
};
```

- [ ] **Step 3: Create `.gitignore`**

```
node_modules/
```

- [ ] **Step 4: Install dependencies**

Run: `npm install`
Expected: `node_modules/` created, `package-lock.json` created, no errors.

- [ ] **Step 5: Write the failing test**

Create `tests/textUtils.test.js`:

```javascript
const { truncateText } = require('../src/textUtils');

describe('truncateText', () => {
  test('returns text unchanged when shorter than maxLength', () => {
    expect(truncateText('hello', 10)).toBe('hello');
  });

  test('returns text unchanged when exactly maxLength', () => {
    expect(truncateText('hello', 5)).toBe('hello');
  });

  test('truncates and appends ellipsis when longer than maxLength', () => {
    const result = truncateText('hello world', 5);
    expect(result).toBe('hell…');
    expect(result.length).toBe(5);
  });

  test('handles empty string', () => {
    expect(truncateText('', 10)).toBe('');
  });
});
```

- [ ] **Step 6: Run test to verify it fails**

Run: `npx jest tests/textUtils.test.js`
Expected: FAIL with "Cannot find module '../src/textUtils'"

- [ ] **Step 7: Write minimal implementation**

Create `src/textUtils.js`:

```javascript
function truncateText(text, maxLength) {
  if (text.length <= maxLength) {
    return text;
  }
  return text.slice(0, maxLength - 1) + '…';
}

if (typeof module !== 'undefined') {
  module.exports = { truncateText };
}
```

- [ ] **Step 8: Run test to verify it passes**

Run: `npx jest tests/textUtils.test.js`
Expected: PASS (4 tests)

- [ ] **Step 9: Commit**

```bash
git add package.json jest.config.js .gitignore src/textUtils.js tests/textUtils.test.js package-lock.json
git commit -m "chore: scaffold project with Jest, add truncateText utility"
```

---

### Task 2: `retryPolicy.js`

**Files:**
- Create: `src/retryPolicy.js`
- Test: `tests/retryPolicy.test.js`

**Interfaces:**
- Produces: `shouldRetry(attempt: number, maxAttempts: number): boolean` — `true` if `attempt < maxAttempts`.
- Produces: `computeBackoffMs(attempt: number): number` — returns `2000 * 2^(attempt - 1)` (attempt 1 → 2000, attempt 2 → 4000, attempt 3 → 8000).

- [ ] **Step 1: Write the failing test**

Create `tests/retryPolicy.test.js`:

```javascript
const { shouldRetry, computeBackoffMs } = require('../src/retryPolicy');

describe('shouldRetry', () => {
  test('returns true when attempt is below maxAttempts', () => {
    expect(shouldRetry(1, 3)).toBe(true);
    expect(shouldRetry(2, 3)).toBe(true);
  });

  test('returns false when attempt equals maxAttempts', () => {
    expect(shouldRetry(3, 3)).toBe(false);
  });
});

describe('computeBackoffMs', () => {
  test('returns 2000 for attempt 1', () => {
    expect(computeBackoffMs(1)).toBe(2000);
  });

  test('returns 4000 for attempt 2', () => {
    expect(computeBackoffMs(2)).toBe(4000);
  });

  test('returns 8000 for attempt 3', () => {
    expect(computeBackoffMs(3)).toBe(8000);
  });
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npx jest tests/retryPolicy.test.js`
Expected: FAIL with "Cannot find module '../src/retryPolicy'"

- [ ] **Step 3: Write minimal implementation**

Create `src/retryPolicy.js`:

```javascript
function shouldRetry(attempt, maxAttempts) {
  return attempt < maxAttempts;
}

function computeBackoffMs(attempt) {
  return 2000 * Math.pow(2, attempt - 1);
}

if (typeof module !== 'undefined') {
  module.exports = { shouldRetry, computeBackoffMs };
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `npx jest tests/retryPolicy.test.js`
Expected: PASS (5 tests)

- [ ] **Step 5: Commit**

```bash
git add src/retryPolicy.js tests/retryPolicy.test.js
git commit -m "feat: add retry/backoff policy for WaSender API calls"
```

---

### Task 3: `templateMatcher.js`

**Files:**
- Create: `src/templateMatcher.js`
- Test: `tests/templateMatcher.test.js`

**Interfaces:**
- Consumes: none (pure).
- Produces: `matchTemplate(senderEmail: string, templates: Array<{templateId: string, senderMatch: string, fields: Array<{name: string, regex: string}>}>): object|null` — returns the first template whose `senderMatch` (lowercased) is a substring of `senderEmail` (lowercased), or `null` if none match. Later tasks (`fieldExtractor.js`, `Code.js`) rely on this exact template shape: `{templateId, senderMatch, fields: [{name, regex}, ...]}`.

- [ ] **Step 1: Write the failing test**

Create `tests/templateMatcher.test.js`:

```javascript
const { matchTemplate } = require('../src/templateMatcher');

const templates = [
  {
    templateId: 'vendor-invoice',
    senderMatch: 'billing@vendor.com',
    fields: [{ name: 'Invoice #', regex: 'Invoice\\s*#?\\s*:?\\s*(\\S+)' }]
  },
  {
    templateId: 'bank-statement',
    senderMatch: 'statements@bank.com',
    fields: [{ name: 'Balance', regex: 'Balance\\s*:?\\s*\\$?([0-9,.]+)' }]
  }
];

describe('matchTemplate', () => {
  test('matches when sender contains senderMatch substring (case-insensitive)', () => {
    const result = matchTemplate('Billing Team <BILLING@vendor.com>', templates);
    expect(result.templateId).toBe('vendor-invoice');
  });

  test('matches a different template for a different sender', () => {
    const result = matchTemplate('statements@bank.com', templates);
    expect(result.templateId).toBe('bank-statement');
  });

  test('returns null when no template matches', () => {
    const result = matchTemplate('someone@unknown.com', templates);
    expect(result).toBeNull();
  });

  test('returns null when templates array is empty', () => {
    expect(matchTemplate('billing@vendor.com', [])).toBeNull();
  });
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npx jest tests/templateMatcher.test.js`
Expected: FAIL with "Cannot find module '../src/templateMatcher'"

- [ ] **Step 3: Write minimal implementation**

Create `src/templateMatcher.js`:

```javascript
function matchTemplate(senderEmail, templates) {
  const lowerSender = senderEmail.toLowerCase();
  for (let i = 0; i < templates.length; i++) {
    const template = templates[i];
    if (lowerSender.indexOf(template.senderMatch.toLowerCase()) !== -1) {
      return template;
    }
  }
  return null;
}

if (typeof module !== 'undefined') {
  module.exports = { matchTemplate };
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `npx jest tests/templateMatcher.test.js`
Expected: PASS (4 tests)

- [ ] **Step 5: Commit**

```bash
git add src/templateMatcher.js tests/templateMatcher.test.js
git commit -m "feat: add sender-to-template matcher"
```

---

### Task 4: `fieldExtractor.js`

**Files:**
- Create: `src/fieldExtractor.js`
- Test: `tests/fieldExtractor.test.js`

**Interfaces:**
- Consumes: a template shaped `{templateId, senderMatch, fields: [{name, regex}]}` (from Task 3).
- Produces: `extractFields(rawText: string, template: object): Array<{name: string, value: string}>` — for each entry in `template.fields`, runs `new RegExp(field.regex, 'i')` against `rawText`; if the regex has a capture group, `value` is `match[1]`, else `match[0]`; if no match at all, `value` is the literal string `'(not found)'`. Later tasks (`messageFormatter.js`, `Code.js`) rely on this exact `{name, value}` array shape.

- [ ] **Step 1: Write the failing test**

Create `tests/fieldExtractor.test.js`:

```javascript
const { extractFields } = require('../src/fieldExtractor');

describe('extractFields', () => {
  test('extracts a field using its capture group', () => {
    const template = {
      templateId: 'vendor-invoice',
      senderMatch: 'billing@vendor.com',
      fields: [{ name: 'Invoice #', regex: 'Invoice\\s*#?\\s*:?\\s*(\\S+)' }]
    };
    const result = extractFields('Invoice #: INV-4821\nThank you for your business.', template);
    expect(result).toEqual([{ name: 'Invoice #', value: 'INV-4821' }]);
  });

  test('extracts multiple fields in template field order', () => {
    const template = {
      templateId: 'bank-statement',
      senderMatch: 'statements@bank.com',
      fields: [
        { name: 'Balance', regex: 'Balance\\s*:?\\s*\\$?([0-9,.]+)' },
        { name: 'Account #', regex: 'Account\\s*#?\\s*:?\\s*(\\S+)' }
      ]
    };
    const result = extractFields('Account #: 000123\nBalance: $1,204.55', template);
    expect(result).toEqual([
      { name: 'Balance', value: '1,204.55' },
      { name: 'Account #', value: '000123' }
    ]);
  });

  test('uses "(not found)" when the pattern does not match', () => {
    const template = {
      templateId: 'vendor-invoice',
      senderMatch: 'billing@vendor.com',
      fields: [{ name: 'Due Date', regex: 'Due Date\\s*:?\\s*(\\S+)' }]
    };
    const result = extractFields('No due date mentioned here.', template);
    expect(result).toEqual([{ name: 'Due Date', value: '(not found)' }]);
  });

  test('falls back to full match when regex has no capture group', () => {
    const template = {
      templateId: 'form',
      senderMatch: 'forms@example.com',
      fields: [{ name: 'Keyword', regex: 'URGENT' }]
    };
    const result = extractFields('This is URGENT please review.', template);
    expect(result).toEqual([{ name: 'Keyword', value: 'URGENT' }]);
  });
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npx jest tests/fieldExtractor.test.js`
Expected: FAIL with "Cannot find module '../src/fieldExtractor'"

- [ ] **Step 3: Write minimal implementation**

Create `src/fieldExtractor.js`:

```javascript
function extractFields(rawText, template) {
  return template.fields.map(function (field) {
    const pattern = new RegExp(field.regex, 'i');
    const match = rawText.match(pattern);
    let value = '(not found)';
    if (match) {
      value = match.length > 1 && match[1] !== undefined ? match[1] : match[0];
    }
    return { name: field.name, value: value };
  });
}

if (typeof module !== 'undefined') {
  module.exports = { extractFields };
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `npx jest tests/fieldExtractor.test.js`
Expected: PASS (4 tests)

- [ ] **Step 5: Commit**

```bash
git add src/fieldExtractor.js tests/fieldExtractor.test.js
git commit -m "feat: add regex-based field extraction from matched templates"
```

---

### Task 5: `messageFormatter.js`

**Files:**
- Create: `src/messageFormatter.js`
- Test: `tests/messageFormatter.test.js`

**Interfaces:**
- Consumes: `truncateText` (Task 1), field array shape `{name, value}` (Task 4).
- Produces: `formatTemplateMessage(sender: string, fields: Array<{name, value}>): string` and `formatFallbackMessage(sender: string, subject: string, rawText: string): string`. `Code.js` (Task 10) calls both by these exact names.

- [ ] **Step 1: Write the failing test**

Create `tests/messageFormatter.test.js`:

```javascript
const { formatTemplateMessage, formatFallbackMessage } = require('../src/messageFormatter');

describe('formatTemplateMessage', () => {
  test('formats sender and fields as a structured message', () => {
    const fields = [
      { name: 'Invoice #', value: 'INV-4821' },
      { name: 'Amount', value: '$1,204.55' }
    ];
    const result = formatTemplateMessage('billing@vendor.com', fields);
    expect(result).toBe(
      '📄 New document from billing@vendor.com\nInvoice #: INV-4821\nAmount: $1,204.55'
    );
  });
});

describe('formatFallbackMessage', () => {
  test('formats sender, subject, and truncated raw text', () => {
    const result = formatFallbackMessage('someone@unknown.com', 'Quick question', 'Hi, just checking in.');
    expect(result).toBe(
      '📧 New email from someone@unknown.com\nSubject: Quick question\n\nHi, just checking in.'
    );
  });

  test('truncates raw text longer than 3500 characters', () => {
    const longText = 'x'.repeat(4000);
    const result = formatFallbackMessage('someone@unknown.com', 'Long email', longText);
    const bodyPart = result.split('\n\n')[1];
    expect(bodyPart.length).toBe(3500);
    expect(bodyPart.endsWith('…')).toBe(true);
  });
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npx jest tests/messageFormatter.test.js`
Expected: FAIL with "Cannot find module '../src/messageFormatter'"

- [ ] **Step 3: Write minimal implementation**

Create `src/messageFormatter.js`:

```javascript
var MAX_MESSAGE_TEXT_LENGTH = 3500;

function formatTemplateMessage(sender, fields) {
  const lines = fields.map(function (field) {
    return field.name + ': ' + field.value;
  });
  return '📄 New document from ' + sender + '\n' + lines.join('\n');
}

function formatFallbackMessage(sender, subject, rawText) {
  const truncated = truncateText(rawText, MAX_MESSAGE_TEXT_LENGTH);
  return '📧 New email from ' + sender + '\nSubject: ' + subject + '\n\n' + truncated;
}

if (typeof module !== 'undefined') {
  var truncateText = require('./textUtils').truncateText;
  module.exports = { formatTemplateMessage, formatFallbackMessage };
}
```

**Note:** in the Apps Script runtime, `truncateText` is already a global function from `textUtils.js` (same project, no `require` needed or available). The `var truncateText = require(...)` line only executes under Node/Jest, inside the `typeof module !== 'undefined'` guard, so it never runs in Apps Script.

- [ ] **Step 4: Run test to verify it passes**

Run: `npx jest tests/messageFormatter.test.js`
Expected: PASS (3 tests)

- [ ] **Step 5: Commit**

```bash
git add src/messageFormatter.js tests/messageFormatter.test.js
git commit -m "feat: add WhatsApp message formatting for matched and fallback cases"
```

---

### Task 6: `sheetParsing.js`

**Files:**
- Create: `src/sheetParsing.js`
- Test: `tests/sheetParsing.test.js`

**Interfaces:**
- Produces: `parseLabelsRows(rows: Array<Array<any>>): Array<string>` — takes raw 2D values from the `Labels` tab (header row already excluded), trims each first-column value, filters out empty strings.
- Produces: `parseTemplatesRows(rows: Array<Array<any>>): Array<{templateId, senderMatch, fields: [{name, regex}]}>` — takes raw 2D values from the `Templates` tab (header row already excluded, columns are `[Template ID, Sender Match, Field Name, Regex Pattern]`), groups rows by `Template ID` preserving first-seen order, returns the template array shape consumed by `matchTemplate` (Task 3) and `extractFields` (Task 4).

- [ ] **Step 1: Write the failing test**

Create `tests/sheetParsing.test.js`:

```javascript
const { parseLabelsRows, parseTemplatesRows } = require('../src/sheetParsing');

describe('parseLabelsRows', () => {
  test('trims and returns label names, skipping blanks', () => {
    const rows = [['WhatsApp-Notify'], [' Invoices-WA '], ['']];
    expect(parseLabelsRows(rows)).toEqual(['WhatsApp-Notify', 'Invoices-WA']);
  });

  test('returns empty array for no rows', () => {
    expect(parseLabelsRows([])).toEqual([]);
  });
});

describe('parseTemplatesRows', () => {
  test('groups rows by Template ID into template objects', () => {
    const rows = [
      ['vendor-invoice', 'billing@vendor.com', 'Invoice #', 'Invoice\\s*#?\\s*:?\\s*(\\S+)'],
      ['vendor-invoice', 'billing@vendor.com', 'Amount', 'Amount\\s*:?\\s*\\$?([0-9,.]+)'],
      ['bank-statement', 'statements@bank.com', 'Balance', 'Balance\\s*:?\\s*\\$?([0-9,.]+)']
    ];
    const result = parseTemplatesRows(rows);
    expect(result).toEqual([
      {
        templateId: 'vendor-invoice',
        senderMatch: 'billing@vendor.com',
        fields: [
          { name: 'Invoice #', regex: 'Invoice\\s*#?\\s*:?\\s*(\\S+)' },
          { name: 'Amount', regex: 'Amount\\s*:?\\s*\\$?([0-9,.]+)' }
        ]
      },
      {
        templateId: 'bank-statement',
        senderMatch: 'statements@bank.com',
        fields: [{ name: 'Balance', regex: 'Balance\\s*:?\\s*\\$?([0-9,.]+)' }]
      }
    ]);
  });

  test('returns empty array for no rows', () => {
    expect(parseTemplatesRows([])).toEqual([]);
  });
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npx jest tests/sheetParsing.test.js`
Expected: FAIL with "Cannot find module '../src/sheetParsing'"

- [ ] **Step 3: Write minimal implementation**

Create `src/sheetParsing.js`:

```javascript
function parseLabelsRows(rows) {
  return rows
    .map(function (row) { return String(row[0]).trim(); })
    .filter(function (name) { return name.length > 0; });
}

function parseTemplatesRows(rows) {
  const templatesById = {};
  const orderedIds = [];

  rows.forEach(function (row) {
    const templateId = String(row[0]).trim();
    const senderMatch = String(row[1]).trim();
    const fieldName = String(row[2]).trim();
    const regex = String(row[3]).trim();
    if (!templateId) return;

    if (!templatesById[templateId]) {
      templatesById[templateId] = { templateId: templateId, senderMatch: senderMatch, fields: [] };
      orderedIds.push(templateId);
    }
    templatesById[templateId].fields.push({ name: fieldName, regex: regex });
  });

  return orderedIds.map(function (id) { return templatesById[id]; });
}

if (typeof module !== 'undefined') {
  module.exports = { parseLabelsRows, parseTemplatesRows };
}
```

- [ ] **Step 4: Run test to verify it passes**

Run: `npx jest tests/sheetParsing.test.js`
Expected: PASS (4 tests)

- [ ] **Step 5: Commit**

```bash
git add src/sheetParsing.js tests/sheetParsing.test.js
git commit -m "feat: add Google Sheet row parsing for labels and templates"
```

---

### Task 7: `sheetStore.js` (Apps Script glue — Config Sheet CRUD)

**Files:**
- Create: `src/sheetStore.js`

**Interfaces:**
- Consumes: `parseLabelsRows`, `parseTemplatesRows` (Task 6) — available as globals in the Apps Script runtime.
- Produces (globals, used by `Code.js` Task 10 and `WebApp.js` Task 11): `getConfigSpreadsheet(): Spreadsheet`, `getLabels(): Array<string>`, `getTemplates(): Array<object>`, `addLabel(name: string): void`, `deleteLabel(name: string): void`, `saveTemplate(templateId: string, senderMatch: string, fields: Array<{name, regex}>): void`, `deleteTemplate(templateId: string): void`.

This file cannot be unit tested with Jest (it calls `SpreadsheetApp` and `PropertiesService`, which only exist inside the Apps Script runtime). It is verified manually in Step 2 below, after the Apps Script project exists (Task 12). For now, write the file and rely on the already-tested `parseLabelsRows`/`parseTemplatesRows` it delegates to.

- [ ] **Step 1: Write the implementation**

Create `src/sheetStore.js`:

```javascript
function getConfigSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let sheetId = props.getProperty('CONFIG_SHEET_ID');
  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }
  const ss = SpreadsheetApp.create('WhatsApp Notifier Config');
  props.setProperty('CONFIG_SHEET_ID', ss.getId());
  setupConfigSheetTabs(ss);
  return ss;
}

function setupConfigSheetTabs(ss) {
  const labelsSheet = ss.getSheetByName('Labels') || ss.insertSheet('Labels');
  labelsSheet.clear();
  labelsSheet.appendRow(['Label Name']);

  const templatesSheet = ss.getSheetByName('Templates') || ss.insertSheet('Templates');
  templatesSheet.clear();
  templatesSheet.appendRow(['Template ID', 'Sender Match', 'Field Name', 'Regex Pattern']);
  templatesSheet.appendRow(['example-invoice', 'billing@example.com', 'Invoice #', 'Invoice\\s*#?\\s*:?\\s*(\\S+)']);
  templatesSheet.appendRow(['example-invoice', 'billing@example.com', 'Amount', 'Amount\\s*:?\\s*\\$?([0-9,.]+)']);

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet) {
    ss.deleteSheet(defaultSheet);
  }
}

function getLabels() {
  const sheet = getConfigSpreadsheet().getSheetByName('Labels');
  const values = sheet.getDataRange().getValues();
  return parseLabelsRows(values.slice(1));
}

function getTemplates() {
  const sheet = getConfigSpreadsheet().getSheetByName('Templates');
  const values = sheet.getDataRange().getValues();
  return parseTemplatesRows(values.slice(1));
}

function addLabel(name) {
  const trimmed = name.trim();
  if (!trimmed) {
    throw new Error('Label name cannot be empty');
  }
  if (getLabels().indexOf(trimmed) !== -1) {
    return;
  }
  getConfigSpreadsheet().getSheetByName('Labels').appendRow([trimmed]);
}

function deleteLabel(name) {
  const sheet = getConfigSpreadsheet().getSheetByName('Labels');
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (values[i][0] === name) {
      sheet.deleteRow(i + 1);
    }
  }
}

function saveTemplate(templateId, senderMatch, fields) {
  deleteTemplate(templateId);
  const sheet = getConfigSpreadsheet().getSheetByName('Templates');
  fields.forEach(function (field) {
    sheet.appendRow([templateId, senderMatch, field.name, field.regex]);
  });
}

function deleteTemplate(templateId) {
  const sheet = getConfigSpreadsheet().getSheetByName('Templates');
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (values[i][0] === templateId) {
      sheet.deleteRow(i + 1);
    }
  }
}
```

- [ ] **Step 2: Commit**

```bash
git add src/sheetStore.js
git commit -m "feat: add Config Sheet CRUD glue for labels and templates"
```

*(Manual verification of this file happens in Task 12's post-deployment checklist, once the Apps Script project and Config Sheet actually exist.)*

---

### Task 8: `pdfExtractor.js` (Apps Script glue — PDF OCR extraction)

**Files:**
- Create: `src/pdfExtractor.js`

**Interfaces:**
- Produces (global, used by `Code.js` Task 10): `extractPdfText(pdfBlob: Blob): string`.

Requires the **Drive API** Advanced Service enabled on the Apps Script project (configured in Task 12's manifest). Not Jest-testable (uses `DriveApp`/`Drive` and `DocumentApp`, only available in the Apps Script runtime). Verified manually in Task 12's checklist.

- [ ] **Step 1: Write the implementation**

Create `src/pdfExtractor.js`:

```javascript
function extractPdfText(pdfBlob) {
  const resource = {
    title: pdfBlob.getName() + '-ocr-temp',
    mimeType: MimeType.GOOGLE_DOCS
  };
  const file = Drive.Files.insert(resource, pdfBlob, { ocr: true, ocrLanguage: 'en' });
  const doc = DocumentApp.openById(file.id);
  const text = doc.getBody().getText();
  Drive.Files.remove(file.id);
  return text;
}
```

- [ ] **Step 2: Commit**

```bash
git add src/pdfExtractor.js
git commit -m "feat: add PDF-to-text extraction via Drive OCR conversion"
```

---

### Task 9: `wasenderClient.js` (Apps Script glue — WaSender API call with retry)

**Files:**
- Create: `src/wasenderClient.js`

**Interfaces:**
- Consumes: `shouldRetry`, `computeBackoffMs` (Task 2), globals in Apps Script runtime.
- Produces (global, used by `Code.js` Task 10): `sendWhatsAppMessage(text: string): void` — throws if all attempts fail or if Script Properties are missing.

Reads `WASENDER_API_KEY` and `WASENDER_GROUP_ID` from Script Properties (set manually in Task 12/13, never hardcoded). Not Jest-testable (uses `UrlFetchApp`, `PropertiesService`, `Utilities.sleep`). Verified manually in Task 12's checklist by sending a real test message.

- [ ] **Step 1: Write the implementation**

Create `src/wasenderClient.js`:

```javascript
// Confirm this endpoint/payload shape against your own WaSender dashboard docs during setup (Task 12/13) —
// adjust this one constant and the payload below if your account's API differs.
var WASENDER_SEND_URL = 'https://wasenderapi.com/api/send-message';

function sendWhatsAppMessage(text) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('WASENDER_API_KEY');
  const groupId = props.getProperty('WASENDER_GROUP_ID');
  if (!apiKey || !groupId) {
    throw new Error('WASENDER_API_KEY or WASENDER_GROUP_ID not set in Script Properties');
  }

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify({ to: groupId, text: text }),
    muteHttpExceptions: true
  };

  const maxAttempts = 3;
  let lastError = null;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const response = UrlFetchApp.fetch(WASENDER_SEND_URL, options);
      const code = response.getResponseCode();
      if (code >= 200 && code < 300) {
        return;
      }
      lastError = new Error('WaSender API returned HTTP ' + code + ': ' + response.getContentText());
    } catch (err) {
      lastError = err;
    }
    if (shouldRetry(attempt, maxAttempts)) {
      Utilities.sleep(computeBackoffMs(attempt));
    }
  }

  throw lastError;
}
```

- [ ] **Step 2: Commit**

```bash
git add src/wasenderClient.js
git commit -m "feat: add WaSender API client with retry and exponential backoff"
```

---

### Task 10: `Code.js` (main orchestration)

**Files:**
- Create: `src/Code.js`

**Interfaces:**
- Consumes: `getLabels`, `getTemplates` (Task 7), `matchTemplate` (Task 3), `extractFields` (Task 4), `formatTemplateMessage`, `formatFallbackMessage` (Task 5), `extractPdfText` (Task 8), `sendWhatsAppMessage` (Task 9) — all as Apps Script globals.
- Produces (global, wired to the time-driven trigger in Task 13): `checkAndSendEmails(): void`.

Not Jest-testable as a whole (uses `GmailApp`, `MailApp`, `Session`). All the logic it depends on is already unit tested; this task is verified manually against a real Gmail account in Task 13's checklist.

- [ ] **Step 1: Write the implementation**

Create `src/Code.js`:

```javascript
var PROCESSED_LABEL_NAME = 'WA-Processed';

function checkAndSendEmails() {
  const labels = getLabels();
  if (labels.length === 0) {
    return;
  }

  const labelClauses = labels.map(function (label) { return 'label:' + label; });
  const query = '(' + labelClauses.join(' OR ') + ') -label:' + PROCESSED_LABEL_NAME;
  const threads = GmailApp.search(query, 0, 50);
  const templates = getTemplates();

  threads.forEach(function (thread) {
    try {
      processThread(thread, templates);
    } catch (err) {
      Logger.log('Error processing thread ' + thread.getId() + ': ' + err);
    }
  });
}

function processThread(thread, templates) {
  const messages = thread.getMessages();
  const message = messages[messages.length - 1];
  const sender = message.getFrom();
  const subject = message.getSubject();
  const rawText = getRawTextForMessage(message);
  const matched = matchTemplate(sender, templates);

  const text = matched
    ? formatTemplateMessage(sender, extractFields(rawText, matched))
    : formatFallbackMessage(sender, subject, rawText);

  try {
    sendWhatsAppMessage(text);
    thread.addLabel(getOrCreateProcessedLabel());
  } catch (err) {
    sendAlertEmail(subject, sender, thread.getPermalink(), err.message);
  }
}

function getRawTextForMessage(message) {
  const attachments = message.getAttachments();
  for (let i = 0; i < attachments.length; i++) {
    if (attachments[i].getContentType() === 'application/pdf') {
      return extractPdfText(attachments[i].copyBlob());
    }
  }
  return message.getPlainBody();
}

function getOrCreateProcessedLabel() {
  let label = GmailApp.getUserLabelByName(PROCESSED_LABEL_NAME);
  if (!label) {
    label = GmailApp.createLabel(PROCESSED_LABEL_NAME);
  }
  return label;
}

function sendAlertEmail(subject, sender, threadUrl, errorMessage) {
  MailApp.sendEmail({
    to: Session.getActiveUser().getEmail(),
    subject: 'WhatsApp notifier failed: ' + subject,
    body: 'Sender: ' + sender + '\nSubject: ' + subject + '\nThread: ' + threadUrl + '\nError: ' + errorMessage
  });
}
```

- [ ] **Step 2: Commit**

```bash
git add src/Code.js
git commit -m "feat: add main orchestration for labeled-email-to-WhatsApp flow"
```

---

### Task 11: Dashboard (`WebApp.js` + `Dashboard.html`)

**Files:**
- Create: `src/WebApp.js`
- Create: `src/Dashboard.html`

**Interfaces:**
- Consumes: `getLabels`, `addLabel`, `deleteLabel`, `getTemplates`, `saveTemplate`, `deleteTemplate` (Task 7).
- Produces (global, called by `Dashboard.html` via `google.script.run`): `doGet()`, `dashboardGetLabels()`, `dashboardAddLabel(name)`, `dashboardDeleteLabel(name)`, `dashboardGetTemplates()`, `dashboardSaveTemplate(templateId, senderMatch, fieldsJson)`, `dashboardDeleteTemplate(templateId)`.

Not Jest-testable (HtmlService/web app request handling only exists in the deployed Apps Script runtime). Verified manually in Task 13's checklist by using the deployed dashboard.

- [ ] **Step 1: Write `src/WebApp.js`**

```javascript
function doGet() {
  return HtmlService.createTemplateFromFile('Dashboard')
    .evaluate()
    .setTitle('WhatsApp Notifier Dashboard');
}

function dashboardGetLabels() {
  return getLabels();
}

function dashboardAddLabel(name) {
  addLabel(name);
  return getLabels();
}

function dashboardDeleteLabel(name) {
  deleteLabel(name);
  return getLabels();
}

function dashboardGetTemplates() {
  return getTemplates();
}

function dashboardSaveTemplate(templateId, senderMatch, fieldsJson) {
  const fields = JSON.parse(fieldsJson);
  saveTemplate(templateId, senderMatch, fields);
  return getTemplates();
}

function dashboardDeleteTemplate(templateId) {
  deleteTemplate(templateId);
  return getTemplates();
}
```

- [ ] **Step 2: Write `src/Dashboard.html`**

```html
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <style>
    body { font-family: Arial, sans-serif; max-width: 720px; margin: 2rem auto; color: #222; }
    h1 { font-size: 1.4rem; }
    h2 { font-size: 1.1rem; margin-top: 2rem; border-bottom: 1px solid #ddd; padding-bottom: 0.3rem; }
    .row { display: flex; gap: 0.5rem; margin-bottom: 0.5rem; align-items: center; }
    input[type=text] { flex: 1; padding: 0.4rem; border: 1px solid #ccc; border-radius: 4px; }
    button { padding: 0.4rem 0.8rem; border: none; border-radius: 4px; background: #2563eb; color: white; cursor: pointer; }
    button.secondary { background: #6b7280; }
    button.danger { background: #dc2626; }
    ul { list-style: none; padding: 0; }
    li { display: flex; justify-content: space-between; align-items: center; padding: 0.4rem 0; border-bottom: 1px solid #eee; }
    .template-card { border: 1px solid #ddd; border-radius: 6px; padding: 1rem; margin-bottom: 1rem; }
    .field-row { display: flex; gap: 0.5rem; margin-bottom: 0.4rem; }
  </style>
</head>
<body>
  <h1>WhatsApp Notifier Dashboard</h1>

  <h2>Watched Labels</h2>
  <div class="row">
    <input type="text" id="newLabelInput" placeholder="e.g. WhatsApp-Notify">
    <button onclick="addLabel()">Add Label</button>
  </div>
  <ul id="labelsList"></ul>

  <h2>Sender Templates</h2>
  <div id="templatesList"></div>
  <button class="secondary" onclick="addBlankTemplateCard()">+ Add Template</button>

  <script>
    function loadLabels() {
      google.script.run.withSuccessHandler(renderLabels).dashboardGetLabels();
    }

    function renderLabels(labels) {
      const list = document.getElementById('labelsList');
      list.innerHTML = '';
      labels.forEach(function (name) {
        const li = document.createElement('li');
        li.textContent = name;
        const btn = document.createElement('button');
        btn.className = 'danger';
        btn.textContent = 'Remove';
        btn.onclick = function () { deleteLabel(name); };
        li.appendChild(btn);
        list.appendChild(li);
      });
    }

    function addLabel() {
      const input = document.getElementById('newLabelInput');
      const name = input.value.trim();
      if (!name) return;
      google.script.run.withSuccessHandler(function (labels) {
        renderLabels(labels);
        input.value = '';
      }).dashboardAddLabel(name);
    }

    function deleteLabel(name) {
      google.script.run.withSuccessHandler(renderLabels).dashboardDeleteLabel(name);
    }

    function loadTemplates() {
      google.script.run.withSuccessHandler(renderTemplates).dashboardGetTemplates();
    }

    function renderTemplates(templates) {
      const container = document.getElementById('templatesList');
      container.innerHTML = '';
      templates.forEach(function (template) {
        container.appendChild(buildTemplateCard(template));
      });
    }

    function buildTemplateCard(template) {
      const card = document.createElement('div');
      card.className = 'template-card';

      const idRow = document.createElement('div');
      idRow.className = 'row';
      const idInput = inputWithValue('Template ID', template.templateId, !!template.templateId);
      const senderInput = inputWithValue('Sender contains (e.g. billing@vendor.com)', template.senderMatch);
      idRow.appendChild(idInput);
      idRow.appendChild(senderInput);
      card.appendChild(idRow);

      const fieldsContainer = document.createElement('div');
      (template.fields || []).forEach(function (field) {
        fieldsContainer.appendChild(buildFieldRow(field.name, field.regex));
      });
      card.appendChild(fieldsContainer);

      const addFieldBtn = document.createElement('button');
      addFieldBtn.className = 'secondary';
      addFieldBtn.textContent = '+ Add Field';
      addFieldBtn.onclick = function () {
        fieldsContainer.appendChild(buildFieldRow('', ''));
      };
      card.appendChild(addFieldBtn);

      const actionsRow = document.createElement('div');
      actionsRow.className = 'row';
      const saveBtn = document.createElement('button');
      saveBtn.textContent = 'Save Template';
      saveBtn.onclick = function () {
        saveTemplate(idInput.value.trim(), senderInput.value.trim(), fieldsContainer);
      };
      actionsRow.appendChild(saveBtn);

      if (template.templateId) {
        const deleteBtn = document.createElement('button');
        deleteBtn.className = 'danger';
        deleteBtn.textContent = 'Delete Template';
        deleteBtn.onclick = function () { deleteTemplate(template.templateId); };
        actionsRow.appendChild(deleteBtn);
      }
      card.appendChild(actionsRow);

      return card;
    }

    function buildFieldRow(name, regex) {
      const row = document.createElement('div');
      row.className = 'field-row';
      row.appendChild(inputWithValue('Field name (e.g. Invoice #)', name, false, 'fieldName'));
      row.appendChild(inputWithValue('Regex pattern', regex, false, 'fieldRegex'));
      return row;
    }

    function inputWithValue(placeholder, value, readOnly, dataAttr) {
      const input = document.createElement('input');
      input.type = 'text';
      input.placeholder = placeholder;
      input.value = value || '';
      if (readOnly) input.readOnly = true;
      if (dataAttr) input.dataset.role = dataAttr;
      return input;
    }

    function addBlankTemplateCard() {
      const container = document.getElementById('templatesList');
      container.appendChild(buildTemplateCard({ templateId: '', senderMatch: '', fields: [{ name: '', regex: '' }] }));
    }

    function saveTemplate(templateId, senderMatch, fieldsContainer) {
      if (!templateId || !senderMatch) {
        alert('Template ID and Sender are required.');
        return;
      }
      const rows = fieldsContainer.querySelectorAll('.field-row');
      const fields = [];
      rows.forEach(function (row) {
        const nameInput = row.querySelector('[data-role="fieldName"]');
        const regexInput = row.querySelector('[data-role="fieldRegex"]');
        if (nameInput.value.trim() && regexInput.value.trim()) {
          fields.push({ name: nameInput.value.trim(), regex: regexInput.value.trim() });
        }
      });
      google.script.run.withSuccessHandler(renderTemplates)
        .dashboardSaveTemplate(templateId, senderMatch, JSON.stringify(fields));
    }

    function deleteTemplate(templateId) {
      google.script.run.withSuccessHandler(renderTemplates).dashboardDeleteTemplate(templateId);
    }

    loadLabels();
    loadTemplates();
  </script>
</body>
</html>
```

- [ ] **Step 3: Commit**

```bash
git add src/WebApp.js src/Dashboard.html
git commit -m "feat: add dashboard web app for managing labels and templates"
```

---

### Task 12: Apps Script manifest, clasp project setup, and first deployment

**Files:**
- Create: `src/appsscript.json`

This task requires interactive Google account access (OAuth login) that only the project operator can perform — it cannot be run by an autonomous agent. Follow these steps yourself (or hand them to whoever has access to the target Google account).

- [ ] **Step 1: Write the manifest**

Create `src/appsscript.json`:

```json
{
  "timeZone": "Etc/UTC",
  "dependencies": {
    "enabledAdvancedServices": [
      {
        "userSymbol": "Drive",
        "serviceId": "drive",
        "version": "v2"
      }
    ]
  },
  "webapp": {
    "access": "MYSELF",
    "executeAs": "USER_DEPLOYING"
  },
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8"
}
```

- [ ] **Step 2: Install clasp and log in**

Run: `npm install -g @google/clasp`
Run: `clasp login`
Expected: a browser window opens for Google OAuth consent; after approving, the terminal prints "Authorization successful."

- [ ] **Step 3: Create the Apps Script project**

Run (from the repo root): `clasp create --title "WhatsApp Email Notifier" --rootDir ./src --type standalone`
Expected: creates `.clasp.json` in the repo root containing a real `scriptId`, and prints a link to the new script at `https://script.google.com/d/<scriptId>/edit`.

- [ ] **Step 4: Push the code**

Run: `clasp push`
Expected: lists all files under `src/` (`appsscript.json`, all `.js` files, `Dashboard.html`) as pushed, no errors.

- [ ] **Step 5: Enable the Drive API in the associated Cloud project**

In the Apps Script editor (the URL from Step 3) → Services (+) → confirm "Drive API" (v2) is listed (it was declared in the manifest). If the editor prompts you to enable the Drive API in the linked Google Cloud project, click through and enable it.

- [ ] **Step 6: Set Script Properties**

In the Apps Script editor → Project Settings → Script Properties → add:
- `WASENDER_API_KEY` = your WaSender API key
- `WASENDER_GROUP_ID` = your target WhatsApp group's ID (per WaSender's dashboard/docs — confirm the exact ID format they expect)

- [ ] **Step 7: Deploy the Web App (dashboard)**

Run: `clasp deploy --description "Dashboard v1"`
Expected: prints a deployment ID. Run `clasp open --webapp` to get the Web App URL, confirm it opens the dashboard (empty Labels and Templates lists initially — this triggers `getConfigSpreadsheet()` to auto-create the Config Sheet with its example template row).

- [ ] **Step 8: Verify the Config Sheet was created**

In Google Drive, confirm a new Spreadsheet named "WhatsApp Notifier Config" exists, with `Labels` and `Templates` tabs, and the `Templates` tab has the pre-filled `example-invoice` rows.

- [ ] **Step 9: Commit the manifest and `.clasp.json`**

```bash
git add src/appsscript.json .clasp.json
git commit -m "chore: add Apps Script manifest and clasp project configuration"
```

---

### Task 13: Gmail filter, watched label, and time-driven trigger

This task is manual Gmail/Apps Script UI configuration — no code changes.

- [ ] **Step 1: Create the Gmail filter and label**

In Gmail → Settings → Filters and Blocked Addresses → Create a new filter matching whichever senders/subjects/keywords should trigger this automation → "Create filter" → check "Apply the label" → "New label" → name it `WhatsApp-Notify` (or your preferred name) → Create filter.

- [ ] **Step 2: Register the label in the dashboard**

Open the dashboard Web App URL (from Task 12 Step 7) → under "Watched Labels" → type the exact label name from Step 1 → "Add Label" → confirm it appears in the list.

- [ ] **Step 3: Add a real sender template (optional, replaces/extends the example)**

Under "Sender Templates" → "+ Add Template" → fill in a Template ID, the sender substring to match, and one or more `{Field name, Regex pattern}` rows → "Save Template" → confirm it appears back in the templates list after saving.

- [ ] **Step 4: Run a manual test of the automation**

In the Apps Script editor, select `checkAndSendEmails` from the function dropdown → click Run → grant any additional permission prompts (Gmail, Drive, external requests) → check Executions log for errors.

- [ ] **Step 5: Send yourself a real test email**

Send an email that matches your Gmail filter (Step 1), wait for it to be labeled, then manually run `checkAndSendEmails` again (or wait up to 5 minutes once the trigger is installed in Step 7) → confirm the WhatsApp group receives the message.

- [ ] **Step 6: Verify dedup**

Run `checkAndSendEmails` a second time immediately → confirm no duplicate WhatsApp message is sent (the thread now has the `WA-Processed` label).

- [ ] **Step 7: Install the time-driven trigger**

In the Apps Script editor → Triggers (clock icon) → Add Trigger → choose function `checkAndSendEmails` → Select event source "Time-driven" → "Minutes timer" → "Every 5 minutes" → Save.

- [ ] **Step 8: Verify the retry + alert path**

In Script Properties, temporarily change `WASENDER_API_KEY` to an invalid value → send/label a new test email → run `checkAndSendEmails` → confirm it takes noticeably longer (retry backoff) and that an alert email arrives at your address → restore the correct `WASENDER_API_KEY` afterward.

---

### Task 14: `docs/SETUP.md`

**Files:**
- Create: `docs/SETUP.md`

- [ ] **Step 1: Write the setup guide**

Create `docs/SETUP.md`:

```markdown
# Setup Guide: WhatsApp Email Notifier

## Prerequisites

- A Google account with Gmail
- Node.js and npm installed locally
- A WaSender API subscription (API key + target WhatsApp group ID)

## 1. Install dependencies and run tests

    npm install
    npm test

All tests under `tests/` should pass before proceeding.

## 2. Install clasp and create the Apps Script project

    npm install -g @google/clasp
    clasp login
    clasp create --title "WhatsApp Email Notifier" --rootDir ./src --type standalone
    clasp push

This creates `.clasp.json` with your project's `scriptId` and uploads all files under `src/`.

## 3. Enable the Drive API advanced service

Open the Apps Script editor (`clasp open`) → Services (+) → confirm "Drive API" is enabled (declared in `src/appsscript.json`). Approve any Cloud project prompt to enable it.

## 4. Set your WaSender credentials

In the Apps Script editor → Project Settings → Script Properties, add:

- `WASENDER_API_KEY` — your WaSender API key
- `WASENDER_GROUP_ID` — your target WhatsApp group's ID

Confirm the exact request format (`WASENDER_SEND_URL` in `src/wasenderClient.js`, and the JSON payload shape) against your own WaSender dashboard/docs — adjust if your account's API differs.

## 5. Deploy the dashboard

    clasp deploy --description "Dashboard v1"
    clasp open --webapp

Opening the Web App URL for the first time auto-creates a "WhatsApp Notifier Config" Google Sheet (with `Labels` and `Templates` tabs, and one example template) in your Drive.

## 6. Create your Gmail filter and label

In Gmail → Settings → Filters and Blocked Addresses → create a filter for the emails you want forwarded → apply a label (e.g., `WhatsApp-Notify`).

## 7. Register the label and add templates in the dashboard

Open the dashboard Web App URL:
- Under **Watched Labels**, add the exact label name from Step 6.
- Under **Sender Templates**, add one entry per known sender/document type: a Template ID, the sender substring to match, and one or more `{Field name, Regex pattern}` rows. Any email whose sender doesn't match a template falls back to sending its raw extracted text, so nothing is silently dropped — add templates incrementally as you identify new senders.

## 8. Install the time-driven trigger

In the Apps Script editor → Triggers → Add Trigger → function `checkAndSendEmails` → Time-driven → Minutes timer → Every 5 minutes → Save.

## 9. Test end-to-end

1. Send yourself an email matching your Gmail filter (with a PDF attachment, to test OCR extraction).
2. Wait for the label to apply, then either wait up to 5 minutes for the trigger, or manually run `checkAndSendEmails` from the Apps Script editor.
3. Confirm the WhatsApp group receives the message.
4. Run `checkAndSendEmails` again immediately — confirm no duplicate message (dedup via the `WA-Processed` label).

## Troubleshooting

- **No WhatsApp message arrives:** check Apps Script → Executions for errors; check Script Properties has correct `WASENDER_API_KEY`/`WASENDER_GROUP_ID`; check the thread doesn't already have `WA-Processed`.
- **PDF extraction returns empty/garbled text:** confirm the Drive API advanced service is enabled; some scanned PDFs OCR imperfectly — consider adding a more specific field regex or fall back to the raw-text mode by leaving that sender unmatched.
- **You get repeated failure alert emails:** the WaSender API is failing after 3 retries — check your API key, group ID, and WaSender account status.
- **Adding a new sender type:** go to the dashboard, add a new template with the sender substring and field/regex pairs. No code deploy needed.

## Adding a new sender template

1. Open the dashboard Web App URL.
2. Under **Sender Templates**, click **+ Add Template**.
3. Enter a unique Template ID (e.g., `new-vendor-invoice`).
4. Enter the sender substring to match against the "From" header (e.g., `billing@newvendor.com`).
5. Add one field row per value you want extracted: a human-readable field name, and a regex pattern with one capture group for the value (e.g., `Total Due\\s*:?\\s*\\$?([0-9,.]+)`).
6. Click **Save Template**.
```

- [ ] **Step 2: Commit**

```bash
git add docs/SETUP.md
git commit -m "docs: add end-to-end setup and troubleshooting guide"
```

---

### Task 15: End-to-end verification against the spec's test plan

This task re-confirms every scenario in the spec's Testing/Validation Plan section is actually working, after all prior tasks are deployed.

- [ ] **Step 1: Run the full Jest suite one more time**

Run: `npm test`
Expected: all tests across `textUtils`, `retryPolicy`, `templateMatcher`, `fieldExtractor`, `messageFormatter`, `sheetParsing` pass.

- [ ] **Step 2: Verify PDF extraction path**

Label an email with a PDF attachment matching a configured template. Run `checkAndSendEmails`. Confirm the WhatsApp message shows the structured fields with correct extracted values (not `(not found)` unless genuinely absent from the PDF).

- [ ] **Step 3: Verify plain-text extraction path**

Label an email with no attachment, whose body contains the same fields a template expects (or send from an unconfigured sender to test fallback). Run `checkAndSendEmails`. Confirm the message reflects the plain-text body content correctly (structured fields if sender matches, raw truncated text otherwise).

- [ ] **Step 4: Verify raw-text fallback for unknown senders**

Label an email from a sender with no matching template. Run `checkAndSendEmails`. Confirm the WhatsApp message contains the raw extracted text (truncated to 3500 chars if long) rather than failing or being skipped.

- [ ] **Step 5: Verify dedup**

Run `checkAndSendEmails` twice back-to-back against the same labeled threads. Confirm no duplicate WhatsApp messages on the second run.

- [ ] **Step 6: Verify the dashboard round-trip**

Add a new label via the dashboard → confirm the next `checkAndSendEmails` run picks it up. Edit a template's fields via the dashboard → confirm extraction reflects the change on the next run. Delete a template → confirm matching emails now fall back to raw-text mode.

- [ ] **Step 7: Verify error handling**

Temporarily set an invalid `WASENDER_API_KEY` in Script Properties. Label and process a test email. Confirm 3 retry attempts occur (visible via elapsed time / Executions log) and a failure alert email arrives. Restore the correct API key.

- [ ] **Step 8: Final commit**

```bash
git add -A
git commit -m "chore: complete end-to-end verification of WhatsApp email notifier" --allow-empty
```
