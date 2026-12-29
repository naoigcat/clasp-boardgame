/**
 * TitleUpdater normalization and batch-ordering tests.
 *
 * Pure spelling rules are loaded without Apps Script doubles; run() scenarios
 * cover Rankings URL intake, failed-row deferral, and the final retry pass.
 */
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const { createHash } = require('node:crypto');

const { createClockDate, loadScripts } = require('./helpers/appScriptHarness');

/** Titles sheet column indexes mirrored from SheetSchema for assertions. */
const TITLE_URL_COLUMN = 0;
const TITLE_SOURCE_COLUMN = 1;
const TITLE_NORMALIZED_COLUMN = 2;
const TITLE_ERROR_COLUMN = 3;

/**
 * Loads only the title-normalization dependencies so the tests stay independent
 * from Apps Script services that are irrelevant to spelling rules.
 */
function loadTitleUpdater() {
  return loadScripts({}, [
    { path: 'src/config/TitleRules.ts', exports: [] },
    { path: 'src/services/TitleUpdater.ts', exports: ['TitleUpdater'] },
  ]);
}

/**
 * Loads the Apps Script dependency chain used by TitleUpdater.run.
 */
function loadTitleUpdaterService(sandbox) {
  return loadScripts(sandbox, [
    { path: 'src/config/AppConfig.ts', exports: [] },
    { path: 'src/config/SheetSchema.ts', exports: [] },
    { path: 'src/config/TitleRules.ts', exports: [] },
    { path: 'src/shared/DateUtils.ts', exports: [] },
    { path: 'src/shared/ErrorUtils.ts', exports: [] },
    { path: 'src/shared/SpreadsheetUtils.ts', exports: [] },
    { path: 'src/infrastructure/ScriptPropertyStore.ts', exports: [] },
    { path: 'src/infrastructure/HttpClient.ts', exports: ['HttpClient'] },
    { path: 'src/infrastructure/SpreadsheetGateway.ts', exports: [] },
    { path: 'src/services/TitleUpdater.ts', exports: ['TitleUpdater'] },
  ]);
}

/**
 * Creates Titles and Rankings sheet doubles around queued HTTP responses.
 */
function createTitleSandbox({
  titleRows,
  responses,
  failOnSetValues = false,
  rankingUrls = [],
  DateConstructor = Date,
  properties = new Map(),
}) {
  const responseQueue = [...responses];
  const fetchedUrls = [];
  const writes = [];
  const clears = [];
  const operations = [];
  const titlesRangeReads = [];
  const rankingsRangeReads = [];
  const titlesSheet = {
    writes,
    clears,
    operations,
    rangeReads: titlesRangeReads,
    getMaxRows: () => Math.max(1000, titleRows.length + rankingUrls.length + 1),
    getLastRow() {
      // Header row plus every physical data row, including mid-sheet blanks.
      return titleRows.length + 1;
    },
    getRange(a1NotationOrRow, column, numRows, numColumns) {
      if (typeof a1NotationOrRow === 'string') {
        throw new Error(`Unexpected open-ended range: ${a1NotationOrRow}`);
      }

      return {
        getValues() {
          titlesRangeReads.push({
            row: a1NotationOrRow,
            column,
            numRows,
            numColumns,
          });
          return titleRows.slice(0, numRows).map((row) => row.slice());
        },
        clearContent() {
          const clear = {
            row: a1NotationOrRow,
            column,
            numRows,
            numColumns,
          };
          clears.push(clear);
          operations.push({ type: 'clearContent', ...clear });
        },
        setValues(values) {
          if (failOnSetValues) {
            throw new Error('setValues failed');
          }
          const write = {
            row: a1NotationOrRow,
            column,
            numRows,
            numColumns,
            values: JSON.parse(JSON.stringify(values)),
          };
          writes.push(write);
          operations.push({ type: 'setValues', ...write });
        },
      };
    },
  };
  const rankingsSheet = {
    rangeReads: rankingsRangeReads,
    getLastRow() {
      return rankingUrls.length + 1;
    },
    getRange(a1NotationOrRow, column, numRows, numColumns) {
      if (typeof a1NotationOrRow === 'string') {
        throw new Error(`Unexpected open-ended range: ${a1NotationOrRow}`);
      }

      rankingsRangeReads.push({
        row: a1NotationOrRow,
        column,
        numRows,
        numColumns,
      });
      return {
        getValues() {
          return rankingUrls.slice(0, numRows).map((url) => [url]);
        },
      };
    },
  };

  return {
    titlesSheet,
    rankingsSheet,
    fetchedUrls,
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty: (key) => properties.get(key) ?? null,
          setProperty: (key, value) => properties.set(key, value),
          deleteProperty: (key) => properties.delete(key),
        };
      },
    },
    SpreadsheetApp: {
      getActiveSpreadsheet() {
        return {
          getSheetByName(name) {
            if (name === 'Titles') {
              return titlesSheet;
            }
            if (name === 'Rankings') {
              return rankingsSheet;
            }
            return null;
          },
        };
      },
    },
    UrlFetchApp: {
      fetch(url, options = {}) {
        fetchedUrls.push(url);
        const response = responseQueue.shift();
        assert.ok(response, `Unexpected fetch: ${url}`);
        // Mirror UrlFetchApp: non-2xx throws unless muteHttpExceptions is set.
        if (
          (response.status < 200 || response.status >= 300) &&
          options.muteHttpExceptions !== true
        ) {
          throw new Error(`Request failed for ${url}: ${response.status}`);
        }
        return {
          getResponseCode() {
            return response.status;
          },
          getContentText() {
            return response.body;
          },
        };
      },
    },
    Utilities: {
      sleep() {},
      DigestAlgorithm: { SHA_256: 'sha256' },
      computeDigest(algorithm, value) {
        return Array.from(
          createHash(algorithm).update(value).digest(),
          (byte) => (byte > 127 ? byte - 256 : byte),
        );
      },
    },
    Logger: {
      log() {},
    },
    Date: DateConstructor,
  };
}

/**
 * Builds the Board Game Arena markup fragment consumed by TitleUpdater.
 */
function titlePage(gameName, { compact = false } = {}) {
  // Compact panels keep the closing `>` on the same line; the live markup
  // usually inserts a newline, and both forms must match GAME_NAME_PATTERN.
  const separator = compact ? '' : '\n';
  return `id="game_name" class="block gamename"${separator}>${gameName}</a`;
}

test('TitleUpdater extracts titles from compacted Board Game Arena markup', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=compact', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カタン', { compact: true }) }],
  });
  const context = loadTitleUpdaterService(sandbox);

  // Without allowing whitespace after gamename, same-line panels yield
  // "game name not found" for every URL and drain the queue after one retry.
  assert.equal(context.TitleUpdater.run(), false);

  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_SOURCE_COLUMN], 'カタン');
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.equal(written[0][TITLE_ERROR_COLUMN], '');
});

test('TitleUpdater keeps the Titles phase when the Titles sheet is missing', () => {
  const logs = [];
  const sandbox = createTitleSandbox({
    titleRows: [],
    responses: [],
  });
  sandbox.SpreadsheetApp = {
    getActiveSpreadsheet() {
      return {
        getSheetByName() {
          return null;
        },
      };
    },
  };
  sandbox.Logger = {
    log(message) {
      logs.push(message);
    },
  };
  const context = loadTitleUpdaterService(sandbox);

  // false would let UpdateCoordinator.finishUpdate treat a renamed or deleted
  // Titles tab as a completed Titles phase and clear UPDATE_STEP/trigger.
  assert.equal(context.TitleUpdater.run(), true);
  assert.deepEqual(logs, [
    'Titles sheet "Titles" is missing; keeping the Titles phase until the tab is restored.',
  ]);
});

test('TitleUpdater normalizes existing rows when the Rankings sheet is missing', () => {
  const logs = [];
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=solo', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カタン') }],
    rankingUrls: ['https://ja.boardgamearena.com/gamepanel?game=ignored'],
  });
  sandbox.SpreadsheetApp = {
    getActiveSpreadsheet() {
      return {
        getSheetByName(name) {
          if (name === 'Titles') {
            return sandbox.titlesSheet;
          }
          return null;
        },
      };
    },
  };
  sandbox.Logger = {
    log(message) {
      logs.push(message);
    },
  };
  const context = loadTitleUpdaterService(sandbox);

  // Rankings absence must not finish the queue; existing Titles rows still
  // normalize, and Ranking-only URLs are not ingested until the tab returns.
  assert.equal(context.TitleUpdater.run(), false);
  assert.deepEqual(logs, [
    'Rankings sheet "Rankings" is missing; continuing Titles normalization without new Ranking URLs.',
  ]);
  assert.deepEqual(sandbox.rankingsSheet.rangeReads, []);
  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written.length, 1);
  assert.equal(written[0][TITLE_SOURCE_COLUMN], 'カタン');
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.equal(written[0][TITLE_ERROR_COLUMN], '');
});

test('TitleUpdater escapes formula-like scraped titles before setValues', () => {
  const formulaTitle = '=1+2';
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=formula', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage(formulaTitle) }],
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.equal(context.TitleUpdater.run(), false);

  const written = sandbox.titlesSheet.writes[0].values[0];
  // Escape only the write payload; source text starting with "=" must not become
  // an executable sheet formula while ordinary https URLs stay unprefixed.
  assert.equal(written[TITLE_SOURCE_COLUMN], `'${formulaTitle}`);
  assert.equal(written[TITLE_NORMALIZED_COLUMN], `'${formulaTitle}`);
  assert.equal(
    written[TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=formula',
  );
  assert.equal(written[TITLE_ERROR_COLUMN], '');
});

test('TitleUpdater rejects non-game-panel URLs before fetching', () => {
  const disallowedUrls = [
    'https://evil.example/steal',
    // Host-suffix lookalikes must not satisfy a naive hostname contains check.
    'https://ja.boardgamearena.com.evil.example/gamepanel?game=catan',
    'https://ja.boardgamearena.com/other?game=catan',
  ];
  const titleRows = disallowedUrls.map((url) => [url, '', '', '']);
  const sandbox = createTitleSandbox({
    titleRows,
    // An empty queue fails the test if UrlFetchApp.fetch is reached.
    responses: [],
  });
  const context = loadTitleUpdaterService(sandbox);

  // Preferred pass records the allowlist error without issuing a request, then
  // keeps the queue alive for the one-shot retry used by other title failures.
  assert.equal(context.TitleUpdater.run(), true);

  const written = sandbox.titlesSheet.writes[0].values;
  for (let index = 0; index < disallowedUrls.length; index += 1) {
    assert.equal(written[index][TITLE_SOURCE_COLUMN], '');
    assert.equal(written[index][TITLE_NORMALIZED_COLUMN], '');
    assert.equal(
      written[index][TITLE_ERROR_COLUMN],
      `Unsupported Board Game Arena URL: ${disallowedUrls[index]}`,
    );
  }
});

test('TitleUpdater documents that allowed-host redirects are fine', () => {
  const source = fs.readFileSync(
    path.join(__dirname, '..', 'src', 'services', 'TitleUpdater.ts'),
    'utf8',
  );

  assert.match(
    source,
    /Redirects issued by that already-allowed\s+\*\s+host are fine/,
  );
});

test('TitleUpdater bounds Titles and Rankings reads to getLastRow instead of open-ended A1 ranges', () => {
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=existing',
      'カタン',
      'カタン',
      '',
    ],
    [
      'https://ja.boardgamearena.com/gamepanel?game=from-rankings',
      'カルカソンヌ',
      'カルカソンヌ',
      '',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    rankingUrls: [
      'https://ja.boardgamearena.com/gamepanel?game=existing',
      'https://ja.boardgamearena.com/gamepanel?game=from-rankings',
      'https://ja.boardgamearena.com/gamepanel?game=new',
    ],
    responses: [{ status: 200, body: titlePage('アズール') }],
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.equal(context.TitleUpdater.run(), false);

  // Titles has two physical rows; Rankings contributes one unseen URL. Reads
  // must use those getLastRow-derived heights, not open-ended `$A$2:$D` / `$A$2:$A`.
  assert.deepEqual(sandbox.titlesSheet.rangeReads, [
    { row: 2, column: 1, numRows: 2, numColumns: 4 },
    { row: 2, column: 1, numRows: 2, numColumns: 4 },
  ]);
  assert.deepEqual(sandbox.rankingsSheet.rangeReads, [
    { row: 2, column: 1, numRows: 3, numColumns: 1 },
  ]);

  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written.length, 3);
  assert.equal(
    written[2][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=new',
  );
  assert.equal(written[2][TITLE_NORMALIZED_COLUMN], 'アズール');
});

test('TitleUpdater applies generic cleanup before exact aliases', () => {
  const context = loadTitleUpdater();

  assert.equal(
    context.TitleUpdater.normalizeTitle('ザ・クルー 深海に眠る遺跡 第2版'),
    'ザ・クルー：深海に眠る遺跡',
  );
});

test('TitleUpdater keeps family aliases while preserving a title suffix', () => {
  const context = loadTitleUpdater();

  assert.equal(
    context.TitleUpdater.normalizeTitle('チケット・トゥ・ライド：ヨーロッパ'),
    'チケットトゥライド：ヨーロッパ',
  );
});

test('TitleUpdater handles a source-specific title that needs no generic cleanup', () => {
  const context = loadTitleUpdater();

  assert.equal(
    context.TitleUpdater.normalizeTitle('タペストリー ～文明の錦の御旗～'),
    'タペストリー',
  );
  assert.equal(
    context.TitleUpdater.normalizeTitle('ワイナリーの四季 拡張 ボルドー'),
    'ワイナリーの四季：ボルドー',
  );
});

test('TitleUpdater normalizes edition-only titles to an empty string', () => {
  const context = loadTitleUpdater();

  assert.equal(context.TitleUpdater.normalizeTitle('《新版》'), '');
  assert.equal(context.TitleUpdater.normalizeTitle('第1版'), '');
  assert.equal(context.TitleUpdater.normalizeTitle('-Deluxe-'), '');
});

test('TitleUpdater reports no remaining work when every title is already normalized', () => {
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=done',
      'カタン',
      'カタン',
      '',
    ],
    [
      'https://ja.boardgamearena.com/gamepanel?game=also-done',
      'カルカソンヌ',
      'カルカソンヌ',
      '',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [],
  });
  const context = loadTitleUpdaterService(sandbox);

  // Incomplete determination must treat a blank pending count as done without
  // fetching, while still rewriting Titles so blank-URL compaction can run.
  assert.equal(context.TitleUpdater.run(), false);
  assert.equal(sandbox.titlesSheet.writes.length, 1);
  assert.deepEqual(sandbox.titlesSheet.writes[0].values, titleRows);
  assert.deepEqual(
    sandbox.titlesSheet.operations.map((operation) => operation.type),
    ['setValues'],
  );
});

test('TitleUpdater compacts mid-sheet blanks when every title is already normalized', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=a', 'カタン', 'カタン', ''],
    ['', '', '', ''],
    [
      'https://ja.boardgamearena.com/gamepanel?game=b',
      'カルカソンヌ',
      'カルカソンヌ',
      '',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [],
  });
  const context = loadTitleUpdaterService(sandbox);

  // Pending-free Titles must still flush loadRows compaction; otherwise empty
  // URL slots remain until a later pending row forces a rewrite.
  assert.equal(context.TitleUpdater.run(), false);
  assert.deepEqual(
    sandbox.titlesSheet.operations.map((operation) => operation.type),
    ['setValues', 'clearContent'],
  );
  assert.deepEqual(sandbox.titlesSheet.clears, [
    { row: 4, column: 1, numRows: 1, numColumns: 4 },
  ]);
  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written.length, 2);
  assert.equal(
    written[0][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=a',
  );
  assert.equal(
    written[1][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=b',
  );
  assert.equal(written[1][TITLE_NORMALIZED_COLUMN], 'カルカソンヌ');
});

test('TitleUpdater keeps the queue alive when only failed pending titles remain', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=ok', '', '', ''],
    [
      'https://ja.boardgamearena.com/gamepanel?game=fail',
      '',
      '',
      'previous error',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カタン') }],
  });
  const context = loadTitleUpdaterService(sandbox);

  // After preferred rows finish, remaining failed pending rows must still
  // count as incomplete so the shared trigger can run the one-shot retry pass.
  assert.equal(context.TitleUpdater.run(), true);

  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.equal(written[0][TITLE_ERROR_COLUMN], '');
  assert.equal(written[1][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[1][TITLE_ERROR_COLUMN], 'previous error');
});

test('TitleUpdater records empty normalization as an error and ends the preferred queue', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=empty-norm', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('《新版》') }],
  });
  const context = loadTitleUpdaterService(sandbox);

  // First pass records the empty normalization as a failure and schedules the
  // one-shot retry pass used for other permanent title errors.
  assert.equal(context.TitleUpdater.run(), true);

  let written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_SOURCE_COLUMN], '《新版》');
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[0][TITLE_ERROR_COLUMN], 'normalized title is empty');

  titleRows.splice(0, titleRows.length, ...written);
  sandbox.titlesSheet.writes.length = 0;

  // Without recording an error, this row would stay preferred and run() would
  // keep returning true, holding the shared trigger open indefinitely.
  assert.equal(context.TitleUpdater.run(), false);
  written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[0][TITLE_ERROR_COLUMN], 'normalized title is empty');
});

test('TitleUpdater stops starting title fetches once the soft runtime budget elapses', () => {
  const titleRows = Array.from({ length: 3 }, (_, index) => [
    `https://ja.boardgamearena.com/gamepanel?game=${index + 1}`,
    '',
    '',
    '',
  ]);
  const { ClockDate, clock } = createClockDate(0);
  const sandbox = createTitleSandbox({
    titleRows,
    DateConstructor: ClockDate,
    responses: [
      { status: 200, body: titlePage('カタン') },
      { status: 200, body: titlePage('カルカソンヌ') },
      { status: 200, body: titlePage('チケットトゥライド') },
    ],
  });
  const context = loadTitleUpdaterService(sandbox);
  const originalSleep = sandbox.Utilities.sleep;
  sandbox.Utilities.sleep = () => {
    clock.nowMs += context.UPDATE_QUEUE_CONFIG.MAX_RUNTIME_MILLISECONDS;
    originalSleep();
  };

  assert.equal(context.TitleUpdater.run(), true);

  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.equal(written[1][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[2][TITLE_NORMALIZED_COLUMN], '');
});

test('TitleUpdater prefers unfailed title rows over permanently failing head rows', () => {
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=fail-1',
      '',
      '',
      'previous error',
    ],
    [
      'https://ja.boardgamearena.com/gamepanel?game=fail-2',
      '',
      '',
      'previous error',
    ],
    ['https://ja.boardgamearena.com/gamepanel?game=ok', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [
      { status: 200, body: titlePage('カタン') },
      { status: 500, body: 'error' },
      { status: 500, body: 'error' },
    ],
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.equal(context.TitleUpdater.run(), true);

  let written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[0][TITLE_ERROR_COLUMN], 'previous error');
  assert.equal(written[1][TITLE_NORMALIZED_COLUMN], '');
  assert.equal(written[1][TITLE_ERROR_COLUMN], 'previous error');
  assert.equal(written[2][TITLE_SOURCE_COLUMN], 'カタン');
  assert.equal(written[2][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.equal(written[2][TITLE_ERROR_COLUMN], '');

  // Persist the first write so the retry pass sees the successful row as done.
  titleRows.splice(0, titleRows.length, ...written);
  sandbox.titlesSheet.writes.length = 0;

  assert.equal(context.TitleUpdater.run(), false);
  written = sandbox.titlesSheet.writes[0].values;
  assert.match(
    written[0][TITLE_ERROR_COLUMN],
    /Board Game Arena returned HTTP 500/,
  );
  assert.match(
    written[1][TITLE_ERROR_COLUMN],
    /Board Game Arena returned HTTP 500/,
  );
  assert.equal(written[2][TITLE_NORMALIZED_COLUMN], 'カタン');
});

test('TitleUpdater retries failed titles once when only failures remain', () => {
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=retry',
      '',
      '',
      'previous error',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カルカソンヌ') }],
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.equal(context.TitleUpdater.run(), false);

  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(
    written[0][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=retry',
  );
  assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'カルカソンヌ');
  assert.equal(written[0][TITLE_ERROR_COLUMN], '');
});

test('TitleUpdater clears surplus Titles rows after compacting mid-sheet blanks', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=a', 'カタン', 'カタン', ''],
    ['', '', '', ''],
    ['https://ja.boardgamearena.com/gamepanel?game=b', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カルカソンヌ') }],
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.equal(context.TitleUpdater.run(), false);

  // Write first so a failed setValues cannot wipe Titles, then trim only the
  // abandoned physical row left by compacting out the blank URL slot.
  assert.deepEqual(
    sandbox.titlesSheet.operations.map((operation) => operation.type),
    ['setValues', 'clearContent'],
  );
  assert.deepEqual(sandbox.titlesSheet.clears, [
    { row: 4, column: 1, numRows: 1, numColumns: 4 },
  ]);
  const written = sandbox.titlesSheet.writes[0].values;
  assert.equal(written.length, 2);
  assert.equal(
    written[0][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=a',
  );
  assert.equal(
    written[1][TITLE_URL_COLUMN],
    'https://ja.boardgamearena.com/gamepanel?game=b',
  );
  assert.equal(written[1][TITLE_NORMALIZED_COLUMN], 'カルカソンヌ');
});

test('TitleUpdater leaves Titles intact when compacted setValues fails', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=a', 'カタン', 'カタン', ''],
    ['', '', '', ''],
    ['https://ja.boardgamearena.com/gamepanel?game=b', '', '', ''],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    responses: [{ status: 200, body: titlePage('カルカソンヌ') }],
    failOnSetValues: true,
  });
  const context = loadTitleUpdaterService(sandbox);

  assert.throws(() => context.TitleUpdater.run(), /setValues failed/);

  // Clearing must not run after a write failure; otherwise source titles and
  // manual corrections would disappear even though Rankings cannot restore them.
  assert.deepEqual(sandbox.titlesSheet.operations, []);
  assert.deepEqual(sandbox.titlesSheet.clears, []);
  assert.deepEqual(titleRows, [
    ['https://ja.boardgamearena.com/gamepanel?game=a', 'カタン', 'カタン', ''],
    ['', '', '', ''],
    ['https://ja.boardgamearena.com/gamepanel?game=b', '', '', ''],
  ]);
});

test('TitleUpdater resumes 41 permanent failures across execution boundaries', () => {
  const titleRows = Array.from({ length: 41 }, (_, index) => [
    `https://ja.boardgamearena.com/gamepanel?game=${index}`,
    '',
    '',
    'previous error',
  ]);
  const properties = new Map();
  const fetchedUrls = [];
  for (const [count, remaining] of [
    [20, true],
    [20, true],
    [1, false],
  ]) {
    const { ClockDate, clock } = createClockDate();
    const sandbox = createTitleSandbox({
      titleRows,
      properties,
      DateConstructor: ClockDate,
      responses: Array.from({ length: count }, () => ({
        status: 500,
        body: 'error',
      })),
    });
    sandbox.Utilities.sleep = () => {
      clock.nowMs += 1000;
    };
    const context = loadTitleUpdaterService(sandbox);
    assert.equal(context.TitleUpdater.run(), remaining);
    assert.equal(sandbox.fetchedUrls.length, count);
    fetchedUrls.push(...sandbox.fetchedUrls);
    titleRows.splice(
      0,
      titleRows.length,
      ...sandbox.titlesSheet.writes[0].values,
    );
  }
  assert.deepEqual(
    fetchedUrls,
    titleRows.map((row) => row[TITLE_URL_COLUMN]),
  );
  assert.ok(titleRows.every((row) => /HTTP 500/.test(row[TITLE_ERROR_COLUMN])));
});

test('TitleUpdater retry position survives successful rows and completes at the runtime boundary', () => {
  const titleRows = Array.from({ length: 3 }, (_, index) => [
    `https://ja.boardgamearena.com/gamepanel?game=${index}`,
    '',
    '',
    'previous error',
  ]);
  const properties = new Map();
  const fetchedUrls = [];
  const results = [
    { status: 200, body: titlePage('カタン') },
    { status: 500, body: 'error' },
    { status: 200, body: titlePage('カルカソンヌ') },
  ];
  for (const [index, response] of results.entries()) {
    const { ClockDate, clock } = createClockDate();
    const sandbox = createTitleSandbox({
      titleRows,
      properties,
      DateConstructor: ClockDate,
      responses: [response],
    });
    const context = loadTitleUpdaterService(sandbox);
    sandbox.Utilities.sleep = () => {
      clock.nowMs += context.UPDATE_QUEUE_CONFIG.MAX_RUNTIME_MILLISECONDS;
    };
    assert.equal(context.TitleUpdater.run(), index < results.length - 1);
    fetchedUrls.push(...sandbox.fetchedUrls);
    titleRows.splice(
      0,
      titleRows.length,
      ...sandbox.titlesSheet.writes[0].values,
    );
  }
  assert.deepEqual(
    fetchedUrls,
    titleRows.map((row) => row[TITLE_URL_COLUMN]),
  );
  assert.equal(titleRows[0][TITLE_NORMALIZED_COLUMN], 'カタン');
  assert.match(titleRows[1][TITLE_ERROR_COLUMN], /HTTP 500/);
  assert.equal(titleRows[2][TITLE_NORMALIZED_COLUMN], 'カルカソンヌ');
});

test('TitleUpdater preserves legacy retry state when the sheet write fails', () => {
  const properties = new Map([['TITLE_RETRY_ROW', '1']]);
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=first',
      '',
      '',
      'previous error',
    ],
    [
      'https://ja.boardgamearena.com/gamepanel?game=second',
      '',
      '',
      'previous error',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    properties,
    responses: Array.from({ length: 2 }, () => ({
      status: 500,
      body: 'error',
    })),
    failOnSetValues: true,
  });
  const context = loadTitleUpdaterService(sandbox);
  assert.throws(() => context.TitleUpdater.run(), /setValues failed/);
  // A legacy offset has no URL order to verify, so restart rather than skip.
  assert.deepEqual(
    sandbox.fetchedUrls,
    titleRows.map((row) => row[TITLE_URL_COLUMN]),
  );
  assert.equal(properties.get('TITLE_RETRY_ROW'), '1');
  assert.deepEqual(sandbox.titlesSheet.writes, []);
  assert.equal(titleRows[1][TITLE_ERROR_COLUMN], 'previous error');
});

for (const status of [200, 503]) {
  test(`TitleUpdater preserves edits, reordered URLs and appended rows during HTTP ${status}`, () => {
    const url = (name) =>
      `https://ja.boardgamearena.com/gamepanel?game=${name}`;
    const titleRows = [
      [url('pending'), '', '', ''],
      [url('done'), 'source', 'canonical', ''],
      [url('deleted'), 'old', 'old', ''],
    ];
    const sandbox = createTitleSandbox({
      titleRows,
      responses: [{ status, body: titlePage('カタン') }],
    });
    const fetch = sandbox.UrlFetchApp.fetch;
    sandbox.UrlFetchApp.fetch = (...args) => {
      titleRows[1][TITLE_NORMALIZED_COLUMN] = 'manual canonical';
      titleRows[0][TITLE_SOURCE_COLUMN] = 'manual source';
      titleRows.splice(2, 1);
      titleRows.reverse();
      titleRows.push([url('added'), '', '', '']);
      return fetch(...args);
    };
    const context = loadTitleUpdaterService(sandbox);
    assert.equal(context.TitleUpdater.run(), true);
    const written = sandbox.titlesSheet.writes[0].values;
    assert.deepEqual(
      written.map((row) => row[0]),
      [url('done'), url('pending'), url('added')],
    );
    assert.equal(written[0][TITLE_NORMALIZED_COLUMN], 'manual canonical');
    assert.equal(written[1][TITLE_SOURCE_COLUMN], 'manual source');
    assert.equal(written[1][TITLE_NORMALIZED_COLUMN], '');
    assert.equal(written[2][TITLE_NORMALIZED_COLUMN], '');
    assert.deepEqual(sandbox.titlesSheet.clears, []);
  });
}

test('TitleUpdater keeps a newly appended URL pending after the final retry', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=retry', '', '', 'old error'],
  ];
  const properties = new Map();
  const sandbox = createTitleSandbox({
    titleRows,
    properties,
    responses: [{ status: 503, body: '' }],
  });
  sandbox.Utilities.sleep = () => {
    titleRows.push([
      'https://ja.boardgamearena.com/gamepanel?game=new',
      '',
      '',
      '',
    ]);
  };
  const context = loadTitleUpdaterService(sandbox);
  assert.equal(context.TitleUpdater.run(), true);
  assert.equal(properties.has('TITLE_RETRY_ROW'), false);
  assert.equal(sandbox.titlesSheet.writes[0].values.length, 2);
});

for (const status of [200, 503]) {
  test(`TitleUpdater preserves edited cells while updating unchanged cells after HTTP ${status}`, () => {
    const titleRows = [
      [
        'https://ja.boardgamearena.com/gamepanel?game=edit',
        '',
        '',
        'old error',
      ],
    ];
    const sandbox = createTitleSandbox({
      titleRows,
      responses: [{ status, body: titlePage('カタン') }],
    });
    sandbox.Utilities.sleep = () => {
      titleRows[0][TITLE_NORMALIZED_COLUMN] = 'manual canonical';
      titleRows[0][TITLE_ERROR_COLUMN] = 'manual note';
    };
    const context = loadTitleUpdaterService(sandbox);
    assert.equal(context.TitleUpdater.run(), false);
    const row = sandbox.titlesSheet.writes[0].values[0];
    assert.equal(row[TITLE_NORMALIZED_COLUMN], 'manual canonical');
    assert.equal(row[TITLE_ERROR_COLUMN], 'manual note');
    assert.equal(row[TITLE_SOURCE_COLUMN], status === 200 ? 'カタン' : '');
  });
}

test('TitleUpdater does not resurrect replaced URLs or apply results to new duplicate URLs', () => {
  for (const duplicate of [false, true]) {
    const url = 'https://ja.boardgamearena.com/gamepanel?game=old';
    const titleRows = [[url, '', '', '']];
    const sandbox = createTitleSandbox({
      titleRows,
      responses: [{ status: 200, body: titlePage('カタン') }],
    });
    sandbox.Utilities.sleep = () => {
      if (duplicate) titleRows.push([url, 'manual source', 'manual title', '']);
      else
        titleRows[0][0] =
          'https://ja.boardgamearena.com/gamepanel?game=replaced';
    };
    const context = loadTitleUpdaterService(sandbox);
    assert.equal(context.TitleUpdater.run(), true);
    assert.deepEqual(sandbox.titlesSheet.writes[0].values, titleRows);
  }
});

test('TitleUpdater preserves edits and retry cursor when the merged write fails', () => {
  const titleRows = [
    ['https://ja.boardgamearena.com/gamepanel?game=retry', '', '', 'old error'],
  ];
  const properties = new Map([['TITLE_RETRY_ROW', '0']]);
  const sandbox = createTitleSandbox({
    titleRows,
    properties,
    failOnSetValues: true,
    responses: [{ status: 503, body: '' }],
  });
  sandbox.Utilities.sleep = () => {
    titleRows[0][TITLE_SOURCE_COLUMN] = 'manual source';
  };
  const context = loadTitleUpdaterService(sandbox);
  assert.throws(() => context.TitleUpdater.run(), /setValues failed/);
  assert.equal(properties.get('TITLE_RETRY_ROW'), '0');
  assert.equal(titleRows[0][TITLE_SOURCE_COLUMN], 'manual source');
  assert.deepEqual(sandbox.titlesSheet.operations, []);
});

for (const edit of ['delete', 'reorder', 'insert']) {
  test(`TitleUpdater retries every remaining URL after ${edit} between executions`, () => {
    const url = (name) =>
      `https://ja.boardgamearena.com/gamepanel?game=${name}`;
    const titleRows = ['a', 'b', 'c'].map((name) => [
      url(name),
      '',
      '',
      'old error',
    ]);
    const properties = new Map();
    const { ClockDate, clock } = createClockDate();
    const first = createTitleSandbox({
      titleRows,
      properties,
      DateConstructor: ClockDate,
      responses: [{ status: 503, body: '' }],
    });
    first.Utilities.sleep = () => {
      clock.nowMs += 180000;
    };
    assert.equal(loadTitleUpdaterService(first).TitleUpdater.run(), true);
    assert.deepEqual(first.fetchedUrls, [url('a')]);
    titleRows.splice(
      0,
      titleRows.length,
      ...first.titlesSheet.writes[0].values,
    );
    if (edit === 'delete') titleRows.shift();
    if (edit === 'reorder') titleRows.reverse();
    if (edit === 'insert') titleRows.unshift([url('new'), '', '', 'old error']);
    const second = createTitleSandbox({
      titleRows,
      properties,
      responses: titleRows.map(() => ({ status: 503, body: '' })),
    });
    assert.equal(loadTitleUpdaterService(second).TitleUpdater.run(), false);
    for (const row of titleRows)
      assert.ok(
        second.fetchedUrls.includes(row[0]),
        `URL was skipped: ${row[0]}`,
      );
    assert.equal(second.titlesSheet.writes[0].values.length, titleRows.length);
  });
}

test('TitleUpdater retains a verified retry cursor after a failed write and retries unsaved URLs', () => {
  const titleRows = ['a', 'b', 'c'].map((name) => [
    `https://ja.boardgamearena.com/gamepanel?game=${name}`,
    '',
    '',
    'old error',
  ]);
  const properties = new Map();
  const { ClockDate, clock } = createClockDate();
  const first = createTitleSandbox({
    titleRows,
    properties,
    DateConstructor: ClockDate,
    responses: [{ status: 503, body: '' }],
  });
  first.Utilities.sleep = () => {
    clock.nowMs += 180000;
  };
  assert.equal(loadTitleUpdaterService(first).TitleUpdater.run(), true);
  titleRows.splice(0, titleRows.length, ...first.titlesSheet.writes[0].values);
  const cursor = properties.get('TITLE_RETRY_ROW');
  for (const failOnSetValues of [true, false]) {
    const sandbox = createTitleSandbox({
      titleRows,
      properties,
      failOnSetValues,
      responses: [
        { status: 503, body: '' },
        { status: 503, body: '' },
      ],
    });
    const run = () => loadTitleUpdaterService(sandbox).TitleUpdater.run();
    if (failOnSetValues) {
      assert.throws(run, /setValues failed/);
      assert.equal(properties.get('TITLE_RETRY_ROW'), cursor);
      assert.deepEqual(sandbox.titlesSheet.operations, []);
    } else {
      assert.equal(run(), false);
    }
    assert.deepEqual(
      sandbox.fetchedUrls,
      titleRows.slice(1).map((row) => row[0]),
    );
  }
});

test('TitleUpdater safely restarts an unverifiable legacy offset past the current sheet', () => {
  const titleRows = [
    [
      'https://ja.boardgamearena.com/gamepanel?game=remaining',
      '',
      '',
      'old error',
    ],
  ];
  const sandbox = createTitleSandbox({
    titleRows,
    properties: new Map([['TITLE_RETRY_ROW', '180']]),
    responses: [{ status: 200, body: titlePage('カタン') }],
  });
  assert.equal(loadTitleUpdaterService(sandbox).TitleUpdater.run(), false);
  assert.deepEqual(sandbox.fetchedUrls, [titleRows[0][0]]);
  assert.equal(
    sandbox.titlesSheet.writes[0].values[0][TITLE_NORMALIZED_COLUMN],
    'カタン',
  );
});
