/**
 * 弟兄姊妹之家統計表單 automation
 *
 * Observed workbook structure:
 *   生活操練表!D2:J2  Monday-Sunday dates
 *   生活操練表!C3:C8  six statistic labels
 *   生活操練表!D3:J8  manually entered daily values
 *   總表!C4:...       one column per week
 *   總表!B5:B10      the same six statistic labels
 *
 * Run setupAutomation() once after pasting this file into the spreadsheet's
 * bound Apps Script project.
 */

const CONFIG = Object.freeze({
  spreadsheetId: '19c_kr3aQ61tRPRkRHnZabJDQaMJyS42umSIIIP4rvkU',
  timeZone: 'Asia/Taipei',

  sourceSheet: '生活操練表',
  sourceDateRow: 2,
  sourceFirstDateColumn: 4, // D
  sourceDays: 7,
  sourceLabelColumn: 3, // C
  sourceFirstDataRow: 3,
  sourceDataRows: 6,

  summarySheet: '總表',
  summaryWeekLabelRow: 4,
  summaryFirstWeekColumn: 3, // C
  summaryLabelColumn: 2, // B
  summaryFirstDataRow: 5,
  summaryDataRows: 6,
  summaryLastTemplateRow: 15,

  triggerHandler: 'scheduledTick',
  syncPropertyPrefix: 'daily-sync:',
  rollPropertyPrefix: 'weekly-roll:'
});

/**
 * Adds the spreadsheet menu whenever the file is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('生活操練自動化')
    .addItem('建立／重建排程', 'setupAutomation')
    .addItem('立即同步本週（不換週）', 'syncNow')
    .addSeparator()
    .addItem('停止自動排程', 'removeAutomation')
    .addToUi();
}

/**
 * Run this once manually.
 *
 * The trigger checks once per minute, but exits before opening the spreadsheet
 * except during 23:59 or the short retry window after midnight. This avoids
 * Apps Script's +/-15-minute uncertainty for ordinary daily clock triggers.
 */
function setupAutomation() {
  const ss = openSpreadsheet_();
  validateStructure_(ss);
  ss.setSpreadsheetTimeZone(CONFIG.timeZone);

  deleteHandlerTriggers_();
  ScriptApp.newTrigger(CONFIG.triggerHandler)
    .timeBased()
    .everyMinutes(1)
    .create();

  ensureSummaryWeekColumn_(ss, getSourceDates_(ss));
  ss.toast(
    '自動排程已建立：每日 23:59 同步；週日同步後自動換週。',
    '生活操練自動化',
    8
  );
}

/**
 * Trigger entry point. Do not run this function directly for testing.
 *
 * Normal run: 23:59 Asia/Taipei.
 * Retry run: 00:00-00:10 for the preceding date, only when required.
 */
function scheduledTick() {
  const targetDate = targetDateForThisTick_(new Date());
  if (!targetDate) {
    return;
  }

  processDate_(targetDate);
}

/**
 * Manually recalculates the currently displayed source week in 總表.
 * It never changes the source dates and never clears source values.
 */
function syncNow() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const ss = openSpreadsheet_();
    validateStructure_(ss);
    const sourceDates = getSourceDates_(ss);
    const summaryColumn = syncSourceWeekToSummary_(ss, sourceDates);
    ss.toast(
      '本週數值已同步到總表第 ' + columnToLetter_(summaryColumn) + ' 欄。',
      '生活操練自動化',
      6
    );
  } finally {
    lock.releaseLock();
  }
}

/**
 * Removes only the trigger created for scheduledTick().
 */
function removeAutomation() {
  const count = deleteHandlerTriggers_();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    count ? '已停止自動排程。' : '目前沒有自動排程。',
    '生活操練自動化',
    6
  );
}

function processDate_(targetDate) {
  const targetKey = dateKey_(targetDate);
  const syncKey = CONFIG.syncPropertyPrefix + targetKey;
  const rollKey = CONFIG.rollPropertyPrefix + targetKey;
  const properties = PropertiesService.getScriptProperties();

  let syncDone = properties.getProperty(syncKey) !== null;
  let rollDone = properties.getProperty(rollKey) !== null;
  const targetIsSunday = targetDate.getUTCDay() === 0;

  // Most minute-trigger executions leave here without touching the workbook.
  if (syncDone && (!targetIsSunday || rollDone)) {
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return;
  }

  try {
    // Re-read properties after acquiring the lock to prevent double execution.
    syncDone = properties.getProperty(syncKey) !== null;
    rollDone = properties.getProperty(rollKey) !== null;

    const ss = openSpreadsheet_();
    validateStructure_(ss);
    let sourceDates = getSourceDates_(ss);
    const firstSourceKey = dateKey_(sourceDates[0]);
    const lastSourceKey = dateKey_(sourceDates[sourceDates.length - 1]);

    if (!syncDone) {
      if (targetKey < firstSourceKey || targetKey > lastSourceKey) {
        console.log(
          'Skipped %s because it is outside source week %s through %s.',
          targetKey,
          firstSourceKey,
          lastSourceKey
        );
        return;
      }

      syncSourceWeekToSummary_(ss, sourceDates);
      properties.setProperty(syncKey, new Date().toISOString());
      syncDone = true;
    }

    // Sunday is the final source column. Sync first, then advance the date row
    // and clear only the six-by-seven manual-entry area.
    if (targetIsSunday && !rollDone) {
      sourceDates = getSourceDates_(ss);
      const currentFirstKey = dateKey_(sourceDates[0]);
      const currentLastKey = dateKey_(sourceDates[sourceDates.length - 1]);

      if (currentLastKey === targetKey) {
        const nextWeekDates = rollSourceToNextWeek_(ss, sourceDates);
        ensureSummaryWeekColumn_(ss, nextWeekDates);
        properties.setProperty(rollKey, new Date().toISOString());
      } else if (currentFirstKey > targetKey) {
        // A prior retry completed the rollover but stopped before recording it.
        properties.setProperty(rollKey, new Date().toISOString());
      } else {
        throw new Error(
          'Refusing to roll 生活操練表: its final date is ' +
            currentLastKey +
            ', not ' +
            targetKey +
            '.'
        );
      }
    }

    deleteOldRunProperties_(properties, targetDate);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Recalculates the whole displayed week instead of incrementing a daily total.
 * Therefore retries cannot double-count and later corrections are picked up.
 */
function syncSourceWeekToSummary_(ss, sourceDates) {
  const source = ss.getSheetByName(CONFIG.sourceSheet);
  const summary = ss.getSheetByName(CONFIG.summarySheet);
  const summaryColumn = ensureSummaryWeekColumn_(ss, sourceDates);

  const sourceLabels = source
    .getRange(
      CONFIG.sourceFirstDataRow,
      CONFIG.sourceLabelColumn,
      CONFIG.sourceDataRows,
      1
    )
    .getDisplayValues()
    .flat();

  const summaryLabels = summary
    .getRange(
      CONFIG.summaryFirstDataRow,
      CONFIG.summaryLabelColumn,
      CONFIG.summaryDataRows,
      1
    )
    .getDisplayValues()
    .flat();

  if (sourceLabels.join('\u001f') !== summaryLabels.join('\u001f')) {
    throw new Error(
      'The six labels no longer match. 生活操練表 has [' +
        sourceLabels.join(', ') +
        '], but 總表 has [' +
        summaryLabels.join(', ') +
        '].'
    );
  }

  const dailyValues = source
    .getRange(
      CONFIG.sourceFirstDataRow,
      CONFIG.sourceFirstDateColumn,
      CONFIG.sourceDataRows,
      CONFIG.sourceDays
    )
    .getValues();

  const totals = dailyValues.map(function (row, rowOffset) {
    return [
      row.reduce(function (sum, value, columnOffset) {
        if (value === '' || value === null) {
          return sum;
        }

        if (typeof value === 'number' && Number.isFinite(value)) {
          return sum + value;
        }

        const numericValue = Number(value);
        if (!Number.isFinite(numericValue)) {
          const cell = source.getRange(
            CONFIG.sourceFirstDataRow + rowOffset,
            CONFIG.sourceFirstDateColumn + columnOffset
          );
          throw new Error(
            'Expected a number or blank in ' +
              CONFIG.sourceSheet +
              '!' +
              cell.getA1Notation() +
              ', but found "' +
              value +
              '".'
          );
        }
        return sum + numericValue;
      }, 0)
    ];
  });

  summary
    .getRange(
      CONFIG.summaryFirstDataRow,
      summaryColumn,
      CONFIG.summaryDataRows,
      1
    )
    .setValues(totals);

  return summaryColumn;
}

/**
 * Returns the matching weekly column, creating a new formatted column when the
 * requested week does not exist. This is what lets 總表 continue indefinitely.
 */
function ensureSummaryWeekColumn_(ss, sourceDates) {
  const summary = ss.getSheetByName(CONFIG.summarySheet);
  const weekLabel = weekLabel_(sourceDates[0], sourceDates[sourceDates.length - 1]);
  const maxColumns = summary.getMaxColumns();
  const width = maxColumns - CONFIG.summaryFirstWeekColumn + 1;
  const labels = summary
    .getRange(CONFIG.summaryWeekLabelRow, CONFIG.summaryFirstWeekColumn, 1, width)
    .getDisplayValues()[0];

  for (let index = 0; index < labels.length; index += 1) {
    if (normalizeLabel_(labels[index]) === normalizeLabel_(weekLabel)) {
      return CONFIG.summaryFirstWeekColumn + index;
    }
  }

  let lastWeekColumn = CONFIG.summaryFirstWeekColumn - 1;
  labels.forEach(function (label, index) {
    if (String(label).trim() !== '') {
      lastWeekColumn = CONFIG.summaryFirstWeekColumn + index;
    }
  });

  const templateColumn =
    lastWeekColumn >= CONFIG.summaryFirstWeekColumn
      ? lastWeekColumn
      : CONFIG.summaryFirstWeekColumn;
  const newColumn = lastWeekColumn + 1;

  if (newColumn > summary.getMaxColumns()) {
    summary.insertColumnAfter(summary.getMaxColumns());
  }

  const templateRange = summary.getRange(
    1,
    templateColumn,
    CONFIG.summaryLastTemplateRow,
    1
  );
  const newRange = summary.getRange(
    1,
    newColumn,
    CONFIG.summaryLastTemplateRow,
    1
  );
  templateRange.copyTo(
    newRange,
    SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
    false
  );
  summary.setColumnWidth(newColumn, summary.getColumnWidth(templateColumn));
  summary.getRange(CONFIG.summaryWeekLabelRow, newColumn).setValue(weekLabel);

  return newColumn;
}

function rollSourceToNextWeek_(ss, sourceDates) {
  const source = ss.getSheetByName(CONFIG.sourceSheet);
  const manualEntryRange = source.getRange(
    CONFIG.sourceFirstDataRow,
    CONFIG.sourceFirstDateColumn,
    CONFIG.sourceDataRows,
    CONFIG.sourceDays
  );

  if (manualEntryRange.getFormulas().flat().some(String)) {
    throw new Error(
      'Refusing to clear ' +
        CONFIG.sourceSheet +
        '!' +
        manualEntryRange.getA1Notation() +
        ' because it now contains a formula.'
    );
  }

  const nextWeekDates = sourceDates.map(function (date) {
    return new Date(date.getTime() + 7 * 24 * 60 * 60 * 1000);
  });

  source
    .getRange(
      CONFIG.sourceDateRow,
      CONFIG.sourceFirstDateColumn,
      1,
      CONFIG.sourceDays
    )
    .setValues([nextWeekDates])
    .setNumberFormat('m/d');

  manualEntryRange.clearContent();
  return nextWeekDates;
}

function validateStructure_(ss) {
  const source = ss.getSheetByName(CONFIG.sourceSheet);
  const summary = ss.getSheetByName(CONFIG.summarySheet);

  if (!source || !summary) {
    throw new Error('Both 生活操練表 and 總表 must exist.');
  }

  const dates = getSourceDates_(ss);
  for (let index = 1; index < dates.length; index += 1) {
    const dayDifference = Math.round(
      (dates[index].getTime() - dates[index - 1].getTime()) /
        (24 * 60 * 60 * 1000)
    );
    if (dayDifference !== 1) {
      throw new Error('生活操練表!D2:J2 must contain seven consecutive dates.');
    }
  }

  const sourceLabels = source
    .getRange(
      CONFIG.sourceFirstDataRow,
      CONFIG.sourceLabelColumn,
      CONFIG.sourceDataRows,
      1
    )
    .getDisplayValues()
    .flat();
  const summaryLabels = summary
    .getRange(
      CONFIG.summaryFirstDataRow,
      CONFIG.summaryLabelColumn,
      CONFIG.summaryDataRows,
      1
    )
    .getDisplayValues()
    .flat();

  if (
    sourceLabels.some(function (label) {
      return !label;
    }) ||
    sourceLabels.join('\u001f') !== summaryLabels.join('\u001f')
  ) {
    throw new Error(
      'Expected matching labels in 生活操練表!C3:C8 and 總表!B5:B10.'
    );
  }
}

function getSourceDates_(ss) {
  const source = ss.getSheetByName(CONFIG.sourceSheet);
  const dates = source
    .getRange(
      CONFIG.sourceDateRow,
      CONFIG.sourceFirstDateColumn,
      1,
      CONFIG.sourceDays
    )
    .getValues()[0];

  if (
    dates.length !== CONFIG.sourceDays ||
    dates.some(function (value) {
      return !(value instanceof Date) || Number.isNaN(value.getTime());
    })
  ) {
    throw new Error('生活操練表!D2:J2 must contain seven real date values.');
  }

  return dates;
}

function targetDateForThisTick_(now) {
  const hour = Number(Utilities.formatDate(now, CONFIG.timeZone, 'H'));
  const minute = Number(Utilities.formatDate(now, CONFIG.timeZone, 'm'));
  const today = localDateFromKey_(dateKey_(now));

  if (hour === 23 && minute === 59) {
    return today;
  }

  // Retry a missed/failed 23:59 run just after midnight.
  if (hour === 0 && minute <= 10) {
    return addLocalDays_(today, -1);
  }

  return null;
}

function weekLabel_(monday, sunday) {
  return (
    Utilities.formatDate(monday, CONFIG.timeZone, 'M/d') +
    '~' +
    Utilities.formatDate(sunday, CONFIG.timeZone, 'M/d')
  );
}

function normalizeLabel_(label) {
  return String(label).replace(/\s/g, '').replace(/[～〜]/g, '~');
}

function dateKey_(date) {
  return Utilities.formatDate(date, CONFIG.timeZone, 'yyyy-MM-dd');
}

function localDateFromKey_(key) {
  const parts = key.split('-').map(Number);
  // Noon UTC remains the same calendar date in Asia/Taipei.
  return new Date(Date.UTC(parts[0], parts[1] - 1, parts[2], 12));
}

function addLocalDays_(date, days) {
  return new Date(date.getTime() + days * 24 * 60 * 60 * 1000);
}

function openSpreadsheet_() {
  return SpreadsheetApp.openById(CONFIG.spreadsheetId);
}

function deleteHandlerTriggers_() {
  let deleted = 0;
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === CONFIG.triggerHandler) {
      ScriptApp.deleteTrigger(trigger);
      deleted += 1;
    }
  });
  return deleted;
}

function deleteOldRunProperties_(properties, targetDate) {
  const cutoff = dateKey_(addLocalDays_(targetDate, -35));
  const allProperties = properties.getProperties();

  Object.keys(allProperties).forEach(function (key) {
    const isAutomationKey =
      key.indexOf(CONFIG.syncPropertyPrefix) === 0 ||
      key.indexOf(CONFIG.rollPropertyPrefix) === 0;
    if (!isAutomationKey) {
      return;
    }

    const keyDate = key.substring(key.lastIndexOf(':') + 1);
    if (/^\d{4}-\d{2}-\d{2}$/.test(keyDate) && keyDate < cutoff) {
      properties.deleteProperty(key);
    }
  });
}

function columnToLetter_(column) {
  let result = '';
  let value = column;
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}
