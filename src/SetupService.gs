/**
 * Initializes and styles the entire AI Operations Recurring Task Tracker workbook.
 * Creates sheets, headers, KPI formulas, cadence breakdowns, charts, validations, and task master data.
 */
const SetupService = (function () {
  const T = Config.THEME;

  function initializeWorkbook(resetExisting, referenceNow) {
    const ss = SheetRepository.getSpreadsheet();
    const tz = Config.DEFAULT_SETTINGS.find(function (s) { return s[0] === 'TIMEZONE'; })[1];
    ss.setSpreadsheetTimeZone(tz);
    const now = referenceNow ? new Date(referenceNow) : new Date();

    const sheetSpecs = [
      { name: Config.SHEETS.PENDING_TASKS, color: T.INDIGO },
      { name: Config.SHEETS.MANAGER_DASHBOARD, color: T.NAVY },
      { name: Config.SHEETS.TASK_MASTER, color: T.SLATE_DARK },
      { name: Config.SHEETS.COMPLETION_LOG, color: '#15803D' },
      { name: Config.SHEETS.ESCALATION_LOG, color: '#B91C1C' },
      { name: Config.SHEETS.SETTINGS, color: '#D97706' }
    ];

    sheetSpecs.forEach(function (spec, idx) {
      let sheet = ss.getSheetByName(spec.name);
      if (!sheet) {
        sheet = ss.insertSheet(spec.name, idx);
      } else if (resetExisting) {
        sheet.clear();
        sheet.clearConditionalFormatRules();
        removeExistingBandings(sheet);
        removeExistingCharts(sheet);
        removeExistingProtections(sheet);
      }
      sheet.setTabColor(spec.color);
    });

    // Remove default 'Sheet1' if empty and unused
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet);
    }

    setupSettingsSheet(ss.getSheetByName(Config.SHEETS.SETTINGS), resetExisting);
    setupTaskMasterSheet(ss.getSheetByName(Config.SHEETS.TASK_MASTER), resetExisting, tz, now);
    setupPendingTasksSheet(ss.getSheetByName(Config.SHEETS.PENDING_TASKS), resetExisting);
    setupManagerDashboardSheet(ss.getSheetByName(Config.SHEETS.MANAGER_DASHBOARD), resetExisting);
    setupLogSheet(
      ss.getSheetByName(Config.SHEETS.COMPLETION_LOG),
      'AI OPERATIONS — COMPLETION AUDIT LOG',
      'Immutable record of completed recurring task cycles, proofs, verification status, and SLA performance.',
      T.NAVY,
      Config.HEADERS.COMPLETION_LOG,
      [150, 145, 85, 230, 130, 125, 150, 140, 150, 130, 210, 165, 225, 145, 120, 145],
      resetExisting
    );
    setupLogSheet(
      ss.getSheetByName(Config.SHEETS.ESCALATION_LOG),
      'AI OPERATIONS — ALERT & ESCALATION LOG',
      'Audit trail of same-day manager alerts, manager acknowledgements, leadership escalations, and resolutions.',
      T.NAVY,
      Config.HEADERS.ESCALATION_LOG,
      [150, 150, 145, 85, 230, 130, 180, 220, 340, 120],
      resetExisting
    );

    CycleService.syncCycles(now);
    ss.setActiveSheet(ss.getSheetByName(Config.SHEETS.PENDING_TASKS));
  }

  /**
   * Fast state reset for automated test isolation without rebuilding sheet formatting/charts/protections.
   */
  function resetRuntimeStateForTest(referenceNow) {
    const ss = SheetRepository.getSpreadsheet();
    const tz = Config.DEFAULT_SETTINGS.find(function (s) { return s[0] === 'TIMEZONE'; })[1];
    const now = referenceNow ? new Date(referenceNow) : new Date();

    const required = [
      Config.SHEETS.PENDING_TASKS,
      Config.SHEETS.MANAGER_DASHBOARD,
      Config.SHEETS.TASK_MASTER,
      Config.SHEETS.COMPLETION_LOG,
      Config.SHEETS.ESCALATION_LOG,
      Config.SHEETS.SETTINGS
    ];
    const needsInit = required.some(function (name) {
      const sh = ss.getSheetByName(name);
      return !sh || sh.getLastRow() === 0;
    });
    if (needsInit) {
      initializeWorkbook(true, now);
      return;
    }

    clearDataRows(ss.getSheetByName(Config.SHEETS.PENDING_TASKS), Config.LAYOUT.PENDING_HEADER_ROW, Config.HEADERS.PENDING_TASKS.length);
    clearDataRows(ss.getSheetByName(Config.SHEETS.MANAGER_DASHBOARD), Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW, Config.HEADERS.MANAGER_QUEUE.length);
    clearDataRows(ss.getSheetByName(Config.SHEETS.COMPLETION_LOG), Config.LAYOUT.LOG_HEADER_ROW, Config.HEADERS.COMPLETION_LOG.length);
    clearDataRows(ss.getSheetByName(Config.SHEETS.ESCALATION_LOG), Config.LAYOUT.LOG_HEADER_ROW, Config.HEADERS.ESCALATION_LOG.length);

    // Reset Settings
    const settingsSheet = ss.getSheetByName(Config.SHEETS.SETTINGS);
    clearDataRows(settingsSheet, Config.LAYOUT.SETTINGS_HEADER_ROW, Config.HEADERS.SETTINGS.length);
    settingsSheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 1, Config.DEFAULT_SETTINGS.length, 3)
      .setValues(buildDefaultSettingsRows());

    // Reset Task Master anchored to `now`
    const masterSheet = ss.getSheetByName(Config.SHEETS.TASK_MASTER);
    clearDataRows(masterSheet, Config.LAYOUT.MASTER_HEADER_ROW, Config.HEADERS.TASK_MASTER.length);
    const settings = SheetRepository.getSettings();
    const workingDaysCsv = settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri';
    const rows = buildMasterTaskRows(now, workingDaysCsv, tz);
    masterSheet.getRange(Config.LAYOUT.MASTER_DATA_START_ROW, 1, rows.length, Config.HEADERS.TASK_MASTER.length)
      .setValues(rows);

    CycleService.syncCycles(now);
  }

  function buildDefaultSettingsRows() {
    let detectedUrl = '';
    try {
      if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getService === 'function') {
        detectedUrl = String(ScriptApp.getService().getUrl() || '').trim();
      }
    } catch (e) {
      detectedUrl = '';
    }
    return Config.DEFAULT_SETTINGS.map(function (row) {
      const copy = row.slice();
      if (copy[0] === 'WEB_APP_URL' && !copy[1] && detectedUrl) {
        copy[1] = detectedUrl;
      }
      return copy;
    });
  }

  function buildMasterTaskRows(referenceNow, workingDaysCsv, tz) {
    const headers = Config.HEADERS.TASK_MASTER;
    const cycleDaysIdx = headers.indexOf('Cycle Days');
    const startIdx = headers.indexOf('Start Date');
    const nextDueIdx = headers.indexOf('Next Due Date');

    const today = DateUtils.parseDateOnly(referenceNow || new Date(), tz);
    const todayStr = DateUtils.formatDate(today, tz);
    const dailyStart = DateUtils.formatDate(DateUtils.snapToWorkingDay(today, workingDaysCsv, tz), tz);

    return Config.DEFAULT_TASKS.map(function (task) {
      const copy = task.slice();
      const isDaily = Number(copy[cycleDaysIdx]) === 1;
      copy[startIdx] = isDaily ? dailyStart : todayStr;
      copy[nextDueIdx] = isDaily ? dailyStart : todayStr;
      return copy;
    });
  }

  function getUniqueTeamMembers() {
    const headers = Config.HEADERS.TASK_MASTER;
    const nameIdx = headers.indexOf('Assigned To');
    const emailIdx = headers.indexOf('Assignee Email');
    const seen = {};
    const members = [];

    Config.DEFAULT_TASKS.forEach(function (task) {
      const name = String(task[nameIdx] || '').trim();
      const email = String(task[emailIdx] || '').trim();
      if (name && !seen[name]) {
        seen[name] = true;
        members.push({ name: name, email: email });
      }
    });
    return members;
  }

  function clearDataRows(sheet, headerRow, numCols) {
    const lastRow = sheet.getLastRow();
    if (lastRow > headerRow) {
      sheet.getRange(headerRow + 1, 1, lastRow - headerRow, numCols).clearContent();
    }
  }

  function styleBanner(sheet, totalCols, bgColor, title, subtitle) {
    sheet.setHiddenGridlines(false);
    sheet.getRange(1, 1, 1, totalCols).merge()
      .setValue(title)
      .setBackground(bgColor)
      .setFontColor(T.WHITE)
      .setFontFamily(T.FONT_FAMILY)
      .setFontSize(14)
      .setFontWeight('bold')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left');
    sheet.setRowHeight(1, 38);

    sheet.getRange(2, 1, 1, totalCols).merge()
      .setValue(subtitle)
      .setBackground('#F1F5F9')
      .setFontColor(T.SLATE_DARK)
      .setFontFamily(T.FONT_FAMILY)
      .setFontSize(10)
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left');
    sheet.setRowHeight(2, 24);
    sheet.setRowHeight(3, 10);
  }

  function styleTableHeader(sheet, row, headers, bgColor) {
    const range = sheet.getRange(row, 1, 1, headers.length);
    range.setValues([headers])
      .setBackground(bgColor)
      .setFontColor(T.WHITE)
      .setFontFamily(T.FONT_FAMILY)
      .setFontSize(10)
      .setFontWeight('bold')
      .setVerticalAlignment('middle')
      .setHorizontalAlignment('left')
      .setWrap(true);
    sheet.setRowHeight(row, 32);
    sheet.setFrozenRows(row);
  }

  function setupSettingsSheet(sheet, resetExisting) {
    const headers = Config.HEADERS.SETTINGS;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        headers.length,
        T.NAVY,
        'AI OPERATIONS — SYSTEM & SLA SETTINGS',
        'Configure manager/leadership recipients, working days, SLA windows, and notification mode.'
      );
      styleTableHeader(sheet, Config.LAYOUT.SETTINGS_HEADER_ROW, headers, T.INDIGO);
      const settingsRows = buildDefaultSettingsRows();
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 1, settingsRows.length, 3)
        .setValues(settingsRows)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 1, settingsRows.length, 1)
        .setFontWeight('bold')
        .setFontColor(T.NAVY);
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 2, settingsRows.length, 1)
        .setBackground(T.INPUT_BG);
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 3, settingsRows.length, 1)
        .setFontColor(T.SLATE_MUTED);

      [250, 310, 500].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
      sheet.getRange(Config.LAYOUT.SETTINGS_HEADER_ROW, 1, settingsRows.length + 1, 3)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);
    }
  }

  function setupTaskMasterSheet(sheet, resetExisting, tz, referenceNow) {
    const headers = Config.HEADERS.TASK_MASTER;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        headers.length,
        T.NAVY,
        'AI OPERATIONS — RECURRING TASK MASTER',
        'Master schedule for recurring operational tasks. Next Due Date updates automatically upon cycle completion.'
      );
      styleTableHeader(sheet, Config.LAYOUT.MASTER_HEADER_ROW, headers, T.INDIGO);

      const settings = SheetRepository.getSettings();
      const workingDaysCsv = settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri';
      const rows = buildMasterTaskRows(referenceNow, workingDaysCsv, tz);

      const startRow = Config.LAYOUT.MASTER_DATA_START_ROW;
      const dataRange = sheet.getRange(startRow, 1, rows.length, headers.length);
      dataRange.setValues(rows)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      const priorityCol = headers.indexOf('Priority') + 1;
      const freqCol = headers.indexOf('Frequency') + 1;
      const workingCol = headers.indexOf('Working Days Only') + 1;
      const dueTimeCol = headers.indexOf('Due Time') + 1;
      const proofCol = headers.indexOf('Proof Type') + 1;
      const startDateCol = headers.indexOf('Start Date') + 1;
      const activeCol = headers.indexOf('Active') + 1;

      sheet.getRange(startRow, workingCol, rows.length, 1).insertCheckboxes();
      sheet.getRange(startRow, activeCol, rows.length, 1).insertCheckboxes();
      sheet.getRange(startRow, workingCol, rows.length, 1).setValues(rows.map(function (r) { return [r[workingCol - 1]]; }));
      sheet.getRange(startRow, activeCol, rows.length, 1).setValues(rows.map(function (r) { return [r[activeCol - 1]]; }));

      const priorityRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(['P1 - High', 'P2 - Normal', 'P3 - Low'], true)
        .build();
      sheet.getRange(startRow, priorityCol, 25, 1).setDataValidation(priorityRule);

      const freqRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(['Daily', 'Every 7 Days', 'Every 15 Days', 'Every 30 Days', 'Custom'], true)
        .build();
      sheet.getRange(startRow, freqCol, 25, 1).setDataValidation(freqRule);

      const proofRule = SpreadsheetApp.newDataValidation()
        .requireValueInList([Config.PROOF_TYPE.TICKET_ID, Config.PROOF_TYPE.WHATSAPP_UPDATE], true)
        .build();
      sheet.getRange(startRow, proofCol, 25, 1).setDataValidation(proofRule);

      sheet.getRange(startRow, startDateCol, 25, 2).setNumberFormat('yyyy-mm-dd');
      sheet.getRange(startRow, dueTimeCol, 25, 1).setNumberFormat('@');

      const widths = [85, 235, 120, 95, 130, 225, 120, 90, 125, 85, 130, 110, 110, 150, 165, 70, 125, 145];
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
      sheet.getRange(Config.LAYOUT.MASTER_HEADER_ROW, 1, rows.length + 1, headers.length)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);
    }
  }

  function setupPendingTasksSheet(sheet, resetExisting) {
    const headers = Config.HEADERS.PENDING_TASKS;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        headers.length,
        T.NAVY,
        'AI OPERATIONS — EMPLOYEE PENDING TASKS (SINGLE-POINT OPERATING VIEW)',
        'Filter by "Assigned To" below. Enter your Ticket ID (or check "Mark Done" for Daily updates) directly in the blue columns.'
      );

      // Status is col I (index 8 -> col 9), Alert/Ack Status is col P (col 16)
      const kpis = [
        { labelCol: 1, title: 'ACTIVE ITEMS', formula: '=COUNTA(A8:A)', bg: '#EFF6FF', fg: T.INDIGO },
        { labelCol: 4, title: 'PENDING / DUE', formula: '=COUNTIF(I8:I,"Due Today")+COUNTIF(I8:I,"Pending")', bg: T.YELLOW_BG, fg: T.YELLOW_FG },
        { labelCol: 7, title: 'OVERDUE / ESCALATED', formula: '=COUNTIF(I8:I,"Overdue")+COUNTIF(I8:I,"Escalated")', bg: T.RED_BG, fg: T.RED_FG },
        { labelCol: 10, title: 'COMPLETED (IN VIEW)', formula: '=COUNTIF(I8:I,"Completed")', bg: T.GREEN_BG, fg: T.GREEN_FG }
      ];

      sheet.setRowHeight(4, 20);
      sheet.setRowHeight(5, 28);
      sheet.setRowHeight(6, 10);

      kpis.forEach(function (k) {
        sheet.getRange(4, k.labelCol, 1, 2).merge()
          .setValue(k.title)
          .setBackground(k.bg)
          .setFontColor(k.fg)
          .setFontFamily(T.FONT_FAMILY)
          .setFontSize(9)
          .setFontWeight('bold')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');

        sheet.getRange(5, k.labelCol, 1, 2).merge()
          .setFormula(k.formula)
          .setBackground(k.bg)
          .setFontColor(k.fg)
          .setFontFamily(T.FONT_FAMILY)
          .setFontSize(16)
          .setFontWeight('bold')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');

        sheet.getRange(4, k.labelCol, 2, 2)
          .setBorder(true, true, true, true, false, false, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);
      });

      // Employee View Filter Dropdown (M4:N5)
      sheet.getRange(4, 13, 1, 2).merge()
        .setValue('FILTER BY EMPLOYEE')
        .setBackground('#EFF6FF')
        .setFontColor(T.INDIGO)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(9)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');

      const empFilterRange = sheet.getRange(5, 13, 1, 2).merge()
        .setValue('All Employees')
        .setBackground(T.WHITE)
        .setFontColor(T.NAVY)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(11)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      const empNames = ['All Employees'].concat(
        getUniqueTeamMembers().map(function (m) { return m.name; })
      );
      const empFilterRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(empNames, true)
        .build();
      empFilterRange.setDataValidation(empFilterRule);
      sheet.getRange(4, 13, 2, 2)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      // 1-Click Mobile Daily Check-In Link (O4:O5)
      sheet.getRange(4, 15).setValue('DAILY CHECK-IN')
        .setBackground('#F0FDFA')
        .setFontColor('#0F766E')
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(9)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.getRange(5, 15)
        .setFormula('=IF(IFERROR(VLOOKUP("WEB_APP_URL",Settings!A5:B20,2,FALSE),"")="","Set WEB_APP_URL",HYPERLINK(VLOOKUP("WEB_APP_URL",Settings!A5:B20,2,FALSE)&"?action=checkin","Open 1-Click Check-In"))')
        .setBackground('#F0FDFA')
        .setFontColor('#0F766E')
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.getRange(4, 15, 2, 1)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      // Web Operations Dashboard Link (P4:P5)
      sheet.getRange(4, 16).setValue('WEB DASHBOARD')
        .setBackground('#EFF6FF')
        .setFontColor(T.INDIGO)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(9)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.getRange(5, 16)
        .setFormula('=IF(IFERROR(VLOOKUP("WEB_APP_URL",Settings!A5:B20,2,FALSE),"")="","Set WEB_APP_URL",HYPERLINK(VLOOKUP("WEB_APP_URL",Settings!A5:B20,2,FALSE)&"?action=dashboard","Open Live Dashboard"))')
        .setBackground('#EFF6FF')
        .setFontColor(T.INDIGO)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.getRange(4, 16, 2, 1)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      styleTableHeader(sheet, Config.LAYOUT.PENDING_HEADER_ROW, headers, T.INDIGO);
      applyAlternatingBanding(sheet, 8, 200, headers.length);

      const ticketCol = headers.indexOf('Ticket ID / Proof') + 1;
      const markDoneCol = headers.indexOf('Mark Done') + 1;
      const dueDateCol = headers.indexOf('Due Date') + 1;
      const dueTimeCol = headers.indexOf('Due Time') + 1;
      const mgrAckCol = headers.indexOf('Manager Ack') + 1;

      sheet.getRange(8, ticketCol, 200, 2).setBackground(T.INPUT_BG);
      sheet.getRange(8, mgrAckCol, 200, 1).setBackground('#F0FDFA');
      sheet.getRange(8, 1, 200, headers.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      sheet.getRange(8, 1, 200, 1).setFontColor(T.SLATE_MUTED);
      sheet.getRange(8, dueDateCol, 200, 1).setNumberFormat('yyyy-mm-dd');
      sheet.getRange(8, dueTimeCol, 200, 1).setNumberFormat('@');
      sheet.getRange(8, mgrAckCol + 1, 200, 3).setFontColor(T.SLATE_MUTED);

      if (sheet.getFilter()) {
        sheet.getFilter().remove();
      }
      sheet.getRange(Config.LAYOUT.PENDING_HEADER_ROW, 1, 200, headers.length).createFilter();

      const widths = [145, 78, 235, 130, 95, 115, 100, 80, 110, 125, 200, 90, 135, 150, 225, 165, 105, 150, 150, 150];
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

      applyStatusConditionalFormatting(sheet, 'I8:I200', 'P8:P200');
      if (typeof sheet.showColumns === 'function') {
        sheet.showColumns(1, headers.length);
      }
      if (typeof sheet.hideColumns === 'function') {
        sheet.hideColumns(mgrAckCol, 4);
      }
      protectWarningRange(sheet.getRange('A4:L7'), 'System KPIs and table headers');
      protectWarningRange(sheet.getRange('O4:T7'), 'System links and table headers');
      protectWarningRange(sheet.getRange('A8:J200'), 'System-managed task cycle fields');
      protectWarningRange(sheet.getRange('M8:P200'), 'System-managed completion and alert fields');
      protectWarningRange(sheet.getRange('R8:T200'), 'System-managed SLA timestamps');
    }
  }

  function setupManagerDashboardSheet(sheet, resetExisting) {
    const queueHeaders = Config.HEADERS.MANAGER_QUEUE;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        queueHeaders.length,
        T.NAVY,
        'AI OPERATIONS — MANAGER MONITORING & ESCALATION DASHBOARD',
        'Executive SLA KPIs, employee & cadence matrices, and overdue/escalated review queue. Check "Manager Ack" to log review.'
      );

      // 7 Executive KPI Cards (Rows 4-5 across columns A:N)
      const dashKpis = [
        { col: 1, title: 'ACTIVE TASKS', formula: '=COUNTIF(\'Task Master\'!P5:P50,TRUE)', bg: '#EFF6FF', fg: T.INDIGO },
        { col: 3, title: 'PENDING / DUE', formula: '=COUNTIF(\'Pending Tasks\'!I8:I,"Pending")+COUNTIF(\'Pending Tasks\'!I8:I,"Due Today")', bg: T.YELLOW_BG, fg: T.YELLOW_FG },
        { col: 5, title: 'OVERDUE', formula: '=COUNTIF(\'Pending Tasks\'!I8:I,"Overdue")', bg: T.RED_BG, fg: T.RED_FG },
        { col: 7, title: 'ESCALATED', formula: '=COUNTIF(\'Pending Tasks\'!I8:I,"Escalated")', bg: T.ORANGE_BG, fg: T.ORANGE_FG },
        { col: 9, title: 'PENDING MGR ACK', formula: '=COUNTIFS(\'Pending Tasks\'!I8:I,"<>Completed",\'Pending Tasks\'!R8:R,"<>",\'Pending Tasks\'!Q8:Q,FALSE)', bg: '#FEF3C7', fg: '#92400E' },
        { col: 11, title: 'COMPLETED', formula: '=COUNTA(\'Completion Log\'!A5:A)', bg: T.GREEN_BG, fg: T.GREEN_FG },
        { col: 13, title: 'ON-TIME SLA %', formula: '=IFERROR(COUNTIF(\'Completion Log\'!N5:N,"On Time")/K5,0)', bg: '#EFF6FF', fg: T.INDIGO, format: '0.0%' }
      ];

      sheet.setRowHeight(4, 20);
      sheet.setRowHeight(5, 28);
      sheet.setRowHeight(6, 10);

      dashKpis.forEach(function (k) {
        sheet.getRange(4, k.col, 1, 2).merge()
          .setValue(k.title)
          .setBackground(k.bg)
          .setFontColor(k.fg)
          .setFontFamily(T.FONT_FAMILY)
          .setFontSize(9)
          .setFontWeight('bold')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');

        const valCell = sheet.getRange(5, k.col, 1, 2).merge()
          .setFormula(k.formula)
          .setBackground(k.bg)
          .setFontColor(k.fg)
          .setFontFamily(T.FONT_FAMILY)
          .setFontSize(16)
          .setFontWeight('bold')
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle');
        if (k.format) valCell.setNumberFormat(k.format);

        sheet.getRange(4, k.col, 2, 2)
          .setBorder(true, true, true, true, false, false, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);
      });

      // Section 1: Team Member Workload & SLA Matrix (Row 7 header, Rows 8..11 unique members)
      const summaryHeaders = [
        'Team Member',
        'Assignee Email',
        'Active Tasks',
        'Pending / Due',
        'Overdue',
        'Escalated',
        'Manager Ack\'d',
        'Completed',
        'On-Time %',
        'Health Status'
      ];
      styleTableHeader(sheet, Config.LAYOUT.DASHBOARD_SUMMARY_HEADER_ROW, summaryHeaders, T.INDIGO);

      const members = getUniqueTeamMembers();
      const summaryRows = members.map(function (m, idx) {
        const dashRow = Config.LAYOUT.DASHBOARD_SUMMARY_START_ROW + idx;
        return [
          m.name,
          m.email,
          '=COUNTIFS(\'Task Master\'!$E$5:$E$50, A' + dashRow + ', \'Task Master\'!$P$5:$P$50, TRUE)',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$I$8:$I, "Due Today")+COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$I$8:$I, "Pending")',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$I$8:$I, "Overdue")',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$I$8:$I, "Escalated")',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$Q$8:$Q, TRUE)',
          '=COUNTIF(\'Completion Log\'!$E$5:$E, A' + dashRow + ')',
          '=IFERROR(COUNTIFS(\'Completion Log\'!$E$5:$E, A' + dashRow + ', \'Completion Log\'!$N$5:$N, "On Time")/H' + dashRow + ', 0)',
          '=IF(F' + dashRow + '>0,"Escalated",IF(E' + dashRow + '>0,"Action Needed","On Track"))'
        ];
      });

      const summaryStartRow = Config.LAYOUT.DASHBOARD_SUMMARY_START_ROW;
      const summaryRange = sheet.getRange(summaryStartRow, 1, summaryRows.length, summaryHeaders.length);
      summaryRange.setValues(summaryRows)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      sheet.getRange(summaryStartRow, 1, summaryRows.length, 1).setFontWeight('bold').setFontColor(T.NAVY);
      sheet.getRange(summaryStartRow, 3, summaryRows.length, 6).setHorizontalAlignment('center');
      sheet.getRange(summaryStartRow, 9, summaryRows.length, 1).setNumberFormat('0.0%').setHorizontalAlignment('center');
      sheet.getRange(Config.LAYOUT.DASHBOARD_SUMMARY_HEADER_ROW, 1, summaryRows.length + 1, summaryHeaders.length)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      // Section 2: Cadence & Proof Method SLA Breakdown (Rows 14..18)
      sheet.setRowHeight(13, 12);
      const cadenceHeaders = [
        'Frequency',
        'Proof Method',
        'Active Tasks',
        'Open Cycles',
        'Overdue / Escalated',
        'Completed',
        'On-Time %'
      ];
      styleTableHeader(sheet, Config.LAYOUT.DASHBOARD_CADENCE_HEADER_ROW, cadenceHeaders, T.TEAL);

      const cadenceSpecs = [
        [Config.FREQUENCY.DAILY, Config.PROOF_TYPE.WHATSAPP_UPDATE],
        [Config.FREQUENCY.WEEKLY, Config.PROOF_TYPE.TICKET_ID],
        [Config.FREQUENCY.BIWEEKLY, Config.PROOF_TYPE.TICKET_ID],
        [Config.FREQUENCY.MONTHLY, Config.PROOF_TYPE.TICKET_ID]
      ];
      const cadenceRows = cadenceSpecs.map(function (spec, idx) {
        const r = Config.LAYOUT.DASHBOARD_CADENCE_START_ROW + idx;
        return [
          spec[0],
          spec[1],
          '=COUNTIFS(\'Task Master\'!$G$5:$G$50, A' + r + ', \'Task Master\'!$P$5:$P$50, TRUE)',
          '=COUNTIFS(\'Pending Tasks\'!$F$8:$F, A' + r + ', \'Pending Tasks\'!$I$8:$I, "<>Completed")',
          '=COUNTIFS(\'Pending Tasks\'!$F$8:$F, A' + r + ', \'Pending Tasks\'!$I$8:$I, "Overdue")+COUNTIFS(\'Pending Tasks\'!$F$8:$F, A' + r + ', \'Pending Tasks\'!$I$8:$I, "Escalated")',
          '=COUNTIF(\'Completion Log\'!$F$5:$F, A' + r + ')',
          '=IFERROR(COUNTIFS(\'Completion Log\'!$F$5:$F, A' + r + ', \'Completion Log\'!$N$5:$N, "On Time")/F' + r + ', 0)'
        ];
      });
      sheet.getRange(Config.LAYOUT.DASHBOARD_CADENCE_START_ROW, 1, cadenceRows.length, cadenceHeaders.length)
        .setValues(cadenceRows)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      sheet.getRange(Config.LAYOUT.DASHBOARD_CADENCE_START_ROW, 1, cadenceRows.length, 1).setFontWeight('bold').setFontColor(T.NAVY);
      sheet.getRange(Config.LAYOUT.DASHBOARD_CADENCE_START_ROW, 3, cadenceRows.length, 4).setHorizontalAlignment('center');
      sheet.getRange(Config.LAYOUT.DASHBOARD_CADENCE_START_ROW, 7, cadenceRows.length, 1).setNumberFormat('0.0%').setHorizontalAlignment('center');
      sheet.getRange(Config.LAYOUT.DASHBOARD_CADENCE_HEADER_ROW, 1, cadenceRows.length + 1, cadenceHeaders.length)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      // Section 3: Attention Queue Header (Rows 20-21)
      sheet.setRowHeight(19, 12);
      sheet.getRange(Config.LAYOUT.DASHBOARD_QUEUE_BANNER_ROW, 1, 1, queueHeaders.length).merge()
        .setValue('OVERDUE, ALERTED & ESCALATED ITEMS REQUIRING MANAGER ATTENTION')
        .setBackground('#F1F5F9')
        .setFontColor(T.NAVY)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setFontWeight('bold')
        .setVerticalAlignment('middle');
      sheet.setRowHeight(Config.LAYOUT.DASHBOARD_QUEUE_BANNER_ROW, 26);

      styleTableHeader(sheet, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW, queueHeaders, T.INDIGO);
      sheet.setFrozenRows(0);

      applyAlternatingBanding(sheet, Config.LAYOUT.DASHBOARD_QUEUE_START_ROW, 100, queueHeaders.length);
      const qAckCol = queueHeaders.indexOf('Manager Ack') + 1;
      sheet.getRange(Config.LAYOUT.DASHBOARD_QUEUE_START_ROW, qAckCol, 100, 2).setBackground('#F0FDFA');
      sheet.getRange(Config.LAYOUT.DASHBOARD_QUEUE_START_ROW, 1, 100, queueHeaders.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      const widths = [145, 78, 220, 130, 115, 100, 80, 105, 165, 105, 185, 105, 220, 150];
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

      const qStart = Config.LAYOUT.DASHBOARD_QUEUE_START_ROW;
      applyStatusConditionalFormatting(sheet, 'H' + qStart + ':H200', 'I' + qStart + ':I200');
      const healthRange = sheet.getRange('J' + summaryStartRow + ':J' + (summaryStartRow + summaryRows.length - 1));
      const extraRules = sheet.getConditionalFormatRules();
      extraRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo('Escalated')
          .setBackground(T.ORANGE_BG).setFontColor(T.ORANGE_FG).setBold(true)
          .setRanges([healthRange])
          .build(),
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo('Action Needed')
          .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
          .setRanges([healthRange])
          .build(),
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo('On Track')
          .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true)
          .setRanges([healthRange])
          .build()
      );
      sheet.setConditionalFormatRules(extraRules);

      addEmployeeStatusChart(sheet, summaryRows.length);
      protectWarningRange(sheet.getRange('A4:N21'), 'Dashboard KPIs, team/cadence matrices, and queue headers');
    }
  }

  function setupLogSheet(sheet, title, subtitle, accentColor, headers, widths, resetExisting) {
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(sheet, headers.length, accentColor, title, subtitle);
      styleTableHeader(sheet, Config.LAYOUT.LOG_HEADER_ROW, headers, T.INDIGO);
      applyAlternatingBanding(sheet, Config.LAYOUT.LOG_DATA_START_ROW, 200, headers.length);
      sheet.getRange(Config.LAYOUT.LOG_DATA_START_ROW, 1, 200, headers.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
      protectWarningRange(sheet.getRange(Config.LAYOUT.LOG_HEADER_ROW, 1, 1, headers.length), 'Audit log header');
    }
  }

  function applyStatusConditionalFormatting(sheet, statusRangeA1, alertRangeA1) {
    const statusRange = sheet.getRange(statusRangeA1);
    const alertRange = sheet.getRange(alertRangeA1);

    const rules = [
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.COMPLETED)
        .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.DUE_TODAY)
        .setBackground(T.YELLOW_BG).setFontColor(T.YELLOW_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.PENDING)
        .setBackground(T.YELLOW_BG).setFontColor(T.YELLOW_FG)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.OVERDUE)
        .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.ESCALATED)
        .setBackground(T.ORANGE_BG).setFontColor(T.ORANGE_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.MANAGER_ACKED)
        .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true)
        .setRanges([alertRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.MANAGER_ALERTED)
        .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
        .setRanges([alertRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.ESCALATED)
        .setBackground(T.ORANGE_BG).setFontColor(T.ORANGE_FG).setBold(true)
        .setRanges([alertRange]).build()
    ];

    sheet.setConditionalFormatRules(rules);
  }

  function applyAlternatingBanding(sheet, startRow, numRows, numCols) {
    const range = sheet.getRange(startRow, 1, numRows, numCols);
    if (typeof range.applyRowBanding === 'function' && typeof SpreadsheetApp.BandingTheme !== 'undefined') {
      range.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
    }
  }

  function protectWarningRange(range, description) {
    if (typeof range.protect === 'function') {
      const protection = range.protect();
      protection.setDescription(description);
      protection.setWarningOnly(true);
    }
  }

  function removeExistingBandings(sheet) {
    if (typeof sheet.getBandings === 'function') {
      sheet.getBandings().forEach(function (b) {
        b.remove();
      });
    }
  }

  function removeExistingProtections(sheet) {
    if (typeof sheet.getProtections === 'function' && typeof SpreadsheetApp.ProtectionType !== 'undefined') {
      sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
        p.remove();
      });
    }
  }

  function removeExistingCharts(sheet) {
    if (typeof sheet.getCharts === 'function') {
      sheet.getCharts().forEach(function (c) {
        sheet.removeChart(c);
      });
    }
  }

  function addEmployeeStatusChart(sheet, memberCount) {
    if (typeof sheet.newChart !== 'function' || typeof Charts === 'undefined') return;
    const endRow = Config.LAYOUT.DASHBOARD_SUMMARY_HEADER_ROW + memberCount;
    const chart = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sheet.getRange('A7:A' + endRow))
      .addRange(sheet.getRange('D7:F' + endRow))
      .addRange(sheet.getRange('H7:H' + endRow))
      .setNumHeaders(1)
      .setMergeStrategy(Charts.ChartMergeStrategy.MERGE_COLUMNS)
      .setOption('title', 'Employee-Wise Workload & SLA Status')
      .setOption('legend', { position: 'bottom' })
      .setOption('colors', ['#EAB308', '#DC2626', '#EA580C', '#16A34A'])
      .setOption('width', 520)
      .setOption('height', 260)
      .setPosition(7, 11, 10, 0)
      .build();
    sheet.insertChart(chart);
  }

  return {
    initializeWorkbook,
    resetRuntimeStateForTest
  };
})();
