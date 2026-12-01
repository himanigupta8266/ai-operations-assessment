/**
 * Initializes and styles the entire AI Operations Recurring Task Tracker workbook.
 * Creates sheets, headers, KPI formulas, data validations, conditional formatting, and sample tasks.
 */
const SetupService = (function () {
  const T = Config.THEME;

  function initializeWorkbook(resetExisting) {
    const ss = SheetRepository.getSpreadsheet();
    const tz = Config.DEFAULT_SETTINGS.find(function (s) { return s[0] === 'TIMEZONE'; })[1];
    ss.setSpreadsheetTimeZone(tz);

    const sheetSpecs = [
      { name: Config.SHEETS.PENDING_TASKS, color: T.INDIGO },
      { name: Config.SHEETS.MANAGER_DASHBOARD, color: T.TEAL },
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
      }
      sheet.setTabColor(spec.color);
    });

    // Remove default 'Sheet1' if empty and unused
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
      ss.deleteSheet(defaultSheet);
    }

    setupSettingsSheet(ss.getSheetByName(Config.SHEETS.SETTINGS), resetExisting);
    setupTaskMasterSheet(ss.getSheetByName(Config.SHEETS.TASK_MASTER), resetExisting, tz);
    setupPendingTasksSheet(ss.getSheetByName(Config.SHEETS.PENDING_TASKS), resetExisting);
    setupManagerDashboardSheet(ss.getSheetByName(Config.SHEETS.MANAGER_DASHBOARD), resetExisting);
    setupLogSheet(
      ss.getSheetByName(Config.SHEETS.COMPLETION_LOG),
      'AI OPERATIONS — COMPLETION AUDIT LOG',
      'Immutable record of completed recurring task cycles, proofs, timestamps, and SLA performance.',
      '#15803D',
      Config.HEADERS.COMPLETION_LOG,
      [150, 145, 85, 200, 120, 125, 150, 140, 150, 130, 210, 175, 145, 120, 145],
      resetExisting
    );
    setupLogSheet(
      ss.getSheetByName(Config.SHEETS.ESCALATION_LOG),
      'AI OPERATIONS — ALERT & ESCALATION LOG',
      'Audit trail of same-day manager alerts, manager acknowledgements, leadership escalations, and resolutions.',
      '#991B1B',
      Config.HEADERS.ESCALATION_LOG,
      [150, 150, 145, 85, 200, 120, 175, 220, 320, 120],
      resetExisting
    );

    CycleService.syncCycles();
    ss.setActiveSheet(ss.getSheetByName(Config.SHEETS.PENDING_TASKS));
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
        '#B45309',
        'AI OPERATIONS — SYSTEM & SLA SETTINGS',
        'Configure manager/leadership recipients, working days, SLA windows, and notification mode.'
      );
      styleTableHeader(sheet, Config.LAYOUT.SETTINGS_HEADER_ROW, headers, '#D97706');
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 1, Config.DEFAULT_SETTINGS.length, 3)
        .setValues(Config.DEFAULT_SETTINGS)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 1, Config.DEFAULT_SETTINGS.length, 1)
        .setFontWeight('bold')
        .setFontColor(T.NAVY);
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 2, Config.DEFAULT_SETTINGS.length, 1)
        .setBackground(T.INPUT_BG);
      sheet.getRange(Config.LAYOUT.SETTINGS_DATA_START_ROW, 3, Config.DEFAULT_SETTINGS.length, 1)
        .setFontColor(T.SLATE_MUTED);

      [250, 290, 480].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
      sheet.getRange(Config.LAYOUT.SETTINGS_HEADER_ROW, 1, Config.DEFAULT_SETTINGS.length + 1, 3)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);
    }
  }

  function setupTaskMasterSheet(sheet, resetExisting, tz) {
    const headers = Config.HEADERS.TASK_MASTER;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        headers.length,
        T.SLATE_DARK,
        'AI OPERATIONS — RECURRING TASK MASTER',
        'Master schedule for recurring operational tasks. Next Due Date updates automatically upon cycle completion.'
      );
      styleTableHeader(sheet, Config.LAYOUT.MASTER_HEADER_ROW, headers, T.NAVY);

      const settings = SheetRepository.getSettings();
      const workingDaysCsv = settings.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri';
      const today = DateUtils.parseDateOnly(new Date(), tz);
      const todayStr = DateUtils.formatDate(today, tz);
      const dailyStart = DateUtils.formatDate(DateUtils.snapToWorkingDay(today, workingDaysCsv, tz), tz);

      const rows = Config.DEFAULT_TASKS.map(function (task) {
        const copy = task.slice();
        const isDaily = copy[5] === 1;
        copy[9] = isDaily ? dailyStart : todayStr;
        copy[10] = isDaily ? dailyStart : todayStr;
        return copy;
      });

      const startRow = Config.LAYOUT.MASTER_DATA_START_ROW;
      const dataRange = sheet.getRange(startRow, 1, rows.length, headers.length);
      dataRange.setValues(rows)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      // Checkboxes for Working Days Only (col 7) and Active (col 14)
      sheet.getRange(startRow, 7, 25, 1).insertCheckboxes();
      sheet.getRange(startRow, 14, 25, 1).insertCheckboxes();
      sheet.getRange(startRow, 7, rows.length, 1).setValues(rows.map(function (r) { return [r[6]]; }));
      sheet.getRange(startRow, 14, rows.length, 1).setValues(rows.map(function (r) { return [r[13]]; }));

      // Dropdown validations for Frequency and Proof Type
      const freqRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(['Daily', 'Every 7 Days', 'Every 15 Days', 'Every 30 Days', 'Custom'], true)
        .build();
      sheet.getRange(startRow, 5, 25, 1).setDataValidation(freqRule);

      const proofRule = SpreadsheetApp.newDataValidation()
        .requireValueInList([Config.PROOF_TYPE.TICKET_ID, Config.PROOF_TYPE.WHATSAPP_UPDATE], true)
        .build();
      sheet.getRange(startRow, 9, 25, 1).setDataValidation(proofRule);

      sheet.getRange(startRow, 10, 25, 2).setNumberFormat('yyyy-mm-dd');
      sheet.getRange(startRow, 8, 25, 1).setNumberFormat('@');

      const widths = [85, 200, 120, 220, 120, 90, 125, 85, 130, 110, 110, 150, 160, 70, 125, 145];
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
        T.INDIGO,
        'AI OPERATIONS — EMPLOYEE PENDING TASKS (SINGLE-POINT OPERATING VIEW)',
        'Filter by "Assigned To" below. Enter your Ticket ID (or check "Mark Done" for Daily updates) directly in the blue columns.'
      );

      // KPI Cards on Rows 4-5
      const kpis = [
        { labelCol: 1, title: 'ACTIVE ITEMS', formula: '=COUNTA(A8:A)', bg: '#EFF6FF', fg: T.INDIGO },
        { labelCol: 4, title: 'DUE TODAY', formula: '=COUNTIF(H8:H,"Due Today")', bg: T.BLUE_BG, fg: T.BLUE_FG },
        { labelCol: 7, title: 'OVERDUE / ESCALATED', formula: '=COUNTIF(H8:H,"Overdue")+COUNTIF(H8:H,"Escalated")', bg: T.RED_BG, fg: T.RED_FG },
        { labelCol: 10, title: 'COMPLETED (IN VIEW)', formula: '=COUNTIF(H8:H,"Completed")', bg: T.GREEN_BG, fg: T.GREEN_FG }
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

      styleTableHeader(sheet, Config.LAYOUT.PENDING_HEADER_ROW, headers, T.INDIGO);

      // Highlight editable columns (J = Ticket ID / Proof, K = Mark Done, O = Manager Ack)
      sheet.getRange(8, 10, 200, 2).setBackground(T.INPUT_BG);
      sheet.getRange(8, 15, 200, 1).setBackground('#F0FDFA');
      sheet.getRange(8, 1, 200, headers.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      sheet.getRange(8, 1, 200, 1).setFontColor(T.SLATE_MUTED);
      sheet.getRange(8, 6, 200, 1).setNumberFormat('yyyy-mm-dd');
      sheet.getRange(8, 7, 200, 1).setNumberFormat('@');
      sheet.getRange(8, 16, 200, 3).setFontColor(T.SLATE_MUTED);

      // Enable AutoFilter on Header Row so employees can filter by Assigned To in 1 click
      if (!sheet.getFilter()) {
        sheet.getRange(Config.LAYOUT.PENDING_HEADER_ROW, 1, 200, headers.length).createFilter();
      }

      const widths = [145, 78, 200, 115, 115, 100, 80, 110, 125, 200, 90, 130, 150, 155, 105, 150, 150, 150];
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

      applyStatusConditionalFormatting(sheet, 'H8:H200', 'N8:N200');
    }
  }

  function setupManagerDashboardSheet(sheet, resetExisting) {
    const queueHeaders = Config.HEADERS.MANAGER_QUEUE;
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(
        sheet,
        queueHeaders.length,
        T.TEAL,
        'AI OPERATIONS — MANAGER MONITORING & ESCALATION DASHBOARD',
        'Live team workload summary and overdue/escalated review queue. Check "Manager Ack" to record review.'
      );

      const summaryHeaders = [
        'Team Member',
        'Assignee Email',
        'Due Today',
        'Overdue',
        'Escalated',
        'Completed (Total)',
        'Attention Needed'
      ];
      styleTableHeader(sheet, Config.LAYOUT.DASHBOARD_SUMMARY_HEADER_ROW, summaryHeaders, T.TEAL);

      // Team Summary Rows (Rows 5..8 linked dynamically to Task Master rows 5..8)
      const summaryFormulas = [];
      for (let i = 0; i < 4; i++) {
        const masterRow = Config.LAYOUT.MASTER_DATA_START_ROW + i;
        const dashRow = Config.LAYOUT.DASHBOARD_SUMMARY_START_ROW + i;
        summaryFormulas.push([
          "='Task Master'!C" + masterRow,
          "='Task Master'!D" + masterRow,
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$H$8:$H, "Due Today")',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$H$8:$H, "Overdue")',
          '=COUNTIFS(\'Pending Tasks\'!$D$8:$D, A' + dashRow + ', \'Pending Tasks\'!$H$8:$H, "Escalated")',
          '=COUNTIF(\'Completion Log\'!$E$5:$E, A' + dashRow + ')',
          '=IF((D' + dashRow + '+E' + dashRow + ')>0, "Action Needed", "On Track")'
        ]);
      }

      const summaryRange = sheet.getRange(Config.LAYOUT.DASHBOARD_SUMMARY_START_ROW, 1, 4, 7);
      summaryRange.setFormulas(summaryFormulas)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      sheet.getRange(Config.LAYOUT.DASHBOARD_SUMMARY_START_ROW, 3, 4, 4).setHorizontalAlignment('center');
      sheet.getRange(Config.LAYOUT.DASHBOARD_SUMMARY_HEADER_ROW, 1, 5, 7)
        .setBorder(true, true, true, true, true, true, T.BORDER, SpreadsheetApp.BorderStyle.SOLID);

      // Attention Queue Header (Row 11-12)
      sheet.setRowHeight(10, 12);
      sheet.getRange(11, 1, 1, queueHeaders.length).merge()
        .setValue('OVERDUE, ALERTED & ESCALATED ITEMS REQUIRING MANAGER ATTENTION')
        .setBackground('#F1F5F9')
        .setFontColor(T.NAVY)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setFontWeight('bold')
        .setVerticalAlignment('middle');
      sheet.setRowHeight(11, 26);

      styleTableHeader(sheet, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW, queueHeaders, '#0F766E');
      sheet.setFrozenRows(0);

      sheet.getRange(13, 11, 100, 2).setBackground('#F0FDFA');
      sheet.getRange(13, 1, 100, queueHeaders.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');

      const widths = [145, 78, 200, 120, 115, 100, 80, 110, 165, 105, 105, 220, 150];
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });

      applyStatusConditionalFormatting(sheet, 'H13:H200', 'I13:I200');
      const extraRules = sheet.getConditionalFormatRules();
      extraRules.push(
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo('Action Needed')
          .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
          .setRanges([sheet.getRange('G5:G8')])
          .build(),
        SpreadsheetApp.newConditionalFormatRule()
          .whenTextEqualTo('On Track')
          .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true)
          .setRanges([sheet.getRange('G5:G8')])
          .build()
      );
      sheet.setConditionalFormatRules(extraRules);
    }
  }

  function setupLogSheet(sheet, title, subtitle, accentColor, headers, widths, resetExisting) {
    if (resetExisting || sheet.getLastRow() === 0) {
      styleBanner(sheet, headers.length, accentColor, title, subtitle);
      styleTableHeader(sheet, Config.LAYOUT.LOG_HEADER_ROW, headers, T.NAVY);
      sheet.getRange(Config.LAYOUT.LOG_DATA_START_ROW, 1, 200, headers.length)
        .setFontFamily(T.FONT_FAMILY)
        .setFontSize(10)
        .setVerticalAlignment('middle');
      widths.forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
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
        .setBackground(T.BLUE_BG).setFontColor(T.BLUE_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.OVERDUE)
        .setBackground(T.AMBER_BG).setFontColor(T.AMBER_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.ESCALATED)
        .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.STATUS.PENDING)
        .setBackground(T.SLATE_BG).setFontColor(T.SLATE_FG)
        .setRanges([statusRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.MANAGER_ACKED)
        .setBackground(T.GREEN_BG).setFontColor(T.GREEN_FG).setBold(true)
        .setRanges([alertRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.MANAGER_ALERTED)
        .setBackground(T.AMBER_BG).setFontColor(T.AMBER_FG).setBold(true)
        .setRanges([alertRange]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(Config.ALERT_STATUS.ESCALATED)
        .setBackground(T.RED_BG).setFontColor(T.RED_FG).setBold(true)
        .setRanges([alertRange]).build()
    ];

    sheet.setConditionalFormatRules(rules);
  }

  return {
    initializeWorkbook
  };
})();
