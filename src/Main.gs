/**
 * Application entry points: custom Google Sheets menu, single-point onEdit router,
 * scheduled trigger handlers, and trigger installer.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI Operations Tracker')
    .addItem('Sync Pending Cycles Now', 'menuSyncCycles')
    .addItem('Run SLA & Escalation Check', 'menuRunSLACheck')
    .addItem('Send Test Manager Alert Email', 'menuSendTestAlertEmail')
    .addSeparator()
    .addItem('Run All 12 Verification Tests', 'menuRunAllTests')
    .addItem('Install Automatic Triggers', 'menuInstallTriggers')
    .addSeparator()
    .addItem('Initialize / Reset Workbook', 'menuInitializeWorkbook')
    .addToUi();
}

/**
 * Single-point edit handler for Pending Tasks and Manager Dashboard.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;

  if (sheetName === Config.SHEETS.PENDING_TASKS) {
    if (row === 5 && (col === 13 || col === 14)) {
      handlePendingEmployeeFilter(sheet, e.value);
      return;
    }
    if (row >= Config.LAYOUT.PENDING_DATA_START_ROW) {
      handlePendingTasksEdit(sheet, row, col, e.value);
    }
  } else if (sheetName === Config.SHEETS.MANAGER_DASHBOARD && row >= Config.LAYOUT.DASHBOARD_QUEUE_START_ROW) {
    handleManagerDashboardEdit(sheet, row, col, e.value);
  }
}

function handlePendingEmployeeFilter(sheet, selectedValue) {
  const filter = sheet.getFilter();
  if (!filter) return;
  const assignedCol = Config.HEADERS.PENDING_TASKS.indexOf('Assigned To') + 1;
  const choice = String(selectedValue || '').trim();
  if (!choice || choice === 'All Employees') {
    filter.removeColumnFilterCriteria(assignedCol);
  } else {
    const criteria = SpreadsheetApp.newFilterCriteria()
      .whenTextEqualTo(choice)
      .build();
    filter.setColumnFilterCriteria(assignedCol, criteria);
  }
}

function handlePendingTasksEdit(sheet, row, col, rawValue) {
  const headers = Config.HEADERS.PENDING_TASKS;
  const ticketCol = headers.indexOf('Ticket ID / Proof') + 1;
  const markDoneCol = headers.indexOf('Mark Done') + 1;
  const mgrAckCol = headers.indexOf('Manager Ack') + 1;

  if (col === ticketCol) {
    const proofText = String(rawValue || '').trim();
    if (proofText.length < 2) return;
    const reqProof = String(sheet.getRange(row, headers.indexOf('Required Proof') + 1).getValue()).trim();
    const status = String(sheet.getRange(row, headers.indexOf('Status') + 1).getValue()).trim();
    if (status === Config.STATUS.COMPLETED) return;
    if (reqProof === Config.PROOF_TYPE.TICKET_ID || (reqProof === Config.PROOF_TYPE.WHATSAPP_UPDATE && proofText.length >= 3)) {
      const res = TaskService.completeTaskRow(row, { proofValue: proofText });
      notifyEditResult(res);
    }
    return;
  }

  if (col === markDoneCol && (rawValue === 'TRUE' || rawValue === true)) {
    const res = TaskService.completeTaskRow(row, {});
    notifyEditResult(res);
    return;
  }

  if (col === mgrAckCol && (rawValue === 'TRUE' || rawValue === true)) {
    const cycleId = String(sheet.getRange(row, 1).getValue()).trim();
    if (cycleId) {
      const ackRes = EscalationService.acknowledgeCycle(cycleId, null, 'Checked in Pending Tasks');
      if (ackRes.ok) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          'Acknowledged "' + ackRes.taskName + '" at ' + ackRes.acknowledgedAt,
          'Manager Review Logged',
          5
        );
      }
    }
  }
}

function handleManagerDashboardEdit(sheet, row, col, rawValue) {
  const headers = Config.HEADERS.MANAGER_QUEUE;
  const mgrAckCol = headers.indexOf('Manager Ack') + 1;
  if (col === mgrAckCol && (rawValue === 'TRUE' || rawValue === true)) {
    const cycleId = String(sheet.getRange(row, 1).getValue()).trim();
    const notes = String(sheet.getRange(row, headers.indexOf('Manager Notes') + 1).getValue() || '').trim();
    if (cycleId) {
      const ackRes = EscalationService.acknowledgeCycle(cycleId, null, notes || 'Checked in Manager Dashboard');
      if (ackRes.ok) {
        SpreadsheetApp.getActiveSpreadsheet().toast(
          'Acknowledged "' + ackRes.taskName + '" at ' + ackRes.acknowledgedAt,
          'Manager Review Logged',
          5
        );
      }
    }
  }
}

function notifyEditResult(res) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!res) return;
  if (res.validationError) {
    ss.toast(res.message, 'Ticket ID Required', 6);
  } else if (res.ok && !res.alreadyCompleted) {
    ss.toast(
      'Completed "' + res.taskName + '" (' + res.proofValue + '). Next cycle due: ' + res.nextDueDate,
      'Cycle Closed',
      6
    );
  }
}

/**
 * Scheduled job: Syncs daily/periodic cycles and evaluates SLA alerts & escalations.
 */
function runScheduledAutomation() {
  CycleService.syncCycles();
  EscalationService.evaluateSLAs();
}

function menuSyncCycles() {
  const res = CycleService.syncCycles();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Spawned ' + res.spawnedCount + ' cycle(s), archived ' + res.archivedCount + '.',
    'Cycles Synced',
    5
  );
}

function menuRunSLACheck() {
  const res = EscalationService.evaluateSLAs();
  let note = 'Manager Alerts: ' + res.managerAlertsTriggered + ' | Escalations: ' + res.leadershipEscalationsTriggered;
  if (res.managerEmailResult && res.managerEmailResult.error) {
    note += ' (Email error: ' + res.managerEmailResult.error + ')';
  }
  SpreadsheetApp.getActiveSpreadsheet().toast(note, 'SLA Check Complete', 6);
}

function menuSendTestAlertEmail() {
  const res = NotificationService.sendTestAlertEmail();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (res.sent) {
    ss.toast('Test alert sent to ' + res.to + ' (' + res.itemCount + ' task(s)). Check inbox for 1-Click Ack link.', 'Test Email Sent', 7);
  } else if (res.dryRun) {
    ss.toast('Dry-run mode: set EMAIL_NOTIFICATIONS_ENABLED = TRUE and a valid MANAGER_EMAIL in Settings.', 'Email Dry-Run', 7);
  } else {
    ss.toast('Email failed: ' + (res.error || 'Unknown error'), 'Email Error', 8);
  }
}

function menuRunAllTests() {
  const summary = TestSuite.runAllTests();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    summary.passed + '/' + summary.total + ' tests passed. See "Test Report" sheet.',
    'Verification Suite',
    8
  );
}

function menuInstallTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === 'runScheduledAutomation') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('runScheduledAutomation')
    .timeBased()
    .everyMinutes(30)
    .create();

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Installed 30-minute automation trigger (runScheduledAutomation).',
    'Triggers Ready',
    5
  );
}

function menuInitializeWorkbook() {
  SetupService.initializeWorkbook(true);
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'AI Operations Recurring Task Tracker initialized.',
    'Setup Complete',
    5
  );
}
