/**
 * Web App HTTP handler for:
 * 1) Live Operations Dashboard (?action=dashboard)
 * 2) 1-Click Manager Acknowledgement links embedded in Manager Alert emails (?action=ack)
 * 3) 1-Click Daily Check-In mobile view for WhatsApp daily updates (?action=checkin)
 */
const WebAppHandler = (function () {
  function handleGet(e) {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'checkin').toLowerCase();

    if (action === 'ack') {
      return renderAckResponse(params);
    }
    if (action === 'dashboard') {
      return renderDashboardPage();
    }
    return renderDailyCheckInPage(params);
  }

  function renderDashboardPage() {
    const template = HtmlService.createTemplateFromFile('Dashboard');
    template.initialDataJson = JSON.stringify(getDashboardData());
    template.sheetUrl = getSheetUrl();
    return template.evaluate()
      .setTitle('AI Operations — Operations Dashboard')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  function renderAckResponse(params) {
    const cycleId = String(params.cycleId || '').trim();
    const token = String(params.token || '').trim();
    const template = HtmlService.createTemplateFromFile('AckPage');

    if (!cycleId || !EscalationService.verifyAckToken(cycleId, token)) {
      template.ok = false;
      template.heading = 'Invalid or Expired Acknowledgement Link';
      template.message = 'The verification token could not be validated. Please acknowledge directly in the Manager Dashboard sheet.';
      template.details = cycleId ? 'Cycle ID: ' + cycleId : '';
      template.sheetUrl = getSheetUrl();
      return template.evaluate().setTitle('AI Operations — Manager Acknowledgement');
    }

    const result = EscalationService.acknowledgeCycle(cycleId, 'Operations Manager (Email Link)', 'Acknowledged via 1-Click Email');
    if (!result.ok) {
      template.ok = false;
      template.heading = 'Cycle Not Found';
      template.message = result.error || 'Unable to locate this cycle.';
      template.details = 'Cycle ID: ' + cycleId;
      template.sheetUrl = getSheetUrl();
      return template.evaluate().setTitle('AI Operations — Manager Acknowledgement');
    }

    template.ok = true;
    template.heading = result.alreadyAcknowledged ? 'Already Acknowledged' : 'Acknowledgement Recorded';
    template.message = result.alreadyAcknowledged
      ? 'This task alert was already acknowledged earlier.'
      : 'Thank you. Your review has been logged in the Manager Dashboard and Escalation Log.';
    template.details = result.taskName + ' (' + result.cycleId + ') • ' + result.acknowledgedAt;
    template.sheetUrl = getSheetUrl();
    return template.evaluate().setTitle('AI Operations — Manager Acknowledgement');
  }

  function renderDailyCheckInPage(params) {
    const template = HtmlService.createTemplateFromFile('DailyCheckIn');
    template.preselectedTaskId = String(params.taskId || '').trim();
    template.tasksJson = JSON.stringify(TaskService.getOpenDailyTasks());
    template.sheetUrl = getSheetUrl();
    return template.evaluate()
      .setTitle('AI Operations — Daily Update Check-In')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  function submitDailyCheckIn(cycleId, summaryNote) {
    const proof = String(summaryNote || '').trim() || 'WhatsApp group update confirmed (1-Click Check-In)';
    return TaskService.completeTaskByCycleId(cycleId, proof, null, '1-Click Daily Check-In');
  }

  function completeTaskFromDashboard(cycleId, proofValue, completedBy, referenceNow) {
    return TaskService.completeTaskByCycleId(
      cycleId,
      proofValue,
      completedBy || null,
      'Operations Dashboard',
      referenceNow
    );
  }

  function acknowledgeFromDashboard(cycleId, notes, referenceNow) {
    return EscalationService.acknowledgeCycle(
      cycleId,
      null,
      String(notes || '').trim() || 'Acknowledged via Operations Dashboard',
      referenceNow
    );
  }

  function syncAndEvaluateFromDashboard(referenceNow) {
    const syncRes = CycleService.syncCycles(referenceNow);
    const slaRes = EscalationService.evaluateSLAs(referenceNow);
    return {
      ok: true,
      sync: syncRes,
      sla: slaRes
    };
  }

  function getDashboardData(referenceNow) {
    const settings = SheetRepository.getSettings();
    const tz = DateUtils.getTimeZone(settings);
    const now = referenceNow ? new Date(referenceNow) : new Date();

    const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
    const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
    const queueTable = SheetRepository.readTable(Config.SHEETS.MANAGER_DASHBOARD, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW);
    const completionTable = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW);
    const escalationTable = SheetRepository.readTable(Config.SHEETS.ESCALATION_LOG, Config.LAYOUT.LOG_HEADER_ROW);

    const pendingTasks = pendingTable.rows.map(function (r) {
      return {
        cycleId: String(r['Cycle ID'] || ''),
        taskId: String(r['Task ID'] || ''),
        taskName: String(r['Task Name'] || ''),
        assignedTo: String(r['Assigned To'] || ''),
        frequency: String(r['Frequency'] || ''),
        dueDate: formatCellDate(r['Due Date'], tz),
        dueTime: DateUtils.formatTime(r['Due Time'], tz),
        status: String(r['Status'] || ''),
        requiredProof: String(r['Required Proof'] || ''),
        ticketIdProof: String(r['Ticket ID / Proof'] || ''),
        markDone: Boolean(r['Mark Done']),
        completedBy: String(r['Completed By'] || ''),
        completedAt: formatCellDateTime(r['Completed At'], tz),
        alertAckStatus: String(r['Alert / Ack Status'] || ''),
        managerAck: Boolean(r['Manager Ack']),
        managerAlertSentAt: formatCellDateTime(r['Manager Alert Sent At'], tz),
        managerAckAt: formatCellDateTime(r['Manager Ack At'], tz),
        escalatedAt: formatCellDateTime(r['Escalated At'], tz)
      };
    });

    const taskMaster = masterTable.rows.map(function (r) {
      return {
        taskId: String(r['Task ID'] || ''),
        taskName: String(r['Task Name'] || ''),
        assignedTo: String(r['Assigned To'] || ''),
        assigneeEmail: String(r['Assignee Email'] || ''),
        frequency: String(r['Frequency'] || ''),
        cycleDays: Number(r['Cycle Days'] || 1),
        workingDaysOnly: r['Working Days Only'] === true || String(r['Working Days Only']).toUpperCase() === 'TRUE',
        dueTime: DateUtils.formatTime(r['Due Time'], tz),
        proofType: String(r['Proof Type'] || ''),
        startDate: formatCellDate(r['Start Date'], tz),
        nextDueDate: formatCellDate(r['Next Due Date'], tz),
        lastCompletedAt: formatCellDateTime(r['Last Completed At'], tz),
        lastProof: String(r['Last Proof / Ticket ID'] || ''),
        active: r['Active'] === true || String(r['Active']).toUpperCase() === 'TRUE',
        alertDelayHrs: Number(r['Alert Delay (Hrs)'] || 1),
        escalationDelayHrs: Number(r['Escalation Delay (Hrs)'] || 24)
      };
    });

    const completionLog = completionTable.rows.map(function (r) {
      return {
        logId: String(r['Log ID'] || ''),
        cycleId: String(r['Cycle ID'] || ''),
        taskId: String(r['Task ID'] || ''),
        taskName: String(r['Task Name'] || ''),
        assignedTo: String(r['Assigned To'] || ''),
        frequency: String(r['Frequency'] || ''),
        dueDateTime: formatCellDateTime(r['Due DateTime'], tz),
        completedBy: String(r['Completed By'] || ''),
        completedAt: formatCellDateTime(r['Completed At'], tz),
        proofType: String(r['Proof Type'] || ''),
        ticketIdProof: String(r['Ticket ID / Proof'] || ''),
        completionChannel: String(r['Completion Channel'] || ''),
        slaStatus: String(r['SLA Status'] || ''),
        managerAlerted: String(r['Manager Alerted'] || ''),
        managerAcknowledged: String(r['Manager Acknowledged'] || '')
      };
    }).reverse();

    const escalationLog = escalationTable.rows.map(function (r) {
      return {
        eventId: String(r['Event ID'] || ''),
        timestamp: formatCellDateTime(r['Timestamp'], tz),
        cycleId: String(r['Cycle ID'] || ''),
        taskId: String(r['Task ID'] || ''),
        taskName: String(r['Task Name'] || ''),
        assignedTo: String(r['Assigned To'] || ''),
        eventType: String(r['Event Type'] || ''),
        recipients: String(r['Recipients'] || ''),
        details: String(r['Details / SLA Reason'] || ''),
        emailDispatched: r['Email Dispatched'] === true || String(r['Email Dispatched']).toUpperCase() === 'TRUE'
      };
    }).reverse();

    const managerQueue = queueTable.rows.map(function (r) {
      return {
        cycleId: String(r['Cycle ID'] || ''),
        taskId: String(r['Task ID'] || ''),
        taskName: String(r['Task Name'] || ''),
        assignedTo: String(r['Assigned To'] || ''),
        frequency: String(r['Frequency'] || ''),
        dueDate: formatCellDate(r['Due Date'], tz),
        dueTime: DateUtils.formatTime(r['Due Time'], tz),
        status: String(r['Status'] || ''),
        alertAckStatus: String(r['Alert / Ack Status'] || ''),
        hoursOverdue: String(r['Hours Overdue'] || '0.0'),
        managerAck: Boolean(r['Manager Ack']),
        managerNotes: String(r['Manager Notes'] || ''),
        ackTimestamp: formatCellDateTime(r['Ack Timestamp'], tz)
      };
    });

    const teamMap = {};
    const teamOrder = [];
    taskMaster.forEach(function (t) {
      if (!t.assignedTo) return;
      if (!teamMap[t.assignedTo]) {
        teamMap[t.assignedTo] = {
          member: t.assignedTo,
          email: t.assigneeEmail,
          dueToday: 0,
          overdue: 0,
          escalated: 0,
          completedTotal: 0,
          attentionNeeded: 'On Track'
        };
        teamOrder.push(t.assignedTo);
      }
    });

    pendingTasks.forEach(function (p) {
      const entry = teamMap[p.assignedTo];
      if (!entry) return;
      if (p.status === Config.STATUS.DUE_TODAY) entry.dueToday++;
      if (p.status === Config.STATUS.OVERDUE) entry.overdue++;
      if (p.status === Config.STATUS.ESCALATED) entry.escalated++;
    });

    completionLog.forEach(function (c) {
      const entry = teamMap[c.assignedTo];
      if (entry) entry.completedTotal++;
    });

    const teamSummary = teamOrder.map(function (name) {
      const row = teamMap[name];
      row.attentionNeeded = (row.overdue + row.escalated) > 0 ? 'Action Needed' : 'On Track';
      return row;
    });

    const kpis = {
      activeTasks: taskMaster.filter(function (t) { return t.active; }).length,
      openCycles: pendingTasks.filter(function (p) { return p.status !== Config.STATUS.COMPLETED; }).length,
      dueToday: pendingTasks.filter(function (p) { return p.status === Config.STATUS.DUE_TODAY; }).length,
      overdue: pendingTasks.filter(function (p) { return p.status === Config.STATUS.OVERDUE; }).length,
      escalated: pendingTasks.filter(function (p) { return p.status === Config.STATUS.ESCALATED; }).length,
      completedInView: pendingTasks.filter(function (p) { return p.status === Config.STATUS.COMPLETED; }).length,
      completedTotal: completionLog.length,
      managerAlerts: escalationLog.filter(function (e) { return e.eventType === Config.EVENT_TYPE.MANAGER_ALERT; }).length,
      leadershipEscalations: escalationLog.filter(function (e) { return e.eventType === Config.EVENT_TYPE.LEADERSHIP_ESCALATION; }).length
    };

    return {
      generatedAt: DateUtils.formatDateTime(now, tz),
      timezone: tz,
      kpis: kpis,
      pendingTasks: pendingTasks,
      teamSummary: teamSummary,
      managerQueue: managerQueue,
      taskMaster: taskMaster,
      completionLog: completionLog,
      escalationLog: escalationLog,
      settings: {
        MANAGER_NAME: String(settings.MANAGER_NAME || ''),
        MANAGER_EMAIL: String(settings.MANAGER_EMAIL || ''),
        LEADERSHIP_EMAIL: String(settings.LEADERSHIP_EMAIL || ''),
        WORKING_DAYS: String(settings.WORKING_DAYS || ''),
        DEFAULT_ALERT_DELAY_HOURS: String(settings.DEFAULT_ALERT_DELAY_HOURS || '1'),
        MANAGER_ACK_SLA_HOURS: String(settings.MANAGER_ACK_SLA_HOURS || '4'),
        DEFAULT_ESCALATION_DELAY_HOURS: String(settings.DEFAULT_ESCALATION_DELAY_HOURS || '24'),
        EMAIL_NOTIFICATIONS_ENABLED: String(settings.EMAIL_NOTIFICATIONS_ENABLED || 'TRUE')
      }
    };
  }

  function formatCellDate(val, tz) {
    if (!val) return '';
    return val instanceof Date ? DateUtils.formatDate(val, tz) : String(val);
  }

  function formatCellDateTime(val, tz) {
    if (!val) return '';
    return val instanceof Date ? DateUtils.formatDateTime(val, tz) : String(val);
  }

  function getSheetUrl() {
    try {
      return SheetRepository.getSpreadsheet().getUrl();
    } catch (e) {
      return '';
    }
  }

  return {
    handleGet,
    submitDailyCheckIn,
    completeTaskFromDashboard,
    acknowledgeFromDashboard,
    syncAndEvaluateFromDashboard,
    getDashboardData
  };
})();

function doGet(e) {
  return WebAppHandler.handleGet(e);
}

function submitDailyCheckIn(cycleId, summaryNote) {
  return WebAppHandler.submitDailyCheckIn(cycleId, summaryNote);
}

function getDashboardData() {
  return WebAppHandler.getDashboardData();
}

function completeTaskFromDashboard(cycleId, proofValue, completedBy) {
  return WebAppHandler.completeTaskFromDashboard(cycleId, proofValue, completedBy);
}

function acknowledgeFromDashboard(cycleId, notes) {
  return WebAppHandler.acknowledgeFromDashboard(cycleId, notes);
}

function syncAndEvaluateFromDashboard() {
  return WebAppHandler.syncAndEvaluateFromDashboard();
}
