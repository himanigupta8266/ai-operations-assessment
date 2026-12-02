/**
 * Evaluates SLA timers for same-day Manager Alerts, Manager Acknowledgements,
 * and Leadership Escalations. Strictly idempotent per Cycle ID.
 */
const EscalationService = (function () {
  /**
   * Evaluates all open cycles at `referenceNow` and dispatches Stage 1 / Stage 2 notices once per cycle.
   */
  function evaluateSLAs(referenceNow) {
    return SheetRepository.withScriptLock(function () {
      const now = referenceNow ? new Date(referenceNow) : new Date();
      const settings = SheetRepository.getSettings();
      const tz = DateUtils.getTimeZone(settings);
      const defaultAlertDelay = Number(settings.DEFAULT_ALERT_DELAY_HOURS || 1);
      const defaultEscDelay = Number(settings.DEFAULT_ESCALATION_DELAY_HOURS || 24);
      const managerAckSlaHrs = Number(settings.MANAGER_ACK_SLA_HOURS || 4);

      const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
      const taskConfigById = {};
      masterTable.rows.forEach(function (t) {
        taskConfigById[String(t['Task ID']).trim()] = t;
      });

      const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
      const managerAlerts = [];
      const leadershipEscalations = [];
      const nowStr = DateUtils.formatDateTime(now, tz);

      pendingTable.rows.forEach(function (row) {
        const status = String(row['Status'] || '').trim();
        if (status === Config.STATUS.COMPLETED) return;

        const cycleId = String(row['Cycle ID'] || '').trim();
        const taskId = String(row['Task ID'] || '').trim();
        const taskCfg = taskConfigById[taskId] || {};
        const alertDelayHrs = Number(taskCfg['Alert Delay (Hrs)'] || defaultAlertDelay);
        const escDelayHrs = Number(taskCfg['Escalation Delay (Hrs)'] || defaultEscDelay);

        const dueDateTime = DateUtils.combineDateAndTime(row['Due Date'], row['Due Time'], tz);
        if (!dueDateTime) return;

        const alertTriggerAt = DateUtils.addHours(dueDateTime, alertDelayHrs);
        const alertSentAt = row['Manager Alert Sent At'] ? new Date(row['Manager Alert Sent At']) : null;
        const ackAt = row['Manager Ack At'] ? new Date(row['Manager Ack At']) : null;
        const escalatedAt = row['Escalated At'] ? new Date(row['Escalated At']) : null;

        // Stage 1: Same-Day Manager Alert (once per cycle)
        const formattedDueDate = row['Due Date'] instanceof Date ? DateUtils.formatDate(row['Due Date'], tz) : String(row['Due Date']);
        const formattedDueTime = DateUtils.formatTime(row['Due Time'], tz);

        if (!alertSentAt && now.getTime() >= alertTriggerAt.getTime()) {
          managerAlerts.push({
            rowNumber: row._rowNumber,
            cycleId: cycleId,
            taskId: taskId,
            taskName: String(row['Task Name']),
            assignedTo: String(row['Assigned To']),
            dueDate: formattedDueDate,
            dueTime: formattedDueTime,
            status: Config.STATUS.OVERDUE
          });
          return;
        }

        // Stage 2: Leadership Escalation (only after Manager Alert was sent, and once per cycle)
        if (alertSentAt && !escalatedAt) {
          const hoursSinceAlert = DateUtils.diffHours(now, alertSentAt);
          const unackedBreach = !ackAt && hoursSinceAlert >= managerAckSlaHrs;
          const unresolvedBreach = hoursSinceAlert >= escDelayHrs;

          if (unackedBreach || unresolvedBreach) {
            const reason = unackedBreach
              ? 'Manager alert unacknowledged for ' + hoursSinceAlert.toFixed(1) + 'h (Ack SLA: ' + managerAckSlaHrs + 'h)'
              : 'Task unresolved ' + hoursSinceAlert.toFixed(1) + 'h after manager alert (Escalation SLA: ' + escDelayHrs + 'h)';

            leadershipEscalations.push({
              rowNumber: row._rowNumber,
              cycleId: cycleId,
              taskId: taskId,
              taskName: String(row['Task Name']),
              assignedTo: String(row['Assigned To']),
              dueDate: formattedDueDate,
              dueTime: formattedDueTime,
              managerAcked: Boolean(ackAt),
              managerAckAt: ackAt ? DateUtils.formatDateTime(ackAt, tz) : '',
              reason: reason
            });
          }
        }
      });

      let managerEmailResult = null;
      if (managerAlerts.length > 0) {
        managerEmailResult = NotificationService.sendManagerAlertEmail(managerAlerts, settings, tz);
        const mgrLogs = [];
        managerAlerts.forEach(function (item) {
          SheetRepository.updateRowFields(
            Config.SHEETS.PENDING_TASKS,
            Config.LAYOUT.PENDING_HEADER_ROW,
            item.rowNumber,
            {
              'Status': Config.STATUS.OVERDUE,
              'Alert / Ack Status': Config.ALERT_STATUS.MANAGER_ALERTED,
              'Manager Alert Sent At': nowStr
            }
          );
          mgrLogs.push({
            'Event ID': 'EVT-MGR-' + item.cycleId,
            'Timestamp': nowStr,
            'Cycle ID': item.cycleId,
            'Task ID': item.taskId,
            'Task Name': item.taskName,
            'Assigned To': item.assignedTo,
            'Event Type': Config.EVENT_TYPE.MANAGER_ALERT,
            'Recipients': settings.MANAGER_EMAIL || '',
            'Details / SLA Reason': 'Past cutoff (' + item.dueDate + ' ' + item.dueTime + '); same-day alert triggered.' + (managerEmailResult.error ? ' [Email Error: ' + managerEmailResult.error + ']' : ''),
            'Email Dispatched': managerEmailResult.sent
          });
        });
        SheetRepository.appendRecords(Config.SHEETS.ESCALATION_LOG, Config.LAYOUT.LOG_HEADER_ROW, mgrLogs);
      }

      let leadershipEmailResult = null;
      if (leadershipEscalations.length > 0) {
        leadershipEmailResult = NotificationService.sendLeadershipEscalationEmail(leadershipEscalations, settings);
        const escLogs = [];
        leadershipEscalations.forEach(function (item) {
          SheetRepository.updateRowFields(
            Config.SHEETS.PENDING_TASKS,
            Config.LAYOUT.PENDING_HEADER_ROW,
            item.rowNumber,
            {
              'Status': Config.STATUS.ESCALATED,
              'Alert / Ack Status': Config.ALERT_STATUS.ESCALATED,
              'Escalated At': nowStr
            }
          );
          escLogs.push({
            'Event ID': 'EVT-ESC-' + item.cycleId,
            'Timestamp': nowStr,
            'Cycle ID': item.cycleId,
            'Task ID': item.taskId,
            'Task Name': item.taskName,
            'Assigned To': item.assignedTo,
            'Event Type': Config.EVENT_TYPE.LEADERSHIP_ESCALATION,
            'Recipients': settings.LEADERSHIP_EMAIL || '',
            'Details / SLA Reason': item.reason + (leadershipEmailResult.error ? ' [Email Error: ' + leadershipEmailResult.error + ']' : ''),
            'Email Dispatched': leadershipEmailResult.sent
          });
        });
        SheetRepository.appendRecords(Config.SHEETS.ESCALATION_LOG, Config.LAYOUT.LOG_HEADER_ROW, escLogs);
      }

      refreshManagerQueueInternal(now);

      return {
        evaluatedAt: nowStr,
        managerAlertsTriggered: managerAlerts.length,
        leadershipEscalationsTriggered: leadershipEscalations.length,
        managerEmailResult: managerEmailResult,
        leadershipEmailResult: leadershipEmailResult
      };
    });
  }

  /**
   * Records Manager acknowledgement for a Cycle ID (via Web App link, Manager Dashboard, or Pending Tasks).
   */
  function acknowledgeCycle(cycleId, ackBy, notes, referenceNow) {
    return SheetRepository.withScriptLock(function () {
      const now = referenceNow ? new Date(referenceNow) : new Date();
      const settings = SheetRepository.getSettings();
      const tz = DateUtils.getTimeZone(settings);
      const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
      const row = pendingTable.rows.find(function (r) {
        return String(r['Cycle ID']).trim() === String(cycleId).trim();
      });

      if (!row) {
        return { ok: false, error: 'Cycle ID not found: ' + cycleId };
      }

      if (row['Manager Ack At']) {
        return {
          ok: true,
          alreadyAcknowledged: true,
          cycleId: cycleId,
          taskName: row['Task Name'],
          acknowledgedAt: String(row['Manager Ack At'])
        };
      }

      const nowStr = DateUtils.formatDateTime(now, tz);
      const nextAlertStatus = row['Escalated At']
        ? Config.ALERT_STATUS.ESCALATED
        : Config.ALERT_STATUS.MANAGER_ACKED;

      SheetRepository.updateRowFields(
        Config.SHEETS.PENDING_TASKS,
        Config.LAYOUT.PENDING_HEADER_ROW,
        row._rowNumber,
        {
          'Manager Ack': true,
          'Manager Ack At': nowStr,
          'Alert / Ack Status': nextAlertStatus
        }
      );

      const reviewer = ackBy || settings.MANAGER_NAME || 'Priya Kapoor (Ops Manager)';
      const detailText = 'Reviewed by ' + reviewer + (notes ? ' — Note: ' + notes : '');

      SheetRepository.appendRecord(Config.SHEETS.ESCALATION_LOG, Config.LAYOUT.LOG_HEADER_ROW, {
        'Event ID': 'EVT-ACK-' + cycleId,
        'Timestamp': nowStr,
        'Cycle ID': cycleId,
        'Task ID': row['Task ID'],
        'Task Name': row['Task Name'],
        'Assigned To': row['Assigned To'],
        'Event Type': Config.EVENT_TYPE.MANAGER_ACK,
        'Recipients': reviewer,
        'Details / SLA Reason': detailText,
        'Email Dispatched': false
      });

      const noteOverrides = {};
      if (notes) {
        noteOverrides[String(cycleId).trim()] = String(notes).trim();
      }
      refreshManagerQueueInternal(now, noteOverrides);

      return {
        ok: true,
        alreadyAcknowledged: false,
        cycleId: cycleId,
        taskName: row['Task Name'],
        acknowledgedAt: nowStr
      };
    });
  }

  /**
   * Syncs the Attention Queue in Manager Dashboard with all overdue, alerted, or escalated open items.
   * Preserves any existing Manager Notes entered on the dashboard and applies optional note overrides.
   */
  function refreshManagerQueueInternal(referenceNow, overrideNotesByCycle) {
    const now = referenceNow ? new Date(referenceNow) : new Date();
    const settings = SheetRepository.getSettings();
    const tz = DateUtils.getTimeZone(settings);

    const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
    const existingDash = SheetRepository.readTable(Config.SHEETS.MANAGER_DASHBOARD, Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW);
    const notesByCycle = {};
    existingDash.rows.forEach(function (r) {
      if (r['Cycle ID'] && r['Manager Notes']) {
        notesByCycle[String(r['Cycle ID']).trim()] = r['Manager Notes'];
      }
    });
    if (overrideNotesByCycle) {
      Object.keys(overrideNotesByCycle).forEach(function (k) {
        if (overrideNotesByCycle[k]) {
          notesByCycle[String(k).trim()] = overrideNotesByCycle[k];
        }
      });
    }

    const attentionRows = pendingTable.rows
      .filter(function (r) {
        const st = String(r['Status'] || '').trim();
        return st !== Config.STATUS.COMPLETED &&
               (st === Config.STATUS.OVERDUE || st === Config.STATUS.ESCALATED || Boolean(r['Manager Alert Sent At']));
      })
      .map(function (r) {
        const dueDt = DateUtils.combineDateAndTime(r['Due Date'], r['Due Time'], tz);
        const hrsOverdue = dueDt ? Math.max(0, DateUtils.diffHours(now, dueDt)).toFixed(1) : '0.0';
        const cId = String(r['Cycle ID']).trim();
        let slaStage = 'Overdue (Pre-Alert)';
        if (r['Escalated At']) {
          slaStage = 'Stage 2: Leadership Escalated';
        } else if (r['Manager Ack At']) {
          slaStage = 'Stage 1: Manager Acked';
        } else if (r['Manager Alert Sent At']) {
          slaStage = 'Stage 1: Manager Alerted';
        }
        return {
          'Cycle ID': cId,
          'Task ID': r['Task ID'],
          'Task Name': r['Task Name'],
          'Assigned To': r['Assigned To'],
          'Frequency': r['Frequency'],
          'Due Date': r['Due Date'] instanceof Date ? DateUtils.formatDate(r['Due Date'], tz) : r['Due Date'],
          'Due Time': DateUtils.formatTime(r['Due Time'], tz),
          'Status': r['Status'],
          'Alert / Ack Status': r['Alert / Ack Status'],
          'Hours Overdue': hrsOverdue,
          'SLA Stage': slaStage,
          'Manager Ack': Boolean(r['Manager Ack']),
          'Manager Notes': notesByCycle[cId] || '',
          'Ack Timestamp': r['Manager Ack At'] || ''
        };
      });

    SheetRepository.replaceTableRows(
      Config.SHEETS.MANAGER_DASHBOARD,
      Config.LAYOUT.DASHBOARD_QUEUE_HEADER_ROW,
      Config.HEADERS.MANAGER_QUEUE,
      attentionRows
    );

    const dashSheet = SheetRepository.getSheet(Config.SHEETS.MANAGER_DASHBOARD);
    const ackCol = Config.HEADERS.MANAGER_QUEUE.indexOf('Manager Ack') + 1;
    if (attentionRows.length > 0 && ackCol > 0) {
      dashSheet
        .getRange(Config.LAYOUT.DASHBOARD_QUEUE_START_ROW, ackCol, attentionRows.length, 1)
        .insertCheckboxes();
    }
  }

  function getAckSecret() {
    const props = PropertiesService.getScriptProperties();
    let secret = props.getProperty('ACK_SECRET');
    if (!secret) {
      secret = Utilities.getUuid();
      props.setProperty('ACK_SECRET', secret);
    }
    return secret;
  }

  function buildAckToken(cycleId) {
    const raw = Utilities.computeHmacSha256Signature(String(cycleId), getAckSecret());
    return raw.map(function (b) {
      const hex = (b & 0xff).toString(16);
      return hex.length === 1 ? '0' + hex : hex;
    }).join('').slice(0, 24);
  }

  function verifyAckToken(cycleId, token) {
    if (!cycleId || !token) return false;
    return buildAckToken(cycleId) === String(token).trim();
  }

  return {
    evaluateSLAs,
    acknowledgeCycle,
    refreshManagerQueueInternal,
    buildAckToken,
    verifyAckToken
  };
})();
