/**
 * Handles single-point task completion from Pending Tasks or 1-Click Daily Check-In.
 * Validates required proof, logs immutable completion entries, and triggers next-cycle scheduling.
 */
const TaskService = (function () {
  /**
   * Completes a task row directly from the Pending Tasks sheet.
   * Called by onEdit trigger (single-point entry) or by completeTaskByCycleId.
   */
  function completeTaskRow(rowNumber, options) {
    const opts = options || {};
    return SheetRepository.withScriptLock(function () {
      const settings = SheetRepository.getSettings();
      const tz = DateUtils.getTimeZone(settings);
      const now = opts.completedAt ? new Date(opts.completedAt) : new Date();
      const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
      const row = pendingTable.rows.find(function (r) { return r._rowNumber === rowNumber; });

      if (!row) {
        return { ok: false, error: 'Task row not found.' };
      }

      const cycleId = String(row['Cycle ID'] || '').trim();
      const taskId = String(row['Task ID'] || '').trim();
      const taskName = String(row['Task Name'] || '').trim();
      const proofType = String(row['Required Proof'] || '').trim();
      const currentStatus = String(row['Status'] || '').trim();

      // Idempotency guard: prevent duplicate Completion Log entries
      if (currentStatus === Config.STATUS.COMPLETED || isAlreadyLogged(cycleId)) {
        return {
          ok: true,
          alreadyCompleted: true,
          cycleId: cycleId,
          taskName: taskName
        };
      }

      let proofValue = opts.proofValue !== undefined
        ? String(opts.proofValue).trim()
        : String(row['Ticket ID / Proof'] || '').trim();

      if (proofType === Config.PROOF_TYPE.TICKET_ID) {
        if (!proofValue || proofValue.length < 2) {
          // Revert checkbox if employee checked Mark Done without entering Ticket ID
          SheetRepository.updateRowFields(
            Config.SHEETS.PENDING_TASKS,
            Config.LAYOUT.PENDING_HEADER_ROW,
            rowNumber,
            { 'Mark Done': false }
          );
          return {
            ok: false,
            validationError: true,
            message: 'Please enter a valid Ticket ID in "Ticket ID / Proof" before marking "' + taskName + '" done.'
          };
        }
      } else if (!proofValue) {
        // Daily WhatsApp task default proof note
        proofValue = 'WhatsApp update confirmed (' + DateUtils.formatDateTime(now, tz) + ')';
      }

      const completedBy = opts.completedBy || resolveActorName(row['Assigned To']);
      const completedAtStr = DateUtils.formatDateTime(now, tz);
      const channel = opts.channel || 'In-Sheet (Pending Tasks)';
      const verificationStatus = determineVerificationStatus(proofType, proofValue, opts);

      // Compute SLA status at completion time
      const dueDateTime = DateUtils.combineDateAndTime(row['Due Date'], row['Due Time'], tz);
      const wasEscalated = Boolean(row['Escalated At']);
      const wasAlerted = Boolean(row['Manager Alert Sent At']);
      const wasAcked = Boolean(row['Manager Ack At']) || row['Manager Ack'] === true;

      let slaStatus = 'On Time';
      if (wasEscalated) {
        slaStatus = 'Late (Escalated)';
      } else if (wasAlerted) {
        slaStatus = 'Late (Manager Alerted)';
      } else if (dueDateTime && now.getTime() > dueDateTime.getTime()) {
        slaStatus = 'Late (Before Alert)';
      }

      // 1. Update Pending Tasks row (single source of truth for active view)
      SheetRepository.updateRowFields(
        Config.SHEETS.PENDING_TASKS,
        Config.LAYOUT.PENDING_HEADER_ROW,
        rowNumber,
        {
          'Status': Config.STATUS.COMPLETED,
          'Ticket ID / Proof': proofValue,
          'Mark Done': true,
          'Completed By': completedBy,
          'Completed At': completedAtStr,
          'Verification Status': verificationStatus
        }
      );

      // 2. Append immutable record to Completion Log
      const dueStr = dueDateTime
        ? DateUtils.formatDateTime(dueDateTime, tz)
        : String(row['Due Date']) + ' ' + String(row['Due Time']);

      SheetRepository.appendRecord(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW, {
        'Log ID': 'LOG-' + cycleId,
        'Cycle ID': cycleId,
        'Task ID': taskId,
        'Task Name': taskName,
        'Assigned To': row['Assigned To'],
        'Frequency': row['Frequency'],
        'Due DateTime': dueStr,
        'Completed By': completedBy,
        'Completed At': completedAtStr,
        'Proof Type': proofType,
        'Ticket ID / Proof': proofValue,
        'Completion Channel': channel,
        'Verification Status': verificationStatus,
        'SLA Status': slaStatus,
        'Manager Alerted': wasAlerted ? 'Yes' : 'No',
        'Manager Acknowledged': wasAcked ? 'Yes' : 'No'
      });

      // 3. Log resolution in Escalation Log if task had an active alert/escalation
      if (wasAlerted || wasEscalated) {
        SheetRepository.appendRecord(Config.SHEETS.ESCALATION_LOG, Config.LAYOUT.LOG_HEADER_ROW, {
          'Event ID': 'EVT-RES-' + cycleId,
          'Timestamp': completedAtStr,
          'Cycle ID': cycleId,
          'Task ID': taskId,
          'Task Name': taskName,
          'Assigned To': row['Assigned To'],
          'Event Type': Config.EVENT_TYPE.RESOLVED_AFTER_ALERT,
          'Recipients': settings.MANAGER_EMAIL || '',
          'Details / SLA Reason': 'Completed by ' + completedBy + ' with proof: ' + proofValue,
          'Email Dispatched': false
        });
      }

      // 4. Advance recurring cycle in Task Master automatically
      const nextCycle = CycleService.advanceTaskCycle(taskId, now, proofValue);

      // 5. Refresh Manager Dashboard attention queue
      EscalationService.refreshManagerQueueInternal(now);

      return {
        ok: true,
        alreadyCompleted: false,
        cycleId: cycleId,
        taskId: taskId,
        taskName: taskName,
        proofValue: proofValue,
        completedBy: completedBy,
        completedAt: completedAtStr,
        verificationStatus: verificationStatus,
        slaStatus: slaStatus,
        nextDueDate: nextCycle ? nextCycle.nextDueDate : ''
      };
    });
  }

  function determineVerificationStatus(proofType, proofValue, opts) {
    if (proofType === Config.PROOF_TYPE.TICKET_ID) {
      return Config.VERIFICATION_STATUS.TICKET_LOGGED;
    }
    if (opts && opts.independentlyVerified) {
      return Config.VERIFICATION_STATUS.INDEPENDENTLY_VERIFIED;
    }
    const lower = String(proofValue || '').toLowerCase();
    const hasIndependentProof =
      lower.indexOf('https://wa.me/') !== -1 ||
      lower.indexOf('https://chat.whatsapp.com/') !== -1 ||
      lower.indexOf('wa-msg:') !== -1 ||
      lower.indexOf('[verified]') !== -1;
    return hasIndependentProof
      ? Config.VERIFICATION_STATUS.INDEPENDENTLY_VERIFIED
      : Config.VERIFICATION_STATUS.EMPLOYEE_CONFIRMED;
  }

  /**
   * Completes a pending cycle by Cycle ID (used by 1-Click Daily Check-In Web App & Tests).
   */
  function completeTaskByCycleId(cycleId, proofValue, completedBy, channel, completedAt) {
    const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
    const row = pendingTable.rows.find(function (r) {
      return String(r['Cycle ID']).trim() === String(cycleId).trim();
    });
    if (!row) {
      return { ok: false, error: 'Active cycle not found: ' + cycleId };
    }
    return completeTaskRow(row._rowNumber, {
      proofValue: proofValue,
      completedBy: completedBy,
      channel: channel || '1-Click Web Check-In',
      completedAt: completedAt
    });
  }

  /**
   * Returns open Daily tasks for the 1-Click Daily Check-In web interface.
   */
  function getOpenDailyTasks() {
    const pendingTable = SheetRepository.readTable(Config.SHEETS.PENDING_TASKS, Config.LAYOUT.PENDING_HEADER_ROW);
    return pendingTable.rows
      .filter(function (r) {
        return String(r['Status']).trim() !== Config.STATUS.COMPLETED &&
               String(r['Required Proof']).trim() === Config.PROOF_TYPE.WHATSAPP_UPDATE;
      })
      .map(function (r) {
        return {
          cycleId: String(r['Cycle ID']),
          taskId: String(r['Task ID']),
          taskName: String(r['Task Name']),
          assignedTo: String(r['Assigned To']),
          dueDate: String(r['Due Date']),
          dueTime: String(r['Due Time']),
          status: String(r['Status'])
        };
      });
  }

  function isAlreadyLogged(cycleId) {
    const logTable = SheetRepository.readTable(Config.SHEETS.COMPLETION_LOG, Config.LAYOUT.LOG_HEADER_ROW);
    return logTable.rows.some(function (r) {
      return String(r['Cycle ID']).trim() === String(cycleId).trim();
    });
  }

  function resolveActorName(fallbackAssignee) {
    try {
      const email = Session.getActiveUser().getEmail();
      if (!email) return String(fallbackAssignee || 'Team Member');
      const masterTable = SheetRepository.readTable(Config.SHEETS.TASK_MASTER, Config.LAYOUT.MASTER_HEADER_ROW);
      const match = masterTable.rows.find(function (r) {
        return String(r['Assignee Email'] || '').trim().toLowerCase() === email.toLowerCase();
      });
      return match ? String(match['Assigned To']) : email;
    } catch (err) {
      return String(fallbackAssignee || 'Team Member');
    }
  }

  return {
    completeTaskRow,
    completeTaskByCycleId,
    getOpenDailyTasks
  };
})();
