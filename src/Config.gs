/**
 * Central configuration, sheet schemas, statuses, SLA defaults, and visual theme.
 * Single source of truth across all services for AI Operations.
 */
const Config = (function () {
  const SHEETS = {
    PENDING_TASKS: 'Pending Tasks',
    MANAGER_DASHBOARD: 'Manager Dashboard',
    TASK_MASTER: 'Task Master',
    COMPLETION_LOG: 'Completion Log',
    ESCALATION_LOG: 'Escalation Log',
    SETTINGS: 'Settings',
    TEST_REPORT: 'Test Report'
  };

  const STATUS = {
    PENDING: 'Pending',
    DUE_TODAY: 'Due Today',
    OVERDUE: 'Overdue',
    ESCALATED: 'Escalated',
    COMPLETED: 'Completed'
  };

  const ALERT_STATUS = {
    NONE: 'None',
    MANAGER_ALERTED: 'Manager Alerted',
    MANAGER_ACKED: 'Manager Acknowledged',
    ESCALATED: 'Escalated to Leadership'
  };

  const PROOF_TYPE = {
    TICKET_ID: 'Ticket ID',
    WHATSAPP_UPDATE: 'WhatsApp Update'
  };

  const VERIFICATION_STATUS = {
    EMPLOYEE_CONFIRMED: 'Employee-Confirmed (Unverified)',
    INDEPENDENTLY_VERIFIED: 'Independently Verified (WhatsApp Proof)',
    TICKET_LOGGED: 'Portal Ticket ID Provided'
  };

  const FREQUENCY = {
    DAILY: 'Daily',
    WEEKLY: 'Every 7 Days',
    BIWEEKLY: 'Every 15 Days',
    MONTHLY: 'Every 30 Days'
  };

  const EVENT_TYPE = {
    MANAGER_ALERT: 'Manager Alert',
    MANAGER_ACK: 'Manager Acknowledged',
    LEADERSHIP_ESCALATION: 'Leadership Escalation',
    RESOLVED_AFTER_ALERT: 'Resolved After Alert'
  };

  // Layout anchors (1-based row numbers)
  const LAYOUT = {
    PENDING_HEADER_ROW: 7,
    PENDING_DATA_START_ROW: 8,
    DASHBOARD_KPI_ROW: 4,
    DASHBOARD_SUMMARY_HEADER_ROW: 7,
    DASHBOARD_SUMMARY_START_ROW: 8,
    DASHBOARD_CADENCE_HEADER_ROW: 14,
    DASHBOARD_CADENCE_START_ROW: 15,
    DASHBOARD_QUEUE_BANNER_ROW: 20,
    DASHBOARD_QUEUE_HEADER_ROW: 21,
    DASHBOARD_QUEUE_START_ROW: 22,
    MASTER_HEADER_ROW: 4,
    MASTER_DATA_START_ROW: 5,
    LOG_HEADER_ROW: 4,
    LOG_DATA_START_ROW: 5,
    SETTINGS_HEADER_ROW: 4,
    SETTINGS_DATA_START_ROW: 5
  };

  // Column definitions (ordered arrays match sheet headers left-to-right)
  const HEADERS = {
    PENDING_TASKS: [
      'Cycle ID',
      'Task ID',
      'Task Name',
      'Assigned To',
      'Priority',
      'Frequency',
      'Due Date',
      'Due Time',
      'Status',
      'Required Proof',
      'Ticket ID / Proof',
      'Mark Done',
      'Completed By',
      'Completed At',
      'Verification Status',
      'Alert / Ack Status',
      'Manager Ack',
      'Manager Alert Sent At',
      'Manager Ack At',
      'Escalated At'
    ],
    MANAGER_QUEUE: [
      'Cycle ID',
      'Task ID',
      'Task Name',
      'Assigned To',
      'Frequency',
      'Due Date',
      'Due Time',
      'Status',
      'Alert / Ack Status',
      'Hours Overdue',
      'SLA Stage',
      'Manager Ack',
      'Manager Notes',
      'Ack Timestamp'
    ],
    TASK_MASTER: [
      'Task ID',
      'Task Name',
      'Category',
      'Priority',
      'Assigned To',
      'Assignee Email',
      'Frequency',
      'Cycle Days',
      'Working Days Only',
      'Due Time',
      'Proof Type',
      'Start Date',
      'Next Due Date',
      'Last Completed At',
      'Last Proof / Ticket ID',
      'Active',
      'Alert Delay (Hrs)',
      'Escalation Delay (Hrs)'
    ],
    COMPLETION_LOG: [
      'Log ID',
      'Cycle ID',
      'Task ID',
      'Task Name',
      'Assigned To',
      'Frequency',
      'Due DateTime',
      'Completed By',
      'Completed At',
      'Proof Type',
      'Ticket ID / Proof',
      'Completion Channel',
      'Verification Status',
      'SLA Status',
      'Manager Alerted',
      'Manager Acknowledged'
    ],
    ESCALATION_LOG: [
      'Event ID',
      'Timestamp',
      'Cycle ID',
      'Task ID',
      'Task Name',
      'Assigned To',
      'Event Type',
      'Recipients',
      'Details / SLA Reason',
      'Email Dispatched'
    ],
    SETTINGS: [
      'Setting Key',
      'Value',
      'Description'
    ]
  };

  const DEFAULT_SETTINGS = [
    ['MANAGER_NAME', 'Priya Kapoor (Ops Manager)', 'Name shown in alert emails and acknowledgement logs'],
    ['MANAGER_EMAIL', 'himi8266+manager@gmail.com', 'Primary recipient for same-day pending task alerts'],
    ['LEADERSHIP_NAME', 'Vikram Rao (VP Operations)', 'Name shown in leadership escalation emails'],
    ['LEADERSHIP_EMAIL', 'himi8266+leadership@gmail.com', 'Recipient for unresolved or unacknowledged escalations'],
    ['WORKING_DAYS', 'Mon,Tue,Wed,Thu,Fri', 'Working days for Daily and working-day tasks (3-letter weekday names, comma-separated)'],
    ['DEFAULT_ALERT_DELAY_HOURS', '1', 'Fallback hours after Due Time before sending Manager Alert'],
    ['MANAGER_ACK_SLA_HOURS', '4', 'Hours manager has to acknowledge alert before escalation if still unresolved'],
    ['DEFAULT_ESCALATION_DELAY_HOURS', '24', 'Fallback hours after Manager Alert before escalating to Leadership'],
    ['EMAIL_NOTIFICATIONS_ENABLED', 'TRUE', 'Set FALSE for dry-run mode (logs events without sending emails)'],
    ['ARCHIVE_COMPLETED_AFTER_DAYS', '1', 'Days to keep Completed rows visible in Pending Tasks before rollover'],
    ['WEB_APP_URL', 'https://script.google.com/macros/s/AKfycbwUMppAATR9Jwk6jQ2eQGryRv3iZ9qcNtxxhByEdc339EQL64s290vbWIiXCgeY3kuIFg/exec', 'Deployed Apps Script Web App /exec URL for 1-click Email Ack, Dashboard & Check-in'],
    ['TIMEZONE', 'Asia/Kolkata', 'Operational timezone for due dates and SLA timers']
  ];

  const DEFAULT_TASKS = [
    [
      'OPS-101',
      'Morning Shift Handoff Update',
      'Daily Ops',
      'P1 - High',
      'Aarav Mehta',
      'aarav.mehta@aioperations.io',
      FREQUENCY.DAILY,
      1,
      true,
      '10:30',
      PROOF_TYPE.WHATSAPP_UPDATE,
      '',
      '',
      '',
      '',
      true,
      1,
      4
    ],
    [
      'OPS-102',
      'Incident Triage & Support Queue Sync',
      'Support Ops',
      'P1 - High',
      'Diya Nair',
      'diya.nair@aioperations.io',
      FREQUENCY.WEEKLY,
      7,
      false,
      '17:00',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      1,
      24
    ],
    [
      'OPS-103',
      'API Quota & GPU Billing Reconciliation',
      'Infra & FinOps',
      'P1 - High',
      'Kabir Verma',
      'kabir.verma@aioperations.io',
      FREQUENCY.BIWEEKLY,
      15,
      false,
      '17:00',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      1,
      24
    ],
    [
      'OPS-104',
      'Access Control & Key Rotation Audit',
      'Security & Gov',
      'P1 - High',
      'Meera Krishnan',
      'meera.krishnan@aioperations.io',
      FREQUENCY.MONTHLY,
      30,
      false,
      '17:30',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      2,
      24
    ],
    [
      'OPS-105',
      'Weekly Model Drift & Prompt Ticket Review',
      'ML Quality',
      'P2 - Normal',
      'Aarav Mehta',
      'aarav.mehta@aioperations.io',
      FREQUENCY.WEEKLY,
      7,
      false,
      '16:30',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      1,
      24
    ],
    [
      'OPS-106',
      'Evening SLA Summary in Ops Group',
      'Daily Ops',
      'P2 - Normal',
      'Diya Nair',
      'diya.nair@aioperations.io',
      FREQUENCY.DAILY,
      1,
      true,
      '18:00',
      PROOF_TYPE.WHATSAPP_UPDATE,
      '',
      '',
      '',
      '',
      true,
      1,
      4
    ],
    [
      'OPS-107',
      'Vector Index Health & Latency Ticket',
      'Infra & FinOps',
      'P2 - Normal',
      'Kabir Verma',
      'kabir.verma@aioperations.io',
      FREQUENCY.BIWEEKLY,
      15,
      true,
      '16:00',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      1,
      24
    ],
    [
      'OPS-108',
      'Monthly Cloud Cost Governance Review',
      'Infra & FinOps',
      'P2 - Normal',
      'Meera Krishnan',
      'meera.krishnan@aioperations.io',
      FREQUENCY.MONTHLY,
      30,
      true,
      '15:00',
      PROOF_TYPE.TICKET_ID,
      '',
      '',
      '',
      '',
      true,
      1,
      24
    ]
  ];

  const THEME = {
    FONT_FAMILY: 'Inter',
    NAVY: '#0F172A',
    INDIGO: '#1E3A8A',
    TEAL: '#0F766E',
    SLATE_DARK: '#334155',
    SLATE_MUTED: '#64748B',
    BORDER: '#CBD5E1',
    SURFACE_ALT: '#F8FAFC',
    INPUT_BG: '#EFF6FF',
    WHITE: '#FFFFFF',
    GREEN_BG: '#DCFCE7',
    GREEN_FG: '#166534',
    YELLOW_BG: '#FEF9C3',
    YELLOW_FG: '#854D0E',
    BLUE_BG: '#DBEAFE',
    BLUE_FG: '#1E40AF',
    AMBER_BG: '#FFEDD5',
    AMBER_FG: '#9A3412',
    ORANGE_BG: '#FFEDD5',
    ORANGE_FG: '#9A3412',
    RED_BG: '#FEE2E2',
    RED_FG: '#991B1B',
    SLATE_BG: '#F1F5F9',
    SLATE_FG: '#475569'
  };

  return {
    SHEETS,
    STATUS,
    ALERT_STATUS,
    PROOF_TYPE,
    VERIFICATION_STATUS,
    FREQUENCY,
    EVENT_TYPE,
    LAYOUT,
    HEADERS,
    DEFAULT_SETTINGS,
    DEFAULT_TASKS,
    THEME
  };
})();
