/**
 * @fileoverview OpsPilot 360 — AI-Powered Operations Management System (Allo Innoware).
 * Central configuration constants, sheet names, column schemas, enumerations,
 * safe test-mode defaults, and UI color palette.
 *
 * SECURITY RULE:
 * - Never store passwords, API keys, or real personal/submission emails here.
 * - TEST_MODE defaults to TRUE with dummy *.test.local identities so testing never
 *   dispatches real emails until an Admin explicitly configures production recipients
 *   and sets TEST_MODE=FALSE.
 */

const CONFIG = Object.freeze({
  APP_NAME: 'OpsPilot 360 — AI Operations Management System',
  ORG_NAME: 'Allo Innoware',
  VERSION: '2.0.0',
  DEFAULT_TIMEZONE: 'Asia/Kolkata',
  LOCK_TIMEOUT_MS: 20000,
  MAX_UPLOAD_BYTES: 5 * 1024 * 1024, // 5 MB
  MAX_MAIL_ATTEMPTS: 5,
  ALLOWED_PROOF_EXTENSIONS: Object.freeze(['png', 'jpg', 'jpeg', 'pdf', 'txt', 'csv', 'xlsx', 'docx']),

  SHEETS: Object.freeze({
    DASHBOARD: 'Dashboard',
    TASK_MASTER: 'Task Master',
    EMPLOYEE_WORKSPACE: 'Employee Workspace',
    COMPLETION_HISTORY: 'Completion History',
    MANAGER_DASHBOARD: 'Manager Dashboard',
    ESCALATION_LOG: 'Escalation Log',
    SYSTEM_SETTINGS: 'System Settings',
    AUDIT_LOG: 'Audit Log'
  }),

  ROLES: Object.freeze({
    ADMIN: 'Admin',
    MANAGER: 'Manager',
    EMPLOYEE: 'Employee',
    SYSTEM: 'System'
  }),

  PRIORITIES: Object.freeze({
    HIGH: 'High',
    MEDIUM: 'Medium',
    LOW: 'Low'
  }),

  FREQUENCY_TYPES: Object.freeze({
    DAILY_WORKING_DAY: 'DAILY_WORKING_DAY',
    EVERY_N_DAYS: 'EVERY_N_DAYS'
  }),

  TASK_CATEGORIES: Object.freeze({
    DAILY_WHATSAPP: 'Daily WhatsApp',
    PORTAL_TASK: 'Portal Task'
  }),

  TASK_STATUS: Object.freeze({
    PENDING: 'Pending',
    OVERDUE: 'Overdue',
    COMPLETED: 'Completed',
    INACTIVE: 'Inactive'
  }),

  VERIFICATION_STATUS: Object.freeze({
    PENDING: 'Pending Verification',
    VERIFIED: 'Verified',
    REJECTED: 'Rejected'
  }),

  ISSUE_STATUS: Object.freeze({
    PENDING_ALERT: 'Pending Alert',
    MGR_ALERTED: 'Mgr Alerted',
    FOLLOWUP_24H_SENT: 'Follow-Up 24h Sent',
    LEADERSHIP_ESCALATED: 'Leadership Escalated',
    ACKNOWLEDGED: 'Acknowledged',
    COMPLETION_REJECTED: 'Completion Rejected',
    RESOLVED: 'Resolved'
  }),

  ACK_STATUS: Object.freeze({
    PENDING: 'Pending',
    ACKNOWLEDGED: 'Acknowledged'
  }),

  NOTIFICATION_STATE: Object.freeze({
    NONE: 'NONE',
    MGR_ALERT_SENT: 'MGR_ALERT_SENT',
    MGR_FOLLOWUP_SENT: 'MGR_FOLLOWUP_SENT',
    LEADERSHIP_ESCALATED: 'LEADERSHIP_ESCALATED'
  }),

  DELIVERY_MODE: Object.freeze({
    MOCK_TEST_LOGGED: 'MOCK_TEST_LOGGED',
    SENT: 'SENT',
    SUPPRESSED: 'SUPPRESSED',
    FAILED: 'FAILED'
  }),

  WORKDAYS_MODE: Object.freeze({
    MON_FRI: 'MON_FRI',
    MON_SAT: 'MON_SAT'
  }),

  RECURRENCE_ANCHOR_MODE: Object.freeze({
    FROM_COMPLETION: 'FROM_COMPLETION',
    FIXED_SCHEDULE: 'FIXED_SCHEDULE'
  }),

  COLORS: Object.freeze({
    PRIMARY_NAVY: '#1B365D',
    SECONDARY_SLATE: '#2C5282',
    ACCENT_TEAL: '#0D9488',
    HEADER_TEXT: '#FFFFFF',
    SUBHEADER_BG: '#EDF2F7',
    BORDER: '#CBD5E1',
    ZEBRA_ALT: '#F8FAFC',
    STAGING_BG: '#EFF6FF',
    GREEN_BG: '#DCFCE7',
    GREEN_FG: '#166534',
    YELLOW_BG: '#FEF9C3',
    YELLOW_FG: '#854D0E',
    RED_BG: '#FEE2E2',
    RED_FG: '#991B1B',
    GRAY_BG: '#F1F5F9',
    GRAY_FG: '#475569'
  }),

  PROP_KEYS: Object.freeze({
    SYSTEM_INITIALIZED: 'OPSPILOT_SYSTEM_INITIALIZED',
    ADMIN_EMAILS: 'OPSPILOT_ADMIN_EMAILS',
    DRIVE_ROOT_FOLDER_ID: 'OPSPILOT_DRIVE_ROOT_FOLDER_ID',
    DRIVE_PROOFS_FOLDER_ID: 'OPSPILOT_DRIVE_PROOFS_FOLDER_ID',
    DRIVE_DOCS_FOLDER_ID: 'OPSPILOT_DRIVE_DOCS_FOLDER_ID',
    DRIVE_EXPORTS_FOLDER_ID: 'OPSPILOT_DRIVE_EXPORTS_FOLDER_ID',
    WEB_APP_URL: 'OPSPILOT_WEB_APP_URL',
    LAST_HEALTH_ALERT_DATE: 'OPSPILOT_LAST_HEALTH_ALERT_DATE',
    SEQ_COMPLETION: 'OPSPILOT_SEQ_COMPLETION',
    SEQ_ESCALATION: 'OPSPILOT_SEQ_ESCALATION',
    SEQ_AUDIT: 'OPSPILOT_SEQ_AUDIT',
    SEQ_TASK: 'OPSPILOT_SEQ_TASK'
  }),

  /**
   * Rows 5..30 in System Settings sheet (26 configurable parameters).
   * TEST_MODE defaults to TRUE and uses safe dummy recipients.
   */
  DEFAULT_SETTINGS: Object.freeze([
    ['TIMEZONE', 'Asia/Kolkata', 'System reference timezone (fixed IST)', 'General'],
    ['ORG_NAME', 'Allo Innoware', 'Organization display name', 'General'],
    ['WORKING_DAYS', '1,2,3,4,5', 'Working ISO weekdays (1=Mon..7=Sun). e.g. 1,2,3,4,5 or 1,2,3,4,5,6', 'Recurrence'],
    ['HOLIDAY_DATES', '', 'Comma-separated YYYY-MM-DD non-working holiday dates', 'Recurrence'],
    ['RECURRENCE_ANCHOR_MODE', 'FROM_COMPLETION', 'FROM_COMPLETION or FIXED_SCHEDULE for next cycle date anchor', 'Recurrence'],
    ['PORTAL_ROLL_TO_WORKING_DAY', 'FALSE', 'TRUE rolls portal due dates off weekends/holidays', 'Recurrence'],
    ['DEFAULT_DAILY_DUE_HOUR', '18', 'Daily task cutoff hour (0-23, IST)', 'SLA'],
    ['DEFAULT_DAILY_DUE_MINUTE', '0', 'Daily task cutoff minute (0-59, IST)', 'SLA'],
    ['PORTAL_DUE_HOUR', '18', 'Portal task cutoff hour (0-23, IST)', 'SLA'],
    ['PENDING_GRACE_MINUTES', '0', 'Minutes after deadline before marking Overdue', 'SLA'],
    ['MGR_FIRST_ALERT_HOURS', '0', 'Hours after deadline (same day) for 1st Manager alert', 'Notifications'],
    ['MGR_FOLLOWUP_HOURS', '24', 'Hours unresolved after deadline for Manager follow-up', 'Notifications'],
    ['LEADERSHIP_ESCALATION_HOURS', '48', 'Hours unresolved after deadline to escalate to Leadership', 'Escalation'],
    ['MGR_ACK_ESCALATION_HOURS', '24', 'Hours missing Manager acknowledgement after 1st alert to escalate', 'Escalation'],
    ['DEFAULT_MANAGER_EMAIL', 'manager@opspilot360.test.local', 'Fallback Manager email (replace before production)', 'Contacts'],
    ['MANAGER_EMAILS', 'manager@opspilot360.test.local', 'Global Manager emails (replace before production)', 'Contacts'],
    ['LEADERSHIP_EMAILS', 'leadership@opspilot360.test.local', 'Leadership escalation emails (replace before production)', 'Contacts'],
    ['ADMIN_ALERT_EMAILS', 'admin@opspilot360.test.local', 'Admin trigger-health emails (replace before production)', 'Contacts'],
    ['DRIVE_ROOT_FOLDER_ID', '', 'Google Drive folder ID for proofs & exports (auto-created)', 'Drive'],
    ['WEB_APP_URL', '', 'Deployed Apps Script Web App URL for portal navigation', 'Deployment'],
    ['TEST_MODE', 'TRUE', 'TRUE enables mock notification log & simulated clock (safe default)', 'Testing'],
    ['SIMULATED_NOW_ISO', '', 'Optional IST timestamp when TEST_MODE=TRUE (YYYY-MM-DDTHH:mm:ss+05:30)', 'Testing'],
    ['TEST_EMAIL_RECIPIENT', '', 'Optional sandbox email address (used ONLY if ALLOW_REAL_TEST_EMAILS=TRUE)', 'Testing'],
    ['ALLOW_REAL_TEST_EMAILS', 'FALSE', 'FALSE guarantees zero real emails are ever sent during testing', 'Testing'],
    ['TRIGGER_HEARTBEAT_LAST', '', 'Last successful scheduled automation timestamp (IST)', 'Health'],
    ['TRIGGER_HEALTH_MAX_GAP_HOURS', '2', 'Max hours before trigger health monitor flags stale trigger', 'Health'],
    ['HEALTH_MIN_MAIL_QUOTA', '20', 'Minimum daily MailApp quota threshold for health check', 'Health'],
    ['EMAIL_SENDING_ENABLED', 'TRUE', 'Master switch to enable/pause production email delivery', 'Notifications']
  ])
});

/**
 * 0-based column indices (1-based sheet column = index + 1) across all sheets.
 */
const SCHEMA = Object.freeze({
  SETTINGS_START_ROW: 5,
  SETTINGS_END_ROW: 33, // accommodates 28 default keys + room for custom keys before row 35 clock
  SETTINGS_CLOCK_ROW: 35,
  SETTINGS_KV_COLS: Object.freeze({ KEY: 0, VALUE: 1, DESCRIPTION: 2, CATEGORY: 3 }),
  USERS_START_ROW: 5,
  USERS_COLS: Object.freeze({ EMAIL: 5, NAME: 6, ROLE: 7, MANAGER_EMAIL: 8, ACTIVE: 9 }), // F:J

  TASK_MASTER_HEADER_ROW: 4,
  TASK_MASTER_START_ROW: 5,
  TASK_COLS: Object.freeze({
    TASK_ID: 0,
    TASK_NAME: 1,
    CATEGORY: 2,
    PRIORITY: 3,
    EMPLOYEE_NAME: 4,
    EMPLOYEE_EMAIL: 5,
    MANAGER_EMAIL: 6,
    FREQUENCY_TYPE: 7,
    FREQUENCY_DAYS: 8,
    DUE_TIME: 9,
    REQUIRES_TICKET_ID: 10,
    REQUIRES_PROOF: 11,
    ACTIVE: 12,
    CURRENT_CYCLE_ID: 13,
    CYCLE_NUMBER: 14,
    CYCLE_START_DATE: 15,
    CURRENT_DUE_AT: 16,
    CURRENT_STATUS: 17,
    LAST_COMPLETED_AT: 18,
    LAST_COMPLETED_BY: 19,
    LAST_PROOF_REF: 20,
    LAST_VERIFICATION_STATUS: 21,
    NOTIFICATION_STATE: 22,
    SOP_NOTES: 23,
    CREATED_AT: 24,
    UPDATED_AT: 25,
    UPDATED_BY: 26
  }),

  COMPLETION_HEADER_ROW: 4,
  COMPLETION_START_ROW: 5,
  COMPLETION_COLS: Object.freeze({
    COMPLETION_ID: 0,
    TASK_ID: 1,
    TASK_NAME: 2,
    PRIORITY: 3,
    CYCLE_ID: 4,
    CYCLE_NUMBER: 5,
    EMPLOYEE_NAME: 6,
    EMPLOYEE_EMAIL: 7,
    DUE_AT: 8,
    COMPLETED_AT: 9,
    TIMELINESS: 10,
    DELAY_HOURS: 11,
    TICKET_ID: 12,
    WHATSAPP_SHARED: 13,
    PROOF_REF: 14,
    EMPLOYEE_REMARKS: 15,
    DRIVE_FILE_URL: 16,
    SUBMISSION_CHANNEL: 17,
    RECORDED_BY: 18,
    SUBMISSION_TOKEN: 19,
    IDEMPOTENCY_KEY: 20,
    VERIFICATION_STATUS: 21,
    VERIFIED_BY: 22,
    VERIFIED_AT: 23,
    MANAGER_REMARKS: 24
  }),

  ESCALATION_HEADER_ROW: 4,
  ESCALATION_START_ROW: 5,
  ESCALATION_COLS: Object.freeze({
    ESCALATION_ID: 0,
    TASK_ID: 1,
    TASK_NAME: 2,
    PRIORITY: 3,
    CYCLE_ID: 4,
    EMPLOYEE_NAME: 5,
    EMPLOYEE_EMAIL: 6,
    MANAGER_EMAIL: 7,
    DUE_AT: 8,
    DETECTED_AT: 9,
    ISSUE_STATUS: 10,
    OVERDUE_HOURS: 11,
    FIRST_ALERT_AT: 12,
    FOLLOWUP_24H_AT: 13,
    LEADERSHIP_ESC_AT: 14,
    ESCALATION_REASON: 15,
    MGR_ACK_STATUS: 16,
    MGR_ACK_BY: 17,
    MGR_ACK_AT: 18,
    MGR_COMMENTS: 19,
    ACTION_TAKEN: 20,
    RESOLVED_AT: 21,
    RESOLUTION_NOTE: 22,
    DELIVERY_MODE: 23,
    NOTIFIED_RECIPIENTS: 24,
    NOTIFICATION_KEYS: 25
  }),

  AUDIT_HEADER_ROW: 4,
  AUDIT_START_ROW: 5,
  AUDIT_COLS: Object.freeze({
    AUDIT_ID: 0,
    TIMESTAMP: 1,
    ACTOR_EMAIL: 2,
    ACTOR_ROLE: 3,
    ACTION_TYPE: 4,
    TARGET_ENTITY: 5,
    OUTCOME: 6,
    DETAILS: 7,
    ENVIRONMENT: 8
  })
});
