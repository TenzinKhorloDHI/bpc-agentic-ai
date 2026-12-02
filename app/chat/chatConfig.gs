/**
 * POIMS chatbot ("Ask POIMS"): configuration. The only file you edit when moving between dev and production.
 *
 * The chatbot uses Claude (Anthropic API). The API key is NOT stored here. Put it in
 * Project Settings -> Script properties:
 *   ANTHROPIC_API_KEY        required
 *   CLAUDE_MODEL             optional: overrides CHAT_MODEL below without editing code
 *   CLAUDE_FALLBACK_MODELS   optional: comma-separated models to try if the main one is overloaded or unavailable
 *
 * The chatbot is read-only. Claude never sees user/staff data; it calls the tools in chatTools.gs, which return
 * aggregated figures from the sheets below. Exceptions: check_categories sends each checked trip's Detail Remarks, and
 * outage_notifications sends the area and reason text of published outage notices (already public).
 * The deploy account needs view access to every sheet listed here and to each division's trip sheet listed in DivDatabaseID.
 */
const CHAT_ENV = 'prod';

const CHAT_SHEETS = {
  dev: {
    overall:   'DEV_OVERALL_SHEET_ID', // Overall Tripping Database
    customers: 'DEV_CUSTOMERS_SHEET_ID', // MonthWiseCustomer
    causes:    'DEV_CAUSES_SHEET_ID', // Causes list (the outage form's dropdown source)
    feeders:   'DEV_FEEDERS_SHEET_ID', // Feeder and Tripping point Data (one tab per division)
    notices:   'DEV_NOTICES_SHEET_ID'  // Notification Database
  },
  prod: {
    overall:   'PROD_OVERALL_SHEET_ID',
    customers: 'PROD_CUSTOMERS_SHEET_ID',
    causes:    'PROD_CAUSES_SHEET_ID',
    feeders:   'PROD_FEEDERS_SHEET_ID',
    notices:   'PROD_NOTICES_SHEET_ID'
  }
};
// Each sheet is read only when a question needs it (see chatTools.gs, section 1).
const CHAT_OVERALL_TAB     = 'Overall';
const CHAT_CUSTOMER_TAB    = 'CustomerMonthly';
const CHAT_FEEDER_CUST_TAB = 'MonthlyFeederCustomerServed'; // in the customers sheet: customers per feeder per month
const CHAT_CAUSE_TAB       = 'cause_impact';      // A: outage type, B: root cause (used by check_categories)
const CHAT_NOTICE_TAB      = 'NotificationDB';    // in the notices sheet
const CHAT_DIVDB_TAB       = 'DivDatabaseID';     // in the overall sheet: each division's trip sheet ID (A division, B ID, C range)
const CHAT_DIV_TRIP_TAB    = 'Both';              // in each division's trip sheet: ESD and TD trips together, A:AH

const CHAT_MODEL           = 'claude-haiku-5-5';  // fast, low cost. 'claude-opus-5-5' for harder questions
const CHAT_FALLBACK_MODELS = ['claude-sonnet-5-5'];  // tried if the main model is overloaded (429/529/5xx), unavailable (404) or declines
const CHAT_EFFORT          = 'medium';    // low | medium | high: how much Claude reasons per answer

const CHAT_MAX_TOOL_ROUNDS = 6;           // tool calls per question before giving up
const CHAT_MAX_HISTORY     = 12;          // past messages sent with each question
const CHAT_MAX_INPUT_CHARS = 1000;
const CHAT_MAX_TOKENS      = 16000;       // per Claude response
const CHAT_CACHE_MINUTES   = 10;          // each sheet's data is cached between questions
const CHAT_AUTO_CHARTS     = true;        // add a chart when Claude answers a trend/ranking/forecast without one
