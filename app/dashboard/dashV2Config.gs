/**
 * POIMS Dashboard v2: configuration. This is the ONLY file you edit when moving between your dev copy and BPC production.
 *
 *   DASH2_ENV = 'dev'   -> reads your own converted copies
 *   DASH2_ENV = 'prod'  -> reads the BPC production sheets
 *
 * The dashboard is read-only. It never writes to any sheet and never reads the Users or Sessions tabs.
 */
const DASH2_ENV = 'prod';

const DASH2_SHEETS = {
  dev: {
    overall:   'DEV_OVERALL_SHEET_ID', // Overall Tripping Database
    customers: 'DEV_CUSTOMERS_SHEET_ID'  // MonthWiseCustomer
  },
  prod: {
    overall:   'PROD_OVERALL_SHEET_ID', // Overall Tripping Database -New (BPC)
    customers: 'PROD_CUSTOMERS_SHEET_ID'  // Customer monthly (BPC)
  }
};

const DASH2_OVERALL_TAB  = 'Overall';          // columns A to M, headers in row 1
const DASH2_CUSTOMER_TAB = 'CustomerMonthly';  // Record ID, Division, Period, Total Customer
