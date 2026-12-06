# AKASH PORTFOLIO — V9 SIP MANAGER

The existing portfolio dashboard remains available. A **SIP MANAGER V9** link is added to the dashboard and opens `sip-v9.html`.

## V9 features
- Create SIPs for existing or new investor names.
- Future start dates are supported; schedules are generated for up to two years.
- Daily, weekly, monthly, quarterly, half-yearly and yearly frequencies.
- Separate MF, NSE, BSE and bank/payment calendar selection.
- Weekend adjustment to the next weekday and manual verified holiday adjustment.
- Original SIP date and adjusted expected date are retained separately.
- Calendar-year coverage is explicitly registered by the operator. Until coverage is registered, instalments show **CALENDAR VERIFICATION REQUIRED**.
- Planned instalments do not count as invested. Record actual execution with actual date, amount and NAV/execution price to create units and a BUY entry.
- Duplicate execution is blocked.
- SIP data is stored in separate Google Sheets tabs; legacy Transactions and Snapshots are retained.

## Required Apps Script deployment
GitHub Pages hosts the interface only. The SIP API also needs the updated `Code.gs` deployed in the Google Apps Script project connected to your portfolio spreadsheet.

1. Open the Apps Script project currently used by the portfolio.
2. Replace its `Code.gs` with the repository's updated `Code.gs`. Keep your existing spreadsheet ID and secret token values; do not use placeholder values.
3. Save, then **Deploy → Manage deployments → Edit → New version → Deploy**. Keep the same Web App URL and access settings.
4. Open the portfolio dashboard and choose **SIP MANAGER V9**. Enter the same Web App URL and token already used by the portfolio.

The backend creates `SIP_Master`, `SIP_Installments`, `SIP_Holidays`, and `SIP_Calendar_Coverage` as needed. It does not clear the existing Transactions or Snapshots sheets.

## Holiday and NAV cautions
- Holiday lists must be entered from the applicable official source; the app does not claim to download or certify live official calendars.
- MF scheme holidays, exchange holidays and bank/payment holidays are distinct. Select the relevant calendar for each SIP.
- Calendar coverage is a user confirmation for a complete year, not independent verification by the app.
- Mutual-fund NAV depends on scheme rules, cut-off time and when funds are received. It is not automatically the next business day's NAV.
- ETF and stock purchases use actual exchange execution prices, not mutual-fund NAV.
- No SIP is automatically debited or executed.
