# TranslatorWeb • Worklog
Use a dedicated Supabase project, separate from DCC. Only the static app belongs on GitHub Pages. Never commit credentials, exports or backups.

1. Run supabase/setup.sql once. Disable public signups, create a confirmed password user in Authentication and provision its UUID with the commented INSERT. Use the same verified email for Google. Only provisioned accounts can read and update their own report.
2. Deploy translator-login from supabase/functions with JWT verification off for this pre-login endpoint. Keep privileged keys in the function environment only.
3. Enable Google in Supabase Auth with the project's callback URL registered in Google OAuth. Set the Site URL and allowed redirect to https://ireneezheng.github.io/translatorwebrecords/
4. Set config.js to the project URL and browser publishable key. Enable Pages from account / (root). Verify both login methods, sign-out and save/reload before migrating.
5. In the original browser use Data → Download backup. After signing in here use Data → Restore from backup. Restore replaces this account's records and approval counts. Existing local records are never uploaded automatically.

Select Weekly, Monthly or Yearly and choose PowerPoint. Every deck starts with the original cover followed by a summary with editable charts. Detailed tables are separated by category. The inclusive date range filters the data without printing a range header. Dates use DD-MM-YYYY. Month-only entries are counted for full months only.
Enter dates as DD-MM-YYYY. Stored dates use ISO format to preserve older backups.

For selections within one Sunday-to-Saturday week the Summary slide shows all four categories, compares earlier weeks and highlights the selected week. Later slots show zero. W1 starts on the first Sunday. W5 appears only for months with five Sundays. The starting Sunday determines the month even across New Year. Calendar reports retain their selected dates. Detail tables use the selected dates only. The optional December 2026 sample grouping applies the supplied reporting cutoffs and sample approval counts if manual approval totals are missing.

Weekly slides average the weeks shown through the highlighted week. Later placeholders are excluded. Other translation charts average periods with logged work. Document Approvals and Document Creation stay visible even when empty.

Three month-only Document Creation imports from the December template use reporting dates in December W1. Entering an exact date overrides the assignment.

Full calendar months use the section 13 format. Summary charts compare months in the same year through the selected month. Details cover that month only. Notes and Others are optional fields for each export.

Auto Detect uses Weekly for 1-7 days, Monthly for 8-31 days and Yearly for one full calendar year. Choose a format manually for other ranges. The selected dates always govern the tables. For long weekly exports, the charts focus on the last reporting month.

Excel exports the chosen calendar year from all saved entries, independently of the active view. Use the Excel button and choose a year. Summary uses editable charts and formulas. The annual workbook keeps the four category sheets, with totals at the end. Month-only dates display their month and year.
