# Savings Jar

A simple savings tracker for iPhone. Log money you make and spend, see what you have, and save toward goals in their own jars. Entries are saved on your phone only.

- Home shows what you have now and the latest entries; other tools sit in the menu
- Start over: erase everything on the phone and begin from your current balance (Settings)
- Side jars, and monthly jars that empty on a day you pick
- Budgets, with a bar that fills up as you spend. A budget can fill itself from a category or from recurring spending
- All budgets on one page: what is left this month, the percentage spent in total and per budget, and earlier months
- Recurring expenses found by themselves in an uploaded card statement. Unclear ones are asked about once
- A list of purchases that aren't in any budget, to sort into one, and an "Everything else" budget that catches the rest
- Move one budget into another: purchases, repeats and automatic filling go along
- Suggested budgets by subject, with amounts based on what you usually spend
- Recurring income and expenses that log themselves
- Insights: on-device pattern analysis, plus an "Ask Claude" hand-off
- Card statement upload: reads the Excel file from Max on the phone, sorts purchases into categories and skips ones already logged
- Monthly Needs vs Wants report, exportable as a PDF (lib/ holds jsPDF and html2canvas, loaded only when you export)
