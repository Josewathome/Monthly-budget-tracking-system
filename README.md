# Monthly Budget Tracker

**Know where every shilling goes, month by month.**

A free, open-source budget tracker that runs on **your own Google Sheet**. You get a phone-friendly web app with a live dashboard, budgets that carry over, an "extra cash" safety net for overspending, and phone alerts. There's no subscription, no ads, and nobody else's server holds your data.

![Dashboard](docs/screenshots/dashboard.png)

🎬 **Watch the 90-second intro:** [docs/intro-video.mp4](docs/intro-video.mp4)

---

## Why I built it

It's the 25th of the month. Where did the salary go?

- **Spreadsheets** get messy. Formulas break, and nobody keeps them up after week two.
- **Budget apps** cost money every month, and your financial data lives on someone else's servers.
- **You find out too late.** Overspending only shows up at month end.

So I built something simple, free and honest about money: give every shilling a job, see what's left at any moment, and fix mistakes in one tap.

---

## What it does

| | |
|---|---|
| **Dashboard** | Left to spend this month, how much you can spend per day, where the money went (Core / Flexible / Savings), and a 50/30/20-style rule check. |
| **Budgets that carry over** | Money left in a budget stays there next month. Overspending carries over as a negative amount. You can switch this off. |
| **Extra cash** | Income you haven't given to any budget. It covers overspending automatically, and you can move leftovers into it. |
| **Savings pots** | Track deposits and withdrawals. A pot can never go below zero. |
| **The right month, always** | Every change lands in the month you're viewing. Change October's budget and September stays exactly as it was. |
| **Fix mistakes** | Typed 20,000 instead of 2,000? Fix it or undo it in one tap, and everything recalculates. |
| **History with filters** | Search by name, note or amount. Filter by budget, type, date range and amount, then sort. Totals update as you filter. |
| **Phone alerts** | Email or push notifications (via the free [ntfy](https://ntfy.sh) app) when a budget goes over, plus an optional evening reminder and a monthly summary. |
| **Any currency** | KSh, ₦, R, $, €, or anything else. |
| **Light and dark mode** | Plus a built-in Help page where every topic has a **Show me** button that takes you to the control. |

| Overspending is covered | Move leftovers | Fix a mistake |
|---|---|---|
| ![Alerts](docs/screenshots/alerts.png) | ![Move money](docs/screenshots/move-money.png) | <img src="docs/screenshots/phone-fix-it.png" width="220"> |

---

## Set it up (about 5 minutes)

You need a Google account. Nothing to install.

### 1. Create the sheet
1. Go to [sheets.new](https://sheets.new) to create a blank Google Sheet, and name it something like **Budget**.
2. Leave sharing set to **Restricted**. Only you need access.

### 2. Add the code
1. In the sheet, open **Extensions → Apps Script**.
2. Open the file called `Code.gs`, select everything in it, delete it, and paste in the contents of [`Code.gs`](Code.gs) from this repository.
3. Click **+** next to *Files* → **HTML**, and name it exactly **`Index`**. Apps Script adds `.html` itself.
4. Select everything in the new file, delete it, and paste in the contents of [`Index.html`](Index.html).
5. Press **Ctrl+S** (or **⌘+S** on a Mac) to save.

> Paste the code. Don't type it: the editor adds brackets automatically, which corrupts code that's typed in.

### 3. Run setup once
1. At the top of the editor, choose **`setup`** in the function list and click **Run**.
2. Google asks you to authorise the script. Choose your account. If you see *"Google hasn't verified this app"*, click **Advanced → Go to (project name)**. It's your own script running in your own account. Review the permissions and click **Allow**.
3. The execution log should end with **"Execution completed"**. Your sheet now has the tabs `Settings`, `Categories`, `Transactions`, `Budgets` and `MonthSettings`.

The permissions are for reading and writing this spreadsheet, sending you alert emails, contacting ntfy.sh for push notifications if you use them, and scheduling the optional reminders.

### 4. Publish it as a web app
1. Click **Deploy → New deployment**, click the gear icon, and choose **Web app**.
2. Set:
   - **Execute as:** *User accessing the web app*
   - **Who has access:** *Anyone with Google account*
3. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

These settings are safe. The app can only open the sheet for people the sheet is shared with, so anyone else who gets the link sees "permission denied".

### 5. Open it on your phone
1. Open the `/exec` link on your phone and sign in with the same Google account.
2. Add it to your home screen: in Chrome, **⋮ → Add to Home screen**; in Safari, **Share → Add to Home Screen**.

### 6. Make it yours
In the app, open **Budget** (gear icon):
1. **App settings → Currency label.** Type `KSh`, `₦`, `R`, `$`, `€` or anything you like, then **Save app settings**.
2. **Categories & monthly budgets.** Rename the sample categories, give each a monthly budget, then **Save categories**.
   - **Core** = needs (rent, utilities, food, transport)
   - **Flexible** = wants (eating out, shopping, fun)
   - **Savings** = pots (emergency fund, investments)
   - **Income** = where money comes from (salary, side income)
3. **Money plan.** Set your expected monthly income and pick a budget rule (50/30/20, 60/20/20, 70/20/10, 40/30/30, or custom), then **Save plan**.
4. **Phone alerts** (optional). Enter your email and/or an ntfy topic, select **Save alerts**, then **Send a test alert**.

Then log your salary with **+ Add → Income**. You're ready.

### Using it on more than one Google account
Share the sheet (**Share → Restricted**) with the other email as **Editor**. Each account opens the same `/exec` link and approves the permissions once.

---

## How to use it day to day

1. **Set your budgets** — Budget → Categories
2. **Log your income** — + Add → Income
3. **Log spending as it happens** — + Add → Expense
4. **Check your dashboard** — Home

Everything you do applies to the month shown at the top of the screen. Switch months with ‹ and ›.

| Change | Affects |
|---|---|
| Logging income, spending, savings or a money move | That month only |
| A budget amount | That month and every month after. Earlier months keep theirs. |
| Money plan (expected income, rule, carry-over, auto-cover) | That month and every month after |
| Remove a budget for one month | That month only |
| Renaming a category | Every month, so history stays together |
| Currency, theme, alerts, tracking start month | Every month |

The **?** button in the app opens a Help page that explains each feature and shows you where it is.

### How the money is counted

```
Available in a budget = monthly budget
                      + leftover carried from last month (or minus overspending)
                      + money moved in from extra cash or savings
                      − money moved out

Extra cash = income
           − money given to budgets
           − money put into savings
           + savings withdrawals not tied to a budget
           + leftovers you move in
           − overspending it covers
           (carries from month to month)
```

Money in all budgets plus extra cash always equals *income − savings deposits + savings withdrawals − spending*. Before release this was checked against an independent calculation over 30 months of simulated use, with 0 mismatches.

---

## Updating to a new version

1. Replace the contents of `Code.gs` and `Index.html` in Apps Script with the new versions, and save.
2. Run **`setup`** once. It only adds anything new, and never deletes your data.
3. Click **Deploy → Manage deployments → ✎ (edit) → Version: New version → Deploy**.

Your link stays the same.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| **"You need access"** on your phone | Your phone is signed in with an email the sheet isn't shared with. Share the sheet with that email as Editor. |
| **Changes don't show up** after pasting new code | You need a new deployment version: **Deploy → Manage deployments → ✎ → New version**. |
| **"Google hasn't verified this app"** | Normal for personal scripts. Click **Advanced → Go to (project)**, review, then **Allow**. |
| **The test alert says "Sent: email" but nothing arrives** | Check spam and mark the email as *Not spam*. |
| **Charts don't appear** | The chart library loads from the internet. Check your connection; your numbers are still correct. |
| **An old month shows "Not tracked yet"** | It's before your tracking start month. Change it in **Budget → App settings → Tracking starts from**. |

---

## Your data and privacy

- Everything is stored in **your** Google Sheet, in plain tabs you can read, export or back up.
- The app runs as the Google account that opens it, and only works for people the sheet is shared with.
- Alert emails go to the address you set. Push alerts go through ntfy.sh, so use a hard-to-guess topic name, because anyone who knows it can read those alerts.
- There's no analytics and no tracking. The only outside requests are Google Fonts, the Chart.js library (from cdnjs) and, if you turn it on, ntfy.

---

## Project files

| File | What it is |
|---|---|
| `Code.gs` | Server side (Google Apps Script): stores and validates data in the sheet, runs setup, sends alerts, schedules reminders. |
| `Index.html` | The whole web app: dashboard, forms, history, trends, settings and help. |
| `docs/` | Screenshots and the intro video. |

## Contributing

Issues and pull requests are welcome. Please describe what you changed, and check your change in both light and dark mode at phone and desktop sizes.

## License

[MIT](LICENSE): free to use, change and share.
