# Personal Expense Entry + Personal Expense Statistic: setup

Two apps that share one sign-in and one Excel file (**PA Working File.xlsx** in your OneDrive):

| App | Address | What it does |
|---|---|---|
| **Personal Expense Entry** | `https://yeungleslie.github.io/expenses/` | Add expenses (type, scan or attach a receipt). **Entries** tab: change or delete past entries. |
| **Personal Expense Statistic** | `https://yeungleslie.github.io/expenses/stats/` | Month total, today, yesterday, year to date, monthly average, top 10 this month, top 10 this year, monthly chart. Locked with Face ID. Read-only. |

Both work on the iPhone (added to the home screen) and in a computer browser.

---

## 1. Upload the files to GitHub (replaces the old single app)

1. Unzip **Expense-apps.zip** on your computer. You get these files and one folder:
   `index.html`, `common.js`, `common.css`, `sw.js`, `manifest.webmanifest`, `icon-192.png`,
   `icon-512.png`, `SETUP.md`, and the folder **`stats`** (with `index.html`, `sw.js`,
   `manifest.webmanifest`, `icon-192.png`, `icon-512.png`).
2. Open **github.com/yeungleslie/expenses** → **Add file → Upload files**.
3. Drag in **all the files and the `stats` folder together** (select everything inside the unzipped
   folder and drag). GitHub keeps the folder. Use Chrome or Edge if your browser won't take a folder.
4. Click **Commit changes**. Check the file list now shows a `stats` folder.

## 2. Allow the Statistic app to sign in (one extra address at Microsoft)

1. Go to **portal.azure.com** (sign in with yeungleslie@gmail.com) → **App registrations** → **Expenses**.
2. Left menu: **Authentication**. Under **Single-page application**, click **Add URI**.
3. Enter exactly `https://yeungleslie.github.io/expenses/stats/` (with the `/` at the end) and click **Save**.
   The existing address `https://yeungleslie.github.io/expenses/` stays as it is.

## 3. Install both on your iPhone

For **each** address in the table above:
1. Open it in **Safari** → **Share** → **Add to Home Screen** → **Add**.
   (iPhone shortens long names under the icon; you can type a shorter name, e.g. "Expense Entry" /
   "Expense Stats", before tapping Add.)
2. Open it **from the new home-screen icon**, paste your **Application (client) ID**, tap **Save**,
   then **Sign in with Microsoft** (yeungleslie@gmail.com). Each home-screen app asks once.

The Entry app has the green icon with a **+**; the Statistic app has the dark blue icon with a chart.
Remove the old "Expenses" icon if it's still there (press and hold → Remove App → Delete).

## 4. Face ID on the Statistic app

- The first time, tap **Turn on Face ID**. The iPhone creates a passkey for this app (you may see a
  "Save a passkey for yeungleslie.github.io?" message: tap **Continue**). It's kept in your iCloud Keychain.
- After that, Face ID (or your iPhone passcode) is needed **every time you open the app**, and again if
  you leave it for more than a minute. The figures are hidden as soon as you switch away, so they don't
  show in the app switcher. **Lock** in the header locks it straight away.
- On a computer, the browser uses that computer's own unlock (Touch ID, Windows Hello or its password).
  If the computer has none, you can choose to use it without a lock there.
- **Can't unlock?** Tap **Can't unlock? Sign out, then sign in again**. After signing in to Microsoft
  again you set up a new Face ID lock, so only someone with your Microsoft password can reset it.
- The lock protects what's on screen. Your data itself stays in your OneDrive, behind your Microsoft sign-in.

---

## Personal Expense Entry

**Add tab** (as before, ending at Remark / Unusual expense)
- Scan or attach a receipt (photo, screenshot or PDF; English, Traditional and Simplified Chinese), or type.
- Type and Sub-Type are filled in from your past entries; check the orange fields.
- After **Add expense**: the row is written to the month's sheet (e.g. `2026-12`), the sheet is sorted by
  Expense No, and a pop-up confirms what was saved, the row and the Expense No.
- No signal: the expense waits on the phone and is added automatically when you're back online.

**Entries tab**
- ‹ › to change month, **Search** by description, type, remark or amount. Newest first.
- Tap an entry to **change** it: currency, amount, description, type, sub-type, date, Angel, remark,
  unusual expense. Only those cells are rewritten; Receipt (D), Verified? (F) and the formulas in
  E, G and I are left as they are.
  - New date in the same month: it gets a new Expense No for that day and the sheet is re-sorted.
  - New date in another month: it is added to that month's sheet and removed from this one.
- **Delete this expense** asks you to confirm, then removes the entry's cells A–O and moves the
  rows below up one. This can't be undone from the app (Excel's version history can restore the file).

## Personal Expense Statistic (all in HKD)

- **Summary**: this month's total and number of entries, Today, Yesterday, Year to date, and the
  Monthly average (January up to last month).
- **Top 10 expenses this month** and **Top 10 expenses this year** (this month included), ranked by
  Amount (HKD). The paid amount is shown too when it wasn't HKD.
  - The yearly list uses months that have their own sheet (currently Sep–Dec 2026). January–August
    only exist as monthly totals in the `2026` sheet, so their individual expenses can't be ranked.
- **Monthly spending** chart: last 12 months, from the "Total Expense" row of the yearly sheet; this
  month is live. Tap a point for the exact amount; **Show as table** lists them all.
- **↻ Refresh** reloads everything. It also refreshes by itself when you come back to the app, so
  expenses added in the Entry app show up.

## Good to know

- **New month**: create its sheet (e.g. `2027-01`) and `2027-01 - Summary` in Excel as you do now.
- **New year**: the Statistic app reads the yearly sheet named after the year (e.g. `2027`) for totals.
- **Quick-pick buttons** (Bus + MTR, Lunch, …) are in `index.html`, line starting `const QUICK =`.
- **Costs**: none. GitHub Pages, the Microsoft app registration and reading/writing your own OneDrive
  file are free.
