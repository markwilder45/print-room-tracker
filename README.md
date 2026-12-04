# Print Room Tracker

Floor log, volume dashboard, time study and staffing forecast for the print department
(posters, vinyl/decals, canvas, wrapping paper singles and bulk, ribbons, ScanCafe photo prints).

- **Page:** `index.html`, served by GitHub Pages.
- **Data:** a Google Sheet. `apps-script/Code.gs` runs inside the sheet and saves every entry as a row
  on the `Entries` tab and the setup (products, steps, hourly targets, people, printers) on the `Config` tab.

## How it fits together

1. People open the GitHub Pages link and enter the team passcode once per device.
2. Timers and entries are sent to the sheet's Apps Script web app, which checks the passcode and writes the row.
3. Every open copy of the page checks the sheet for changes every 20 seconds.

The page is public, but it shows nothing and saves nothing without the passcode. The passcode lives only
in the copy of `Code.gs` inside the Google Sheet. The copy in this repo says `CHANGE-ME` on purpose.

## Changing the passcode

1. Open the sheet → Extensions → Apps Script.
2. Edit the `PASSCODE` line and save.
3. Deploy → Manage deployments → edit (pencil) → Version: New version → Deploy.
   The web app URL stays the same.

## Updating the script

When a new `Code.gs` comes along, paste it over the old one in Extensions → Apps Script, put your passcode
back on the `PASSCODE` line, save, then Deploy → Manage deployments → edit (pencil) → Version: New version → Deploy.
The web app URL stays the same.

## Emailed forecast reports

The Forecast tab's **Email report** button sends the forecast shown on screen to the addresses on Setup →
Forecast email list. The sheet's script sends it with Gmail from the Google account that owns the sheet, so
replies go to that account. Recipients always come from the saved list, never from the page.

- Limits: 25 recipients per report and 20 reports a day. A personal Gmail account can send to about 100
  recipients a day through scripts in total.
- Every report sent is logged on the sheet's `Reports` tab.
- After pasting a script version that adds email, run `authorizeEmail` once from the Apps Script editor and
  approve the "send email as you" permission, then deploy a new version.

## Yesterday's results and productivity

The Forecast tab's Day view starts with Yesterday's results. The tech types each person's hours worked from the
timeclock; everything else comes from the floor log for that date.

- **Earned hours:** for each hands-on step, units completed ÷ that step's target rate in Setup. Printer steps are
  left out. Maintenance and clean-up are credited at the time logged. Steps with no target earn nothing and are listed.
- **Productivity:** earned hours ÷ hours worked, per tech and for the department. The goal (95% by default) is set
  on Setup. Targets are the standard, so only managers should change them or use "Use actual".
- **Planned vs finished:** each day report stores its planned units on the `Reports` tab (`reportDate`, `plan`),
  and the next day's results compare finished units against them. Needs script version 5.

## Orders and carry-over

- **Orders:** the finishing step (Pack & ship, or Package) asks for units and orders side by side; orders starts at 1.
  Stored in the `orders` column (script version 6).
- **Carry-over:** for each product, units started at the first step minus units shipped, carried day to day from the
  "Count carry-over from" date on Setup. The morning report lists products with open units and needs a short note for
  each before it sends. Units that aren't really pending can be cleared with a reason: "Shipped, but not logged" counts
  them as shipped; "Misprint or scrap" and "Entered by mistake" just remove them. Clears are rows on `Entries` with
  stepId `_shipped`, `_scrap` or `_error` and kind `adjust`; deleting one from the Day log undoes it.
- **Work in progress:** carry-over follows units step by step (printer steps aren't logged, so they're skipped), so the
  report shows where open units are waiting and the hours to finish them. The day forecast adds those remaining steps
  to today's labor hours, labelled "carried over". Planned units are new work only. Started vs shipped per product is
  in the report (script version 8).
- **Planned work not started stays planned:** on the Day view, today's planned units fill in once when the boxes are empty. For a
  product ShipStation doesn't cover (bulk wrapping paper, for example), last report's planned units minus the units logged at
  its first step carry into today, labelled "includes work planned <date>, not started", with their oldest order date (saved with
  each report's plan from script version 20). ShipStation products fill from their orders nobody has started.
- **Output vs target:** the work finished at target pace divided by hours worked, with units done vs expected per step.
- **Rates:** the forecast uses each step's Setup target; the measured pace is only used for a step with no target.
- **Orders-per-hour targets:** on Setup, a product's finishing step can set "Target counts" to Orders. Its target is
  then orders per hour; the forecast uses planned orders (typed, or estimated from units at the product's usual units
  per order), and output vs target and the time study measure that step in orders.
- **Printer groups:** on Setup, each product with a printer step lists the printers it can be printed on (none = any).
  The forecast and the emailed report show printer load for each group against that group's hours per day, and flag
  the group that's over capacity (script version 7 for the email table).
- The forecast now uses the planned units at every step (the old learned step ratios are off).

## ShipStation import (script version 11; 12 reads orders store by store)

The sheet's script reads ShipStation each morning at 6 AM (read only, API v1) and keeps the result on the `ShipStation` tab:
orders awaiting shipment by product, store and oldest order date, plus the last 5 days of shipments.

- **Key:** the API key and secret live only in the script's Project Settings → Script Properties as `SHIPSTATION_KEY` and
  `SHIPSTATION_SECRET`, never in this repo or the page. After pasting version 11, run `installShipStationSchedule` once from the
  editor and approve the permissions; it imports right away and sets the daily run.
- **Sorting items:** SKUs starting W, K-W or BUN- are wrapping paper singles (units = rolls, so "(3 Rolls)" counts 3), R is
  ribbons, B is bows. Other items go by name: poster, canvas, decal/wallpaper/vinyl. Pool supplies are skipped. Anything else is
  listed as not counted on the Forecast tab, where a product can be picked for it (saved as `ssSkus` in the setup).
- **Stores:** Setup → ShipStation stores shows each store's awaiting orders and maps it to a distributor or ignores it (Two Guys Print Shop is ignored by default). Ignored stores are never read. Awaiting orders more than 45 days old are left out as never-closed orders.
- **Forecast:** Waiting in ShipStation shows orders, units, units already started (carry-over) and new units. Fill planned units
  copies the new units, orders and oldest order date into Planned units (done automatically on the Day view when they're empty).
  Email orders are added on top by hand.
- **Shipped check:** Yesterday's results show units / orders ShipStation shipped next to Pack & ship, flagged when ShipStation shipped more.
  Only shipments with a ShipStation label are counted.

## Order picking (script version 13)

- **Prep/Queue:** the tech ticks the ShipStation orders being queued (search, or "Tick all shown"). Units and distributors fill in from
  the orders; email and other orders are added to the units by hand. Picks are saved on the entry in the `picks` column as
  `{"orderNumber": units}`, and the Day log lists the order numbers.
- **Pack & ship:** started orders are listed first; ticking fills units and orders. Ticking is optional: an order also closes when
  the next import shows its ShipStation label.
- **Running timers:** "Pick orders" / "Change" on the timer card edits the picks while the timer runs.
- **Carry-over:** a picked order is started until it's packed or labelled, so ShipStation's "Already started" is exact. Picked orders
  that are labelled without a Pack & ship pick are taken out of carry-over that day. The report lists orders started 2+ days ago and
  still not shipped.
- **Imports** run hourly from 6 AM through 5 PM once `installShipStationSchedule` has been run again.
- **Carry-over start time:** Setup's carry-over date can carry a start time (`carryStartAt`); entries before it that day aren't carried.

## Auto entries for unlogged shipments (script version 19)

When ShipStation shows an order labelled on a past day (from the carry-over start date, never today) and no one logged it at that
product's finishing step (Pack & ship, or Package for ribbons and bows), the import adds one entry per product and day: employee
"ShipStation (auto)", no time (0 minutes), the missing units and orders, the order numbers ticked and listed in the note. Units logged
by hand that day without order ticks count against it first. Its id is `ss-auto-<date>-<product>`, so it's made once, and deleting it
keeps it deleted. Its units count as shipped and toward the department's output vs target, but it isn't a tech and has no hours.

## Hours worked from the timeclock (script version 18)

The Forecast tab's **Pull hours from timeclock** button runs the HR timesheet query (the same one the v2 pipeline uses for
RAW Hours) for the Yesterday's results date and fills each tech's Worked hours: Location = Print only, break rows left out, split
night shifts counted on the day they started. Typed numbers can still override.

- The database login lives only in the script's Script Properties: `DB_HOST` (port optional, or `DB_PORT`; 3306 if not given),
  `DB_NAME`, `DB_USER`, `DB_PASSWORD`. A full `DB_URL` (`jdbc:mysql://HOST:3306/DATABASE`) can stand in for host and name. Run `testPullHours` once from the editor to approve the connection and check yesterday's hours.
- The date is passed to the query as a bound parameter, never pasted into the SQL.

## Raw data

The `Entries` tab has one row per task: date, start, end (epoch ms plus readable times), minutes, employee,
product, step, labor or printer time, units, distributor, printer and note. `minutes` is worked time:
the span from start to end minus `pausedMs` (time the timer sat paused). `pausedAt` is filled in only while a timer is paused. Deleted entries stay as rows
with `deleted = TRUE` so every device can sync the deletion. Don't edit the `id` or `updatedAt` columns by hand.
