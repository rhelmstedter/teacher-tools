# Charger Checkout

A Google Form plus an Apps Script for lending out chargers in class.

- Students fill out a short form: **Checking out or returning?** A checkout asks for name and period. A return is a single tap, because the form collects their verified school email.
- You get an email (and, optionally, a Google Chat pop-up) on every checkout.
- When the student's period ends, they get an email reminder to bring the charger back, unless they've already returned it.
- Everything is logged in a Google Sheet.

The bell times in the script are for **Del Sol High School (OUHSD)**. At another school, edit `SCHEDULES` and `WEEKDAY_SCHEDULE` at the top of the script.

## Setup

1. Go to [script.google.com](https://script.google.com) and click **New project**.
2. Delete the placeholder code, paste in [`Code.gs`](Code.gs), and save.
3. Fill in the **SETTINGS** at the top: your name, where chargers go back, and (optionally) a Google Chat webhook URL.
4. In **Project Settings** (gear icon), check that the time zone is **Los Angeles**.
5. Choose **setup** in the function dropdown, click **Run**, and approve the permissions.
6. Open the new **Borrow a Charger** form in Drive and copy the student link.

Run `setup` **once**. Running it again creates a second form and log sheet.

A step-by-step walkthrough with screenshots is in [`screenshots/`](screenshots/).
