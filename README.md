# Instagram Outreach Automation

## What it does

A campaign-based tool that automates Instagram outreach. It sends personalised messages from your Instagram account to a list of brands or creators, rotating message variants so messages don't land in spam, and tracks replies so you can follow up with people who haven't responded.

> Despite the repository name, this project automates Instagram outreach. The Facebook-related scripts in the repo only export creator lists from Meta's Creator Marketing Hub, which can be used as lead lists for a campaign.

## How it works

1. Create a campaign and name it (for example, a brand name).
2. Write your first message in variants 1, 2, 3 (you can add more variants) and one or more follow-up messages. Choose how many people get each variant before the message rotates (the default is 5 people per variant), and after how many days without a reply a follow-up goes out (the default is 3 days).
3. Upload the CSV list of targets (an Excel file works too). The tool reads Instagram usernames from the list.
4. On the home page, choose how many messages to send for every campaign. You can set a different count for each Instagram account and each campaign.
5. See how many follow-ups are due, enter that number, and the tool sends the messages from your Instagram account. Each person gets at most one follow-up per campaign.
6. Check how many haven't replied and follow up with them. The tool scans your Instagram inbox to see who has answered, and only follows up with people who haven't replied.

## Use cases

- **Brands** — outreach to brands for partnerships and campaigns, using the flow above.
- **Creators** — recruit creators for marketing campaigns, using the same flow. Creator lists can be built with `facebook_creator_hub_export.py`, which exports creator usernames and emails from Meta's Creator Marketing Hub into a CSV file.

There is no separate brand or creator mode in the tool: both use the same campaign flow.

## Features

- Campaign management — create, rename and delete campaigns, each with its own message variants, follow-ups and target list.
- Rotating message variants (message 1, 2, 3 and more, plus follow-up messages) — the message rotates after a set number of recipients.
- CSV lead lists — upload a CSV (or Excel) file of Instagram usernames for each campaign.
- Per-campaign send limits — choose how many messages to send for each campaign, per Instagram account.
- Reply tracking and follow-ups — see how many people have replied, how many follow-ups are due, and follow up only with people who haven't responded.
- Works for both brands and creators — the same flow is used for brand outreach and creator recruitment.
- Multiple Instagram accounts — run campaigns from more than one Instagram account.

## Setup

1. Install Python.
2. Install the dependencies:

   ```
   pip install -r requirements.txt
   ```

3. Add your Instagram account details to `account_details.xlsx` (columns: `user name` and `password`).
4. Start the dashboard on Windows by double-clicking `start_dashboard.bat`, or run:

   ```
   python dashboard.py
   ```

   The web UI (`dashboard.html`) then opens in your browser at `http://127.0.0.1:8765`.

## Tech stack

- Python
- HTML web UI
- Selenium (browser automation for Instagram)
- SQLite (local storage for campaigns, settings and send history)
