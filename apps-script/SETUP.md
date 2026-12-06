# Setting up the showing backend

Everything below happens in the **5520ToscanaAvenue** Google account. It takes about 10 minutes.

## 1. Make the sheet and paste the code

1. Sign in to Google as 5520ToscanaAvenue@gmail.com and create a new Google Sheet. Name it **5520 Toscana showings**.
2. In the sheet, open **Extensions → Apps Script**. Name the project **5520 Toscana showings** (click "Untitled project" at the top).
3. Open **Project Settings** (the gear on the left) and set **Time zone** to **(GMT-06:00) Central Time - Chicago**.
4. Back in the **Editor** (the `< >` icon), click `Code.gs`, select everything in it, and replace it with the contents of [Code.js](Code.js).
5. Click **+** next to Files → **Script**, name it `Emails`, and replace its contents with [Emails.js](Emails.js).
6. Press **Cmd+S** to save.

## 2. Run setup once

1. In the toolbar's function menu, pick **setup**, then click **Run**.
2. Google asks for permission. Click **Review permissions**, choose the 5520ToscanaAvenue account, then **Advanced → Go to 5520 Toscana showings (unsafe)** → **Allow**. The warning appears because the script is yours and hasn't gone through Google's review. It only touches this sheet, one Drive folder, your calendar and sending email.
3. When it finishes, the sheet has five tabs: **Showings, Packet requests, Windows, Closed dates, Settings**. Drive has a new folder, **5520 Toscana pre-approvals**.

## 3. Publish it as a web app

1. Click **Deploy → New deployment**. Click the gear next to "Select type" and choose **Web app**.
2. Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy**.
3. Copy the **Web app URL** (it ends in `/exec`) and send it over. It goes into the website's `SCRIPT_URL`.

## 4. Fill in Settings

- **Buyer packet link:** once the packet is in Drive, share it as "Anyone with the link can view" and paste the link here. Until then, packet requests come to you by email to send by hand.
- **Website:** change this when the custom domain is live. Email links and the header image use it.

## Day to day

- **Showings tab:** one row per request. Nothing is ever deleted. A visitor's cancellation changes **Status** to Canceled and frees the slot. Set Status yourself as you go: Verified, Code sent, Done.
- **Windows tab:** the weekly showing times. Change a day or time here and the website updates on the next page load. One window per day.
- **Closed dates tab:** add a date to hide that day's showings, for example while you're away.
- **Settings tab:** groups per half hour, notice times, days shown ahead.
- **Uploads** land in the Drive folder **5520 Toscana pre-approvals**, named by showing date and buyer. Delete them after each showing.
- **Calendar:** each booking adds an event to your Google Calendar. A cancellation renames it "Canceled: …".
- **Emails:** visitors get the confirmation from this account, so their replies come back to this inbox. You get a short note for every booking, cancellation and packet request.

## Changing the code or email wording later

Edit `Code` or `Emails` in the Apps Script editor and save. Then **Deploy → Manage deployments → pencil icon → Version: New version → Deploy**. The web address stays the same. Saving alone doesn't change what the live site uses.

## Limits

A regular Gmail account can send email to about 100 recipients a day from a script. Each booking uses 2: the visitor's confirmation and your notice.
