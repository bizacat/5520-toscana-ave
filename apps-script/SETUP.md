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
3. When it finishes, the sheet has six tabs: **Showings, Packet requests, Feedback, Windows, Closed dates, Settings**. Drive has a new folder, **5520 Toscana pre-approvals**.

## 3. Publish it as a web app

1. Click **Deploy → New deployment**. Click the gear next to "Select type" and choose **Web app**.
2. Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy**.
3. Copy the **Web app URL** (it ends in `/exec`) and send it over. It goes into the website's `SCRIPT_URL`.

## 4. Fill in Settings

- **Buyer packet link:** once the packet is in Drive, share it as "Anyone with the link can view" and paste the link here. Until then, packet requests come to you by email to send by hand.
- **Website:** change this when the custom domain is live. Email links and the header image use it.

## Day to day

- **Showings tab:** one row per request. Nothing is ever deleted. A visitor's cancellation changes **Status** to Canceled and frees the slot. Set Status yourself as you go: Verified, Code sent, Done.
  - **Date** and **Time** are separate columns. Type a date like `12/12` and a time like `10:30 am`.
  - **Role** comes right after the time. **Buyer name / email / phone** and **Agent name / email / phone** are separate: when an agent books, their own details go in the agent columns and the buyer's name, if given, in Buyer name.
  - **Text to send** fills itself in once you type a **Door code**: a ready-to-copy message for the agent when there is one (their first name, the buyer's full name), or for the buyer when there's no agent. Changing the code, date, time or names updates it; clearing the code clears it. To copy it without quotation marks, click the cell, then select the text in the bar above the sheet.
  - **Door code:** type the code you programmed into the lock for that visitor. If they cancel, your cancellation notice reminds you which code to remove.
- **Blocking a time:** add a row in Showings with **Status** set to **Blocked**, the **Date**, and the half-hour start in **Time**, like `10:30 am`. That half hour shows as Full on the site without counting as a booking. Add one row per half hour. Delete the row or change its Status to reopen it. To close a whole day, use **Closed dates** instead.
- **Packet requests tab:** every request from the website or a confirmation email lands here and you get a note. Tick **Replied** once you've sent the packet. When a Buyer packet link is in Settings, it goes out automatically and Status says so.
- **Follow-up emails:** at 10 a.m. the day after a showing whose Status is **Code sent** or **Done**, the visitor gets two one-tap questions, the packet link and offer instructions. **Follow-up sent** is stamped with the time so it never goes twice. Showings left as Requested or Canceled get nothing. Showings more than 3 days past aren't sent, so set the Status within a couple of days. To pause all follow-ups, set **Follow-up emails** to Off in Settings. Offer instructions live in `OFFER_INTRO`, `OFFER_FORMS`, `OFFER_TERMS` and `OFFER_TIMING` in Emails.
- **Feedback tab:** one row per showing, filled in as the visitor taps answers or adds a note. You get an email for each new answer and note.
- **Windows tab:** the weekly showing times. Change a day or time here and the website updates on the next page load. One window per day.
- **Closed dates tab:** add a date to hide that day's showings, for example while you're away.
- **Settings tab:** groups per half hour, notice times, days shown ahead.
- **Uploads** land in the Drive folder **5520 Toscana pre-approvals**, named by showing date and buyer. Delete them after each showing.
- **Calendar:** each booking adds an event to your Google Calendar. A cancellation renames it "Canceled: …".
- **Emails:** visitors get the confirmation from this account, so their replies come back to this inbox. You get a short note for every booking, cancellation and packet request. The email's cancel, calendar and packet links open the website, which talks to the script.

## Changing the code or email wording later

1. Edit `Code` or `Emails` in the Apps Script editor (or paste in the new version) and save.
2. If columns were added, pick **setup** in the function menu and click **Run**. It only adds what's missing and leaves your rows alone. If Google asks for permission again (for example, to run the hourly follow-up), approve it the same way as the first time.
3. **Deploy → Manage deployments → pencil icon → Version: New version → Deploy**. The web address stays the same. Saving alone doesn't change what the live site uses.

## Limits

A regular Gmail account can send email to about 100 recipients a day from a script. Each booking uses 2: the visitor's confirmation and your notice.
