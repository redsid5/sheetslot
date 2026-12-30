# SheetSlot

A free, open-source booking page that runs inside your own Google Sheet. Share a link, people pick an open time, and the meeting lands on both calendars.

There is no server to host and no subscription. Your Google account runs it, and your bookings stay in your sheet.

## What it does

- As many meeting types as you want, each with its own link
- Checks one or more Google Calendars, so you don't get double booked
- Sends a Google Calendar invite with a Google Meet link
- Shows times in the guest's time zone
- Lets guests move or cancel from a link in the invite
- Emails the guest a reminder
- Asks for the guest's LinkedIn, then emails you their profile, a link to their recent posts and what they want to talk about
- Gaps between meetings, minimum notice, limits per day, days off

## Set it up

1. Create a new Google Sheet. Open **Extensions > Apps Script**.
2. In **Project Settings**, tick **Show "appsscript.json" manifest file in editor**.
3. Copy in the four files from `src/`:

   | File here | File in the editor |
   |---|---|
   | `appsscript.json` | `appsscript.json` (replace what is there) |
   | `Code.gs` | `Code.gs` (replace what is there) |
   | `Slots.gs` | new script file named `Slots` |
   | `Booking.html` | new HTML file named `Booking` |

4. Save, then reload the sheet. Choose **SheetSlot > 1. Set up this sheet** and allow access. Google will say the app is not verified, because it is your own private copy. Choose **Advanced** to continue.
5. Fill in the **Settings**, **Meeting types** and **Weekly hours** tabs.
6. In the script editor choose **Deploy > New deployment > Web app**. Set **Execute as: Me** and **Who has access: Anyone**.
7. In the sheet choose **SheetSlot > 2. Get my booking links**.

Book yourself once from another email address before you share the link.

If you change the code later, use **Deploy > Manage deployments > Edit > New version** to keep the same link. Changes in the sheet apply right away.

## Using the sheet

- **Meeting types**: set *Where* to `Google Meet` for a video link, or type a place. End a question with `*` to make it required. *Show* can be `yes`, `hidden` (link only) or `no`.
- **Weekly hours**: one row per block. Two rows for Monday gives you a lunch break.
- **Date changes**: a date alone is a day off. A date with times replaces that day's hours.
- **Time zone**: your hours use the sheet's time zone, under **File > Settings**.
- **Ask for LinkedIn** (in Settings): `yes` makes it required, or use `optional` or `no`.
- **Bookings**: filled in for you. Don't sort it or edit the last columns.

## Good to know

- The link is a long `script.google.com` address, and Google may show a notice above the page saying it was made by a Google Apps Script user.
- Some work or school accounts block public web apps. A personal Gmail account is the simplest choice.
- Google limits how many emails a script can send each day. See the [current quotas](https://developers.google.com/apps-script/guides/services/quotas).
- Guests type their own LinkedIn, so it is not proof of who they are. SheetSlot links to their posts but does not read them.
- Guest emails are not verified. The limits in **Settings** cap how much a spammer can do.
- No payments, team round-robin or Outlook support yet.

## What it can access

The script asks to manage your calendar events, see when you are busy, edit your Google Sheets, send email as you, run hourly and see your email address. The code only touches the sheet it is attached to and the calendars you list. Guests never see your event details, only open times.

## Work on it

```
node --test dev/test.js     # needs Node 20 or newer, nothing to install
node dev/build-demo.js      # rebuilds docs/index.html
```

`docs/index.html` is a demo that runs the real code on a made-up calendar. Turn on GitHub Pages for the `docs` folder to host it.

Functions without a trailing `_` can be called by anyone who opens the booking page. Keep new helpers private.

## License

MIT
