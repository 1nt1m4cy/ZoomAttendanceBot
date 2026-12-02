# Attendance Companion

A Node.js dashboard for collecting Zoom attendance from participant names and
meeting chat. Export a report as Excel, CSV, or PDF. The dashboard runs locally
and opens in your browser.

## Requirements

- Node.js 20 or later
- A Zoom account and meeting link
- Chromium, installed by Playwright

## Install

```bash
git clone https://github.com/1nt1m4cy/ZoomAttendanceBot.git
cd ZoomAttendanceBot
npm ci
npx playwright install chromium
```

Copy `.env.example` to `.env` and add your Zoom credentials, or enter them on
the dashboard when starting a session. Never share or commit your `.env` file.

```bash
npm start
```

The app prints a local address and tries to open it automatically. If it does
not open, copy the address into your browser.

## Collect attendance

Choose a single-group or mixed-group class, enter the meeting link, and start
tracking. The bot joins without microphone or camera permissions and does not
play meeting audio. In a single-group class, participant names need a 7-13 digit
student ID. In a mixed-group class, the group must match the selected group.
Upload a `.txt`, `.md`, `.json`, or `.xlsx` roster if you want to compare
attendees with a class list.

Students using another Zoom display name can send their details in one meeting
chat message:

```text
Name: Kofi Kaya
Index number: 1234567890
Group: A
```

The group is optional for single-group classes. A single line such as
`Kofi Kaya 1234567890` also works. Ordinary chat and incomplete messages
are ignored. A matching index number updates an existing entry. Chat
submissions are not identity-verified; a roster helps check them.

The bot can only read chat messages visible to it. Zoom may change its web
client, and messages that disappear between checks can be missed.

The dashboard shows when the meeting is live, reconnecting, disconnected, or
confirmed ended. A disconnection does not necessarily mean the meeting ended.
You can still export attendance collected before the connection was lost.

When the meeting ends, stops, or disconnects, a **New Session** button appears
so you can return to the landing page and start tracking a new meeting without
restarting the server.

Choose **Save & Export** and select Excel, CSV, or PDF. The selected file is
saved to your Desktop and downloaded through the browser. If `SMTP_EMAIL` and
`SMTP_PASSWORD` are configured, you can email the most recently saved report.
Gmail requires an app password.

## Update

From a clean checkout on the `main` branch, run:

```bash
npm run update
```

The updater stops if you have local changes rather than overwriting them. It
does not touch your `.env` file.

## Notes

Zoom's web client can change or require extra login checks, including a CAPTCHA
or host admission. If names or messages are not collected, check the meeting
and Zoom's web client. The app does not guarantee identity verification.

Created by Osman Mohammed (TheNooB).
