# Gmail Email Tracker

See when your Gmail messages are opened, without a third-party extension or service. It is a Google Apps Script project that runs inside your own Google account and logs opens to your own Google Sheet.

## How it works

1. While writing an email, click **Insert tracker**. This adds an invisible 1×1 image that points to your own Apps Script web app.
2. When the recipient opens the email, their mail app loads the image and the script logs the open in a Google Sheet.
3. Every 10 minutes the script checks your Sent mail to fill in the recipient, subject and sent time.
4. The Gmail side panel lists your tracked emails and their opens. You also get an email the first time each one is opened.

## Files

| File | Purpose |
| --- | --- |
| `Code.gs` | The tracker: web app, Gmail add-on, sent-mail matching and sheet log |
| `appsscript.json` | Apps Script manifest: permissions, web app and add-on settings |
| `test/` | Tests that run `Code.gs` in Node against a simulated Gmail and Sheets |

## Setup

1. Go to [script.google.com](https://script.google.com), create a project named "Email Tracker", open **Project Settings** and tick **Show "appsscript.json" manifest file in editor**.
2. In the editor, replace the contents of `appsscript.json` and `Code.gs` with the files from this repo, then save.
3. Choose `setup` in the function dropdown, click **Run** and allow access. Google warns that the app is unverified because it is your own private script: click **Advanced > Go to Email Tracker > Allow**.
4. Click **Deploy > New deployment > Web app**. Set **Execute as** to **Me** and **Who has access** to **Anyone**. Deploy, then copy the URL ending in `/exec`.
5. Paste that URL into `WEB_APP_URL` at the top of `Code.gs` and save.
6. Click **Deploy > Test deployments > Install > Done**, then reload Gmail.

Keep your real `WEB_APP_URL` in the Apps Script editor only. Leave it empty in this repo.

## Settings

These are at the top of `Code.gs`.

| Setting | Default | Meaning |
| --- | --- | --- |
| `NOTIFY_ON_FIRST_OPEN` | `true` | Email yourself the first time a tracked email is opened |
| `GRACE_SECONDS` | `60` | Ignore opens this soon after sending |
| `SIDEBAR_ITEMS` | `20` | Number of recent emails shown in the side panel |
| `GIVE_UP_AFTER_DAYS` | `7` | Stop looking for an unsent tracked draft after this many days |

After changing a setting, go to **Deploy > Manage deployments**, edit the deployment, choose **New version** and deploy. The URL stays the same.

## Tests

Requires Node.js. There is nothing to install.

```sh
npm test
```

The tests use a simulated Gmail and Sheets, so also send yourself a test email at a second address after setup.

## Limits

- Opening your own sent email counts as an open. Use the side panel or the sheet to check instead.
- Gmail loads images through its own proxy, so there is no reader location or device. With several recipients, you can't tell who opened the email.
- Apple Mail can load images in advance, which creates false opens. Readers with images turned off are never logged.
- Only emails where you clicked **Insert tracker** are tracked.

Some countries have privacy rules about tracking email opens. Check the ones that apply to you and your recipients.
