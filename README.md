# Wazinga's Mail Migrator

**Copy a whole mailbox - every folder, with its dates - from an old email
account to a new one, check that every email arrived, and keep a colour-coded
Excel log of it all.**

Built for people leaving a Virgin Media email address for Gmail, but
it works between any two providers that offer IMAP.

> Copyright (c) 2026 [wazinga](https://github.com/wazinga). All rights
> reserved. See [LICENSE](LICENSE).

**Free to use - donations welcome.** Saved you time?
[Buy me a coffee](https://buymeacoffee.com/wazinga) - see
[Support this project](#support-this-project).

---

## What it does

- **Copies every email** from the old account into matching folders on the new
  one, newest first. Old `Hobbies` becomes `virginmedia-Hobbies`; the Inbox
  becomes `virginmedia-inbox`. Original dates are kept, and Trash and Spam are
  skipped.
- **Confirms every email arrived** by looking for it on the new account
  afterwards, and shows the count live as it works.
- **Tidies the old account safely (optional).** Once an email is confirmed on
  the new account, it can be marked as read and moved into a folder called
  `migrated`. Nothing is ever permanently deleted, and an unconfirmed email is
  never moved.
- **Keeps an Excel log** of every email - sender, subject, date, folder and
  status (*Not sent / Sent / Sent and received*) - with rows coloured by
  importance. It updates every 50 emails.
- **Can be stopped and restarted.** It remembers its progress, avoids
  duplicates, and retries anything that failed.
- **Keeps your computer awake** while it runs (Windows, macOS and most Linux).

## What you need

- A computer running Windows (any Windows version that can run
  Python 3.9 or newer).
- **IMAP access** to both email accounts.
- An **app password** for each account (normal passwords usually don't work):
  - **Virgin Media email:** create an *email app password* in your
    My Virgin Media account (Account Settings > Identity & Security Settings >
    Manage your products > Manage email app password - menu names may change,
    so check Virgin Media's help pages).
  - **Gmail:** turn on 2-Step Verification, then create an app password at
    <https://myaccount.google.com/apppasswords>.
- A stable internet connection and a computer that can stay on and plugged in.

## Getting started

**Option A - run it with Python** (no build needed)

```
pip install openpyxl
python mail_migrator.py
```

`openpyxl` is only needed for the Excel files; without it the program writes
`.csv` files instead.

**Option B - download the ready-made program**
Go to the **Releases** page of this repository, download the file for your
computer and unzip it. Double-click the program to run it.

**Option C - build your own program**
(Windows only) download mail_migrator.py and build_exe.bat. Put them both in a file together and double-click `build_exe.bat`. The result appears
in the `dist` folder.

## Using it, step by step

1. Start the program and choose what you want to do (see the menu below) by typing in the number and pressing enter.
2. Enter the **old** email address and its app password, then the **new**
   address and its app password. Typing a password shows nothing on screen. Press enter when finished.
   The mail server is filled in automatically for Virgin Media, Gmail, Yahoo,
   iCloud and AOL addresses; for others the program asks. Press enter to proceed to the next section.
3. **Check the summary screen** and type y to confirm the details are correct and press enter. The program
   then tests both logins.
4. Read the **power warning**, then press Enter. The program counts the emails
   and shows how many will be copied from each folder. Answer `y` to start.
5. Leave it running. You will see a live progress line, a confirmation message
   every 50 emails, and the Excel log being updated.
6. When it finishes, read the **summary** (to be sent / successfully sent /
   failed / confirmed received).

### The menu

| Option | What it does |
|---|---|
| **1 - Copy emails** | Copies everything (or only what is new since last time), confirms arrival, and keeps the Excel log. Safe to run again. |
| **2 - Retry from a spreadsheet** | Retries the emails listed in a `failed_emails_...` or `not_confirmed_...` spreadsheet made by an earlier run. |
| **3 - Check the `migrated` folder** | Compares every email in the old account's `migrated` folder with the new account and writes any that did not arrive to `not recieved - requires further investigation.xlsx`. At the end it asks whether to move those emails back to the old Inbox as unread so they can be copied again. This step is optional, should you want to leave each email in its original folder on the old email address. |
| **4 - Move emails back to their original folders** | Puts emails from the `migrated` folder back into the folders they came from, working out each folder from the new account and the log. Shows a plan and asks first. |

## If you need to stop or turn the computer off

Keep the computer plugged in, switched on and online until the program says it
has finished. If you must stop:

1. Press **Ctrl+C** in the program window and wait for it to say *Stopped*.
2. Turn the computer off.
3. Later, run the program again and enter the **same details**. It carries on
   where it stopped, skips emails already copied, avoids duplicates and
   finishes confirming that every email arrived.

## Files the program creates

All files are saved in the same folder as the program.

| File | What it is |
|---|---|
| `migration_log_<old>_to_<new>.xlsx` | The main Excel log: one row per email, colour-coded, plus a summary sheet. |
| `migration_log_<old>_to_<new>.json` | The data behind the log. |
| `migrate_state_<old>_to_<new>_folders.json` | The program's progress memory - don't delete it mid-migration. |
| `failed_emails_<date>.xlsx` | Emails that could not be copied, with the reason. |
| `not_confirmed_<date>.xlsx` | Emails the new account accepted but that were not found there afterwards. |
| `moved_back_<date>.xlsx` | Emails moved back during the final check (or that could not be). |
| `not recieved - requires further investigation.xlsx` | Result of menu option 3. |
| `moved back to original folders - report.xlsx` | Result of menu option 4. |

These files contain details of your emails (senders, recipients, subjects,
dates), so keep them private. They never contain the body of an email, an
attachment or a password.

### Colour key (Excel log)

| Colour | Meaning |
|---|---|
| Red | Financial - banks, payments, transactions, tax, insurance, pensions, investments |
| Yellow | School / academic (`.edu`, `.ac.uk`, `.sch.uk`, ...) and work (payslips, HR, recruitment, meetings) |
| Blue | Clubs, societies, associations, leagues, sport and hobby groups |
| Orange | Other important - government, health, travel bookings, legal, security alerts, urgent notices |

Colours are guessed from the sender, the subject and the old folder name. The
program cannot read email bodies, so treat them as a guide.

## Limits and troubleshooting

- **"Invalid credentials" / login failed.** Use an *app password*, not your
  normal password, and check you typed the right address. The error says
  whether the old (OLD) or new (NEW) account failed.
- **Many emails suddenly fail.** Google documents a limit of roughly 500 MB per
  day for uploads over IMAP (Google Workspace documentation; it may change).
  A large mailbox can hit it. Wait about a day, then run option 1 again - failed
  emails are retried automatically.
- **Emails over about 25 MB** are refused by most providers. They appear in the
  `failed_emails_...` spreadsheet.
- **The Excel file is open.** Excel locks files it has open. The program
  skips that update with a message and tries again, and saves a copy under a
  new name at the end if needed. Close the file to let it update.
- **Duplicates.** Gmail normally keeps just one copy of identical emails, so the
  new account can show fewer emails than the old `migrated` folder. Option 3
  shows how much of any difference is duplicates.
- **Computer went to sleep or lost its connection.** Run the program again with
  the same details - see "If you need to stop" above.

## Privacy and security

- The program runs on **your computer** and connects only to the two mail
  servers you enter. It does not ask you to send your email or passwords to
  anyone else.
- Passwords are typed in each time and are **not saved to any file**.
- The program works with email headers (sender, recipient, subject, date,
  message ID) and the emails themselves while copying; it does not keep email
  bodies or attachments in its own files.
- The source code is available to read so you can check all of this.

## Important

- **Keep your own backup** of anything important. Moving email between
  providers can go wrong for reasons outside the program's control.
- The program does **not** permanently delete email, but it can move emails
  between folders on the old account if you choose that option.
- Use it only on mailboxes you own or are authorised to manage, and follow
  your email providers' terms.

## Support this project

Wazinga's Mail Migrator is **free to use** for your own mailboxes. It is built and looked
after by one person. If it saved you hours of work or rescued your old emails,
a small donation is a lovely way to say thank you, and helps keep it maintained
and improving:

**[Buy me a coffee](https://buymeacoffee.com/wazinga)**

Donations are entirely voluntary and never required. A donation is a gift: it
does not buy extra rights, support or updates, and it does not change the terms
of the [LICENSE](LICENSE).

## Licence

Wazinga's Mail Migrator is **free to use** for your own mailboxes, but it is **not open
source**. The source code is visible so you can check what it does. Copying,
modifying or redistributing it, or using it to run a paid migration service for
other people, needs the owner's written permission. Please share it by linking
to this page. Read [LICENSE](LICENSE) for the full terms, and
[THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for the open-source libraries
it uses.

Virgin Media, ntlworld, Blueyonder, Google and Gmail are trademarks of their
respective owners. This program is independent and is not affiliated with or
endorsed by them.

Copyright (c) 2026 wazinga - <https://github.com/wazinga>. All rights reserved.
