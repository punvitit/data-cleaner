# Data Cleaner

Data Cleaner finds and fixes the mistakes in an Excel or CSV table. It is one HTML page, in Thai and
English, that runs in a browser on your own computer.

**Open or download it:** https://punvitit.github.io/data-cleaner/

The downloaded file opens with a double-click and needs no installation and no internet. A new
version is published on the same page. A copy you already downloaded does not update itself.

## Your data stays on your computer

The page blocks its own network access with a Content Security Policy, both as a file and on the
address above, so the browser refuses any request the page makes. A sheet you open cannot be sent
anywhere. The original file is never changed: Data Cleaner saves a new one.

## What it does

- Lists the problems it finds beside the table: extra spaces and hidden characters, Thai vowels and
  tone marks out of order, Thai digits, dates and numbers stored as text, Buddhist-era years,
  duplicate rows, blank rows, spellings that differ by a typo.
- Shows every value before and after a fix, and applies nothing until you say so. Undo and redo.
- Finds the table in a real sheet: names over several rows, notes under the table, a second table.
- Turns columns such as months into rows, and back.
- Shows the lowest and highest number in a column and the numbers far from the rest.
- Hides personal data: hides part or all of a column, swaps names for pseudonyms, or encrypts a
  column with a password that opens it again, then counts the rows that could still identify a
  person.
- Saves the steps you took, to run them on next month's file.

## Reporting a problem

Open an issue: https://github.com/punvitit/data-cleaner/issues

Issues are public. Never attach a real file or paste real data. Rebuild the problem with invented
values, or with the sample file on the download page.

## Status

Beta. Checked in Chrome on a Mac. Not yet tried on Windows or on a phone.

A password protects a column with AES-256, its key made by PBKDF2 with 600,000 rounds. Anyone who
holds the file can try passwords at their own speed, so a short or common password is weak.

## Building it

Python 3 is all the build needs.

```sh
python3 app/build.py
```

It writes `app/Data Cleaner.html` from `app/src/`, with the library, fonts and icon inside the page.
The cleaning is in `app/src/core.js`, pure functions; the screen in `ui.js`; every word in `i18n.js`.

The engine's checks run on invented files, with Node:

```sh
node app/tests/fixtures.cjs && node --test app/tests/core.test.mjs
```

## Licence

MIT, in `LICENSE`. The page carries SheetJS Community Edition, under Apache 2.0, and IBM Plex Sans
Thai Looped, under the SIL Open Font License 1.1: see `NOTICE.md`.
