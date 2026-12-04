<div align="center">

<img src="docs/app-icon-512.png" alt="NFC Validator App icon" width="140" />

# NFC Validator App

**An Android app that lets a vendor and a plant verify paired NFC cards before they are fitted to a refrigerator, and records every check in a date-wise Excel file.**

![Platform](https://img.shields.io/badge/platform-Android%208.0%2B-3DDC84?logo=android&logoColor=white)
![Language](https://img.shields.io/badge/language-Java-007396?logo=openjdk&logoColor=white)
![Build](https://img.shields.io/badge/build-GitHub%20Actions-2088FF?logo=githubactions&logoColor=white)
![Tests](https://img.shields.io/badge/automated%20tests-39%20passing-brightgreen)
![Dependencies](https://img.shields.io/badge/third--party%20libraries-0-blue)

Built by the **MES Team**, **Western Refrigerator Pvt Ltd**

</div>

---

## Table of contents

1. [Overview](#overview)
2. [The problem it solves](#the-problem-it-solves)
3. [Key features](#key-features)
4. [How it works](#how-it-works)
5. [Excel output](#excel-output)
6. [Duplicate card protection](#duplicate-card-protection)
7. [Tech stack](#tech-stack)
8. [Architecture and design decisions](#architecture-and-design-decisions)
9. [Project structure](#project-structure)
10. [Testing](#testing)
11. [CI/CD: automatic APK builds](#cicd-automatic-apk-builds)
12. [Getting started](#getting-started)
13. [Configuration](#configuration)
14. [Known limitations](#known-limitations)
15. [Roadmap](#roadmap)
16. [Resume highlights](#resume-highlights)
17. [Credits and copyright](#credits-and-copyright)

---

## Overview

**NFC Validator App** is a native Android application for NFC-capable phones and handhelds (such as the Zebra TC22). Each refrigerator is fitted with a pair of NFC cards, an **Inner** card fixed inside the cabinet and an **Outer** card mounted on the front, and both must hold the same 20-digit serial number. The operator taps the Inner card and then the Outer card. The app reads both, compares them, and saves the result to **one Excel workbook with one sheet per date**.

It was built so that the **vendor who supplies the cards can check every pair before dispatch**, and so that the **plant can run the same check on receipt**. There is no server and no database to maintain. The Excel file is the only output, which makes the app easy to hand to a vendor and easy to audit.

<!-- Add screenshots here, for example: docs/screenshots/home.png, docs/screenshots/not-matched.png -->

## The problem it solves

**Background.** A refrigerator carries two NFC cards. The **Inner card** is stuck inside the cabinet and the **Outer card** is mounted on the front. Both are supplied by an outside vendor, and both must carry the **same value**, so the cabinet is identified the same way from either card.

**The issue.** Many card pairs arrived at the plant with an Inner value that did not match the Outer value. The mismatch was only discovered when the plant tried to fit the cards, so those cabinets could not be completed, and the cards had to be returned, re-programmed and re-shipped.

**The solution.** Move the check to where the cards are produced. The vendor uses this app to scan each pair before sending anything, sets aside every pair that does not match, and ships only verified pairs together with the Excel record. The plant uses the same app to confirm the pairs on arrival.

| Before                                              | With NFC Validator App                                    |
| --------------------------------------------------- | --------------------------------------------------------- |
| Mismatched pairs found at the plant, after shipping | Mismatches found at the vendor, before shipping           |
| Rejected cabinets, rework and return shipments      | Only verified pairs are sent                              |
| No shared proof of what was checked                 | A dated Excel record per day, sent with the shipment      |
| The same card can end up in two pairs               | Duplicates are blocked at the moment of scanning          |
| Checking needs a server or IT support               | Runs fully on the phone, nothing to install on a computer |

### Who uses it

| User       | When                       | What they do                                                                                                                     |
| ---------- | -------------------------- | -------------------------------------------------------------------------------------------------------------------------------- |
| **Vendor** | Before dispatch            | Scans every pair, sets aside `NOT MATCHED` pairs for correction, and sends the Excel file with the shipment as a dispatch record |
| **Plant**  | On receipt, before fitting | Re-scans the pairs, compares against the vendor's record, and fits only pairs that match                                         |

```
 VENDOR                                        PLANT
 +--------------------------+                  +--------------------------+
 | Scan each Inner + Outer  |                  | Re-scan on receipt       |
 | MATCHED  -> pack & ship  | --- cards  --->  | MATCHED  -> fit on unit  |
 | NOT MATCHED -> correct   | --- Excel  --->  | NOT MATCHED -> report    |
 +--------------------------+                  +--------------------------+
```

## Key features

- **Two-step NFC scan:** Inner card first, then Outer card, with a live display of each card's 20-digit value and hardware ID (MAC/UID).
- **Automatic validation:** equal values are saved as `MATCHED`. Different values are saved as `NOT MATCHED` and shown in a popup that blocks scanning until the operator presses Close.
- **Duplicate card protection:** a card is rejected if its value or its card ID already appears in an earlier matched record, across all dates.
- **Date-wise Excel workbook:** one `.xlsx` file, one sheet per day, with Sr. No. restarting at 1 on each sheet.
- **Safe saving:** every scan is kept in a private log inside the app and the whole workbook is rebuilt from it, so the Excel file always stays complete and valid. If the file is deleted or unreachable, no record is lost.
- **Held-card protection:** a card resting on the reader is not processed twice (1.5 second window).
- **Professional interface:** gradient header, step cards with live status chips, colour-coded status panel, daily and total counters, and branded footer.
- **Adaptive launcher icon:** the standard NFC symbol with a green "validated" check badge.
- **Zero third-party libraries:** the Excel writer is written from scratch in plain Java.
- **Automated tests and CI:** 39 automated tests run on every build, and a ready-to-install APK is published automatically.

## How it works

```
        +------------------+      +--------------------+
Tap --> |  Read Inner card | ---> | Duplicate check #1 |--+
        +------------------+      +--------------------+  |
                                                          v
        +------------------+      +--------------------+  |
Tap --> |  Read Outer card | ---> | Duplicate check #2 |--+
        +------------------+      +--------------------+
                                           |
                    +----------------------+----------------------+
                    v                                             v
        values equal: MATCHED                      values differ: NOT MATCHED
         (green toast, auto-reset)                  (blocking popup, then reset)
                    |                                             |
                    +----------------------+----------------------+
                                           v
                    append to private log  ->  rebuild .xlsx  ->  write to chosen file
```

**Operator flow**

1. **First launch:** choose where to save the Excel file. The app remembers the choice.
2. **Tap the Inner card.** Its value and MAC appear and the Inner chip turns green.
3. **Tap the Outer card.** The app compares the two values immediately.
4. **Read the result:** a green "Saved" message for a match, or a red popup for a mismatch or a duplicate.
5. **Repeat** for the next product. At the end of the day, collect the Excel file.

**Scan outcomes**

| Situation                            | App behaviour                                                                    | Saved to Excel            |
| ------------------------------------ | -------------------------------------------------------------------------------- | ------------------------- |
| Values are equal                     | Green message, screen resets                                                     | Yes, status `MATCHED`     |
| Values differ                        | Blocking `NOT MATCHED` popup                                                     | Yes, status `NOT MATCHED` |
| Card already recorded                | Blocking `DUPLICATE CARD` popup with date, sheet and Sr. No. of the first record | No                        |
| Same card tapped twice               | Error message, Inner card stays captured                                         | No                        |
| Card has no readable 20-digit serial | Error message, tap again                                                         | No                        |
| NFC switched off                     | Red badge in the header, tap it to open NFC settings                             | n/a                       |

## Excel output

One workbook, for example `NFC_Records.xlsx`, with one tab per date (`2026-11-28`, `2026-11-29`, and so on). The newest date opens first.

| Sr. No. | DateTime            | Inner NFC Value      | Inner NFC MAC        | Outer NFC Value      | Outer NFC MAC        | Status      |
| ------- | ------------------- | -------------------- | -------------------- | -------------------- | -------------------- | ----------- |
| 1       | 2026-11-28 09:15:02 | 00000000000000000001 | 04:00:00:00:01:A1:B2 | 00000000000000000001 | 04:00:00:00:02:A1:B2 | MATCHED     |
| 2       | 2026-11-28 09:16:40 | 00000000000000000003 | 04:00:00:00:05:A1:B2 | 00000000000000000009 | 04:00:00:00:06:A1:B2 | NOT MATCHED |

- The 20-digit values are stored as **text**, so Excel never rounds them or switches to scientific notation.
- The header row is frozen, columns are sized for the 20-digit values, `MATCHED` is shown in green and `NOT MATCHED` in red.
- A new sheet is created automatically when the date changes.

## Duplicate card protection

A card is a duplicate if **either** of these is already present in an earlier `MATCHED` record:

- its **20-digit value**, or
- its **card ID** (hardware UID, shown as MAC).

The check runs at both taps, so the operator finds out as early as possible, and it covers every date, not only today. `NOT MATCHED` records are deliberately ignored, so a defective cabinet can be rescanned after a card is replaced. A duplicate is never written to the Excel file.

## Tech stack

| Area                  | Technology                                                                                   |
| --------------------- | -------------------------------------------------------------------------------------------- |
| Language              | Java 8 source level                                                                          |
| Platform              | Android (minSdk 26, targetSdk 34, compileSdk 34)                                             |
| NFC                   | Android NFC reader mode, NDEF parsing, hardware UID                                          |
| File access           | Storage Access Framework with a persisted URI permission, so no storage permission is needed |
| Excel                 | Custom Open XML (`.xlsx`) writer using `java.util.zip`                                       |
| UI                    | Native Android views built in code, vector adaptive icon                                     |
| Build                 | Gradle 8.7, Android Gradle Plugin 8.5.2                                                      |
| CI/CD                 | GitHub Actions on Ubuntu with JDK 17                                                         |
| Testing               | Plain-Java test suite, Python with openpyxl, LibreOffice as a second reader                  |
| Third-party libraries | None                                                                                         |

## Architecture and design decisions

The code is split into three small classes with clear responsibilities.

| File                | Responsibility                                                                                               |
| ------------------- | ------------------------------------------------------------------------------------------------------------ |
| `MainActivity.java` | Android layer: screen, NFC reader mode, file picker, popups, background saving                               |
| `ScanSession.java`  | Business rules in plain Java: scan flow, duplicate check, held-card protection, grouping by date, log format |
| `XlsxWriter.java`   | Writes a valid multi-sheet `.xlsx` file with no external library                                             |

**Why it is built this way**

- **Rules separated from Android.** `ScanSession` has no Android imports, so the exact code that runs on the handheld is unit-tested on an ordinary computer.
- **Rebuild instead of patch.** Editing an existing `.xlsx` in place is fragile. Appending each scan to a small private log and regenerating the whole workbook keeps the output always consistent and removes a whole class of corruption bugs.
- **Custom Excel writer.** Libraries such as Apache POI are heavy on Android. A focused writer produces a small file, adds no dependencies and is fully testable.
- **Storage Access Framework.** The user picks the file once and the app keeps access across restarts, with no broad storage permission.
- **One fixed signing key.** Every CI build uses the same key, so a new build installs over the old one and keeps the saved records.
- **Fail-safe saving.** If the Excel file cannot be written, the record is still kept in the private log. Choosing a file again writes everything.

## Project structure

```
nfc-validator-app/
├── .github/workflows/
│   └── build-apk.yml              # CI: test, build, publish APK
├── app/
│   ├── build.gradle
│   ├── nfc-validator.keystore     # fixed signing key (keep the repo private)
│   └── src/main/
│       ├── AndroidManifest.xml
│       ├── java/com/vendor/nfcrecorder/
│       │   ├── MainActivity.java  # UI, NFC, file picker, popups
│       │   ├── ScanSession.java   # scan rules, duplicate check, date grouping
│       │   └── XlsxWriter.java    # multi-sheet .xlsx writer
│       └── res/
│           ├── drawable/          # icon foreground and background
│           └── mipmap-anydpi-v26/ # adaptive icon definition
├── tests/
│   ├── java/com/vendor/nfcrecorder/TestSuite.java
│   ├── verify_xlsx.py             # independent checks of the Excel output
│   └── run_tests.sh               # one-command test runner
├── docs/
│   └── app-icon-512.png
├── build.gradle
├── settings.gradle
└── README.md
```

## Testing

Testing covers everything that can be checked without a physical NFC card, and lists the rest as a device checklist.

**Automated: 39 tests, all passing**

| Group                 | Tests | What is verified                                                                                                                                                                         |
| --------------------- | ----- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Scan flow             | 9     | Matching and mismatching pairs, unreadable cards, same card tapped twice, held-card protection, reset, ten pairs in a row                                                                |
| Duplicate check       | 9     | Duplicates at Inner and Outer, by value and by card ID, across dates, after an app restart, no false duplicates over 50 pairs                                                            |
| Date-wise sheets      | 5     | Grouping, empty file, midnight rollover, Sr. No. restart, daily counter                                                                                                                  |
| Record log and writer | 3     | Log round trip, damaged lines skipped, empty workbook refused                                                                                                                            |
| Excel output          | 13    | Sheet names and order, headers, 20-digit text values, colours, frozen header, special characters, a 5,000-record file, a file rewritten 12 times, file integrity, opening in LibreOffice |

The Excel files are read back by independent tools (openpyxl and LibreOffice) and checked column by column. The full app source is also compiled against the Android 34 API on every change.

**Manual device checklist: 25 tests.** These cover real card reading, the file picker, popups, layout, rollover at midnight, a deleted Excel file, 200 scans in a row and opening the file in Microsoft Excel. They are listed in the accompanying test-case workbook.

**Run the automated tests**

```bash
# Needs JDK 8+ and Python 3 with openpyxl (pip install openpyxl)
bash tests/run_tests.sh
```

Sample workbooks are written to `test-output/samples/`.

## CI/CD: automatic APK builds

Every push to the main branch triggers a GitHub Actions workflow that:

1. Checks out the code and sets up JDK 17 and Python.
2. Runs the 39 automated tests, and **stops if any fail**.
3. Builds a signed release APK with Gradle 8.7.
4. Uploads the APK and the test results as build artifacts.
5. Publishes a GitHub Release with `NFCValidatorApp-buildN.apk` attached, ready to download and install.

## Getting started

### Option A: download and install (no tools needed)

1. Open the repository's **Releases** page.
2. Download the newest `NFCValidatorApp-buildN.apk`.
3. Copy it to the handheld and open it. Allow **Install unknown apps** if Android asks.
4. On first launch, choose where to save the Excel file, and make sure NFC is switched on.

### Option B: build it yourself

1. Install Android Studio and open the project folder.
2. Let Gradle sync, then run it on a device or choose **Build > Build APK(s)**.

### Option C: let GitHub build it

1. Push the project to a private GitHub repository.
2. Open the **Actions** tab and wait for the green tick.
3. Download the APK from **Releases**.

## Configuration

| What                       | Where                                               | Default            |
| -------------------------- | --------------------------------------------------- | ------------------ |
| Card value format          | `SERIAL` pattern in `MainActivity.java`             | exactly 20 digits  |
| Held-card window           | `DEBOUNCE_MS` in `ScanSession.java`                 | 1500 ms            |
| Excel file name suggestion | `DEFAULT_FILE_NAME` in `MainActivity.java`          | `NFC_Records.xlsx` |
| Signing key                | `app/build.gradle` and `app/nfc-validator.keystore` | fixed shared key   |

## Known limitations

- **Do not edit the Excel file by hand.** Each scan rebuilds the file from the app's private log, so manual edits are overwritten.
- **Duplicate memory lives in the app.** Clearing the app's data resets it, even though old Excel files remain.
- **Card format is assumed** to be a 20-digit serial stored as NDEF data. Other formats need a change to the `SERIAL` pattern.
- **Real-device verification is pending.** The logic, the Excel output and the build are tested automatically, and the 25 device tests are provided to complete verification on the handheld.
- **The signing key is stored in the repository** by design, so the repository should stay private.

## Roadmap

- Vendor name and batch or lot number on every record, so a dispatch report is self-describing.
- Share the day's sheet straight from the app (email or messaging) as a dispatch report.
- Import an existing Excel file to rebuild the duplicate memory.
- Share or export the day's sheet directly from the app.
- Search and filter of past records inside the app.
- Operator login and per-shift reports.
- Optional sync to a shared network folder or cloud storage.
- Support for additional card formats.

## Resume highlights

Ready-to-use points you can adapt for a resume or portfolio:

- Identified a supplier-quality problem (vendor-supplied Inner and Outer refrigerator NFC cards with mismatching values, found only at the plant) and built a native Android app (Java) that lets the vendor verify every pair before dispatch and the plant verify it again on receipt, using NFC reader mode, automatic comparison and duplicate blocking.
- Wrote a dependency-free Open XML (`.xlsx`) writer that produces one Excel sheet per day, and designed a rebuild-from-log saving strategy so the output file is always complete and valid.
- Separated business rules from the Android layer and covered them with 39 automated tests, including independent verification of the generated Excel files with openpyxl and LibreOffice.
- Set up a GitHub Actions pipeline that runs the tests, builds a signed APK and publishes it as a downloadable release on every push, with a fixed signing key so updates install over existing builds.
- Designed the user interface and adaptive app icon, delivering an operator-friendly screen with live card status, colour-coded results and blocking popups for errors.

## Credits and copyright

**Built by the MES Team, Western Refrigerator Pvt Ltd.**

&copy; 2026 MES Team, Western Refrigerator Pvt Ltd. All rights reserved.
