# Vendor NFC Recorder (Android)

Scan the **Inner** NFC card, then the **Outer** NFC card. Each pair is saved to one Excel file (.xlsx)
with one sheet per date (sheet names like `2026-11-28`).

Columns: `Sr. No. | DateTime | Inner NFC Value | Inner NFC MAC | Outer NFC Value | Outer NFC MAC | Status`

- Status is `MATCHED` (values equal) or `NOT MATCHED` (values differ; a blocking popup is shown).
- NFC Value = the 20-digit serial in the card's NDEF data. MAC = the card's hardware UID.
- Sr. No. restarts at 1 on every date sheet. The newest date sheet opens first.

## Build
1. Open this folder in Android Studio and let Gradle sync (no extra libraries are needed).
2. Run on the device, or Build > Build APK(s) and copy the APK to the handheld.
3. On first launch choose where to save the Excel file (for example Documents). Turn NFC on in Android settings.

## Duplicate check
A card is a duplicate if its 20-digit value or its card ID (MAC/UID) already appears in an earlier **MATCHED** record
(any date). This is checked when the Inner card is tapped and again when the Outer card is tapped.
A blocking `DUPLICATE CARD` popup shows the date, sheet and Sr. No. of the first record, and nothing is saved.
`NOT MATCHED` records are ignored by the check, so a cabinet can be rescanned after a card is replaced.
The check uses the app's private record log, so clearing the app's data also clears the duplicate memory.

## How the Excel file is kept
Each scan is appended to a private log inside the app, and the whole .xlsx is rebuilt from that log.
Do not edit the Excel file by hand and do not pick an existing Excel file with data you want to keep:
the next scan rewrites the file from the app's log.

## Change the card format
`MainActivity.java` -> `SERIAL` pattern (currently exactly 20 digits).
