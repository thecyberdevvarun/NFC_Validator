# NFC Validator App (Android)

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

## Build the APK with GitHub (no Android Studio needed)
1. Create a **private** GitHub repository and push this whole folder to it (the `.github` folder must be included).
2. Open the repository's **Actions** tab. The *Build APK* workflow starts by itself (about 3-6 minutes).
   It runs the automated tests first, then builds the app.
3. When it finishes, open the **Releases** page (right side of the repo's main page). The newest release has
   `NFCValidatorApp-buildN.apk` attached. Download it and install it on the handheld.
   (The same APK is also under Actions > the run > Artifacts.)
4. Every later push to the main branch builds a new release. Builds are signed with the key in
   `app/nfc-validator.keystore`, so a new build installs over the old one and keeps the saved records.
5. To build on demand: Actions > Build APK > Run workflow.

Installing on the handheld: copy the APK to the device (USB, email, cloud link) and open it. Android may ask you
to allow "Install unknown apps" for the app you opened it with. On a managed Zebra device your IT admin may need to allow this.
You can also install over USB with `adb install -r NFCValidatorApp-buildN.apk`.

The signing key is stored in the repository on purpose (see `app/build.gradle`). Keep the repository private.

## Tests
`tests/run_tests.sh` compiles the real scan logic (`ScanSession.java`) and Excel writer (`XlsxWriter.java`) on a normal
computer, runs 39 automated tests, and writes sample .xlsx files to `test-output/samples/`.
`Test_Cases_and_Results.xlsx` (delivered with this project) lists every test, plus 25 manual device tests to run on the handheld.

## Code layout
- `ScanSession.java` - scan rules: Inner/Outer flow, duplicate check, date grouping, log format (plain Java, unit-tested)
- `XlsxWriter.java` - writes the multi-sheet .xlsx (plain Java, unit-tested)
- `MainActivity.java` - Android screen, NFC reading, file picker, popups (tested on the device)

## Change the card format
`MainActivity.java` -> `SERIAL` pattern (currently exactly 20 digits).
