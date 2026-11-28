package com.vendor.nfcrecorder;

import android.app.Activity;
import android.app.AlertDialog;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.UriPermission;
import android.database.Cursor;
import android.graphics.Color;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.net.Uri;
import android.nfc.NdefMessage;
import android.nfc.NdefRecord;
import android.nfc.NfcAdapter;
import android.nfc.Tag;
import android.nfc.tech.Ndef;
import android.os.Bundle;
import android.os.SystemClock;
import android.provider.OpenableColumns;
import android.provider.Settings;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.WindowManager;
import android.widget.Button;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;
import android.widget.Toast;

import java.io.BufferedReader;
import java.io.File;
import java.io.FileOutputStream;
import java.io.FileInputStream;
import java.io.IOException;
import java.io.InputStreamReader;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Vendor NFC Recorder.
 * Scan the Inner card, then the Outer card. The pair is saved to ONE Excel file (.xlsx) that has one sheet per date.
 * Columns: Sr. No. | DateTime | Inner NFC Value | Inner NFC MAC | Outer NFC Value | Outer NFC MAC | Status
 *
 * How saving works: every record is appended to a private log inside the app (records.tsv), and the whole Excel
 * file is rebuilt from that log after each scan. The Excel file is therefore always complete and valid.
 * Do not edit the Excel file by hand: the next scan rewrites it from the log.
 */
public class MainActivity extends Activity {
    private static final String PREFS = "recorder_prefs";
    private static final String KEY_URI = "excel_uri";
    private static final String LOG_FILE = "records.tsv";
    private static final String DEFAULT_FILE_NAME = "NFC_Records.xlsx";
    private static final String XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    private static final int REQ_PICK_FILE = 1001;
    private static final long DEBOUNCE_MS = 1500; // a held card can be reported twice; ignore the same card briefly

    // The NFC value is the 20-digit serial stored in the card's NDEF data. Change this if your cards differ.
    private static final Pattern SERIAL = Pattern.compile("\\d{20}");
    private static final DateTimeFormatter STAMP = DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss");

    private static final int INFO = 0, SAVING = 1, OK = 2, ERROR = 3;

    private final ExecutorService executor = Executors.newSingleThreadExecutor();
    private final List<String[]> records = new ArrayList<>(); // {dateTime, innerVal, innerMac, outerVal, outerMac, status}
    private NfcAdapter nfcAdapter;
    private Uri excelUri;

    private String innerValue = "", innerUid = "", outerValue = "", outerUid = "";
    private boolean busy = false; // true while saving or while the NOT MATCHED popup is open
    private String lastUid = "";
    private long lastTime = 0;

    private TextView fileText, nfcText, innerValueText, innerUidText, outerValueText, outerUidText, statusText, countText;

    // ---------- lifecycle ----------
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
        nfcAdapter = NfcAdapter.getDefaultAdapter(this);
        loadRecords();
        loadExcelUri();
        buildUi();
        refresh();
        if (excelUri == null) {
            setStatus(INFO, "Choose where to save the Excel file to begin.");
            pickFile();
        } else {
            setStatus(INFO, "Ready. Tap the Inner NFC card.");
        }
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (nfcAdapter != null && nfcAdapter.isEnabled()) {
            nfcAdapter.enableReaderMode(this, this::onTag,
                    NfcAdapter.FLAG_READER_NFC_A | NfcAdapter.FLAG_READER_NFC_B
                            | NfcAdapter.FLAG_READER_NFC_F | NfcAdapter.FLAG_READER_NFC_V, null);
        }
        updateNfcState();
    }

    @Override
    protected void onPause() {
        super.onPause();
        if (nfcAdapter != null) {
            try { nfcAdapter.disableReaderMode(this); } catch (Exception ignored) { }
        }
    }

    @Override
    protected void onDestroy() {
        super.onDestroy();
        executor.shutdown();
    }

    // ---------- NFC ----------
    // Runs on a background thread. Reads the card, then hands the result to the UI thread.
    private void onTag(Tag tag) {
        final String uid = toHex(tag.getId());
        String serial = null;
        Ndef ndef = Ndef.get(tag);
        if (ndef != null) {
            serial = findSerial(ndef.getCachedNdefMessage());
            if (serial == null) {
                try {
                    ndef.connect();
                    serial = findSerial(ndef.getNdefMessage());
                } catch (Exception ignored) {
                } finally {
                    try { ndef.close(); } catch (Exception ignored) { }
                }
            }
        }
        final String value = serial;
        runOnUiThread(() -> handleTag(uid, value));
    }

    private static String findSerial(NdefMessage message) {
        if (message == null) return null;
        for (NdefRecord record : message.getRecords()) {
            byte[] payload = record.getPayload();
            if (payload == null) continue;
            Matcher m = SERIAL.matcher(new String(payload, StandardCharsets.ISO_8859_1));
            if (m.find()) return m.group();
        }
        return null;
    }

    private static String toHex(byte[] bytes) {
        if (bytes == null) return "";
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < bytes.length; i++) {
            if (i > 0) sb.append(':');
            sb.append(String.format("%02X", bytes[i]));
        }
        return sb.toString();
    }

    // ---------- scan flow (UI thread) ----------
    private void handleTag(String uid, String serial) {
        if (busy) return;
        if (excelUri == null) {
            setStatus(ERROR, "Choose the Excel file first (tap \"Change file\").");
            return;
        }
        long now = SystemClock.elapsedRealtime();
        boolean repeat = uid.equals(lastUid) && now - lastTime < DEBOUNCE_MS;
        lastUid = uid;
        lastTime = now;
        if (repeat) return;

        if (serial == null) {
            setStatus(ERROR, "Could not read a 20-digit serial from this card. Hold it against the reader and try again.");
            return;
        }
        if (innerValue.isEmpty()) {
            String[] dup = findDuplicate(serial, uid);
            if (dup != null) {
                showDuplicate(dup, "Inner");
                return;
            }
            innerValue = serial;
            innerUid = uid;
            refresh();
            setStatus(INFO, "Inner NFC captured. Tap the Outer NFC card.");
            return;
        }
        if (uid.equals(innerUid)) {
            setStatus(ERROR, "This is the Inner card again. Tap the Outer NFC card.");
            return;
        }
        outerValue = serial;
        outerUid = uid;
        refresh();
        String[] dup = findDuplicate(serial, uid);
        if (dup != null) {
            showDuplicate(dup, "Outer");
            return;
        }
        saveRecord(innerValue.equals(outerValue) ? "MATCHED" : "NOT MATCHED");
    }

    private void resetScan() {
        innerValue = innerUid = outerValue = outerUid = "";
        refresh();
    }

    // ---------- duplicate check ----------
    // A card is a duplicate if its 20-digit value or its card ID (MAC/UID) is already in a MATCHED record.
    // NOT MATCHED records are ignored, so a defective cabinet can be rescanned after a card is replaced.
    private String[] findDuplicate(String value, String uid) {
        for (String[] r : records) {
            if (!r[5].equals("MATCHED")) continue;
            if (r[1].equals(value) || r[3].equals(value)
                    || (!uid.isEmpty() && (r[2].equals(uid) || r[4].equals(uid)))) {
                return r;
            }
        }
        return null;
    }

    // Row number of a record inside its date sheet (same numbering as the Sr. No. column).
    private int serialNo(String[] target) {
        String day = target[0].substring(0, 10);
        int n = 0;
        for (String[] r : records) {
            if (r[0].startsWith(day)) n++;
            if (r == target) break;
        }
        return n;
    }

    private void showDuplicate(String[] first, String which) {
        String message = "This " + which + " NFC card was already recorded. Nothing was saved."
                + "\n\nFirst recorded: " + first[0]
                + "\nExcel sheet: " + first[0].substring(0, 10) + ", Sr. No. " + serialNo(first)
                + "\nInner: " + first[1] + "\nOuter: " + first[3];
        setStatus(ERROR, "DUPLICATE - this " + which + " NFC card was already recorded. Not saved.");
        showBlockingDialog("DUPLICATE CARD", message);
    }

    // Popup that stays until Close is pressed. Scans are ignored meanwhile, and the scan restarts on Close.
    private void showBlockingDialog(String title, String message) {
        busy = true;
        new AlertDialog.Builder(this)
                .setTitle(title)
                .setMessage(message)
                .setCancelable(false)
                .setPositiveButton("Close", (d, w) -> {
                    busy = false;
                    resetScan();
                    setStatus(INFO, "Ready. Tap the Inner NFC card.");
                })
                .show();
    }

    // ---------- saving ----------
    private void saveRecord(final String status) {
        final String[] record = {LocalDateTime.now().format(STAMP), innerValue, innerUid, outerValue, outerUid, status};
        records.add(record);
        final List<String[]> snapshot = new ArrayList<>(records);
        final Uri uri = excelUri;
        busy = true;
        setStatus(SAVING, "Saving to Excel...");
        executor.execute(() -> {
            String error = null;
            try {
                appendToLog(record);
            } catch (IOException e) {
                error = "Could not write the app's record log: " + e.getMessage();
            }
            try {
                writeExcel(uri, snapshot);
            } catch (Exception e) {
                error = "Excel file could not be updated. Tap \"Change file\" and choose it again. (" + e.getMessage() + ")";
            }
            final String err = error;
            runOnUiThread(() -> onSaved(status, record, err));
        });
    }

    private void onSaved(String status, String[] record, String error) {
        if (status.equals("MATCHED")) {
            busy = false;
            resetScan();
            if (error == null) {
                setStatus(OK, "Matched and saved. Ready for the next card pair.");
                Toast.makeText(this, "Saved: MATCHED", Toast.LENGTH_SHORT).show();
            } else {
                setStatus(ERROR, "Matched, but: " + error);
            }
            refresh();
            return;
        }
        // NOT MATCHED: blocking popup, ignores scans until Close is pressed.
        String message = "Inner and Outer NFC values are different.\n\nInner: " + record[1] + "\nOuter: " + record[3]
                + (error == null ? "\n\nThe result was recorded as NOT MATCHED." : "\n\n" + error);
        setStatus(ERROR, "NOT MATCHED - Inner and Outer NFC values are different.");
        showBlockingDialog("NOT MATCHED", message);
        refresh();
    }

    private void loadRecords() {
        File file = new File(getFilesDir(), LOG_FILE);
        if (!file.exists()) return;
        try (BufferedReader reader = new BufferedReader(new InputStreamReader(new FileInputStream(file), StandardCharsets.UTF_8))) {
            String line;
            while ((line = reader.readLine()) != null) {
                String[] parts = line.split("\t", -1);
                if (parts.length == 6) records.add(parts);
            }
        } catch (IOException ignored) { }
    }

    private void appendToLog(String[] record) throws IOException {
        try (FileOutputStream out = new FileOutputStream(new File(getFilesDir(), LOG_FILE), true)) {
            out.write((String.join("\t", record) + "\n").getBytes(StandardCharsets.UTF_8));
        }
    }

    // Rebuilds the whole workbook: one sheet per date (yyyy-MM-dd), oldest first, newest tab selected.
    private void writeExcel(Uri uri, List<String[]> all) throws IOException {
        Map<String, List<String[]>> sheets = new TreeMap<>();
        for (String[] r : all) {
            String day = r[0].substring(0, 10);
            List<String[]> list = sheets.get(day);
            if (list == null) { list = new ArrayList<>(); sheets.put(day, list); }
            list.add(r);
        }
        if (sheets.isEmpty()) sheets.put(LocalDate.now().toString(), new ArrayList<String[]>());
        byte[] data = XlsxWriter.build(sheets);
        try (OutputStream out = getContentResolver().openOutputStream(uri, "wt")) {
            if (out == null) throw new IOException("cannot open the file");
            out.write(data);
        }
    }

    // ---------- Excel file location ----------
    private void loadExcelUri() {
        String saved = prefs().getString(KEY_URI, "");
        if (saved.isEmpty()) return;
        Uri uri = Uri.parse(saved);
        for (UriPermission p : getContentResolver().getPersistedUriPermissions()) {
            if (p.getUri().equals(uri) && p.isWritePermission()) { excelUri = uri; return; }
        }
    }

    private SharedPreferences prefs() {
        return getSharedPreferences(PREFS, MODE_PRIVATE);
    }

    private void pickFile() {
        Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType(XLSX_MIME);
        intent.putExtra(Intent.EXTRA_TITLE, DEFAULT_FILE_NAME);
        startActivityForResult(intent, REQ_PICK_FILE);
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode != REQ_PICK_FILE) return;
        if (resultCode != RESULT_OK || data == null || data.getData() == null) {
            if (excelUri == null) setStatus(ERROR, "No Excel file chosen. Tap \"Choose file\" to continue.");
            return;
        }
        final Uri uri = data.getData();
        try {
            getContentResolver().takePersistableUriPermission(uri,
                    Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION);
        } catch (Exception ignored) { }
        excelUri = uri;
        prefs().edit().putString(KEY_URI, uri.toString()).apply();
        refresh();
        setStatus(INFO, "Excel file ready. Tap the Inner NFC card.");
        final List<String[]> snapshot = new ArrayList<>(records);
        executor.execute(() -> {
            String message;
            try { writeExcel(uri, snapshot); message = "Excel file created."; }
            catch (Exception e) { message = "Could not write the Excel file: " + e.getMessage(); }
            final String text = message;
            runOnUiThread(() -> Toast.makeText(this, text, Toast.LENGTH_LONG).show());
        });
    }

    private String fileName(Uri uri) {
        try (Cursor c = getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) return c.getString(0);
        } catch (Exception ignored) { }
        return DEFAULT_FILE_NAME;
    }

    // ---------- UI ----------
    private int dp(int v) {
        return (int) (v * getResources().getDisplayMetrics().density);
    }

    private GradientDrawable box(int fill, int radiusDp) {
        GradientDrawable d = new GradientDrawable();
        d.setColor(fill);
        d.setCornerRadius(dp(radiusDp));
        return d;
    }

    private TextView text(String value, int sp, int color, boolean bold) {
        TextView t = new TextView(this);
        t.setText(value);
        t.setTextSize(sp);
        t.setTextColor(color);
        if (bold) t.setTypeface(Typeface.DEFAULT_BOLD);
        return t;
    }

    private LinearLayout card() {
        LinearLayout c = new LinearLayout(this);
        c.setOrientation(LinearLayout.VERTICAL);
        c.setPadding(dp(16), dp(14), dp(16), dp(14));
        c.setBackground(box(Color.WHITE, 14));
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        lp.topMargin = dp(12);
        c.setLayoutParams(lp);
        return c;
    }

    private Button button(String label, int bg, int fg, View.OnClickListener click) {
        Button b = new Button(this);
        b.setText(label);
        b.setAllCaps(false);
        b.setTextColor(fg);
        b.setBackground(box(bg, 10));
        b.setOnClickListener(click);
        return b;
    }

    private void buildUi() {
        ScrollView scroll = new ScrollView(this);
        scroll.setBackgroundColor(Color.parseColor("#F1F5F9"));
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);
        root.setPadding(dp(16), dp(20), dp(16), dp(20));
        scroll.addView(root);

        root.addView(text("Vendor NFC Recorder", 22, Color.parseColor("#0F172A"), true));
        root.addView(text("Scan the Inner card, then the Outer card.", 14, Color.parseColor("#64748B"), false));

        nfcText = text("", 14, Color.parseColor("#1E40AF"), true);
        nfcText.setPadding(dp(14), dp(12), dp(14), dp(12));
        LinearLayout.LayoutParams nfcLp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        nfcLp.topMargin = dp(14);
        nfcText.setLayoutParams(nfcLp);
        root.addView(nfcText);

        LinearLayout fileCard = card();
        fileCard.addView(text("Excel file", 12, Color.parseColor("#64748B"), true));
        fileText = text("", 16, Color.parseColor("#0F172A"), true);
        fileCard.addView(fileText);
        fileCard.addView(button("Change file", Color.parseColor("#E2E8F0"), Color.parseColor("#0F172A"), v -> {
            if (!busy) pickFile();
        }));
        root.addView(fileCard);

        LinearLayout scanCard = card();
        scanCard.addView(text("1  Inner NFC card", 13, Color.parseColor("#1D4ED8"), true));
        innerValueText = text("", 20, Color.parseColor("#0F172A"), true);
        innerUidText = text("", 13, Color.parseColor("#64748B"), false);
        scanCard.addView(innerValueText);
        scanCard.addView(innerUidText);
        TextView outerLabel = text("2  Outer NFC card", 13, Color.parseColor("#1D4ED8"), true);
        outerLabel.setPadding(0, dp(14), 0, 0);
        scanCard.addView(outerLabel);
        outerValueText = text("", 20, Color.parseColor("#0F172A"), true);
        outerUidText = text("", 13, Color.parseColor("#64748B"), false);
        scanCard.addView(outerValueText);
        scanCard.addView(outerUidText);
        root.addView(scanCard);

        statusText = text("", 16, Color.parseColor("#1E40AF"), true);
        statusText.setPadding(dp(16), dp(14), dp(16), dp(14));
        LinearLayout.LayoutParams stLp = new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        stLp.topMargin = dp(12);
        statusText.setLayoutParams(stLp);
        root.addView(statusText);

        countText = text("", 14, Color.parseColor("#475569"), false);
        countText.setGravity(Gravity.CENTER);
        countText.setPadding(0, dp(12), 0, dp(4));
        root.addView(countText);

        root.addView(button("Clear & rescan", Color.parseColor("#E2E8F0"), Color.parseColor("#0F172A"), v -> {
            if (busy) return;
            resetScan();
            setStatus(INFO, "Cleared. Tap the Inner NFC card.");
        }));

        setContentView(scroll);
    }

    private void refresh() {
        fileText.setText(excelUri == null ? "Not chosen yet" : fileName(excelUri));
        innerValueText.setText(innerValue.isEmpty() ? "Waiting for card..." : innerValue);
        innerUidText.setText(innerUid.isEmpty() ? "" : "MAC / UID: " + innerUid);
        outerValueText.setText(outerValue.isEmpty() ? "Waiting for card..." : outerValue);
        outerUidText.setText(outerUid.isEmpty() ? "" : "MAC / UID: " + outerUid);
        String today = LocalDate.now().toString();
        int count = 0;
        for (String[] r : records) if (r[0].startsWith(today)) count++;
        countText.setText("Records saved today: " + count + "   |   Total: " + records.size());
    }

    private void setStatus(int type, String message) {
        int bg, fg;
        switch (type) {
            case OK: bg = Color.parseColor("#DCFCE7"); fg = Color.parseColor("#166534"); break;
            case ERROR: bg = Color.parseColor("#FEE2E2"); fg = Color.parseColor("#991B1B"); break;
            case SAVING: bg = Color.parseColor("#FEF3C7"); fg = Color.parseColor("#92400E"); break;
            default: bg = Color.parseColor("#DBEAFE"); fg = Color.parseColor("#1E40AF");
        }
        statusText.setText(message);
        statusText.setTextColor(fg);
        statusText.setBackground(box(bg, 12));
    }

    private void updateNfcState() {
        int bg, fg;
        if (nfcAdapter == null) {
            nfcText.setText("This device has no NFC reader.");
            bg = Color.parseColor("#FEF3C7"); fg = Color.parseColor("#92400E");
            nfcText.setOnClickListener(null);
        } else if (!nfcAdapter.isEnabled()) {
            nfcText.setText("NFC is switched off. Tap here to open NFC settings, turn it on, then come back.");
            bg = Color.parseColor("#FEE2E2"); fg = Color.parseColor("#991B1B");
            nfcText.setOnClickListener(v -> startActivity(new Intent(Settings.ACTION_NFC_SETTINGS)));
        } else {
            nfcText.setText("NFC reader ready - hold the card against the back of the device.");
            bg = Color.parseColor("#DCFCE7"); fg = Color.parseColor("#166534");
            nfcText.setOnClickListener(null);
        }
        nfcText.setTextColor(fg);
        nfcText.setBackground(box(bg, 12));
    }
}
