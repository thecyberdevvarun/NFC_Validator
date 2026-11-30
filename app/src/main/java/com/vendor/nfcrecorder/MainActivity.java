package com.vendor.nfcrecorder;

import android.app.Activity;
import android.app.Dialog;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.UriPermission;
import android.content.res.ColorStateList;
import android.database.Cursor;
import android.graphics.Color;
import android.graphics.Typeface;
import android.graphics.drawable.ColorDrawable;
import android.graphics.drawable.GradientDrawable;
import android.graphics.drawable.RippleDrawable;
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
import android.text.TextUtils;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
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
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * NFC Validator App.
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

    // The NFC value is the 20-digit serial stored in the card's NDEF data. Change this if your cards differ.
    private static final Pattern SERIAL = Pattern.compile("\\d{20}");
    private static final DateTimeFormatter STAMP = DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss");

    private static final int INFO = 0, SAVING = 1, OK = 2, ERROR = 3;

    private final ExecutorService executor = Executors.newSingleThreadExecutor();
    private final ScanSession session = new ScanSession(); // scan rules + records (plain Java, unit-tested)
    private NfcAdapter nfcAdapter;
    private Uri excelUri;

    private boolean busy = false; // true while saving or while the NOT MATCHED popup is open

    private TextView fileText, nfcText, innerValueText, innerUidText, innerChip, outerValueText, outerUidText, outerChip,
            statusTitle, statusText, todayText, totalText;
    private LinearLayout statusBox;

    // ---------- lifecycle ----------
    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON);
        getWindow().setStatusBarColor(C_NAVY);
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
        ScanSession.Outcome o = session.onTag(uid, serial, SystemClock.elapsedRealtime(),
                LocalDateTime.now().format(STAMP));
        switch (o.kind) {
            case IGNORED:
                return;
            case PROMPT:
                refresh();
                setStatus(INFO, o.message);
                return;
            case REJECTED:
                setStatus(ERROR, o.message);
                return;
            case DUPLICATE:
                refresh();
                showDuplicate(o.duplicate, o.which);
                return;
            case SAVE:
                refresh();
                saveRecord(o.record);
                return;
        }
    }

    private void resetScan() {
        session.reset();
        refresh();
    }

    // ---------- duplicate popup (the rule itself lives in ScanSession.findDuplicate) ----------
    private void showDuplicate(String[] first, String which) {
        String message = "This " + which + " NFC card was already recorded. Nothing was saved."
                + "\n\nFirst recorded: " + first[0]
                + "\nExcel sheet: " + first[0].substring(0, 10) + ", Sr. No. " + session.serialNo(first)
                + "\nInner: " + first[1] + "\nOuter: " + first[3];
        setStatus(ERROR, "DUPLICATE - this " + which + " NFC card was already recorded. Not saved.");
        showBlockingDialog("DUPLICATE CARD", message, C_ORANGE);
    }

    // Popup that stays until Close is pressed. Scans are ignored meanwhile, and the scan restarts on Close.
    private void showBlockingDialog(String title, String message, int accent) {
        busy = true;
        final Dialog dialog = new Dialog(this);
        dialog.requestWindowFeature(Window.FEATURE_NO_TITLE);

        LinearLayout panel = new LinearLayout(this);
        panel.setOrientation(LinearLayout.VERTICAL);
        panel.setGravity(Gravity.CENTER_HORIZONTAL);
        panel.setPadding(dp(24), dp(24), dp(24), dp(20));
        panel.setBackground(box(Color.WHITE, 22));

        TextView badge = text("!", 30, Color.WHITE, true);
        badge.setGravity(Gravity.CENTER);
        badge.setBackground(oval(accent));
        panel.addView(badge, new LinearLayout.LayoutParams(dp(60), dp(60)));

        TextView titleView = text(title, 22, accent, true);
        titleView.setGravity(Gravity.CENTER);
        titleView.setPadding(0, dp(14), 0, 0);
        panel.addView(titleView);

        TextView messageView = text(message, 15, Color.parseColor("#334155"), false);
        messageView.setGravity(Gravity.CENTER);
        messageView.setPadding(0, dp(10), 0, dp(18));
        panel.addView(messageView);

        panel.addView(button("Close", C_BLUE, Color.WHITE, 0, v -> {
            dialog.dismiss();
            busy = false;
            resetScan();
            setStatus(INFO, "Ready. Tap the Inner NFC card.");
        }), new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, dp(50)));

        dialog.setContentView(panel);
        dialog.setCancelable(false);
        dialog.setCanceledOnTouchOutside(false);
        dialog.getWindow().setBackgroundDrawable(new ColorDrawable(Color.TRANSPARENT));
        dialog.show();
        dialog.getWindow().setLayout((int) (getResources().getDisplayMetrics().widthPixels * 0.9f),
                ViewGroup.LayoutParams.WRAP_CONTENT);
    }

    // ---------- saving ----------
    private void saveRecord(final String[] record) {
        final String status = record[5];
        final List<String[]> snapshot = new ArrayList<>(session.records());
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
        showBlockingDialog("NOT MATCHED", message, C_RED);
        refresh();
    }

    private void loadRecords() {
        File file = new File(getFilesDir(), LOG_FILE);
        if (!file.exists()) return;
        try (BufferedReader reader = new BufferedReader(new InputStreamReader(new FileInputStream(file), StandardCharsets.UTF_8))) {
            String line;
            while ((line = reader.readLine()) != null) {
                String[] parts = ScanSession.parseLine(line);
                if (parts != null) session.records().add(parts);
            }
        } catch (IOException ignored) { }
    }

    private void appendToLog(String[] record) throws IOException {
        try (FileOutputStream out = new FileOutputStream(new File(getFilesDir(), LOG_FILE), true)) {
            out.write((ScanSession.formatLine(record) + "\n").getBytes(StandardCharsets.UTF_8));
        }
    }

    // Rebuilds the whole workbook: one sheet per date (yyyy-MM-dd), oldest first, newest tab selected.
    private void writeExcel(Uri uri, List<String[]> all) throws IOException {
        Map<String, List<String[]>> sheets = ScanSession.groupByDate(all, LocalDate.now().toString());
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
        final List<String[]> snapshot = new ArrayList<>(session.records());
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
    private static final int C_NAVY = Color.parseColor("#0B2E6F");
    private static final int C_BLUE = Color.parseColor("#1D4ED8");
    private static final int C_BG = Color.parseColor("#F1F5F9");
    private static final int C_TEXT = Color.parseColor("#0F172A");
    private static final int C_MUTED = Color.parseColor("#64748B");
    private static final int C_LINE = Color.parseColor("#CBD5E1");
    private static final int C_RED = Color.parseColor("#DC2626");
    private static final int C_ORANGE = Color.parseColor("#EA580C");
    private static final int C_GREEN = Color.parseColor("#16A34A");
    private static final int MATCH = ViewGroup.LayoutParams.MATCH_PARENT;
    private static final int WRAP = ViewGroup.LayoutParams.WRAP_CONTENT;

    private int dp(int v) {
        return (int) (v * getResources().getDisplayMetrics().density);
    }

    private GradientDrawable box(int fill, int radiusDp) {
        GradientDrawable d = new GradientDrawable();
        d.setColor(fill);
        d.setCornerRadius(dp(radiusDp));
        return d;
    }

    private GradientDrawable oval(int fill) {
        GradientDrawable d = new GradientDrawable();
        d.setShape(GradientDrawable.OVAL);
        d.setColor(fill);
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

    private TextView caption(String value) {
        TextView t = text(value, 11, C_MUTED, true);
        t.setLetterSpacing(0.08f);
        return t;
    }

    private LinearLayout.LayoutParams params(int w, int h, int topDp) {
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(w, h);
        lp.topMargin = dp(topDp);
        return lp;
    }

    private LinearLayout card() {
        LinearLayout c = new LinearLayout(this);
        c.setOrientation(LinearLayout.VERTICAL);
        c.setPadding(dp(16), dp(14), dp(16), dp(14));
        c.setBackground(box(Color.WHITE, 16));
        c.setElevation(dp(2));
        c.setLayoutParams(params(MATCH, WRAP, 12));
        return c;
    }

    // strokeColor 0 = no outline. Gives a rounded button with a touch ripple.
    private Button button(String label, int fill, int textColor, int strokeColor, View.OnClickListener click) {
        GradientDrawable shape = box(fill, 12);
        if (strokeColor != 0) shape.setStroke(dp(1), strokeColor);
        Button b = new Button(this);
        b.setText(label);
        b.setAllCaps(false);
        b.setTextSize(15);
        b.setTypeface(Typeface.DEFAULT_BOLD);
        b.setTextColor(textColor);
        b.setStateListAnimator(null);
        b.setBackground(new RippleDrawable(ColorStateList.valueOf(Color.parseColor("#33000000")), shape, null));
        b.setOnClickListener(click);
        return b;
    }

    // holder = {chip, value, uid} of the card that is built
    private LinearLayout stepCard(String number, String title, TextView[] holder) {
        LinearLayout c = card();
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setGravity(Gravity.CENTER_VERTICAL);

        TextView badge = text(number, 14, Color.WHITE, true);
        badge.setGravity(Gravity.CENTER);
        badge.setBackground(oval(C_BLUE));
        row.addView(badge, new LinearLayout.LayoutParams(dp(28), dp(28)));

        TextView name = text(title, 16, C_TEXT, true);
        name.setPadding(dp(10), 0, 0, 0);
        row.addView(name, new LinearLayout.LayoutParams(0, WRAP, 1f));

        TextView chip = text("", 11, C_MUTED, true);
        chip.setPadding(dp(10), dp(4), dp(10), dp(4));
        row.addView(chip);
        c.addView(row);

        TextView value = text("", 18, C_TEXT, true);
        value.setTypeface(Typeface.MONOSPACE, Typeface.BOLD);
        value.setPadding(0, dp(12), 0, 0);
        TextView uid = text("", 12, C_MUTED, false);
        uid.setTypeface(Typeface.MONOSPACE);
        uid.setPadding(0, dp(2), 0, 0);
        c.addView(value);
        c.addView(uid);
        holder[0] = chip;
        holder[1] = value;
        holder[2] = uid;
        return c;
    }

    private LinearLayout statTile(String label, TextView valueView, boolean left) {
        LinearLayout t = card();
        valueView.setTextSize(28);
        valueView.setTextColor(C_BLUE);
        valueView.setTypeface(Typeface.DEFAULT_BOLD);
        t.addView(valueView);
        t.addView(caption(label));
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(0, WRAP, 1f);
        if (left) lp.rightMargin = dp(6); else lp.leftMargin = dp(6);
        t.setLayoutParams(lp);
        return t;
    }

    private void buildUi() {
        LinearLayout page = new LinearLayout(this);
        page.setOrientation(LinearLayout.VERTICAL);
        page.setBackgroundColor(C_BG);

        // ----- header -----
        LinearLayout header = new LinearLayout(this);
        header.setOrientation(LinearLayout.VERTICAL);
        header.setPadding(dp(20), dp(18), dp(20), dp(24));
        GradientDrawable headerBg = new GradientDrawable(GradientDrawable.Orientation.TL_BR, new int[]{C_NAVY, C_BLUE});
        float r = dp(24);
        headerBg.setCornerRadii(new float[]{0, 0, 0, 0, r, r, r, r});
        header.setBackground(headerBg);
        header.setElevation(dp(4));

        LinearLayout titleRow = new LinearLayout(this);
        titleRow.setOrientation(LinearLayout.HORIZONTAL);
        titleRow.setGravity(Gravity.CENTER_VERTICAL);
        LinearLayout titles = new LinearLayout(this);
        titles.setOrientation(LinearLayout.VERTICAL);
        titles.addView(text("NFC Validator App", 22, Color.WHITE, true));
        titles.addView(text("Inner & Outer NFC card verification", 13, Color.parseColor("#BFDBFE"), false));
        titleRow.addView(titles, new LinearLayout.LayoutParams(0, WRAP, 1f));
        nfcText = text("", 11, Color.WHITE, true);
        nfcText.setLetterSpacing(0.05f);
        nfcText.setPadding(dp(12), dp(6), dp(12), dp(6));
        titleRow.addView(nfcText);
        header.addView(titleRow);
        page.addView(header, new LinearLayout.LayoutParams(MATCH, WRAP));

        // ----- scrolling content -----
        ScrollView scroll = new ScrollView(this);
        LinearLayout body = new LinearLayout(this);
        body.setOrientation(LinearLayout.VERTICAL);
        body.setPadding(dp(16), dp(4), dp(16), dp(16));
        scroll.addView(body);
        page.addView(scroll, new LinearLayout.LayoutParams(MATCH, 0, 1f));

        LinearLayout fileCard = card();
        fileCard.setOrientation(LinearLayout.HORIZONTAL);
        fileCard.setGravity(Gravity.CENTER_VERTICAL);
        LinearLayout fileInfo = new LinearLayout(this);
        fileInfo.setOrientation(LinearLayout.VERTICAL);
        fileInfo.addView(caption("SAVING TO EXCEL FILE"));
        fileText = text("", 16, C_TEXT, true);
        fileText.setSingleLine(true);
        fileText.setEllipsize(TextUtils.TruncateAt.END);
        fileInfo.addView(fileText);
        fileCard.addView(fileInfo, new LinearLayout.LayoutParams(0, WRAP, 1f));
        Button change = button("Change file", Color.WHITE, C_BLUE, C_LINE, v -> {
            if (!busy) pickFile();
        });
        change.setPadding(dp(14), 0, dp(14), 0);
        fileCard.addView(change, new LinearLayout.LayoutParams(WRAP, dp(40)));
        body.addView(fileCard);

        TextView[] inner = new TextView[3];
        TextView[] outer = new TextView[3];
        body.addView(stepCard("1", "Inner NFC card", inner));
        body.addView(stepCard("2", "Outer NFC card", outer));
        innerChip = inner[0]; innerValueText = inner[1]; innerUidText = inner[2];
        outerChip = outer[0]; outerValueText = outer[1]; outerUidText = outer[2];

        statusBox = new LinearLayout(this);
        statusBox.setOrientation(LinearLayout.VERTICAL);
        statusBox.setPadding(dp(16), dp(14), dp(16), dp(14));
        statusTitle = text("", 11, C_BLUE, true);
        statusTitle.setLetterSpacing(0.1f);
        statusText = text("", 16, C_BLUE, true);
        statusBox.addView(statusTitle);
        statusBox.addView(statusText);
        body.addView(statusBox, params(MATCH, WRAP, 12));

        LinearLayout stats = new LinearLayout(this);
        stats.setOrientation(LinearLayout.HORIZONTAL);
        todayText = text("0", 28, C_BLUE, true);
        totalText = text("0", 28, C_BLUE, true);
        stats.addView(statTile("SAVED TODAY", todayText, true));
        stats.addView(statTile("TOTAL RECORDS", totalText, false));
        body.addView(stats, params(MATCH, WRAP, 0));

        body.addView(button("Clear & rescan", Color.WHITE, C_BLUE, C_BLUE, v -> {
            if (busy) return;
            resetScan();
            setStatus(INFO, "Cleared. Tap the Inner NFC card.");
        }), params(MATCH, dp(50), 14));

        // ----- footer -----
        View divider = new View(this);
        divider.setBackgroundColor(C_LINE);
        page.addView(divider, new LinearLayout.LayoutParams(MATCH, dp(1)));
        LinearLayout footer = new LinearLayout(this);
        footer.setOrientation(LinearLayout.VERTICAL);
        footer.setGravity(Gravity.CENTER_HORIZONTAL);
        footer.setBackgroundColor(Color.WHITE);
        footer.setPadding(dp(16), dp(10), dp(16), dp(10));
        TextView copyright = text("\u00A9 " + LocalDate.now().getYear() + " MES Team, Western Refrigerator Pvt Ltd", 12, C_TEXT, true);
        copyright.setGravity(Gravity.CENTER);
        TextView built = text("Built by MES Team  \u00B7  All rights reserved", 11, C_MUTED, false);
        built.setGravity(Gravity.CENTER);
        footer.addView(copyright);
        footer.addView(built);
        page.addView(footer, new LinearLayout.LayoutParams(MATCH, WRAP));

        setContentView(page);
    }

    private void setChip(TextView chip, boolean captured) {
        chip.setText(captured ? "CAPTURED" : "WAITING");
        chip.setTextColor(captured ? Color.parseColor("#166534") : C_MUTED);
        chip.setBackground(box(captured ? Color.parseColor("#DCFCE7") : Color.parseColor("#E2E8F0"), 20));
    }

    private void refresh() {
        fileText.setText(excelUri == null ? "Not chosen yet" : fileName(excelUri));
        boolean haveInner = !session.innerValue().isEmpty();
        boolean haveOuter = !session.outerValue().isEmpty();
        innerValueText.setText(haveInner ? session.innerValue() : "Waiting for card...");
        innerValueText.setTextColor(haveInner ? C_TEXT : C_MUTED);
        innerUidText.setText(haveInner ? "MAC  " + session.innerUid() : "");
        outerValueText.setText(haveOuter ? session.outerValue() : "Waiting for card...");
        outerValueText.setTextColor(haveOuter ? C_TEXT : C_MUTED);
        outerUidText.setText(haveOuter ? "MAC  " + session.outerUid() : "");
        setChip(innerChip, haveInner);
        setChip(outerChip, haveOuter);
        todayText.setText(String.valueOf(session.countOnDay(LocalDate.now().toString())));
        totalText.setText(String.valueOf(session.records().size()));
    }

    private void setStatus(int type, String message) {
        int bg, fg;
        String title;
        switch (type) {
            case OK: bg = Color.parseColor("#DCFCE7"); fg = Color.parseColor("#166534"); title = "SAVED"; break;
            case ERROR: bg = Color.parseColor("#FEE2E2"); fg = Color.parseColor("#991B1B"); title = "ATTENTION"; break;
            case SAVING: bg = Color.parseColor("#FEF3C7"); fg = Color.parseColor("#92400E"); title = "SAVING"; break;
            default: bg = Color.parseColor("#DBEAFE"); fg = Color.parseColor("#1E40AF"); title = "READY";
        }
        statusTitle.setText(title);
        statusTitle.setTextColor(fg);
        statusText.setText(message);
        statusText.setTextColor(fg);
        statusBox.setBackground(box(bg, 14));
    }

    private void updateNfcState() {
        int bg;
        String label;
        if (nfcAdapter == null) {
            label = "\u25CF  NO NFC";
            bg = Color.parseColor("#D97706");
            nfcText.setOnClickListener(null);
        } else if (!nfcAdapter.isEnabled()) {
            label = "\u25CF  NFC OFF - TAP TO FIX";
            bg = C_RED;
            nfcText.setOnClickListener(v -> startActivity(new Intent(Settings.ACTION_NFC_SETTINGS)));
        } else {
            label = "\u25CF  NFC READY";
            bg = C_GREEN;
            nfcText.setOnClickListener(null);
        }
        nfcText.setText(label);
        nfcText.setBackground(box(bg, 20));
    }
}