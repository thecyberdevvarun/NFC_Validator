package com.vendor.nfcrecorder;

import com.vendor.nfcrecorder.ScanSession.Kind;
import com.vendor.nfcrecorder.ScanSession.Outcome;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.Map;

/**
 * Runs the real ScanSession and XlsxWriter code (the same classes the Android app uses) on a normal JVM.
 * Usage: TestSuite <outputDir>
 * Writes: logic-results.tsv, sample_run_log.tsv, samples/*.xlsx, work/*.xlsx (files checked afterwards by verify_xlsx.py)
 */
public class TestSuite {
    interface Body { String run() throws Exception; }

    static final List<String[]> RESULTS = new ArrayList<>();

    static void test(String id, String feature, String scenario, String steps, String expected, Body body) {
        String status = "PASS", actual;
        try {
            actual = body.run();
        } catch (Throwable t) {
            status = "FAIL";
            actual = t.getClass().getSimpleName() + ": " + t.getMessage();
        }
        RESULTS.add(new String[]{id, feature, scenario, steps, expected, actual, status});
    }

    static void check(boolean ok, String message) {
        if (!ok) throw new AssertionError(message);
    }

    // ---- helpers ----
    static String v(int n) { return String.format("%020d", n); }             // 20-digit NFC value
    static String u(int n) {                                                   // card ID (UID / "MAC")
        return String.format("04:%02X:%02X:%02X:%02X:A1:B2", (n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255);
    }

    /** A session plus a fake clock, so taps get increasing timestamps. */
    static final class Rig {
        final ScanSession s = new ScanSession();
        long t = 0;
        int sec = 0;
        String day = "2026-11-28";
        String hour = "10";

        Outcome tapAfter(long ms, String uid, String serial) {
            t += ms;
            sec++;
            return s.onTag(uid, serial, t, String.format("%s %s:%02d:%02d", day, hour, (sec / 60) % 60, sec % 60));
        }
        Outcome tap(String uid, String serial) { return tapAfter(10000, uid, serial); }
        Outcome pair(String innerUid, String innerVal, String outerUid, String outerVal) {
            tap(innerUid, innerVal);
            return tap(outerUid, outerVal);
        }
    }

    static String describe(Outcome o) { return o.kind + (o.which != null ? "(" + o.which + ")" : ""); }

    // =====================================================================
    public static void main(String[] args) throws Exception {
        Path out = Paths.get(args.length > 0 ? args[0] : "test-output");
        Files.createDirectories(out.resolve("samples"));
        Files.createDirectories(out.resolve("work/cumulative"));

        scanFlowTests();
        duplicateTests();
        dataTests();
        logTests();
        writerTests();
        generateOutputs(out);

        StringBuilder tsv = new StringBuilder();
        int pass = 0;
        for (String[] r : RESULTS) {
            for (int i = 0; i < r.length; i++) r[i] = r[i].replace("\t", " ").replace("\r", " ").replace("\n", " | ");
            tsv.append(String.join("\t", r)).append("\n");
            if (r[6].equals("PASS")) pass++;
        }
        Files.write(out.resolve("logic-results.tsv"), tsv.toString().getBytes(StandardCharsets.UTF_8));
        System.out.println("Java tests: " + pass + " passed, " + (RESULTS.size() - pass) + " failed, " + RESULTS.size() + " total");
        for (String[] r : RESULTS) if (!r[6].equals("PASS")) System.out.println("  FAIL " + r[0] + " " + r[2] + " -> " + r[5]);
        System.exit(pass == RESULTS.size() ? 0 : 1);
    }

    // ---------------- scan flow ----------------
    static void scanFlowTests() {
        test("T01", "Scan flow", "Matching pair is saved as MATCHED",
                "Tap Inner (value A, card 1). Tap Outer (value A, card 2).",
                "Inner is accepted. Outer completes the pair: 1 record, status MATCHED, correct values and card IDs.", () -> {
            Rig r = new Rig();
            Outcome a = r.tap(u(1), v(1));
            check(a.kind == Kind.PROMPT, "Inner tap should be PROMPT, got " + a.kind);
            Outcome b = r.tap(u(2), v(1));
            check(b.kind == Kind.SAVE, "Outer tap should be SAVE, got " + b.kind);
            String[] rec = b.record;
            check(rec[1].equals(v(1)) && rec[2].equals(u(1)) && rec[3].equals(v(1)) && rec[4].equals(u(2)) && rec[5].equals("MATCHED"),
                    "record wrong: " + Arrays.toString(rec));
            check(r.s.records().size() == 1, "expected 1 record");
            return "PROMPT, then SAVE. Record = " + Arrays.toString(rec);
        });

        test("T02", "Scan flow", "Different values are saved as NOT MATCHED",
                "Tap Inner (value A). Tap Outer (value B).",
                "Pair is saved with status NOT MATCHED (so the Excel Status column shows it).", () -> {
            Rig r = new Rig();
            Outcome b = r.pair(u(1), v(1), u(2), v(2));
            check(b.kind == Kind.SAVE, "expected SAVE, got " + b.kind);
            check(b.record[5].equals("NOT MATCHED"), "status was " + b.record[5]);
            check(!b.record[1].equals(b.record[3]), "values should differ");
            return "SAVE with status " + b.record[5];
        });

        test("T03", "Scan flow", "Unreadable card (no 20-digit serial) is rejected",
                "Tap a card that has no readable serial. Then tap a good card.",
                "Error shown, nothing captured. The next good card is accepted as Inner.", () -> {
            Rig r = new Rig();
            Outcome a = r.tap(u(9), null);
            check(a.kind == Kind.REJECTED, "expected REJECTED, got " + a.kind);
            check(r.s.innerValue().isEmpty(), "inner must stay empty");
            Outcome b = r.tap(u(1), v(1));
            check(b.kind == Kind.PROMPT && r.s.innerValue().equals(v(1)), "good card should become Inner");
            return "REJECTED (inner empty), then next card -> PROMPT";
        });

        test("T04", "Scan flow", "Same physical card tapped again as Outer is rejected",
                "Tap Inner. Wait 5 s. Tap the same card again.",
                "Rejected with 'Inner card again' message. No record. Inner stays captured.", () -> {
            Rig r = new Rig();
            r.tap(u(1), v(1));
            Outcome b = r.tapAfter(5000, u(1), v(1));
            check(b.kind == Kind.REJECTED, "expected REJECTED, got " + b.kind);
            check(b.message.contains("Inner card again"), "message was: " + b.message);
            check(r.s.records().isEmpty(), "no record expected");
            check(r.s.innerValue().equals(v(1)), "inner must be kept");
            return "REJECTED: \"" + b.message + "\"";
        });

        test("T05", "Scan flow", "Card held on the reader (reported twice) is ignored",
                "Tap Inner at 0 ms. Same card reported again at 800 ms. Reported again 1600 ms later.",
                "800 ms report is ignored. A genuine re-tap after the 1.5 s window is processed (here: rejected as same card).", () -> {
            Rig r = new Rig();
            Outcome a = r.tapAfter(0, u(1), v(1));
            Outcome b = r.tapAfter(800, u(1), v(1));
            Outcome c = r.tapAfter(1600, u(1), v(1));
            check(a.kind == Kind.PROMPT, "first: " + a.kind);
            check(b.kind == Kind.IGNORED, "held repeat should be IGNORED, got " + b.kind);
            check(c.kind == Kind.REJECTED, "late re-tap should be REJECTED, got " + c.kind);
            return "PROMPT, IGNORED, REJECTED";
        });

        test("T06", "Scan flow", "A different card inside the debounce window is NOT ignored",
                "Tap Inner at 0 ms. Tap a different Outer card 100 ms later.",
                "The second card is processed immediately and the pair is saved.", () -> {
            Rig r = new Rig();
            r.tapAfter(0, u(1), v(1));
            Outcome b = r.tapAfter(100, u(2), v(1));
            check(b.kind == Kind.SAVE, "expected SAVE, got " + b.kind);
            return "SAVE (" + b.record[5] + ")";
        });

        test("T07", "Scan flow", "Clear & rescan resets the pair",
                "Tap Inner. Press Clear & rescan. Tap a card.",
                "Inner/Outer fields are empty after reset; the next card is treated as Inner again.", () -> {
            Rig r = new Rig();
            r.tap(u(1), v(1));
            r.s.reset();
            check(r.s.innerValue().isEmpty() && r.s.innerUid().isEmpty(), "inner not cleared");
            Outcome b = r.tap(u(3), v(3));
            check(b.kind == Kind.PROMPT, "expected PROMPT, got " + b.kind);
            check(r.s.records().isEmpty(), "no record expected");
            return "After reset the next tap is PROMPT (Inner)";
        });

        test("T08", "Scan flow", "Operator can continue after a NOT MATCHED pair",
                "Scan a mismatching pair. Press Close (reset). Scan a new matching pair.",
                "2 records: NOT MATCHED, then MATCHED.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(2));
            r.s.reset();
            Outcome b = r.pair(u(3), v(3), u(4), v(3));
            check(b.kind == Kind.SAVE && b.record[5].equals("MATCHED"), "second pair should be MATCHED");
            check(r.s.records().size() == 2, "expected 2 records");
            return "Statuses: " + r.s.records().get(0)[5] + ", " + r.s.records().get(1)[5];
        });

        test("T09", "Scan flow", "Ten consecutive different pairs are all saved in order",
                "Scan 10 distinct matching pairs, resetting after each.",
                "10 MATCHED records in scan order, no ignored or lost taps.", () -> {
            Rig r = new Rig();
            for (int i = 1; i <= 10; i++) {
                Outcome o = r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i));
                check(o.kind == Kind.SAVE, "pair " + i + " gave " + o.kind);
                r.s.reset();
            }
            check(r.s.records().size() == 10, "size " + r.s.records().size());
            for (int i = 0; i < 10; i++) check(r.s.records().get(i)[1].equals(v(i + 1)), "order wrong at " + i);
            return "10 records saved in order";
        });
    }

    // ---------------- duplicates ----------------
    static void duplicateTests() {
        test("T10", "Duplicate check", "Re-scanning an already recorded cabinet is blocked at Inner",
                "Scan and save a MATCHED pair. Reset. Tap the same Inner card again.",
                "DUPLICATE (Inner) popup. No new record.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            r.s.reset();
            Outcome o = r.tap(u(1), v(1));
            check(o.kind == Kind.DUPLICATE && "Inner".equals(o.which), "got " + describe(o));
            check(r.s.records().size() == 1, "record count changed");
            check(r.s.innerValue().isEmpty(), "duplicate must not be captured as Inner");
            return describe(o) + ", records still 1";
        });

        test("T11", "Duplicate check", "Outer card with an already-used value is blocked at Outer",
                "Save pair (value 1). Scan new Inner (value 3). Tap an Outer card whose value is 1.",
                "DUPLICATE (Outer). Nothing saved.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            r.s.reset();
            r.tap(u(3), v(3));
            Outcome o = r.tap(u(9), v(1));
            check(o.kind == Kind.DUPLICATE && "Outer".equals(o.which), "got " + describe(o));
            check(r.s.records().size() == 1, "record count changed");
            return describe(o);
        });

        test("T12", "Duplicate check", "Duplicate is caught by card ID even when the value is different",
                "Save pair (cards 1 and 2). Reset. Tap card 1 again but reporting a different value.",
                "DUPLICATE (Inner): the physical card (UID) was already used.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            r.s.reset();
            Outcome o = r.tap(u(1), v(5));
            check(o.kind == Kind.DUPLICATE, "got " + describe(o));
            return describe(o);
        });

        test("T13", "Duplicate check", "Reused Outer card ID is blocked even though the pair would match",
                "Save pair (cards 1,2). Scan Inner card 3 (value 3). Tap Outer = card 2 reading value 3.",
                "DUPLICATE (Outer) because card 2 was already recorded.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            r.s.reset();
            r.tap(u(3), v(3));
            Outcome o = r.tap(u(2), v(3));
            check(o.kind == Kind.DUPLICATE && "Outer".equals(o.which), "got " + describe(o));
            return describe(o);
        });

        test("T14", "Duplicate check", "NOT MATCHED records do not count as duplicates",
                "Save a NOT MATCHED pair. Reset. Tap the same Inner card again.",
                "Accepted as a normal Inner (PROMPT): a defective cabinet can be rescanned after replacing a card.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(2));
            r.s.reset();
            Outcome o = r.tap(u(1), v(1));
            check(o.kind == Kind.PROMPT, "got " + describe(o));
            return describe(o);
        });

        test("T15", "Duplicate check", "Duplicate check covers earlier dates; popup shows the right sheet and Sr. No.",
                "Save 3 records on 2026-11-26 (card pair #2 is the one reused). Next day tap that Inner card again.",
                "DUPLICATE; first record is dated 2026-11-26 and its Sr. No. in that sheet is 2.", () -> {
            Rig r = new Rig();
            r.day = "2026-11-26";
            for (int i = 1; i <= 3; i++) { r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i)); r.s.reset(); }
            r.day = "2026-11-27";
            Outcome o = r.tap(u(3), v(2));
            check(o.kind == Kind.DUPLICATE, "got " + describe(o));
            check(o.duplicate[0].startsWith("2026-11-26"), "date " + o.duplicate[0]);
            int sr = r.s.serialNo(o.duplicate);
            check(sr == 2, "Sr. No. was " + sr);
            return "DUPLICATE of record from " + o.duplicate[0] + ", Sr. No. " + sr;
        });

        test("T16", "Duplicate check", "Duplicate memory survives an app restart (log reload)",
                "Save a pair. Write it to the log line format, load it into a brand-new session, tap the same card.",
                "DUPLICATE is still detected after the 'restart'.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            ScanSession fresh = new ScanSession();
            for (String[] rec : r.s.records()) {
                String[] parsed = ScanSession.parseLine(ScanSession.formatLine(rec));
                check(parsed != null, "line did not parse");
                fresh.records().add(parsed);
            }
            Outcome o = fresh.onTag(u(1), v(1), 0, "2026-11-28 11:00:00");
            check(o.kind == Kind.DUPLICATE, "got " + describe(o));
            return describe(o) + " in a new session";
        });

        test("T17", "Duplicate check", "50 distinct pairs produce no false duplicates",
                "Scan 50 pairs with all-different values and card IDs.",
                "All 50 saved; zero DUPLICATE outcomes.", () -> {
            Rig r = new Rig();
            int dups = 0;
            for (int i = 1; i <= 50; i++) {
                Outcome o = r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i));
                if (o.kind == Kind.DUPLICATE) dups++;
                r.s.reset();
            }
            check(dups == 0, dups + " false duplicates");
            check(r.s.records().size() == 50, "size " + r.s.records().size());
            return "50 saved, 0 false duplicates";
        });

        test("T18", "Duplicate check", "Scanning continues normally after a duplicate popup",
                "Trigger a duplicate. Press Close (reset). Scan a new unique pair.",
                "New pair saved as MATCHED; duplicate attempt left no trace in the records.", () -> {
            Rig r = new Rig();
            r.pair(u(1), v(1), u(2), v(1));
            r.s.reset();
            Outcome d = r.tap(u(1), v(1));
            check(d.kind == Kind.DUPLICATE, "setup");
            r.s.reset();
            Outcome o = r.pair(u(5), v(5), u(6), v(5));
            check(o.kind == Kind.SAVE && r.s.records().size() == 2, "expected 2 records");
            return "SAVE, total records 2";
        });
    }

    // ---------------- grouping by date ----------------
    static void dataTests() {
        test("T20", "Date-wise sheets", "Records are grouped into one sheet per date, oldest first",
                "Records dated 11-27, 11-26, 11-28, 11-26 (out of order).",
                "3 sheets in order 2026-11-26, 2026-11-27, 2026-11-28 with 2, 1, 1 records.", () -> {
            List<String[]> all = new ArrayList<>();
            all.add(new String[]{"2026-11-27 09:00:00", v(1), u(1), v(1), u(2), "MATCHED"});
            all.add(new String[]{"2026-11-26 09:00:00", v(2), u(3), v(2), u(4), "MATCHED"});
            all.add(new String[]{"2026-11-28 09:00:00", v(3), u(5), v(3), u(6), "MATCHED"});
            all.add(new String[]{"2026-11-26 10:00:00", v(4), u(7), v(4), u(8), "MATCHED"});
            Map<String, List<String[]>> m = ScanSession.groupByDate(all, "2026-11-28");
            check(new ArrayList<>(m.keySet()).equals(Arrays.asList("2026-11-26", "2026-11-27", "2026-11-28")), "keys " + m.keySet());
            check(m.get("2026-11-26").size() == 2 && m.get("2026-11-27").size() == 1 && m.get("2026-11-28").size() == 1, "sizes");
            return "Sheets " + m.keySet() + " sizes 2,1,1";
        });

        test("T21", "Date-wise sheets", "No records yet: a single empty sheet for today is produced",
                "Group an empty record list.",
                "One sheet named with today's date and no rows (a workbook needs at least one sheet).", () -> {
            Map<String, List<String[]>> m = ScanSession.groupByDate(new ArrayList<String[]>(), "2026-11-28");
            check(m.size() == 1 && m.containsKey("2026-11-28") && m.get("2026-11-28").isEmpty(), "got " + m);
            return "Sheets " + m.keySet() + ", 0 rows";
        });

        test("T22", "Date-wise sheets", "Midnight rollover starts a new sheet",
                "Records at 23:59:59 and 00:00:01 on the next day.",
                "Two sheets, one record each.", () -> {
            List<String[]> all = new ArrayList<>();
            all.add(new String[]{"2026-11-28 23:59:59", v(1), u(1), v(1), u(2), "MATCHED"});
            all.add(new String[]{"2026-11-29 00:00:01", v(2), u(3), v(2), u(4), "MATCHED"});
            Map<String, List<String[]>> m = ScanSession.groupByDate(all, "2026-11-29");
            check(m.size() == 2 && m.get("2026-11-28").size() == 1 && m.get("2026-11-29").size() == 1, "got " + m.keySet());
            return "Sheets " + m.keySet();
        });

        test("T23", "Date-wise sheets", "Sr. No. restarts at 1 on every date",
                "2 records on day 1, 3 records on day 2.",
                "serialNo: day 1 -> 1,2. day 2 -> 1,2,3.", () -> {
            Rig r = new Rig();
            r.day = "2026-11-26";
            for (int i = 1; i <= 2; i++) { r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i)); r.s.reset(); }
            r.day = "2026-11-27";
            for (int i = 3; i <= 5; i++) { r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i)); r.s.reset(); }
            List<String[]> rec = r.s.records();
            String got = r.s.serialNo(rec.get(0)) + "," + r.s.serialNo(rec.get(1)) + " | "
                    + r.s.serialNo(rec.get(2)) + "," + r.s.serialNo(rec.get(3)) + "," + r.s.serialNo(rec.get(4));
            check(got.equals("1,2 | 1,2,3"), got);
            return got;
        });

        test("T24", "Date-wise sheets", "'Records saved today' counter counts only today",
                "2 records yesterday, 3 today.",
                "countOnDay(today) = 3, total = 5.", () -> {
            Rig r = new Rig();
            r.day = "2026-11-27";
            for (int i = 1; i <= 2; i++) { r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i)); r.s.reset(); }
            r.day = "2026-11-28";
            for (int i = 3; i <= 5; i++) { r.pair(u(i * 2 - 1), v(i), u(i * 2), v(i)); r.s.reset(); }
            check(r.s.countOnDay("2026-11-28") == 3 && r.s.records().size() == 5, "counts wrong");
            return "today=3, total=5";
        });
    }

    // ---------------- private log ----------------
    static void logTests() {
        test("T30", "Record log", "A record survives the log line round trip",
                "formatLine then parseLine.",
                "Identical 6 fields come back.", () -> {
            String[] rec = {"2026-11-28 10:00:00", v(7), u(7), v(7), u(8), "MATCHED"};
            String[] back = ScanSession.parseLine(ScanSession.formatLine(rec));
            check(back != null && Arrays.equals(rec, back), "mismatch " + Arrays.toString(back));
            return "round trip OK";
        });

        test("T31", "Record log", "Damaged log lines are skipped, not loaded",
                "Parse: empty line, 5 columns, 7 columns, short date.",
                "All four return null.", () -> {
            String[] bad = {"", "a\tb\tc\td\te", "a\tb\tc\td\te\tf\tg", "2026\tv\tu\tv\tu\tMATCHED"};
            for (String line : bad) check(ScanSession.parseLine(line) == null, "accepted: '" + line + "'");
            return "4 bad lines rejected";
        });
    }

    // ---------------- Excel writer (Java side) ----------------
    static void writerTests() {
        test("T40", "Excel writer", "A workbook with no sheets is refused",
                "XlsxWriter.build(empty map).",
                "IOException (an .xlsx with zero sheets would be corrupt).", () -> {
            try {
                XlsxWriter.build(new java.util.TreeMap<String, List<String[]>>());
            } catch (IOException e) {
                return "IOException: " + e.getMessage();
            }
            throw new AssertionError("no exception");
        });
    }

    // =====================================================================
    // Output files for verify_xlsx.py + the sample the user receives
    // =====================================================================
    static void generateOutputs(Path out) throws Exception {
        // 1) realistic 3-day sample through the real scan logic, including blocked duplicates
        Rig r = new Rig();
        StringBuilder log = new StringBuilder("step\tday\tcard_id\tvalue_read\tapp_result\n");
        int step = 0;
        String[][] plan = {
                // day, uid-number, value-number (value 0 = unreadable)
                {"2026-11-26", "1", "1", "2", "1"},     // matched
                {"2026-11-26", "3", "2", "4", "2"},     // matched
                {"2026-11-26", "5", "3", "6", "9"},     // NOT MATCHED
                {"2026-11-26", "7", "4", "8", "4"},     // matched
                {"2026-11-27", "9", "5", "10", "5"},    // matched
                {"2026-11-27", "11", "6", "12", "6"},   // matched
                {"2026-11-27", "13", "7", "14", "8"},   // NOT MATCHED
                {"2026-11-27", "15", "10", "16", "10"}, // matched
                {"2026-11-27", "17", "11", "18", "11"}, // matched
                {"2026-11-28", "19", "12", "20", "12"}, // matched
                {"2026-11-28", "1", "1", "21", "13"},   // DUPLICATE (card 1 was used on 11-26)
                {"2026-11-28", "22", "14", "23", "14"}, // matched
                {"2026-11-28", "3", "2", "25", "15"},   // DUPLICATE (value 2 already recorded)
                {"2026-11-28", "26", "16", "27", "16"}, // matched
        };
        for (String[] p : plan) {
            r.day = p[0];
            String[] taps = {p[1], p[2], p[3], p[4]};
            Outcome a = r.tap(u(Integer.parseInt(taps[0])), v(Integer.parseInt(taps[1])));
            log.append(++step).append('\t').append(p[0]).append('\t').append(u(Integer.parseInt(taps[0]))).append('\t')
                    .append(v(Integer.parseInt(taps[1]))).append('\t').append("Inner tap -> " + describe(a)).append('\n');
            if (a.kind == Kind.DUPLICATE) { r.s.reset(); continue; }
            Outcome b = r.tap(u(Integer.parseInt(taps[2])), v(Integer.parseInt(taps[3])));
            String res = describe(b) + (b.record != null ? " [" + b.record[5] + "]" : "");
            log.append(++step).append('\t').append(p[0]).append('\t').append(u(Integer.parseInt(taps[2]))).append('\t')
                    .append(v(Integer.parseInt(taps[3]))).append('\t').append("Outer tap -> " + res).append('\n');
            r.s.reset();
        }
        Files.write(out.resolve("sample_run_log.tsv"), log.toString().getBytes(StandardCharsets.UTF_8));
        write(out.resolve("samples/NFC_Records_sample.xlsx"),
                XlsxWriter.build(ScanSession.groupByDate(r.s.records(), "2026-11-28")));

        // 2) brand-new file, no scans yet
        write(out.resolve("samples/NFC_Records_empty_new_file.xlsx"),
                XlsxWriter.build(ScanSession.groupByDate(new ArrayList<String[]>(), "2026-11-28")));

        // 3) special characters must be escaped, not break the file
        Map<String, List<String[]>> special = new java.util.TreeMap<>();
        List<String[]> rows = new ArrayList<>();
        rows.add(new String[]{"2026-11-28 10:00:00", "A&B <x> \"q\" 'z'", "04:AA", "tab\there", "04:BB", "MATCHED"});
        special.put("2026-11-28", rows);
        write(out.resolve("work/edge_special_characters.xlsx"), XlsxWriter.build(special));

        // 4) large: 5,000 records over 10 days
        Rig big = new Rig();
        for (int d = 0; d < 10; d++) {
            big.day = String.format("2026-11-%02d", 10 + d);
            for (int i = 0; i < 500; i++) {
                int n = d * 500 + i + 1;
                big.pair(u(n * 2 - 1), v(n), u(n * 2), v(n));
                big.s.reset();
            }
        }
        long t0 = System.nanoTime();
        byte[] bigBytes = XlsxWriter.build(ScanSession.groupByDate(big.s.records(), "2026-11-19"));
        long ms = (System.nanoTime() - t0) / 1000000;
        write(out.resolve("work/edge_large_5000_records.xlsx"), bigBytes);
        Files.write(out.resolve("work/large_build_ms.txt"), (ms + "\n").getBytes(StandardCharsets.UTF_8));

        // 5) cumulative rewrite: the app rewrites the SAME file after every scan; snapshot after each write
        Rig cum = new Rig();
        Path live = out.resolve("work/live_file.xlsx");
        for (int i = 1; i <= 12; i++) {
            cum.day = i <= 7 ? "2026-11-27" : "2026-11-28";
            cum.pair(u(i * 2 - 1), v(i), u(i * 2), v(i));
            cum.s.reset();
            write(live, XlsxWriter.build(ScanSession.groupByDate(cum.s.records(), "2026-11-28")));
            Files.copy(live, out.resolve(String.format("work/cumulative/after_save_%02d.xlsx", i)), StandardCopyOption.REPLACE_EXISTING);
        }
    }

    static void write(Path p, byte[] data) throws IOException {
        Files.write(p, data); // overwrites, like openOutputStream(uri, "wt")
    }
}
