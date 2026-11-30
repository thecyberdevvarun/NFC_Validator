package com.vendor.nfcrecorder;

import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;

/**
 * The scan rules, with no Android code so they can be unit-tested on a normal JVM.
 * A record is: {dateTime, innerValue, innerMac, outerValue, outerMac, status}.
 */
final class ScanSession {
    static final long DEBOUNCE_MS = 1500; // a held card can be reported twice; ignore the same card briefly
    static final String MATCHED = "MATCHED";
    static final String NOT_MATCHED = "NOT MATCHED";

    enum Kind {
        IGNORED,    // nothing to do (the same card reported again within DEBOUNCE_MS)
        PROMPT,     // Inner card accepted; show the message and wait for the Outer card
        REJECTED,   // show the error message; scan state is unchanged
        SAVE,       // a pair is complete: outcome.record was added and must be written to Excel
        DUPLICATE   // the card was already recorded: show a blocking popup, save nothing
    }

    static final class Outcome {
        final Kind kind;
        final String message;
        final String[] record;     // SAVE
        final String[] duplicate;  // DUPLICATE: the earlier record
        final String which;        // DUPLICATE: "Inner" or "Outer"

        Outcome(Kind kind, String message, String[] record, String[] duplicate, String which) {
            this.kind = kind;
            this.message = message;
            this.record = record;
            this.duplicate = duplicate;
            this.which = which;
        }
    }

    private final List<String[]> records = new ArrayList<>();
    private String innerValue = "", innerUid = "", outerValue = "", outerUid = "";
    private String lastUid = "";
    private long lastTime = -1000000000L;

    List<String[]> records() { return records; }
    String innerValue() { return innerValue; }
    String innerUid() { return innerUid; }
    String outerValue() { return outerValue; }
    String outerUid() { return outerUid; }

    void reset() {
        innerValue = innerUid = outerValue = outerUid = "";
    }

    /** One NFC tap. serial is null when no 20-digit value could be read from the card. */
    Outcome onTag(String uid, String serial, long nowMs, String stamp) {
        boolean repeat = uid.equals(lastUid) && nowMs - lastTime < DEBOUNCE_MS;
        lastUid = uid;
        lastTime = nowMs;
        if (repeat) return new Outcome(Kind.IGNORED, "", null, null, null);

        if (serial == null) {
            return new Outcome(Kind.REJECTED,
                    "Could not read a 20-digit serial from this card. Hold it against the reader and try again.",
                    null, null, null);
        }
        if (innerValue.isEmpty()) {
            String[] dup = findDuplicate(serial, uid);
            if (dup != null) return new Outcome(Kind.DUPLICATE, "", null, dup, "Inner");
            innerValue = serial;
            innerUid = uid;
            return new Outcome(Kind.PROMPT, "Inner NFC captured. Tap the Outer NFC card.", null, null, null);
        }
        if (uid.equals(innerUid)) {
            return new Outcome(Kind.REJECTED, "This is the Inner card again. Tap the Outer NFC card.", null, null, null);
        }
        outerValue = serial;
        outerUid = uid;
        String[] dup = findDuplicate(serial, uid);
        if (dup != null) return new Outcome(Kind.DUPLICATE, "", null, dup, "Outer");

        String status = innerValue.equals(outerValue) ? MATCHED : NOT_MATCHED;
        String[] record = {stamp, innerValue, innerUid, outerValue, outerUid, status};
        records.add(record);
        return new Outcome(Kind.SAVE, "", record, null, null);
    }

    /**
     * A card is a duplicate if its 20-digit value or its card ID (MAC/UID) is already in a MATCHED record.
     * NOT MATCHED records are ignored, so a defective cabinet can be rescanned after a card is replaced.
     */
    String[] findDuplicate(String value, String uid) {
        for (String[] r : records) {
            if (!r[5].equals(MATCHED)) continue;
            if (r[1].equals(value) || r[3].equals(value)
                    || (!uid.isEmpty() && (r[2].equals(uid) || r[4].equals(uid)))) {
                return r;
            }
        }
        return null;
    }

    /** Row number of a record inside its date sheet (same numbering as the Sr. No. column). */
    int serialNo(String[] target) {
        String day = target[0].substring(0, 10);
        int n = 0;
        for (String[] r : records) {
            if (r[0].startsWith(day)) n++;
            if (r == target) break;
        }
        return n;
    }

    int countOnDay(String day) {
        int n = 0;
        for (String[] r : records) if (r[0].startsWith(day)) n++;
        return n;
    }

    /** Groups records into date sheets (oldest first). An empty list still yields today's empty sheet. */
    static Map<String, List<String[]>> groupByDate(List<String[]> all, String today) {
        Map<String, List<String[]>> sheets = new TreeMap<>();
        for (String[] r : all) {
            String day = r[0].substring(0, 10);
            List<String[]> list = sheets.get(day);
            if (list == null) { list = new ArrayList<>(); sheets.put(day, list); }
            list.add(r);
        }
        if (sheets.isEmpty()) sheets.put(today, new ArrayList<String[]>());
        return sheets;
    }

    // ---- private log format: one record per line, tab separated ----
    static String formatLine(String[] record) {
        return String.join("\t", record);
    }

    /** Returns null for a damaged line (wrong column count or a bad date). */
    static String[] parseLine(String line) {
        String[] parts = line.split("\t", -1);
        if (parts.length != 6 || parts[0].length() < 10) return null;
        return parts;
    }
}
