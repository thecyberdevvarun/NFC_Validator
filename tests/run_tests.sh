#!/usr/bin/env bash
# Runs all automated tests on a normal computer (no Android needed).
# Needs: JDK 8+ (javac, java), Python 3 with openpyxl (pip install openpyxl).
# Usage: tests/run_tests.sh [output-folder]
set -e
cd "$(dirname "$0")/.."
OUT="${1:-test-output}"
JAVAC="${JAVAC:-javac}"
rm -rf build-tests "$OUT"; mkdir -p build-tests
$JAVAC -d build-tests \
  app/src/main/java/com/vendor/nfcrecorder/ScanSession.java \
  app/src/main/java/com/vendor/nfcrecorder/XlsxWriter.java \
  tests/java/com/vendor/nfcrecorder/TestSuite.java
java -cp build-tests com.vendor.nfcrecorder.TestSuite "$OUT"
python3 tests/verify_xlsx.py "$OUT" ${OFFICE_HELPER:+"$OFFICE_HELPER"}
echo "Sample output files: $OUT/samples/"
