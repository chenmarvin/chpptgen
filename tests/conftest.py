"""pytest configuration and failure report generation for test suite."""

import os
import sys
from datetime import datetime
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

# Add parent directory to sys.path for imports
sys.path.insert(0, str(Path(__file__).parent.parent))


REPORT_DIR_GOOGLE_DRIVE = "/mnt/g/我的雲端硬碟/Church/Church PPT/客語堂PPT/test-reports"
REPORT_DIR_FALLBACK = "/tmp/test-reports"


def _get_report_dir():
    """Return the appropriate report directory, creating it if necessary."""
    parent = os.path.dirname(REPORT_DIR_GOOGLE_DRIVE)
    if os.path.isdir(parent):
        os.makedirs(REPORT_DIR_GOOGLE_DRIVE, exist_ok=True)
        return REPORT_DIR_GOOGLE_DRIVE
    # Google Drive not mounted — fall back to /tmp
    os.makedirs(REPORT_DIR_FALLBACK, exist_ok=True)
    print(
        f"⚠️  Google Drive unavailable — writing report to {REPORT_DIR_FALLBACK}",
        file=sys.stderr,
    )
    return REPORT_DIR_FALLBACK


REPORT_DIR = _get_report_dir()


class TestReporter:
    """Collects test results and generates a DOCX failure report."""

    def __init__(self):
        self.total = 0
        self.passed = 0
        self.failed = 0
        self.failures = []  # List of dicts: test_id, inputs, expected, actual, exception
        self.start_time = None
        self.end_time = None

    def record_pass(self):
        self.passed += 1
        self.total += 1

    def record_fail(self, test_id, inputs, expected, actual, exception=None):
        self.failed += 1
        self.total += 1
        self.failures.append(
            {
                "test_id": test_id,
                "inputs": inputs,
                "expected": expected,
                "actual": actual,
                "exception": exception,
            }
        )

    def generate_docx_report(self):
        """Generate a timestamped DOCX failure report."""
        if self.failed == 0:
            return

        timestamp = self.end_time.strftime("%Y%m%d_%H%M%S")
        report_path = os.path.join(REPORT_DIR, f"{timestamp}_test-report.docx")

        doc = Document()

        # ── Executive Summary ─────────────────────────────────────────────────
        doc.add_heading("Test Report", level=1)
        doc.add_paragraph(
            f"Timestamp: {self.end_time.strftime('%Y-%m-%d %H:%M:%S')}"
        )

        import platform
        import pptx
        import docx as docx_lib

        ver_para = doc.add_paragraph()
        ver_para.add_run(f"Python {platform.python_version()}\n").font.size = Pt(10)
        ver_para.add_run(f"python-pptx {pptx.__version__}\n").font.size = Pt(10)
        ver_para.add_run(f"python-docx {docx_lib.__version__}").font.size = Pt(10)

        doc.add_heading("Summary", level=2)
        tbl = doc.add_table(rows=4, cols=2)
        tbl.style = "Light Grid Accent 1"
        tbl.cell(0, 0).text = "Total Tests"
        tbl.cell(0, 1).text = str(self.total)
        tbl.cell(1, 0).text = "Passed"
        tbl.cell(1, 1).text = str(self.passed)
        tbl.cell(2, 0).text = "Failed"
        tbl.cell(2, 1).text = str(self.failed)
        pass_rate = (self.passed / self.total * 100) if self.total > 0 else 0
        tbl.cell(3, 0).text = "Pass Rate"
        tbl.cell(3, 1).text = f"{pass_rate:.1f}%"

        # ── Failed Cases ──────────────────────────────────────────────────────
        if self.failures:
            doc.add_heading("Failed Test Cases", level=2)
            for fail in self.failures:
                doc.add_heading(fail["test_id"], level=3)

                doc.add_paragraph("Inputs:")
                p = doc.add_paragraph(str(fail["inputs"]))
                p.paragraph_format.left_indent = Pt(36)

                doc.add_paragraph("Expected:")
                p = doc.add_paragraph(str(fail["expected"]))
                p.paragraph_format.left_indent = Pt(36)

                doc.add_paragraph("Actual:")
                p = doc.add_paragraph(str(fail["actual"]))
                p.paragraph_format.left_indent = Pt(36)

                if fail["exception"]:
                    doc.add_paragraph("Exception:")
                    exc = doc.add_paragraph(fail["exception"])
                    exc.paragraph_format.left_indent = Pt(36)
                    exc.style = "Intense Quote"
                    for run in exc.runs:
                        run.font.name = "Courier New"
                        run.font.size = Pt(9)

        doc.add_paragraph()
        doc.add_paragraph(f"Report location: {report_path}")

        doc.save(report_path)
        print(f"❌ Test report saved to {report_path}", file=sys.stderr)


# Global reporter instance
_reporter = TestReporter()


@pytest.fixture
def test_reporter():
    """Provide the reporter to tests that need it explicitly."""
    return _reporter


def pytest_configure(config):
    _reporter.start_time = datetime.now()


def pytest_runtest_logreport(report):
    """Track each test result so the reporter has accurate counts."""
    if report.when != "call":
        return
    if report.passed:
        _reporter.record_pass()
    elif report.failed:
        exc_text = str(report.longrepr) if report.longrepr else None
        _reporter.record_fail(
            test_id=report.nodeid,
            inputs="(see pytest output)",
            expected="test passes",
            actual="test failed",
            exception=exc_text,
        )
    # skipped tests are not counted


LOG_FILE = os.path.join(REPORT_DIR, "test-run-history.log")


def _append_to_log(line: str):
    """Append one line to the persistent run-history log."""
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError as e:
        print(f"⚠️  Could not write to log file {LOG_FILE}: {e}", file=sys.stderr)


def pytest_terminal_summary(terminalreporter, exitstatus, config):
    """Generate a DOCX report on failure, print a success line on pass, and always append to the run log."""
    _reporter.end_time = datetime.now()

    if _reporter.total == 0:
        return

    timestamp = _reporter.end_time.strftime("%Y-%m-%d %H:%M %Z")
    duration = (_reporter.end_time - _reporter.start_time).total_seconds()

    if _reporter.failed > 0:
        _reporter.generate_docx_report()
        report_name = (
            f"{_reporter.end_time.strftime('%Y%m%d_%H%M%S')}_test-report.docx"
        )
        log_line = (
            f"[{timestamp}] ❌ FAILED  "
            f"{_reporter.passed}/{_reporter.total} passed, "
            f"{_reporter.failed} failed  "
            f"({duration:.1f}s)  report={report_name}"
        )
    else:
        summary = f"✅ All {_reporter.total} tests passed [{timestamp}]"
        print(summary)
        log_line = (
            f"[{timestamp}] ✅ PASSED  "
            f"{_reporter.total} tests  ({duration:.1f}s)"
        )

    _append_to_log(log_line)
