import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch, Mock

import ecb_api

ROOT = Path(__file__).resolve().parent
CSV = "TIME_PERIOD,OBS_VALUE\n2025-01-02,1.20\n"


class PortfolioTests(unittest.TestCase):
    def setUp(self):
        # Kiekvienai patikrai sukuriame atskirą katalogą.
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.addCleanup(os.chdir, Path.cwd())
        os.chdir(temp.name)

    def test_demo(self):
        report = subprocess.check_output(
            [sys.executable, str(ROOT / "portfolio_analyzer.py")],
            encoding="utf-8", env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        self.assertRegex(report, r"Bendras kapitalo prieaugis:\s+\+500\.00 EUR")
        self.assertRegex(report, r"Kontrolinis neatitikimas:\s+0\.00 EUR")
        self.assertIn("STATUSAS: Validacija sėkminga", report)
        self.assertEqual(list(Path.cwd().iterdir()), [])

    def test_api_cache(self):
        # Patikriname atsakymo apdorojimą ir kopijos panaudojimą nutrūkus ryšiui.
        with patch("ecb_api.requests.get", return_value=Mock(text=CSV)) as get:
            expected = ecb_api.uzkrauti_ecb_kursus("2025-01-01")
            self.assertEqual(expected, {"2025-01-02": 1.2})
            self.assertEqual(get.call_args.kwargs["params"]["startPeriod"], "2025-01-01")
        with patch("ecb_api.time.sleep"), patch("ecb_api.requests.get", side_effect=ecb_api.requests.Timeout()) as get:
            self.assertEqual(ecb_api.uzkrauti_ecb_kursus("2025-01-01"), expected)
            self.assertEqual(get.call_count, 3)

    def test_invalid_rates(self):
        for value in ("0", "-1", "nan", "inf", "x"):
            with self.subTest(value=value), self.assertRaises(SystemExit):
                ecb_api.apdoroti_ecb_duomenis(CSV.replace("1.20", value))

    def test_missing_cache(self):
        with patch("ecb_api.time.sleep"), patch("ecb_api.requests.get", side_effect=ecb_api.requests.Timeout()), self.assertRaises(SystemExit):
            ecb_api.uzkrauti_ecb_kursus("2025-01-01")
