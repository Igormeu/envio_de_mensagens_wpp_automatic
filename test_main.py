import os
import sys
import unittest
import threading
import time
from unittest.mock import patch, MagicMock
from datetime import date, datetime
from pathlib import Path
import openpyxl
import urllib.parse

# Force the testing script to run from root and import main
sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
import main

class TestWhatsAppAutomation(unittest.TestCase):
    def setUp(self):
        # Patch the LOG_ENVIOS path to avoid touching the real log file
        self.log_envios_patcher = patch("main.LOG_ENVIOS", Path("test_log_envios.json"))
        self.log_envios_patcher.start()

        # We will create a mock excel file
        self.filename = "Acompanhamento_da_experiência.xlsx"
        self.wb = openpyxl.Workbook()

        # Create "Mensagens" sheet
        ws_m = self.wb.active
        ws_m.title = "Mensagens"
        # 15 dias template
        ws_m.cell(row=1, column=1, value="15 dias")
        ws_m.cell(row=1, column=3, value="15 dias")
        ws_m.cell(row=2, column=1, value="Olá, Ingrid, como está?")
        ws_m.cell(row=2, column=3, value="Olá, ____________! Como vão os 15 dias de ____________?")

        # 30 dias template
        ws_m.cell(row=3, column=1, value="30 dias (45 dias)")
        ws_m.cell(row=3, column=3, value="30 dias (45 dias)")
        ws_m.cell(row=4, column=1, value="Olá, Ingrid, como está nos 30?")
        ws_m.cell(row=4, column=3, value="Olá, ____________! Avaliação de 30 dias de ____________.")

        # Create "Acompanhamento" sheet
        ws_a = self.wb.create_sheet(title="Acompanhamento")
        headers = [
            "Situação", "Colaborador", "Gestor imediato", "Contato",
            "15 dias", "30 dias", "45 dias", "75 dias", "90 dias"
        ]
        for col, h in enumerate(headers, 1):
            ws_a.cell(row=1, column=col, value=h)

        # Add a row for "Acompanhamento"
        # Today in our main.py DATA_REF is 2026-07-14.
        # Let's add multiple rows that trigger messages to test sequential delay.
        row1 = [
            "Acompanhando", "João Silva", "Roberto Gestor", "+5585999999999",
            None, date(2026, 7, 14), None, None, None  # 30 dias triggers today (2026-07-14)
        ]
        row2 = [
            "Acompanhando", "Maria Santos", "Carla Gestora", "+5585888888888",
            None, date(2026, 7, 14), None, None, None  # 30 dias triggers today
        ]
        for col, val in enumerate(row1, 1):
            ws_a.cell(row=2, column=col, value=val)
        for col, val in enumerate(row2, 1):
            ws_a.cell(row=3, column=col, value=val)

        self.wb.save(self.filename)

        # Mocking time.sleep to not wait in test
        self.sleep_calls = []
        def mock_sleep(seconds):
            self.sleep_calls.append(seconds)

        self.sleep_patcher = patch("time.sleep", side_effect=mock_sleep)
        self.sleep_patcher.start()

        # Mocking webbrowser.open
        self.webbrowser_calls = []
        def mock_open(url):
            self.webbrowser_calls.append(url)
            return True

        self.webbrowser_patcher = patch("webbrowser.open", side_effect=mock_open)
        self.webbrowser_patcher.start()

    def tearDown(self):
        self.sleep_patcher.stop()
        self.webbrowser_patcher.stop()
        self.log_envios_patcher.stop()
        if os.path.exists(self.filename):
            os.remove(self.filename)
        if os.path.exists("test_log_envios.json"):
            os.remove("test_log_envios.json")

    def test_background_dispatch_and_delay(self):
        # We run the processar_planilha function.
        # It should spawn a thread that runs asynchronously.
        # Let's mock threading.Thread to inspect it, or wait for it to complete.

        # To make sure we can test the result and let the background thread finish,
        # we can join the thread if we capture it. But we want to verify it actually ran.
        # Let's patch threading.Thread so we can inspect and wait on it.
        original_thread = threading.Thread
        threads_created = []

        def mock_thread(*args, **kwargs):
            t = original_thread(*args, **kwargs)
            threads_created.append(t)
            return t

        with patch("threading.Thread", side_effect=mock_thread):
            main.processar_planilha(self.filename)

        self.assertEqual(len(threads_created), 1, "Should have created exactly one background thread.")
        t = threads_created[0]
        # Since it runs in the background, we join it to wait for its completion in the test
        t.join(timeout=5.0)

        # We check that two messages were sent because row1 and row2 trigger on 2026-07-14
        self.assertEqual(len(self.webbrowser_calls), 2, "Should have sent two messages.")

        # Check that delay of 60 seconds was introduced between the first and second message
        self.assertEqual(len(self.sleep_calls), 1, "Should have called time.sleep once between the two messages.")
        self.assertEqual(self.sleep_calls[0], 60, "The sleep duration should be exactly 60 seconds.")

        # Check first message content and recipient
        # Recipient is sanitized (should be 5585999999999)
        self.assertIn("phone=5585999999999", self.webbrowser_calls[0])
        # Checked placeholder substitution: Gestor (Roberto Gestor) and Colaborador (João Silva)
        # Template is "Olá, ____________! Avaliação de 30 dias de ____________."
        # Decoded message should contain Roberto Gestor and João Silva
        decoded_url1 = urllib.parse.unquote(self.webbrowser_calls[0])
        self.assertIn("Olá, Roberto Gestor!", decoded_url1)
        self.assertIn("Avaliação de 30 dias de João Silva.", decoded_url1)

        # Check second message
        self.assertIn("phone=5585888888888", self.webbrowser_calls[1])
        decoded_url2 = urllib.parse.unquote(self.webbrowser_calls[1])
        self.assertIn("Olá, Carla Gestora!", decoded_url2)
        self.assertIn("Avaliação de 30 dias de Maria Santos.", decoded_url2)

if __name__ == "__main__":
    unittest.main()
