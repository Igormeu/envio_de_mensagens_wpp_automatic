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

# Força o script a rodar a partir do diretório atual e importar o main local
sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
import main

class TestWhatsAppAutomation(unittest.TestCase):
    def setUp(self):
        # Substitui LOG_ENVIOS para evitar modificar o arquivo real do log de envios
        self.log_envios_patcher = patch("main.LOG_ENVIOS", Path("test_log_envios.json"))
        self.log_envios_patcher.start()

        # Cria uma planilha Excel temporária para fins de teste
        self.filename = "Acompanhamento_da_experiência.xlsx"
        self.wb = openpyxl.Workbook()

        # Cria aba "Mensagens"
        ws_m = self.wb.active
        ws_m.title = "Mensagens"

        # Template para 15 dias
        ws_m.cell(row=1, column=1, value="15 dias")
        ws_m.cell(row=1, column=3, value="15 dias")
        ws_m.cell(row=2, column=1, value="Olá, Ingrid, como está?")
        ws_m.cell(row=2, column=3, value="Olá, ____________! Como vão os 15 dias de ____________?")

        # Template para 30 dias (45 dias)
        ws_m.cell(row=3, column=1, value="30 dias (45 dias)")
        ws_m.cell(row=3, column=3, value="30 dias (45 dias)")
        ws_m.cell(row=4, column=1, value="Olá, Ingrid, como está nos 30?")
        ws_m.cell(row=4, column=3, value="Olá, ____________! Avaliação de 30 dias de ____________.")

        # Cria aba "Acompanhamento"
        ws_a = self.wb.create_sheet(title="Acompanhamento")
        headers = [
            "Situação", "Colaborador", "Gestor imediato", "Contato",
            "15 dias", "30 dias", "45 dias", "75 dias", "90 dias"
        ]
        for col, h in enumerate(headers, 1):
            ws_a.cell(row=1, column=col, value=h)

        # Insere duas linhas elegíveis na planilha
        # DATA_REF no main.py é definida como 2026-07-14.
        row1 = [
            "Acompanhando", "João Silva", "Roberto Gestor", "+5585999999999",
            None, date(2026, 7, 14), None, None, None  # 30 dias bate com a data hoje (2026-07-14)
        ]
        row2 = [
            "Acompanhando", "Maria Santos", "Carla Gestora", "+5585888888888",
            None, date(2026, 7, 14), None, None, None  # 30 dias bate com a data hoje (2026-07-14)
        ]
        for col, val in enumerate(row1, 1):
            ws_a.cell(row=2, column=col, value=val)
        for col, val in enumerate(row2, 1):
            ws_a.cell(row=3, column=col, value=val)

        self.wb.save(self.filename)

        # Mock para evitar aguardar o time.sleep real de 60 segundos durante a execução do teste
        self.sleep_calls = []
        def mock_sleep(seconds):
            self.sleep_calls.append(seconds)

        self.sleep_patcher = patch("time.sleep", side_effect=mock_sleep)
        self.sleep_patcher.start()

        # Mock para evitar abrir navegador de verdade
        self.webbrowser_calls = []
        def mock_open(url, new=0):
            self.webbrowser_calls.append((url, new))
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
        # Roda o processamento da planilha. Deve criar uma thread de background e retornar imediatamente.
        original_thread = threading.Thread
        threads_created = []

        def mock_thread(*args, **kwargs):
            t = original_thread(*args, **kwargs)
            threads_created.append(t)
            return t

        with patch("threading.Thread", side_effect=mock_thread):
            main.processar_planilha(self.filename)

        # Verifica se uma thread de background foi criada para enviar as mensagens
        self.assertEqual(len(threads_created), 1, "Deve ter criado exatamente uma thread em segundo plano.")

        t = threads_created[0]
        # Aguarda a finalização da thread de background no teste
        t.join(timeout=5.0)

        # Verifica que duas mensagens foram enviadas (para as duas linhas qualificadas)
        self.assertEqual(len(self.webbrowser_calls), 2, "Devem ter sido enviadas duas mensagens via WhatsApp Web.")

        # Verifica se o delay de 60 segundos foi acionado entre os envios
        self.assertEqual(len(self.sleep_calls), 1, "Deve ter chamado time.sleep uma vez entre as duas mensagens.")
        self.assertEqual(self.sleep_calls[0], 60, "O tempo de espera (delay) deve ser exatamente de 60 segundos.")

        # Verifica os destinatários e mensagens enviadas no WhatsApp Web
        url1, _ = self.webbrowser_calls[0]
        self.assertIn("phone=5585999999999", url1)
        decoded_url1 = urllib.parse.unquote(url1)
        self.assertIn("Olá, Roberto Gestor!", decoded_url1)
        self.assertIn("Avaliação de 30 dias de João Silva.", decoded_url1)

        url2, _ = self.webbrowser_calls[1]
        self.assertIn("phone=5585888888888", url2)
        decoded_url2 = urllib.parse.unquote(url2)
        self.assertIn("Olá, Carla Gestora!", decoded_url2)
        self.assertIn("Avaliação de 30 dias de Maria Santos.", decoded_url2)

if __name__ == "__main__":
    unittest.main()
