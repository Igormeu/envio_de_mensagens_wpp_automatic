import unittest
from unittest.mock import patch, MagicMock
import threading
import time
import main

class TestMainAutomation(unittest.TestCase):

    @patch("main.openpyxl.load_workbook")
    @patch("main.carregar_templates_mensagens")
    @patch("main.enviar_mensagem")
    @patch("main.time.sleep")
    @patch("main.carregar_log")
    @patch("main.salvar_log")
    def test_processar_planilha_runs_in_background(self, mock_salvar_log, mock_carregar_log, mock_sleep, mock_enviar_mensagem, mock_carregar_templates, mock_load_workbook):
        # Configure mocks
        mock_wb = MagicMock()
        mock_load_workbook.return_value = mock_wb
        mock_ws = MagicMock()
        mock_wb.__getitem__.return_value = mock_ws

        # Simulating headers
        headers = ["Situação", "Colaborador", "Gestor imediato", "Contato", "15 dias", "30 dias", "45 dias", "75 dias", "90 dias"]
        mock_ws.max_column = len(headers)
        mock_ws.max_row = 3 # header + 2 lines

        def cell_side_effect(row, column):
            cell = MagicMock()
            if row == 1:
                cell.value = headers[column - 1]
            elif row == 2:
                # Active line matching current event date
                data = {
                    "Situação": "Acompanhando",
                    "Colaborador": "Maria",
                    "Gestor imediato": "João",
                    "Contato": "+55 85 99999-9999",
                    "15 dias": main.DATA_REF,
                }
                cell.value = data.get(headers[column - 1])
            elif row == 3:
                # Active line matching current event date as well to test sequence & delay
                data = {
                    "Situação": "Acompanhando",
                    "Colaborador": "José",
                    "Gestor imediato": "Pedro",
                    "Contato": "+55 85 88888-8888",
                    "15 dias": main.DATA_REF,
                }
                cell.value = data.get(headers[column - 1])
            return cell

        mock_ws.cell.side_effect = cell_side_effect
        mock_carregar_templates.return_value = {
            "15 dias": {
                "colaborador": "Olá, Ingrid, bom dia!",
                "gestor": "Olá, ____________, o colaborador ____________ completou 15 dias."
            }
        }

        mock_carregar_log.return_value = {}

        # Act: call processar_planilha
        thread = main.processar_planilha()

        # Verify it returns immediately and returned a running or terminable thread
        self.assertIsInstance(thread, threading.Thread)

        # Wait for thread to finish
        thread.join(timeout=5)
        self.assertFalse(thread.is_alive(), "The background thread took too long to complete or got stuck.")

        # Check that salvar_log was called
        self.assertTrue(mock_salvar_log.called)

        # Check that enviar_mensagem was called for each recipient
        self.assertEqual(mock_enviar_mensagem.call_count, 2)

        # Verify DELAY_ENTRE_ENVIOS is respected (sleep should be called once with DELAY_ENTRE_ENVIOS for 2 messages)
        mock_sleep.assert_called_once_with(main.DELAY_ENTRE_ENVIOS)

    @patch("main.webbrowser.open")
    def test_enviar_mensagem_basic(self, mock_webbrowser_open):
        main.enviar_mensagem("+55 85 99621-2954", "Teste", "Teste")
        mock_webbrowser_open.assert_called_once_with(
            "https://web.whatsapp.com/send?phone=5585996212954&text=Teste"
        )

if __name__ == "__main__":
    unittest.main()
