import unittest
from unittest.mock import patch, MagicMock
import main


class TestWhatsAppAutomation(unittest.TestCase):

    @patch("main.webbrowser.open")
    def test_enviar_mensagem_reuses_tab(self, mock_webbrowser_open):
        # Verify that enviar_mensagem calls webbrowser.open with new=0
        main.enviar_mensagem("+55 85 99621-2954", "Test message", "Test Type")
        mock_webbrowser_open.assert_called_once()
        args, kwargs = mock_webbrowser_open.call_args
        self.assertIn("https://web.whatsapp.com/send", args[0])
        self.assertEqual(kwargs.get("new"), 0)

    @patch("main.enviar_mensagem")
    @patch("main.time.sleep")
    def test_enviar_mensagens_background_delays_correctly(self, mock_sleep, mock_enviar):
        # Create a mock queue
        fila = [
            {"destinatario": "123", "mensagem": "msg1", "tipo": "t1"},
            {"destinatario": "456", "mensagem": "msg2", "tipo": "t2"},
            {"destinatario": "789", "mensagem": "msg3", "tipo": "t3"}
        ]
        main.enviar_mensagens_background(fila)

        # Check that enviar_mensagem was called 3 times
        self.assertEqual(mock_enviar.call_count, 3)

        # Check that sleep was called 2 times with DELAY_ENVIOS
        self.assertEqual(mock_sleep.call_count, 2)
        mock_sleep.assert_any_call(main.DELAY_ENVIOS)

    @patch("main.threading.Thread")
    @patch("main.openpyxl.load_workbook")
    @patch("main.carregar_log")
    @patch("main.salvar_log")
    def test_processar_planilha_runs_background_thread(self, mock_salvar, mock_carregar, mock_load_workbook, mock_thread):
        # Set up a mock workbook and sheet to produce at least one send
        mock_wb = MagicMock()
        mock_ws = MagicMock()
        mock_load_workbook.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_ws

        # Mock reading headers
        mock_ws.max_column = 4
        headers = ["Situação", "Colaborador", "Gestor imediato", "Contato"]
        def get_header_cell(row, column):
            cell = MagicMock()
            cell.value = headers[column - 1] if row == 1 else None
            return cell

        # Mock reading row values
        mock_ws.max_row = 2
        # Mock row data: column indices: 1=Situação, 2=Colaborador, 3=Gestor, 4=Contato
        row_values = ["Acompanhando", "Colaborador Teste", "Gestor Teste", "+55 85 99621-2954"]

        # We also need MAPA_COLUNA_PARA_BLOCO keys mocked in columns
        # Let's say we have header row first, then row 2
        mock_ws.cell.side_effect = lambda row, column: MagicMock(
            value=headers[column - 1] if row == 1 else row_values[column - 1]
        )

        # Let's mock templates as well
        with patch("main.carregar_templates_mensagens") as mock_templates:
            mock_templates.return_value = {
                "15 dias": {"colaborador": "Olá, ____________!", "gestor": "Olá, ____________, do ____________!"}
            }
            # We must map one of the date columns to match today
            main.MAPA_COLUNA_PARA_BLOCO = {"15 dias": "15 dias"}

            # Let's make "15 dias" the 5th column
            mock_ws.max_column = 5
            headers_extended = headers + ["15 dias"]
            # Let's make the 15 dias date match main.DATA_REF
            row_values_extended = row_values + [main.DATA_REF]

            mock_ws.cell.side_effect = lambda row, column: MagicMock(
                value=headers_extended[column - 1] if row == 1 else row_values_extended[column - 1]
            )

            mock_carregar.return_value = {}

            # Execute processar_planilha
            main.processar_planilha("fake_path.xlsx")

            # Check that a threading.Thread was created and started
            mock_thread.assert_called_once()
            args, kwargs = mock_thread.call_args
            self.assertEqual(kwargs.get("target"), main.enviar_mensagens_background)
            self.assertEqual(kwargs.get("daemon"), False)
            # Ensure start was called
            mock_thread.return_value.start.assert_called_once()


if __name__ == "__main__":
    unittest.main()
