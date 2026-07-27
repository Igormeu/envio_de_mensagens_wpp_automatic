import unittest
from unittest.mock import patch, MagicMock
import main


class TestWhatsAppAutomation(unittest.TestCase):

    @patch("main.webbrowser.open")
    def test_enviar_mensagem_new_tab_param(self, mock_webbrowser_open):
        """
        Verify that enviar_mensagem opens the browser with the new=0 parameter.
        """
        destinatario = "+55 85 99621-2954"
        mensagem = "Teste de envio"
        tipo = "Teste"

        main.enviar_mensagem(destinatario, mensagem, tipo)

        # Ensure webbrowser.open was called with the correct arguments and new=0
        mock_webbrowser_open.assert_called_once()
        args, kwargs = mock_webbrowser_open.call_args
        self.assertIn("https://web.whatsapp.com/send", args[0])
        self.assertEqual(kwargs.get("new"), 0)

    @patch("main.time.sleep")
    @patch("main.enviar_mensagem")
    def test_enviar_fila_background_delays_and_sequencing(self, mock_enviar_mensagem, mock_sleep):
        """
        Verify that _enviar_fila_background processes queue elements sequentially,
        and applies DELAY_ENVIOS sleep ONLY between consecutive dispatches.
        """
        fila = [
            {"destinatario": "1111", "mensagem": "Msg 1", "tipo": "Tipo 1"},
            {"destinatario": "2222", "mensagem": "Msg 2", "tipo": "Tipo 2"},
            {"destinatario": "3333", "mensagem": "Msg 3", "tipo": "Tipo 3"}
        ]

        main._enviar_fila_background(fila)

        # Check we called enviar_mensagem 3 times
        self.assertEqual(mock_enviar_mensagem.call_count, 3)

        # Verify time.sleep was called exactly 2 times (only between consecutive elements)
        self.assertEqual(mock_sleep.call_count, 2)
        mock_sleep.assert_called_with(main.DELAY_ENVIOS)

    @patch("main.threading.Thread")
    @patch("main.openpyxl.load_workbook")
    @patch("main.carregar_log")
    @patch("main.salvar_log")
    def test_processar_planilha_spawns_background_thread(self, mock_salvar_log, mock_carregar_log, mock_load_workbook, mock_thread_class):
        """
        Verify that processar_planilha spawns and starts a background thread when there are messages to send.
        """
        # Mock load_workbook to simulate headers and one valid matching row
        mock_wb = MagicMock()
        mock_load_workbook.return_value = mock_wb

        # Acompanhamento sheet
        mock_ws_acomp = MagicMock()
        mock_ws_acomp.max_column = 9
        mock_ws_acomp.max_row = 2

        # Column headers
        headers = ["Situação", "Colaborador", "Gestor imediato", "Contato", "15 dias", "30 dias", "45 dias", "75 dias", "90 dias"]
        def get_cell_val(row, column):
            cell = MagicMock()
            if row == 1:
                cell.value = headers[column - 1]
            elif row == 2:
                if column == 1: # Situação
                    cell.value = "Acompanhando"
                elif column == 2: # Colaborador
                    cell.value = "John Doe"
                elif column == 3: # Gestor imediato
                    cell.value = "Jane Doe"
                elif column == 4: # Contato
                    cell.value = "11999999999"
                elif column == 5: # 15 dias (date matching DATA_REF)
                    cell.value = main.DATA_REF
                else:
                    cell.value = None
            return cell

        mock_ws_acomp.cell.side_effect = get_cell_val
        mock_wb.__getitem__.side_effect = lambda name: mock_ws_acomp if name == main.ABA_ACOMPANHAMENTO else mock_ws_messages

        # Messages templates sheet
        mock_ws_messages = MagicMock()
        mock_ws_messages.max_row = 2
        def get_msg_cell(row, column):
            cell = MagicMock()
            if row == 1:
                cell.value = "15 dias"
            elif row == 2:
                if column == 1:
                    cell.value = "Olá Ingrid, bom dia"
                elif column == 3:
                    cell.value = "Olá, ____________, seu colaborador ____________ completou 15 dias"
            return cell
        mock_ws_messages.cell.side_effect = get_msg_cell

        # Mock logs
        mock_carregar_log.return_value = {}

        # Mock thread instance
        mock_thread_instance = MagicMock()
        mock_thread_class.return_value = mock_thread_instance

        # Run processar_planilha
        main.processar_planilha("fake_path.xlsx")

        # Verify that thread was created as a daemon and started
        mock_thread_class.assert_called_once()
        kwargs = mock_thread_class.call_args[1]
        self.assertEqual(kwargs.get("target"), main._enviar_fila_background)
        self.assertEqual(kwargs.get("daemon"), True)
        mock_thread_instance.start.assert_called_once()


if __name__ == "__main__":
    unittest.main()
