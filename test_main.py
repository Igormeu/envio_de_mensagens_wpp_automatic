import unittest
from unittest.mock import MagicMock, patch
import main
import threading
import time

class TestMainLogic(unittest.TestCase):

    @patch('main.webbrowser.open')
    def test_enviar_mensagem_reuses_tab(self, mock_browser_open):
        """
        Verify that enviar_mensagem calls webbrowser.open with new=0 to reuse the tab.
        """
        destinatario = "+55 85 99621-2954"
        mensagem = "Olá, esta é uma mensagem de teste."
        tipo = "Teste"

        main.enviar_mensagem(destinatario, mensagem, tipo)

        # Verify webbrowser.open was called
        mock_browser_open.assert_called_once()
        # Verify the second positional argument (new) or kwarg 'new' is 0
        args, kwargs = mock_browser_open.call_args
        self.assertEqual(kwargs.get('new', 0), 0)
        # Verify phone cleaning and encoding
        url = args[0]
        self.assertIn("phone=5585996212954", url)
        self.assertIn("text=", url)

    @patch('main.time.sleep')
    @patch('main.enviar_mensagem')
    @patch('main.openpyxl.load_workbook')
    def test_processar_planilha_delay_between_sends(self, mock_load_workbook, mock_enviar_mensagem, mock_sleep):
        """
        Verify that delay of DELAY_ENVIOS is applied between consecutive message sends.
        """
        # Mocking workbook and worksheet
        mock_wb = MagicMock()
        mock_ws_messages = MagicMock()
        mock_ws_acompanhamento = MagicMock()

        # Configure load_workbook to return mock workbook
        mock_load_workbook.return_value = mock_wb
        mock_wb.__getitem__.side_effect = lambda key: mock_ws_acompanhamento if key == "Acompanhamento" else mock_ws_messages

        # Setup messages tab
        # Row 1: labels, Row 2: templates
        mock_ws_messages.max_row = 3
        cells_messages = {
            (1, 1): MagicMock(value="15 dias"),
            (1, 3): MagicMock(value="15 dias"),
            (2, 1): MagicMock(value="Olá, Ingrid, bom dia!"),
            (2, 3): MagicMock(value="Olá, ____________, tudo bem? Feedback do ____________.")
        }
        mock_ws_messages.cell.side_effect = lambda row, column: cells_messages.get((row, column), MagicMock(value=None))

        # Setup acompanhamento tab
        mock_ws_acompanhamento.max_row = 4
        mock_ws_acompanhamento.max_column = 4
        cells_acompanhamento = {
            # Header
            (1, 1): MagicMock(value="Situação"),
            (1, 2): MagicMock(value="Colaborador"),
            (1, 3): MagicMock(value="Gestor imediato"),
            (1, 4): MagicMock(value="15 dias"),
            # Row 2 (should send message)
            (2, 1): MagicMock(value="Acompanhando"),
            (2, 2): MagicMock(value="Colaborador A"),
            (2, 3): MagicMock(value="Gestor A"),
            (2, 4): MagicMock(value=main.DATA_REF),
            # Row 3 (should send message)
            (3, 1): MagicMock(value="Acompanhando"),
            (3, 2): MagicMock(value="Colaborador B"),
            (3, 3): MagicMock(value="Gestor B"),
            (3, 4): MagicMock(value=main.DATA_REF),
        }
        mock_ws_acompanhamento.cell.side_effect = lambda row, column: cells_acompanhamento.get((row, column), MagicMock(value=None))

        # Run processar_planilha
        main.processar_planilha("mock_path.xlsx")

        # Verify that two messages were prepared to be sent
        self.assertEqual(mock_enviar_mensagem.call_count, 2)
        # Verify that time.sleep was called exactly once with DELAY_ENVIOS between consecutive sends
        mock_sleep.assert_called_once_with(main.DELAY_ENVIOS)

    @patch('main.processar_planilha')
    def test_iniciar_processamento_em_segundo_plano_asynchronous(self, mock_processar_planilha):
        """
        Verify that iniciar_processamento_em_segundo_plano spawns a thread and does not block.
        """
        # We want to delay processar_planilha execution in mock to verify it runs in a thread
        event = threading.Event()
        def slow_processar(caminho):
            event.wait(5.0) # Wait up to 5 seconds or until set

        mock_processar_planilha.side_effect = slow_processar

        # Run under background thread
        start_time = time.time()
        thread = main.iniciar_processamento_em_segundo_plano("mock_path.xlsx")
        duration = time.time() - start_time

        # Verify that it returned almost instantly (definitely < 1 second)
        self.assertLess(duration, 1.0)
        self.assertTrue(thread.is_alive())

        # Clean up
        event.set()
        thread.join()

if __name__ == '__main__':
    unittest.main()
