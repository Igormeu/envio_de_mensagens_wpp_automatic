import unittest
from unittest.mock import MagicMock, patch
from datetime import datetime, date
from pathlib import Path
import json

import main

class TestMain(unittest.TestCase):

    def setUp(self):
        # Configurar parâmetros globais para agilizar os testes
        main.DELAY_ENVIOS = 0.001
        main.DATA_REF = date(2026, 7, 14)
        if main.LOG_ENVIOS.exists():
            main.LOG_ENVIOS.unlink()

    def tearDown(self):
        if main.LOG_ENVIOS.exists():
            main.LOG_ENVIOS.unlink()

    def test_preencher_placeholders_gestor(self):
        template = "Olá, ____________, o seu colaborador ____________ completou o período."
        resultado = main.preencher_placeholders_gestor(template, "Bruno", "Ana")
        self.assertEqual(resultado, "Olá, Bruno, o seu colaborador Ana completou o período.")

    def test_personalizar_mensagem_colaborador(self):
        template = "Olá, Ingrid, como vai?"
        resultado = main.personalizar_mensagem_colaborador(template, "Ana Maria")
        self.assertEqual(resultado, "Olá, Ana, como vai?")

    @patch("main.webbrowser.open")
    def test_enviar_mensagem_same_tab(self, mock_browser_open):
        main.enviar_mensagem("+55 11 99999-9999", "Mensagem de teste", "Teste")
        mock_browser_open.assert_called_once()
        args, kwargs = mock_browser_open.call_args
        self.assertIn("5511999999999", args[0])
        # Assert that "new=0" was passed to webbrowser.open
        self.assertEqual(kwargs.get("new"), 0)

    @patch("main.webbrowser.open")
    @patch("main.time.sleep")
    @patch("openpyxl.load_workbook")
    def test_processar_planilha_background(self, mock_load_workbook, mock_sleep, mock_browser_open):
        # Configurar mocks de planilhas excel
        mock_wb = MagicMock()
        mock_ws_mensagens = MagicMock()
        mock_ws_acompanhamento = MagicMock()

        mock_wb.__getitem__.side_effect = lambda key: {
            "Mensagens": mock_ws_mensagens,
            "Acompanhamento": mock_ws_acompanhamento
        }[key]
        mock_load_workbook.return_value = mock_wb

        # Simular aba de Mensagens (2 linhas)
        mock_ws_mensagens.max_row = 2
        messages_cells = {
            (1, 1): "15 dias",
            (1, 3): "15 dias",
            (2, 1): "Olá, Ingrid, como vai?",
            (2, 3): "Olá, ____________, o seu colaborador ____________ completou 15 dias."
        }
        mock_ws_mensagens.cell.side_effect = lambda row, column: MagicMock(value=messages_cells.get((row, column)))

        # Simular aba Acompanhamento (3 linhas: 1 cabeçalho + 2 de dados)
        mock_ws_acompanhamento.max_column = 9
        mock_ws_acompanhamento.max_row = 3

        header = {
            1: "Situação",
            2: "Colaborador",
            3: "Gestor imediato",
            4: "Contato",
            5: "15 dias",
            6: "30 dias",
            7: "45 dias",
            8: "75 dias",
            9: "90 dias"
        }

        row_2 = {
            1: "Acompanhando",
            2: "Ana",
            3: "Bruno",
            4: "11999999999",
            5: datetime(2026, 7, 14),
            6: None, 7: None, 8: None, 9: None
        }

        row_3 = {
            1: "Acompanhando",
            2: "Carlos",
            3: "Daniela",
            4: "11888888888",
            5: datetime(2026, 7, 14),
            6: None, 7: None, 8: None, 9: None
        }

        def acompanhamento_cell_value(row, column):
            if row == 1:
                return header.get(column)
            elif row == 2:
                return row_2.get(column)
            elif row == 3:
                return row_3.get(column)
            return None

        mock_ws_acompanhamento.cell.side_effect = lambda row, column: MagicMock(value=acompanhamento_cell_value(row, column))

        # Iniciar processar_planilha via background thread
        main.DELAY_ENVIOS = 0.05
        thread = main.iniciar_processamento_background("dummy.xlsx")

        # Esperar a thread terminar
        thread.join()

        # Verificar se gravamos os logs
        log = main.carregar_log()
        self.assertEqual(len(log), 2)

        # Verificar se webbrowser.open foi chamado 2 vezes
        self.assertEqual(mock_browser_open.call_count, 2)

        # Verificar se time.sleep foi chamado exatamente 1 vez entre as duas mensagens enviadas
        mock_sleep.assert_called_once_with(0.05)

if __name__ == "__main__":
    unittest.main()
