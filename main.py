"""
Verificação diária da planilha "Acompanhamento da experiência"
================================================================

O que este script faz:
  1. Abre a planilha (aba "Acompanhamento") e lê cada colaborador.
  2. Para cada linha, verifica se a data de HOJE bate com alguma das colunas
     de data: "15 dias", "30 dias", "45 dias", "75 dias" ou "90 dias".
  3. Se bater, monta a mensagem correspondente (aba "Mensagens"),
     substituindo os campos em branco ("____________") pelo nome do
     Gestor imediato e do Colaborador daquela linha.
  4. Envia a mensagem (função `enviar_mensagem`, que você deve conectar ao
     seu canal real: e-mail, WhatsApp, Slack, Teams etc.).
  5. Registra o que já foi enviado em um log (JSON), para não reenviar a
     mesma mensagem se o script rodar mais de uma vez no mesmo dia.

--------------------------------------------------------------------------
COMO ESTÁ MAPEADO (baseado na sua planilha)
--------------------------------------------------------------------------
Aba "Mensagens" tem 3 blocos de mensagens:
  - "15 dias"            -> usado quando a coluna "15 dias" vence hoje
  - "30 dias (45 dias)"  -> usado quando "30 dias" OU "45 dias" vencem hoje
  - "75 dias (90 dias)"  -> usado quando "75 dias" OU "90 dias" vencem hoje

Cada bloco tem duas mensagens:
  - Coluna A: mensagem para o COLABORADOR (ex.: "Olá, Ingrid, bom dia!...")
  - Coluna C: mensagem para o GESTOR (com os campos "____________" a
    preencher: 1º = nome do gestor, 2º = nome do colaborador)

ATENÇÃO / PREMISSAS QUE ASSUMI (ajuste se algo estiver diferente do seu caso):
  - Só processo linhas em que a coluna "Situação" = "Acompanhando"
    (ignoro quem já foi efetivado, desligado etc.). Mude ACOMPANHAMENTO_STATUS
    se quiser incluir outras situações.
  - A mensagem do colaborador (coluna A da aba Mensagens) não tem
    "____________", só um nome de exemplo (Ingrid/Marlete/Amanda). Para
    personalizar mesmo assim, eu troco o nome que vem logo depois de
    "Olá, " pelo nome real do colaborador.
  - Sua planilha não tem e-mail/telefone cadastrado (coluna "Contato" veio
    vazia). Por isso a função `enviar_mensagem` só imprime e grava em log —
    troque pelo envio real (e-mail/WhatsApp) e informe o destinatário.
--------------------------------------------------------------------------
COMO AGENDAR PARA RODAR TODO DIA
--------------------------------------------------------------------------
Este script roda UMA VEZ e termina (não fica em loop). Para rodar
automatica-mente todo dia, agende no sistema operacional:

  Linux/Mac (crontab -e), rodando às 8h da manhã:
      0 8 * * * /usr/bin/python3 /caminho/verificar_acompanhamento.py

  Windows: use o "Agendador de Tarefas" (Task Scheduler) apontando para
  este script, com gatilho diário.
--------------------------------------------------------------------------
"""

import json
import re
import urllib.parse
import webbrowser
import time
import threading
from datetime import date, datetime
from pathlib import Path

import openpyxl

# ==========================================================================
# CONFIGURAÇÕES — ajuste aqui
# ==========================================================================

CAMINHO_PLANILHA = "Acompanhamento_da_experiência.xlsx"
ABA_ACOMPANHAMENTO = "Acompanhamento"
ABA_MENSAGENS = "Mensagens"

# Só processa linhas com esta situação (deixe None para processar todas)
SITUACAO_FILTRO = "Acompanhando"

# Arquivo que guarda o histórico do que já foi enviado (evita duplicidade)
LOG_ENVIOS = Path("log_envios.json")

# Mapeia cada coluna de data da aba "Acompanhamento" para o bloco de
# mensagem correspondente na aba "Mensagens"
MAPA_COLUNA_PARA_BLOCO = {
    "15 dias": "15 dias",
    "30 dias": "30 dias (45 dias)",
    "45 dias": "30 dias (45 dias)",
    "75 dias": "75 dias (90 dias)",
    "90 dias": "75 dias (90 dias)",
}

# Delay em segundos entre os envios de mensagens (60 segundos = 1 minuto)
DELAY_ENVIOS = 60

DATA_TESTE = date(2026, 7, 14) # use None para rodar com a data de hoje
DATA_HOJE = date.today()

DATA_REF = DATA_TESTE if DATA_TESTE is not None else DATA_HOJE

# ==========================================================================
# LEITURA DA ABA "MENSAGENS" (templates)
# ==========================================================================

def carregar_templates_mensagens(wb):
    """
    Lê a aba "Mensagens" e devolve um dicionário:
        {
          "15 dias": {"colaborador": "...", "gestor": "..."},
          "30 dias (45 dias)": {"colaborador": "...", "gestor": "..."},
          "75 dias (90 dias)": {"colaborador": "...", "gestor": "..."},
        }
    """
    ws = wb[ABA_MENSAGENS]
    templates = {}

    linha = 1
    max_linha = ws.max_row
    while linha <= max_linha:
        rotulo = ws.cell(row=linha, column=1).value  # coluna A
        rotulo_gestor = ws.cell(row=linha, column=3).value  # coluna C
        if rotulo and rotulo_gestor and str(rotulo).strip() == str(rotulo_gestor).strip():
            texto_colaborador = ws.cell(row=linha + 1, column=1).value
            texto_gestor = ws.cell(row=linha + 1, column=3).value
            templates[str(rotulo).strip()] = {
                "colaborador": texto_colaborador or "",
                "gestor": texto_gestor or "",
            }
            linha += 2
        else:
            linha += 1

    return templates


# ==========================================================================
# PERSONALIZAÇÃO DAS MENSAGENS
# ==========================================================================

def preencher_placeholders_gestor(template: str, nome_gestor: str, nome_colaborador: str) -> str:
    """
    Substitui, em ordem, os campos em branco ("____________") do template
    do gestor: o primeiro pelo nome do gestor, o segundo pelo nome do
    colaborador (é a ordem em que aparecem nos seus modelos).
    """
    valores = iter([nome_gestor, nome_colaborador])

    def substituir(match):
        try:
            return next(valores)
        except StopIteration:
            return match.group(0)  # sobrou placeholder sem valor: mantém

    # qualquer sequência de 5+ underscores é tratada como campo em branco
    return re.sub(r"_{5,}", substituir, template)


def personalizar_mensagem_colaborador(template: str, nome_colaborador: str) -> str:
    """
    O template do colaborador não usa "____________"; usa um nome de
    exemplo logo após "Olá, ". Trocamos esse nome pelo nome real.
    Ex.: "Olá, Ingrid, bom dia!" -> "Olá, Maria, bom dia!"
    """
    primeiro_nome = nome_colaborador.strip().split(" ")[0].title() if nome_colaborador else ""
    return re.sub(r"(Olá,\s*)[^,]+(,)", rf"\1{primeiro_nome}\2", template, count=1)


# ==========================================================================
# ENVIO — Abre as mensagens através do whatsappweb
# ==========================================================================

def enviar_mensagem(destinatario: str, mensagem: str, tipo: str):
    """
    Envia a mensagem através do WhatsApp Web abrindo o link correspondente no navegador.
    A higienização do número de contato remove tudo exceto dígitos numéricos.
    """
    print("=" * 70)
    print(f"[{tipo}] Enviando via WhatsApp para: {destinatario}")
    print(mensagem)
    print("=" * 70)

    # Limpar número de telefone para manter apenas dígitos
    phone_clean = re.sub(r"\D", "", destinatario)
    if not phone_clean:
        print(f"Aviso: Não foi possível realizar o envio pois o contato do gestor ({destinatario}) é inválido.")
        return

    # Se não tiver código de país, assume o do Brasil (+55)
    if len(phone_clean) <= 11:
        phone_clean = "55" + phone_clean

    # Codifica a mensagem para formato de URL
    encoded_message = urllib.parse.quote(mensagem)
    whatsapp_url = f"https://web.whatsapp.com/send?phone={phone_clean}&text={encoded_message}"

    print(f"Abrindo navegador para: {whatsapp_url}")
    try:
        # Usando new=0 para abrir na mesma janela/aba se possível ("abrir somente uma tela")
        webbrowser.open(whatsapp_url, new=0)
    except Exception as e:
        print(f"Erro ao abrir navegador para {destinatario}: {e}")


# ==========================================================================
# CONTROLE DE ENVIOS JÁ REALIZADOS (evita duplicar no mesmo dia)
# ==========================================================================

def carregar_log():
    if LOG_ENVIOS.exists():
        return json.loads(LOG_ENVIOS.read_text(encoding="utf-8"))
    return {}


def salvar_log(log):
    LOG_ENVIOS.write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")

def limpar_log():
    if LOG_ENVIOS.exists():
        LOG_ENVIOS.unlink()


def ja_enviado(log, chave):
    return chave in log


def marcar_enviado(log, chave):
    log[chave] = datetime.now().isoformat()


# ==========================================================================
# PROCESSAMENTO PRINCIPAL
# ==========================================================================

def processar_planilha(caminho=CAMINHO_PLANILHA):
    hoje = DATA_REF

    wb = openpyxl.load_workbook(caminho, data_only=True)
    templates = carregar_templates_mensagens(wb)
    ws = wb[ABA_ACOMPANHAMENTO]

    # mapeia nome da coluna -> índice, lendo o cabeçalho (linha 1)
    cabecalho = {}
    for col in range(1, ws.max_column + 1):
        titulo = ws.cell(row=1, column=col).value
        if titulo:
            cabecalho[str(titulo).strip()] = col

    col_situacao = cabecalho.get("Situação")
    col_colaborador = cabecalho.get("Colaborador")
    col_gestor = cabecalho.get("Gestor imediato")
    col_contato = cabecalho.get("Contato")

    limpar_log()  # limpa o log para testes; comente esta linha para manter histórico
    log = carregar_log()
    total_enviadas = 0

    fila_envio_whatsapp = []

    for linha in range(2, ws.max_row + 1):
        situacao = ws.cell(row=linha, column=col_situacao).value if col_situacao else None
        if SITUACAO_FILTRO and str(situacao).strip() != SITUACAO_FILTRO:
            continue

        nome_colaborador = ws.cell(row=linha, column=col_colaborador).value
        nome_gestor = ws.cell(row=linha, column=col_gestor).value
        contato = ws.cell(row=linha, column=col_contato).value if col_contato else None

        if not nome_colaborador:
            continue

        for nome_coluna, bloco in MAPA_COLUNA_PARA_BLOCO.items():
            col_idx = cabecalho.get(nome_coluna)
            if not col_idx:
                continue

            valor_data = ws.cell(row=linha, column=col_idx).value
            if not isinstance(valor_data, (datetime, date)):
                continue

            data_evento = valor_data.date() if isinstance(valor_data, datetime) else valor_data
            if data_evento != hoje:
                continue

            template = templates.get(bloco)
            if not template:
                continue

            # mensagem para o gestor (com os campos ____________ preenchidos)
            msg_gestor = preencher_placeholders_gestor(
                template["gestor"], nome_gestor or "", nome_colaborador or ""
            )

            chave = f"{contato}|{msg_gestor}"
            if ja_enviado(log, chave):
                continue

            # Registra no log ANTES do envio via whatsapp web, conforme solicitado
            marcar_enviado(log, chave)
            total_enviadas += 1

            # Adiciona dados do envio na fila para processamento posterior (após gravar o log)
            destinatario_final = contato or nome_gestor or "Gestor não informado"
            fila_envio_whatsapp.append({
                "destinatario": destinatario_final,
                "mensagem": msg_gestor,
                "tipo": f"Gestor - {nome_coluna} - {nome_colaborador}"
            })

    # Gravar todos os dados no log primeiro!
    salvar_log(log)
    print(f"\n[LOG] {total_enviadas} envios registrados com sucesso no log_envios.json.")

    # Agora inicia o envio das mensagens através do whatsapp web
    if fila_envio_whatsapp:
        print("\n[WHATSAPP] Iniciando o envio das mensagens através do WhatsApp Web...")
        for i, item in enumerate(fila_envio_whatsapp):
            if i > 0:
                print(f"[WHATSAPP] Aguardando {DELAY_ENVIOS} segundos antes do próximo envio para evitar flooding...")
                time.sleep(DELAY_ENVIOS)
            enviar_mensagem(
                destinatario=item["destinatario"],
                mensagem=item["mensagem"],
                tipo=item["tipo"]
            )

    print(f"\nConcluído. Processo finalizado para {hoje.isoformat()}.")


# ==========================================================================
# INICIALIZAÇÃO EM SEGUNDO PLANO
# ==========================================================================

def iniciar_processamento_background(caminho=CAMINHO_PLANILHA):
    """
    Inicia o processamento da planilha e o envio de mensagens em segundo plano (background thread).
    Isso garante que o usuário possa continuar trabalhando enquanto o processo é executado.
    """
    print("[BACKGROUND] Iniciando o processo de envio em segundo plano...")
    thread = threading.Thread(
        target=processar_planilha,
        args=(caminho,),
        name="WhatsAppBackgroundThread",
        daemon=False  # Não-daemon para manter o processo ativo até o término dos envios
    )
    thread.start()
    print("[BACKGROUND] O processo foi iniciado em segundo plano com sucesso! Você pode continuar trabalhando normalmente.")
    return thread


if __name__ == "__main__":
    if Path(CAMINHO_PLANILHA).exists():
        iniciar_processamento_background(CAMINHO_PLANILHA)
    else:
        print(f"Erro: A planilha '{CAMINHO_PLANILHA}' não foi encontrada.")
        print("Executando teste de envio em segundo plano...")
        # Fallback para teste de envio direto em background caso a planilha não exista
        teste_thread = threading.Thread(
            target=enviar_mensagem,
            args=("+55 85 99621-2954", "Teste de envio de mensagem via WhatsApp Web em segundo plano.", "Teste"),
            daemon=False
        )
        teste_thread.start()
        print("[BACKGROUND] Teste de envio em segundo plano iniciado.")
