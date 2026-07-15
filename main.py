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
automaticamente todo dia, agende no sistema operacional:

  Linux/Mac (crontab -e), rodando às 8h da manhã:
      0 8 * * * /usr/bin/python3 /caminho/verificar_acompanhamento.py

  Windows: use o "Agendador de Tarefas" (Task Scheduler) apontando para
  este script, com gatilho diário.
--------------------------------------------------------------------------
"""

import json
import re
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

DATA_TESTE = date(2026, 7,14)  # use None para rodar com a data de hoje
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
# ENVIO — troque pelo seu canal real (e-mail, WhatsApp, Slack, Teams...)
# ==========================================================================

def enviar_mensagem(destinatario: str, mensagem: str, tipo: str):
    """
    Stub de envio. Hoje apenas imprime e loga.
    Troque o corpo desta função pela sua integração real, por exemplo:

    - E-mail (smtplib):
        import smtplib
        from email.message import EmailMessage
        msg = EmailMessage()
        msg["Subject"] = f"Acompanhamento - {tipo}"
        msg["From"] = "rh@suaempresa.com"
        msg["To"] = destinatario  # precisa ser um e-mail
        msg.set_content(mensagem)
        with smtplib.SMTP("smtp.suaempresa.com", 587) as s:
            s.starttls()
            s.login("usuario", "senha")
            s.send_message(msg)

    - WhatsApp (ex.: API do Twilio, Meta Cloud API etc.): chame a API
      da sua fornecedora passando `destinatario` (telefone) e `mensagem`.
    """
    print("=" * 70)
    print(f"[{tipo}] Para: {destinatario}")
    print(mensagem)
    print("=" * 70)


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
            enviar_mensagem(
                destinatario=nome_gestor or "Gestor não informado",
                mensagem=msg_gestor,
                tipo=f"Gestor - {nome_coluna} - {nome_colaborador}",
            )

            chave = f"{contato}|{msg_gestor}"
            if ja_enviado(log, chave):
                continue

            # # mensagem para o colaborador
            # msg_colaborador = personalizar_mensagem_colaborador(
            #     template["colaborador"], nome_colaborador or ""
            # )
            # enviar_mensagem(
            #     destinatario=contato or nome_colaborador,
            #     mensagem=msg_colaborador,
            #     tipo=f"Colaborador - {nome_coluna} - {nome_colaborador}",
            # )

            marcar_enviado(log, chave)
            total_enviadas += 2

    salvar_log(log)
    print(f"\nConcluído. {total_enviadas} mensagens processadas para {hoje.isoformat()}.")


if __name__ == "__main__":
    processar_planilha()