#!/usr/bin/env python3
"""
Lembrete de aniversarios via WhatsApp API - Grupo Drumattos
============================================================
Usa a Meta WhatsApp Business Cloud API (sem abrir navegador).
Roda localmente ou no GitHub Actions (agendado as 8h todo dia).

Variaveis de ambiente / GitHub Secrets:
  WHATSAPP_TOKEN   -- token permanente do Sistema User
  PHONE_NUMBER_ID  -- ID do numero de producao (1415439124996608)

Uso:
  py enviar_aniversarios_api.py              # envia de verdade
  py enviar_aniversarios_api.py --simular    # previa sem enviar
  py enviar_aniversarios_api.py --data 25/12 # simula outra data
  py enviar_aniversarios_api.py --numero-teste 5581999999999
"""

import argparse
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from datetime import date, datetime
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")

import openpyxl

# -- Configuracao -------------------------------------------------------------
BASE_DIR = Path(__file__).parent
PLANILHA = BASE_DIR / "Aniversariantes.xlsm"
LOG_DIR  = BASE_DIR / "log"

WHATSAPP_TOKEN  = os.environ.get("WHATSAPP_TOKEN", "")
PHONE_NUMBER_ID = os.environ.get("PHONE_NUMBER_ID", "")
TEMPLATE_NAME   = "lembrete_aniversario"
TEMPLATE_LANG   = "pt_BR"

ABA_DEST  = "Destinatarios"
ABA_COLAB = "Colaboradores"


# -- Helpers ------------------------------------------------------------------
def primeiro_nome(nome):
    return (nome or "").strip().split(" ")[0] if nome else ""


def eh_sim(valor, default=False):
    if valor is None or str(valor).strip() == "":
        return default
    return str(valor).strip().upper() in ("S", "SIM", "Y", "YES", "1", "TRUE", "VERDADEIRO")


def normalizar_telefone(bruto):
    if not bruto:
        return None
    d = re.sub(r"\D", "", str(bruto)).lstrip("0")
    if not d:
        return None
    if d.startswith("55") and len(d) >= 12:
        return d
    if len(d) in (10, 11):
        return "55" + d
    if not d.startswith("55"):
        return "55" + d
    return d


def extrair_dia_mes(valor):
    if isinstance(valor, (datetime, date)):
        return (valor.day, valor.month)
    s = str(valor).strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            return (dt.day, dt.month)
        except ValueError:
            continue
    m = re.match(r"^(\d{1,2})[/\-](\d{1,2})$", s)
    if m:
        d, mes = int(m.group(1)), int(m.group(2))
        if 1 <= d <= 31 and 1 <= mes <= 12:
            return (d, mes)
    return None


PARTICULAS = {"da", "de", "do", "das", "dos", "e"}

def dois_primeiros_nomes(nome_completo):
    partes = (nome_completo or "").strip().split()
    if len(partes) <= 2:
        return " ".join(partes)
    resultado = list(partes[:2])
    for extra in partes[2:]:
        if resultado[-1].lower() in PARTICULAS:
            resultado.append(extra)
        else:
            break
    return " ".join(resultado)


def formato_pessoa(a):
    nome = dois_primeiros_nomes(a["nome"])
    setor = a["setor"]
    if setor:
        return f"{nome} ({setor})"
    return nome


def formato_pessoa_casa(a):
    nome = dois_primeiros_nomes(a["nome"])
    setor = a["setor"]
    anos = a.get("anos_de_casa", 0)
    sufixo = "1 ano" if anos == 1 else f"{anos} anos"
    if setor:
        return f"{nome} ({setor}, {sufixo})"
    return f"{nome} ({sufixo})"


SEP = " • "  # separador entre pessoas na mesma linha


def montar_lista_niver(aniversariantes):
    """Monta o texto do {{2}}: lista de aniversariantes (lideranca primeiro)."""
    if not aniversariantes:
        return "Nenhum nesta data"
    ordenados = sorted(aniversariantes, key=lambda a: (0 if a["lideranca"] else 1))
    itens = []
    for a in ordenados:
        sufixo = " [Liderança]" if a["lideranca"] else ""
        itens.append(formato_pessoa(a) + sufixo)
    return SEP.join(itens)


def montar_lista_casa(aniv_casa):
    """Monta o texto do {{3}}: lista de aniversario de casa (lideranca primeiro)."""
    if not aniv_casa:
        return "Nenhum nesta data"
    ordenados = sorted(aniv_casa, key=lambda a: (0 if a["lideranca"] else 1))
    itens = []
    for a in ordenados:
        sufixo = " [Liderança]" if a["lideranca"] else ""
        itens.append(formato_pessoa_casa(a) + sufixo)
    return SEP.join(itens)


# -- Leitura da planilha ------------------------------------------------------
def _abrir():
    if not PLANILHA.exists():
        print(f"x Planilha nao encontrada: {PLANILHA}")
        sys.exit(1)
    import shutil
    import tempfile
    from zipfile import BadZipFile

    for tentativa in range(3):
        if tentativa > 0:
            print(f"  (arquivo ocupado - aguardando 5s... tentativa {tentativa + 1}/3)")
            time.sleep(5)
        try:
            return openpyxl.load_workbook(PLANILHA, read_only=True, data_only=True, keep_vba=False)
        except (PermissionError, BadZipFile):
            pass
        try:
            tmp = Path(tempfile.gettempdir()) / "aniversariantes_tmp.xlsm"
            shutil.copy2(PLANILHA, tmp)
            return openpyxl.load_workbook(tmp, read_only=True, data_only=True, keep_vba=False)
        except Exception:
            pass

    print("x Nao consegui ler a planilha.")
    sys.exit(1)


def ler_destinatarios(wb):
    ws = wb[ABA_DEST]
    dests = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        nome = row[0] if len(row) > 0 else None
        if not nome or not str(nome).strip():
            continue
        tel         = row[1] if len(row) > 1 else None
        recebe      = str(row[2]).strip().lower() if len(row) > 2 and row[2] else "todos"
        unidades_raw = str(row[3]).strip() if len(row) > 3 and row[3] and str(row[3]).strip() not in ("", "*") else ""
        unidades    = {u.strip() for u in unidades_raw.split(";") if u.strip()} if unidades_raw else None
        dests.append({
            "nome":         str(nome).strip(),
            "telefone":     normalizar_telefone(tel),
            "so_lideranca": recebe.startswith("lider"),
            "unidades":     unidades,
        })
    return dests


def ler_colaboradores(wb):
    ws = wb[ABA_COLAB]
    colabs = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        nome = row[0] if len(row) > 0 else None
        if not nome or not str(nome).strip():
            continue
        if not eh_sim(row[11] if len(row) > 11 else None, default=True):
            continue
        cod      = str(row[12]).strip() if len(row) > 12 and row[12] else ""
        setor    = str(row[8]).strip()  if len(row) > 8  and row[8]  else ""
        admissao = row[5] if len(row) > 5 and isinstance(row[5], (datetime, date)) else None
        colabs.append({
            "nome":          str(nome).strip(),
            "dia_mes":       extrair_dia_mes(row[4] if len(row) > 4 else None),
            "cargo":         str(row[2]).strip() if len(row) > 2 and row[2] else "",
            "setor":         cod or setor,
            "lideranca":     eh_sim(row[10] if len(row) > 10 else None, default=False),
            "data_admissao": admissao,
        })
    return colabs


def aniversariantes_de_hoje(colabs, hoje):
    bissexto = (hoje.year % 4 == 0 and (hoje.year % 100 != 0 or hoje.year % 400 == 0))
    res = []
    for c in colabs:
        dm = c["dia_mes"]
        if not dm:
            continue
        if dm == (hoje.day, hoje.month):
            res.append(c)
        elif dm == (29, 2) and not bissexto and (hoje.day, hoje.month) == (28, 2):
            res.append(c)
    return res


def aniversariantes_de_casa_hoje(colabs, hoje):
    res = []
    for c in colabs:
        da = c.get("data_admissao")
        if not da:
            continue
        if da.day == hoje.day and da.month == hoje.month and da.year < hoje.year:
            anos = hoje.year - da.year
            res.append({**c, "anos_de_casa": anos})
    return res


# -- Controle de envios (evita mandar 2x no mesmo dia) ------------------------
def _arquivo_log(ano):
    return LOG_DIR / f"enviados_{ano}.csv"


def ja_enviado_hoje(telefone, hoje):
    arq = _arquivo_log(hoje.year)
    if not arq.exists():
        return False
    prefixo = f"{hoje.isoformat()},{telefone},"
    for linha in arq.read_text(encoding="utf-8").splitlines():
        if linha.startswith(prefixo) and linha.rstrip().endswith("SUCESSO"):
            return True
    return False


def registrar_envio(hoje, telefone, destinatario, status, detalhe=""):
    LOG_DIR.mkdir(exist_ok=True)
    arq = _arquivo_log(hoje.year)
    novo = not arq.exists()
    with arq.open("a", encoding="utf-8") as f:
        if novo:
            f.write("data,telefone,destinatario,detalhe,status\n")
        dest_s = (destinatario or "").replace(",", " ")
        det_s  = (detalhe or "").replace(",", " ").replace("\n", " ")
        f.write(f"{hoje.isoformat()},{telefone},{dest_s},{det_s},{status}\n")


# -- WhatsApp Cloud API --------------------------------------------------------
def enviar_via_api(telefone, nome_destinatario, lista_niver, lista_casa):
    if not WHATSAPP_TOKEN or not PHONE_NUMBER_ID:
        raise RuntimeError("WHATSAPP_TOKEN ou PHONE_NUMBER_ID nao definidos.")

    url = f"https://graph.facebook.com/v21.0/{PHONE_NUMBER_ID}/messages"
    payload = {
        "messaging_product": "whatsapp",
        "to": telefone,
        "type": "template",
        "template": {
            "name": TEMPLATE_NAME,
            "language": {"code": TEMPLATE_LANG},
            "components": [
                {
                    "type": "body",
                    "parameters": [
                        {"type": "text", "text": primeiro_nome(nome_destinatario)},
                        {"type": "text", "text": lista_niver},
                        {"type": "text", "text": lista_casa},
                    ],
                }
            ],
        },
    }
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=data,
        headers={
            "Authorization": f"Bearer {WHATSAPP_TOKEN}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            result = json.loads(resp.read())
            msg_id = result.get("messages", [{}])[0].get("id", "?")
            return msg_id
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"HTTP {e.code}: {body}")


# -- Principal ----------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Lembrete de aniversarios via WhatsApp API")
    ap.add_argument("--simular", action="store_true", help="Previa sem enviar.")
    ap.add_argument("--data", help="Fingir que hoje e DD/MM (ex: 25/12).")
    ap.add_argument("--numero-teste", dest="numero_teste",
                    help="Manda todos os lembretes para este numero.")
    args = ap.parse_args()

    if args.data:
        dm = extrair_dia_mes(args.data)
        if not dm:
            print(f"x Data invalida: {args.data} (use DD/MM)."); sys.exit(1)
        try:
            hoje = date(date.today().year, dm[1], dm[0])
        except ValueError:
            hoje = date(2024, dm[1], dm[0])
    else:
        hoje = date.today()

    wb     = _abrir()
    dests  = ler_destinatarios(wb)
    colabs = ler_colaboradores(wb)
    wb.close()

    aniversariantes = aniversariantes_de_hoje(colabs, hoje)
    aniv_casa_todos = aniversariantes_de_casa_hoje(colabs, hoje)

    plano = []
    for d in dests:
        relev = [a for a in aniversariantes if a["lideranca"]] if d["so_lideranca"] else list(aniversariantes)
        if d["unidades"]:
            relev = [a for a in relev if a["setor"] in d["unidades"]]
        relev = [a for a in relev if a["nome"].strip().lower() != d["nome"].strip().lower()]

        relev_casa = [a for a in aniv_casa_todos if a["lideranca"]] if d["so_lideranca"] else list(aniv_casa_todos)
        if d["unidades"]:
            relev_casa = [a for a in relev_casa if a["setor"] in d["unidades"]]
        relev_casa = [a for a in relev_casa if a["nome"].strip().lower() != d["nome"].strip().lower()]

        if relev or relev_casa:
            lista_niver = montar_lista_niver(relev)
            lista_casa  = montar_lista_casa(relev_casa)
            plano.append((d, relev, relev_casa, lista_niver, lista_casa))

    print(f"\n📅 Data: {hoje.strftime('%d/%m/%Y')}")
    print(f"🎂 Aniversariantes de hoje: {len(aniversariantes)}")
    for a in aniversariantes:
        tag = "  [lideranca]" if a["lideranca"] else ""
        print(f"   . {a['nome']} - {a['cargo'] or '?'} / {a['setor'] or '?'}{tag}")
    print(f"🏢 Aniversario de Casa hoje: {len(aniv_casa_todos)}")
    for a in aniv_casa_todos:
        tag = "  [lideranca]" if a["lideranca"] else ""
        print(f"   . {a['nome']} - {a['cargo'] or '?'} / {a['setor'] or '?'} - {a['anos_de_casa']} ano(s){tag}")
    print(f"Lembretes a enviar: {len(plano)}")

    if not plano:
        print("\nNada a enviar hoje. OK")
        return

    if args.simular:
        print("\n[SIMULACAO] Nenhuma mensagem foi enviada. Previa:\n")
        for d, _, _, lista_niver, lista_casa in plano:
            print(f"------ para {d['nome']} ({d['telefone'] or 'SEM TELEFONE'}) ------")
            print(f"Ola, {primeiro_nome(d['nome'])}! Seguem os lembretes de aniversario do dia:")
            print()
            print(f"🎂 {lista_niver}")
            print()
            print(f"🏢 {lista_casa}")
            print("\nEndomarketing Drumattos")
            print()
        return

    numero_teste = normalizar_telefone(args.numero_teste) if args.numero_teste else None
    if numero_teste:
        print(f"\n  MODO TESTE: todos os lembretes vao para {numero_teste}")

    enviados = falhas = pulados = 0
    for idx, (d, _, _, lista_niver, lista_casa) in enumerate(plano, 1):
        destino = numero_teste or d["telefone"]
        rotulo  = f"{d['nome']} ({destino})"
        if not destino:
            print(f"  x {d['nome']}: sem telefone - pulado.")
            registrar_envio(hoje, "", d["nome"], "FALHA", "sem telefone")
            falhas += 1
            continue
        if not numero_teste and ja_enviado_hoje(destino, hoje):
            print(f"  -> {rotulo}: ja enviado hoje - pulado.")
            pulados += 1
            continue
        print(f"  -> [{idx}/{len(plano)}] enviando para {rotulo}...")
        try:
            msg_id = enviar_via_api(destino, d["nome"], lista_niver, lista_casa)
            print(f"    OK enviado. (ID: {msg_id})")
            if not numero_teste:
                registrar_envio(hoje, destino, d["nome"], "SUCESSO", msg_id)
            enviados += 1
        except Exception as e:
            print(f"    x falhou: {e}")
            registrar_envio(hoje, destino, d["nome"], "FALHA", str(e))
            falhas += 1
        if idx < len(plano):
            time.sleep(2)

    print(f"\n=== Resumo ===  enviados: {enviados} | falhas: {falhas} | pulados: {pulados}")


if __name__ == "__main__":
    main()
