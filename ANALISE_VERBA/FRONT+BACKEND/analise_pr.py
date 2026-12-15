import re
import time
import logging
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

try:
    import win32com.client
except ImportError:  # permite testar regras puras fora do Windows
    win32com = None

# =====================================================
# CONFIG
# =====================================================

VERSAO_PLANO = "5E2" #variavel
ANO_PLANO = str(datetime.now().year) #variavel

ARQUIVO_EXCEL = r"C:\Users\MDEMOUR\Downloads\TESTE_PRs.xlsx" #variavel

DOWNLOADS = Path.home() / "Downloads" #variavel

COLUNA_PR = "PR"
COLUNA_VALOR = "Valor"          # <- AJUSTAR: nome exato do cabeçalho da coluna C
COLUNA_COMENTARIO = "Comentários"
COLUNA_TIPO_ORDEM = "Tipo de Ordem"   # coluna R/S, normalmente
COLUNA_CENTRO_CUSTO = "Centro de Custo"  # coluna L, normalmente
COLUNA_CLASSE_CUSTO = "Classe de Custo"  # coluna J, normalmente
COLUNA_ORDEM_INTERNA = "Internal Order"  # vazia = PR sem IO (vai para a 620 em lote)

# Grupo de classes de custo usado na 620 para as PRs tipo G (manutenção)
GRUPO_CLASSES_TIPO_G = "R5001-021"

RESULTADO_OK = "Aprovar"
RESULTADO_SEM_BUDGET = "Sem budget"
RESULTADO_TIPO_A = "PR Projetos, tipo A"
RESULTADO_TIPO_G_COM_VERBA = "PR manutenção, com verba"
RESULTADO_TIPO_G_SEM_VERBA = "PR manutenção, sem verba"
RESULTADO_NAO_ENCONTRADO = "Erro: CC não encontrado no relatório da 620"

# True = mostra a estrutura da tela e pausa (input) a cada PR, como era antes
DEBUG = False

# =====================================================
# LOG
# =====================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)

log = logging.getLogger("ANALISE_PR")

# =====================================================
# IDS SAP
# =====================================================

BASE_ITEM = (
    "wnd[0]/usr/subSUB0:SAPLMEGUI:0019/"
    "subSUB3:SAPLMEVIEWS:1100/"
    "subSUB2:SAPLMEVIEWS:1200/"
    "subSUB1:SAPLMEGUI:1301/"
    "subSUB2:SAPLMEGUI:3303/"
)

# Aba "ClassCont" (classificação contábil) do item da PR
ABA_CLASSCONT_ID = BASE_ITEM + "tabsREQ_ITEM_DETAIL/tabpTABREQDT6"

BASE_ACCT = (
    ABA_CLASSCONT_ID + "/"
    "ssubTABSTRIPCONTROL1SUB:SAPLMEVIEWS:1101/"
    "subSUB2:SAPLMEACCTVI:0100/"
    "subSUB1:SAPLMEACCTVI:1100/"
)

CONTA_RAZAO_ID = BASE_ACCT + "ctxtMEACCT1100-SAKTO"
AREA_ID = BASE_ACCT + "subKONTBLOCK:SAPLKACB:1101/ctxtCOBL-KOKRS"
CC_ID = BASE_ACCT + "subKONTBLOCK:SAPLKACB:1101/ctxtCOBL-KOSTL"
ORDEM_ID = BASE_ACCT + "subKONTBLOCK:SAPLKACB:1101/ctxtCOBL-AUFNR"
LABEL_ORDEM_ID = BASE_ACCT + "subKONTBLOCK:SAPLKACB:1101/lblCOBL-AUFNR"

NORMA_ID = (
    "wnd[0]/usr/tblSAPLKOBSTC_RULES/"
    "ctxtCOBRB-KONTY[0,0]"
)

# =====================================================
# SAP
# =====================================================

def esperar(session, timeout=120):
    """Espera o SAP terminar de processar (substitui os time.sleep fixos).

    Volta assim que o SAP fica livre, em vez de esperar sempre o pior caso.
    """
    limite = time.monotonic() + timeout
    while time.monotonic() < limite:
        try:
            if not session.Busy:
                return
        except Exception:
            pass  # o SAP recusa chamadas COM enquanto está ocupado
        time.sleep(0.1)
    log.warning("SAP continuou ocupado depois de %ss", timeout)


def achar(session, id_campo, timeout=30):
    """findById que espera o controle aparecer (tela ainda carregando)."""
    limite = time.monotonic() + timeout
    while True:
        esperar(session)
        try:
            return session.findById(id_campo)
        except Exception:
            if time.monotonic() >= limite:
                raise
            time.sleep(0.2)


def esperar_arquivo(arquivo, timeout=60):
    """Espera o SAP terminar de gravar o arquivo (existe e o tamanho parou de mudar)."""
    limite = time.monotonic() + timeout
    tamanho_anterior = -1
    while time.monotonic() < limite:
        try:
            tamanho = arquivo.stat().st_size
        except OSError:
            tamanho = -1
        if tamanho > 0 and tamanho == tamanho_anterior:
            return arquivo
        tamanho_anterior = tamanho
        time.sleep(0.25)
    raise TimeoutError(f"O SAP não gravou o arquivo {arquivo} em {timeout}s.")


def abrir_transacao(session, transacao):

    campo_comando = achar(session, "wnd[0]/tbar[0]/okcd")
    campo_comando.text = f"/n{transacao}"
    session.findById("wnd[0]").sendVKey(0)
    esperar(session)


def conectar_sap():
    if win32com is None:
        raise RuntimeError("Biblioteca pywin32 não disponível (necessária no Windows para falar com o SAP).")

    print("Conectando SAP...")

    sap = win32com.client.GetObject("SAPGUI")
    print("SAPGUI OK")

    app = sap.GetScriptingEngine
    print("ENGINE OK")

    connection = app.Children(0)
    print("CONNECTION OK")

    session = connection.Children(0)
    print("SESSION OK")

    return session


def dump_tela(session):

    print("\n==============================")
    print("DUMP DA TELA")
    print("==============================")

    root = session.findById("wnd[0]/usr")

    def listar(obj, nivel=0):

        try:
            texto = ""
            try:
                texto = obj.Text
            except Exception:
                pass

            print(" " * nivel, obj.Id, "|", obj.Type, "|", texto)
        except Exception:
            pass

        try:
            for i in range(obj.Children.Count):
                listar(obj.Children(i), nivel + 2)
        except Exception:
            pass

    listar(root)

# =====================================================
# UTIL
# =====================================================

def _normalizar_texto(valor):
    texto = unicodedata.normalize("NFKD", str(valor)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", texto).strip().lower()


def encontrar_coluna(colunas, nome_esperado, apelidos=()):
    """Localiza a coluna ignorando maiúsculas, acentos e espaços extras."""
    mapa = {_normalizar_texto(c): c for c in colunas}
    for candidato in (nome_esperado, *apelidos):
        chave = _normalizar_texto(candidato)
        if chave in mapa:
            return mapa[chave]
    return None


def limpar_codigo_excel(valor):
    """Limpa códigos vindos do Excel (ex.: 500100.0 -> '500100', NaN -> '')."""
    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        return ""
    texto = str(valor).strip()
    if texto.lower() in ("", "nan", "none"):
        return ""
    if re.fullmatch(r"\d+\.0+", texto):
        return texto.split(".", 1)[0]
    return texto


def eh_tipo_a(tipo_ordem):
    """True para tipo de ordem terminado em A (ex.: 540A, XXXA). Aceita também só 'A'."""

    if pd.isna(tipo_ordem):
        return False

    texto = str(tipo_ordem).strip().upper()

    return re.fullmatch(r"[A-Z0-9]{0,5}\s*A", texto) is not None


def eh_tipo_g(tipo_ordem):
    """True para tipo de ordem terminado em G (ex.: 540G, XXXG). Aceita também só 'G'."""

    if pd.isna(tipo_ordem):
        return False

    texto = str(tipo_ordem).strip().upper()

    return re.fullmatch(r"[A-Z0-9]{0,5}\s*G", texto) is not None


def comentario_vazio(valor):

    if pd.isna(valor):
        return True

    return str(valor).strip().lower() in ("", "nan", "none")


def valor_sap(valor):
    """Converte número no formato SAP (1.234,56-) para float."""

    valor = str(valor).strip()

    if not valor:
        return 0

    negativo = valor.endswith("-") or valor.startswith("-")

    valor = valor.replace(".", "")
    valor = valor.replace(",", ".")
    valor = valor.replace("-", "")

    numero = float(valor)

    if negativo:
        numero *= -1

    return numero


def valor_planilha(valor):
    """Converte o valor da PR vindo do Excel (número ou texto BR) para float."""

    if valor is None or (not isinstance(valor, str) and pd.isna(valor)):
        raise ValueError("Valor da PR vazio na planilha")

    if isinstance(valor, (int, float)):
        return float(valor)

    texto = str(valor).strip().replace("R$", "").replace(" ", "")

    if not texto:
        raise ValueError("Valor da PR vazio na planilha")

    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")

    return float(texto)

# =====================================================
# EXCEL (grava no próprio arquivo, preservando formatação)
# =====================================================

def verificar_arquivo_livre():
    """Falha cedo se o Excel estiver aberto (antes de mexer no SAP)."""

    try:
        with open(ARQUIVO_EXCEL, "r+b"):
            pass
    except PermissionError:
        raise Exception(
            "Não consegui abrir o Excel para gravar. "
            "Feche o arquivo e rode de novo."
        )


# Grava o Excel no máximo a cada X segundos (gravar a planilha inteira a cada PR é lento).
# No fim do processamento sempre grava.
INTERVALO_SALVAR_EXCEL = 30
_ultimo_save_excel = 0.0


def salvar_excel(wb, forcar=False):
    global _ultimo_save_excel

    if not forcar and time.monotonic() - _ultimo_save_excel < INTERVALO_SALVAR_EXCEL:
        return

    try:
        wb.save(ARQUIVO_EXCEL)
        _ultimo_save_excel = time.monotonic()
    except PermissionError:
        log.warning(
            "Não consegui salvar: feche o Excel. "
            "Vou tentar de novo na próxima PR."
        )

# =====================================================
# ME53N
# =====================================================

def abrir_pr(session, pr):

    abrir_transacao(session, "ME53N")

    session.findById("wnd[0]").sendVKey(17)

    achar(
        session, "wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-BANFN"
    ).text = str(pr)

    session.findById("wnd[1]").sendVKey(0)
    esperar(session)

    print(session.findById("wnd[0]").Text)

    print("PR aberta")


def abrir_aba_classcont(session):

    achar(session, ABA_CLASSCONT_ID).select()
    esperar(session)

    print("Aba ClassCont aberta")


def ler_dados_me53n(session):

    print("\n==============================")
    print("LENDO DADOS DA ME53N")
    print("==============================")

    def ler(nome, id_campo):
        try:
            texto = session.findById(id_campo).Text.strip()
            print(f"{nome}:", texto)
            return texto
        except Exception as erro:
            print(f"ERRO {nome}")
            print(erro)
            return ""

    conta = ler("CONTA", CONTA_RAZAO_ID)
    area = ler("AREA", AREA_ID)
    cc = ler("CC", CC_ID)
    ordem = ler("ORDEM", ORDEM_ID)

    tipo = "IO" if ordem else "CC"

    print("TIPO DETECTADO:", tipo)

    return {
        "tipo": tipo,
        "conta": conta,
        "area": area,
        "cc": cc,
        "ordem": ordem
    }

# =====================================================
# NORMA APROPRIAÇÃO
# =====================================================

def abrir_norma(session):

    achar(session, LABEL_ORDEM_ID).setFocus()

    session.findById("wnd[0]").sendVKey(2)
    esperar(session)

    try:
        status = ler_status_io(session)
    except ValueError as erro:
        # M/ORS dispensa status; as demais IOs falham de modo seguro abaixo.
        log.warning(str(erro))
        status = ""

    session.findById("wnd[0]").sendVKey(17)
    esperar(session)

    return status


def controles_sap(raiz):
    """Percorre controles reais; não pressupõe IDs de telas de outro operador."""
    yield raiz
    try:
        filhos = raiz.Children
        quantidade = filhos.Count
    except Exception:
        return
    for i in range(quantidade):
        yield from controles_sap(filhos(i))


def _posicao(controle):
    try:
        return controle.ScreenTop, controle.ScreenLeft, controle.Height
    except Exception:
        return None


_ROTULOS_STATUS = ("nº status", "n° status", "no status", "numero status", "nº de status")


def ler_status_io(session):
    usr = session.findById("wnd[0]/usr")
    raiz = usr
    # Para no primeiro "Controle" achado (antes percorria a tela inteira duas vezes)
    for controle in controles_sap(usr):
        if getattr(controle, "Type", "") == "GuiTab" and _normalizar_texto(getattr(controle, "Text", "")) == "controle":
            id_aba = controle.Id
            controle.select()
            esperar(session)
            raiz = session.findById(id_aba)  # lê só o conteúdo da aba Controle
            break

    # Lê Type/Text de cada controle uma única vez (cada leitura é uma chamada ao SAP)
    controles = []
    for c in controles_sap(raiz):
        tipo = getattr(c, "Type", "")
        texto = str(getattr(c, "Text", "") or "")
        controles.append((c, tipo, texto))
    if raiz is not usr and not any(_normalizar_texto(t) in _ROTULOS_STATUS for _, _, t in controles):
        controles = [(c, getattr(c, "Type", ""), str(getattr(c, "Text", "") or "")) for c in controles_sap(usr)]

    rotulos = [_posicao(c) for c, _, t in controles if _normalizar_texto(t) in _ROTULOS_STATUS]
    campos = [(_posicao(c), t.strip()) for c, tipo, t in controles
              if tipo in ("GuiTextField", "GuiCTextField") and re.fullmatch(r"\d+", t.strip())]
    candidatos = []
    for rotulo in rotulos:
        if rotulo is None:
            continue
        r_top, r_left, r_altura = rotulo
        for pos, texto in campos:
            if pos is None:
                continue
            c_top, c_left, c_altura = pos
            if abs(c_top - r_top) <= max(c_altura, r_altura) / 2 and c_left > r_left:
                candidatos.append((c_left - r_left, texto))
    if not candidatos:
        raise ValueError("Não encontrei o Nº status na aba Controle da IO; envie a gravação desse campo no SAP.")
    candidatos.sort()
    status = candidatos[0][1]
    log.info("Nº status IO=%s", status)
    return status


def resultado_io_especial(tipo_norma, status, tipo_ordem=""):
    """M tem prioridade; só status conhecido pode classificar IO ACT."""
    norma = str(tipo_norma).strip().upper()
    if norma in ("M", "ORS") or str(tipo_ordem).strip().upper().endswith("M"):
        return "ORS"
    numero = str(status).strip()
    if not re.fullmatch(r"\d+", numero):
        raise ValueError("Nº status da IO ausente ou inválido")
    if int(numero) != 30:
        return "IO ACT"
    return None


def ler_tipo_norma(session):

    return achar(session, NORMA_ID, timeout=10).Text.strip()

# =====================================================
# 620
# =====================================================

def _preencher_se_existir(session, id_campo, valor, nome_campo):
    if not str(valor or "").strip():
        return
    try:
        session.findById(id_campo).text = str(valor).strip()
    except Exception as erro:
        log.warning(f"Não encontrei o campo '{nome_campo}' ({id_campo}) no SAP: {erro}")


def executar_620(session, cc, conta):

    abrir_transacao(session, "S_ALR_87013620")

    _preencher_se_existir(session, "wnd[0]/usr/txt$1GJAHR", ANO_PLANO, "Ano (620)")
    session.findById("wnd[0]/usr/ctxt$1VERP").text = VERSAO_PLANO
    session.findById("wnd[0]/usr/ctxt_1KOSET-LOW").text = cc
    session.findById("wnd[0]/usr/ctxt_1KSTAR-LOW").text = conta

    session.findById("wnd[0]").sendVKey(8)
    esperar(session)

# =====================================================
# 999
# =====================================================

# Campo "Grupo de classes de custo" da 999 (gravação do SAP: ctxt$6-KSTAR)
GRUPO_CLASSES_999_ID = "wnd[0]/usr/ctxt$6-KSTAR"


def limpar_grupo_classes(session):
    """Esvazia o campo 'Grupo de classes de custo' da 999 ($6-KSTAR) antes do F8.

    Se o campo não existir ou continuar preenchido, para com erro: rodar a 999
    com o grupo preenchido devolve um budget errado.
    """
    try:
        campo = session.findById(GRUPO_CLASSES_999_ID)
    except Exception:
        # Se o ID mudar de número ($5-, $7-...), procura o campo KSTAR (sem -LOW/-HIGH) na tela
        campos = [c for c in controles_sap(session.findById("wnd[0]/usr"))
                  if re.search(r"/ctxt\$\d+-KSTAR$", str(getattr(c, "Id", "")), re.IGNORECASE)]
        if len(campos) != 1:
            raise ValueError("Não encontrei o campo Grupo de classes de custo ($6-KSTAR) na 999.")
        campo = campos[0]

    campo.text = ""
    campo.setFocus()
    campo.caretPosition = 0

    if str(campo.text).strip():
        raise ValueError("Não consegui esvaziar o campo Grupo de classes de custo na 999.")
    log.info("Grupo de classes de custo da 999 esvaziado (%s)", campo.Id)


def executar_999(session, ordem):

    abrir_transacao(session, "S_ALR_87012999")

    _preencher_se_existir(session, "wnd[0]/usr/txt$6-GJAHR", ANO_PLANO, "Ano (999)")
    session.findById("wnd[0]/usr/ctxt$6-VERP").text = VERSAO_PLANO
    session.findById("wnd[0]/usr/ctxt_6-AUFGR-LOW").text = ordem
    limpar_grupo_classes(session)

    session.findById("wnd[0]").sendVKey(8)
    esperar(session)

# =====================================================
# 620 EM LOTE (todos os CCs / classes de uma vez)
# =====================================================

def copiar_para_area_transferencia(valores):
    """Coloca a lista (um valor por linha) na área de transferência do Windows."""
    texto = "\r\n".join(str(v) for v in valores)
    try:
        import win32clipboard
        win32clipboard.OpenClipboard()
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(texto, win32clipboard.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()
    except ImportError:
        import tkinter
        r = tkinter.Tk()
        r.withdraw()
        r.clipboard_clear()
        r.clipboard_append(texto)
        r.update()
        r.destroy()
    time.sleep(0.5)


def _colar_selecao_multipla(session, botao_id, valores):
    copiar_para_area_transferencia(valores)
    session.findById(botao_id).press()
    achar(session, "wnd[1]").sendVKey(24)  # colar da área de transferência
    session.findById("wnd[1]").sendVKey(0)
    session.findById("wnd[1]").sendVKey(8)
    esperar(session)


def _salvar_lista(session, nome_arquivo):
    """Exporta a lista atual (btn 45 -> não convertido) para DOWNLOADS/nome_arquivo."""
    arquivo = DOWNLOADS / nome_arquivo
    try:
        arquivo.unlink()
    except Exception:
        pass
    session.findById("wnd[0]/tbar[1]/btn[45]").press()
    radio = ("wnd[1]/usr/subSUBSCREEN_STEPLOOP:SAPLSPO5:0150/"
             "sub:SAPLSPO5:0150/radSPOPLI-SELFLAG[1,0]")
    session.findById(radio).select()
    session.findById("wnd[1]/tbar[0]/btn[0]").press()
    achar(session, "wnd[1]/usr/ctxtDY_FILENAME")
    _preencher_se_existir(session, "wnd[1]/usr/ctxtDY_PATH", str(DOWNLOADS), "Pasta (exportação)")
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = nome_arquivo
    session.findById("wnd[1]").sendVKey(0)
    esperar(session)
    return esperar_arquivo(arquivo)


def localizar_total_620(session, coluna):
    """Encontra a célula na coluna gravada, mas na linha do total atual."""
    controles = list(controles_sap(session.findById("wnd[0]/usr")))
    celulas = []
    totais = []
    for controle in controles:
        identificador = str(getattr(controle, "Id", ""))
        posicao = re.search(r"/lbl\[(\d+),(\d+)\]$", identificador)
        if not posicao:
            continue
        x, y = map(int, posicao.groups())
        texto = _normalizar_texto(getattr(controle, "Text", ""))
        celulas.append((x, y, controle))
        if "sobreab." in texto or "subabsorcao" in texto:
            totais.append((0, y))
        elif texto.strip(" *") in ("total custos", "custos totais", "total", "custos"):
            totais.append((1, y))
    if totais:
        prioridade = min(p for p, _ in totais)
        linhas = {y for p, y in totais if p == prioridade}
        candidatos = [c for x, y, c in celulas if x == coluna and y in linhas]
        if len(candidatos) == 1:
            log.info("Total 620 localizado: %s", candidatos[0].Id)
            return candidatos[0]
    visiveis = [(getattr(c, "Id", ""), getattr(c, "Text", "")) for _, _, c in celulas]
    log.error("Não localizei total único da 620 na coluna %s. Rótulos visíveis: %s", coluna, visiveis)
    raise ValueError("Total da 620 não localizado com segurança; envie uma captura do relatório antes da exportação.")


def _detalhar(session, coluna, opcao_lbl):
    localizar_total_620(session, coluna).setFocus()
    session.findById("wnd[0]").sendVKey(7)
    achar(session, opcao_lbl).setFocus()
    session.findById("wnd[1]").sendVKey(2)
    esperar(session)


def _voltar_relatorio(session):
    session.findById("wnd[0]/tbar[0]/btn[3]").press()
    esperar(session)
    try:
        session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
        esperar(session)
    except Exception:
        pass


def _abrir_620_lote(session, centros, classes=None, grupo_classes=""):
    abrir_transacao(session, "S_ALR_87013620")
    session.findById("wnd[0]").maximize()
    _preencher_se_existir(session, "wnd[0]/usr/txt$1GJAHR", ANO_PLANO, "Ano (620)")
    _preencher_se_existir(session, "wnd[0]/usr/ctxt$1VERP", VERSAO_PLANO, "Versão (620)")
    session.findById("wnd[0]/usr/ctxt$1KSTAR").text = ""
    _colar_selecao_multipla(session, "wnd[0]/usr/btn%__1KOSET_%_APP_%-VALU_PUSH", centros)
    if classes:
        _colar_selecao_multipla(session, "wnd[0]/usr/btn%__1KSTAR_%_APP_%-VALU_PUSH", classes)
    if grupo_classes:
        session.findById("wnd[0]/usr/ctxt$1KSTAR").text = grupo_classes
        session.findById("wnd[0]").sendVKey(0)
    session.findById("wnd[0]").sendVKey(8)
    esperar(session)


def executar_620_lote_cc(session, centros, classes):
    """PRs sem IO: exporta PLNAJEADO_CC / COMPROMISSO_CC / REAIS_CC (script gravado)."""
    _abrir_620_lote(session, centros, classes=classes)
    try:
        arv = session.findById("wnd[0]/shellcont/shell/shellcont[2]/shell")
        arv.expandNode("000001")
        arv.topNode = "000001"
    except Exception:
        pass

    # Plano
    _detalhar(session, 84, "wnd[1]/usr/lbl[1,3]")
    plano = _salvar_lista(session, "PLNAJEADO_CC.TXT")
    try:
        session.findById("wnd[0]/shellcont").close()
    except Exception:
        pass
    _voltar_relatorio(session)

    # Compromisso
    _detalhar(session, 52, "wnd[1]/usr/lbl[1,2]")
    session.findById("wnd[0]/tbar[1]/btn[34]").press()
    try:
        session.findById("wnd[1]").close()
    except Exception:
        pass
    compromisso = _salvar_lista(session, "COMPROMISSO_CC.TXT")
    _voltar_relatorio(session)

    # Real
    _detalhar(session, 36, "wnd[1]/usr/lbl[1,1]")
    session.findById("wnd[0]/tbar[1]/btn[34]").press()
    try:
        session.findById("wnd[1]").close()
    except Exception:
        pass
    real = _salvar_lista(session, "REAIS_CC.TXT")
    _voltar_relatorio(session)

    voltar(session)
    return plano, real, compromisso


def executar_620_lote_g(session, centros):
    """PRs tipo G: grupo de classes R5001-021, exporta PLANG / REALG (script gravado)."""
    _abrir_620_lote(session, centros, grupo_classes=GRUPO_CLASSES_TIPO_G)

    _detalhar(session, 84, "wnd[1]/usr/lbl[1,3]")
    plano = _salvar_lista(session, "PLANG.TXT")
    _voltar_relatorio(session)

    _detalhar(session, 36, "wnd[1]/usr/lbl[1,1]")
    real = _salvar_lista(session, "REALG.TXT")
    _voltar_relatorio(session)

    voltar(session)
    return plano, real


_RE_NUMERO_SAP = re.compile(r"^-?[\d.]*\d(,\d+)?-?$")


_COLUNAS_VALOR_LISTA = ("tot.val/mo", "valor/moeda obj", "valor/mobj")


def _ler_lista_tabulada(texto):
    """Lista ALV (Saída dinâmica de lista) separada por TAB: uma linha por lançamento."""
    linhas, idx = [], None
    for linha in texto.splitlines():
        if "\t" not in linha:
            continue
        cols = [c.strip() for c in linha.split("\t")]
        norm = [_normalizar_texto(c) for c in cols]
        if "centro cst" in norm and "cl.custo" in norm:
            i_val = next((norm.index(n) for n in _COLUNAS_VALOR_LISTA if n in norm), None)
            if i_val is None:
                raise ValueError("Coluna de valor não encontrada na lista exportada da 620.")
            idx = (norm.index("centro cst"), norm.index("cl.custo"), i_val)
            continue
        if idx is None or len(cols) <= max(idx):
            continue
        cc, classe, valor = (cols[i] for i in idx)
        valor = valor.replace(" ", "")
        if not cc or not _RE_NUMERO_SAP.match(valor) or "," not in valor:
            continue
        codigos = {_cod(cc)} | ({_cod(classe)} if classe else set())
        linhas.append((codigos, valor_sap(valor)))
    return linhas if idx is not None else None


def ler_txt_lote(txt):
    """Lê o TXT exportado da 620 em lote.

    Devolve uma lista de (códigos da linha, valor). Aceita a lista tabulada
    (uma linha por lançamento) e o relatório com barras "|".
    """
    texto = Path(txt).read_text(encoding="latin1", errors="ignore")
    tabulada = _ler_lista_tabulada(texto)
    if tabulada is not None:
        return tabulada
    linhas = []
    for linha in texto.splitlines():
        if "|" not in linha:
            continue
        cols = [c.strip() for c in linha.split("|")]
        numeros = [c for c in cols if c and _RE_NUMERO_SAP.match(c.replace(" ", "")) and "," in c]
        if not numeros:
            continue
        textos = [c for c in cols if c and c not in numeros]
        codigos = set()
        for t in textos:
            for tok in re.findall(r"[A-Za-z0-9-]+", t):
                if any(ch.isdigit() for ch in tok):
                    codigos.add(_cod(tok))
        if not codigos:
            continue
        linhas.append((codigos, valor_sap(numeros[-1].replace(" ", ""))))
    return linhas


def _cod(x):
    """Código sem hífen e sem zeros à esquerda: 5540-0104 = 55400104."""
    return str(x).strip().upper().replace("-", "").lstrip("0") or "0"


def valor_no_lote(linhas, cc, classe=None):
    """Soma das linhas do CC (e da classe, quando informada). None se nenhuma linha bate.

    Com classe, só conta linhas do mesmo CC E da mesma classe; nunca usa outra classe.
    """
    cc = _cod(cc)
    classe = _cod(classe) if classe else None
    valores = [v for cods, v in linhas if cc in cods and (classe is None or classe in cods)]
    return round(sum(valores), 2) if valores else None


def disponivel_cc(plano, real, compromisso, cc, classe):
    """PRs sem IO: Plano - Real - Compromisso (ausente = 0). None se o CC não aparece."""
    p = valor_no_lote(plano, cc, classe)
    r = valor_no_lote(real, cc, classe)
    c = valor_no_lote(compromisso, cc, classe)
    if p is None and r is None and c is None:
        return None
    return (p or 0) - (r or 0) - (c or 0)


def disponivel_g(plano, real, cc):
    """PRs tipo G: Plano - Real (ausente = 0). None se o CC não aparece."""
    p = valor_no_lote(plano, cc)
    r = valor_no_lote(real, cc)
    if p is None and r is None:
        return None
    return (p or 0) - (r or 0)

# =====================================================
# EXPORTAÇÃO TXT
# =====================================================

def exportar_txt(session, pr):

    arquivo = DOWNLOADS / f"{pr}.txt"

    try:
        arquivo.unlink()
    except Exception:
        pass

    achar(
        session, "wnd[0]/mbar/menu[6]/menu[5]/menu[2]/menu[2]"
    ).select()

    achar(session, "wnd[1]").sendVKey(0)

    achar(session, "wnd[1]/usr/ctxtDY_PATH").text = str(DOWNLOADS)
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = f"{pr}.txt"

    session.findById("wnd[1]/tbar[0]/btn[0]").press()
    esperar(session)

    return esperar_arquivo(arquivo)

# =====================================================
# RETORNO
# =====================================================

def voltar(session):

    session.findById("wnd[0]").sendVKey(3)
    esperar(session)

    try:
        session.findById("wnd[1]/usr/btnBUTTON_YES").press()
        esperar(session)
    except Exception:
        pass

# =====================================================
# PARSERS
# =====================================================

def _ler_linha_valores(txt, marcador, msg_erro):

    texto = txt.read_text(encoding="latin1", errors="ignore")

    for linha in texto.splitlines():

        if marcador in linha:

            cols = [c.strip() for c in linha.split("|")]

            return {
                "real": valor_sap(cols[2]),
                "compromisso": valor_sap(cols[3]),
                "disposto": valor_sap(cols[4]),
                "plano": valor_sap(cols[5]),
                "disponivel": valor_sap(cols[6])
            }

    raise Exception(msg_erro)


def ler_txt_cc(txt):
    """CC: o 'disponível' é sempre a ÚLTIMA coluna da tabela do TXT."""

    texto = txt.read_text(encoding="latin1", errors="ignore")

    for linha in texto.splitlines():

        if "Sobreab./subabsorção" in linha:

            cols = [c.strip() for c in linha.split("|")]

            # descarta o vazio depois do "|" final da linha
            if linha.strip().endswith("|"):
                cols = cols[:-1]

            return {"disponivel": valor_sap(cols[-1])}

    raise Exception("Linha CC não encontrada")


# Cabeçalhos aceitos na tabela da 999 (comparação sem acento / maiúsculas)
_CABECALHOS_IO = {
    "real": ("real", "reais", "custos reais"),
    "plano": ("plano", "plan", "plan.", "custos plan."),
    "disponivel": ("disponivel", "budget disponivel", "orcamento disponivel"),
}


def _valor_celula_io(valor, nome):
    """Célula vazia no relatório da 999 = 0; texto que não é número = erro."""
    valor = str(valor).replace(" ", "")
    if not valor:
        return 0.0
    if not _RE_NUMERO_SAP.fullmatch(valor):
        raise ValueError(f"{nome} da IO inválido no TXT ({valor!r}); envie o arquivo para ajuste.")
    return valor_sap(valor)


def ler_txt_io(txt):
    """Lê Plano e Real da linha 'Custos' do TXT da 999.

    Budget da IO = Plano - Real. O Compromisso (e por isso a coluna
    'disponível' do SAP, que é Plano - Disposto) não entra na conta.
    """
    conteudo = txt.read_bytes()
    try:
        texto = conteudo.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = conteudo.decode("latin1")

    indices = None          # posição de Real/Plano/disponível na tabela atual
    viu_cabecalho = False
    encontrados = []        # (tabela tem 'disponível', plano, real)

    for linha in texto.splitlines():
        colunas = [c.strip() for c in linha.strip().strip("|").split("|")]
        normalizadas = [_normalizar_texto(c).strip(" *") for c in colunas]
        if not normalizadas:
            continue

        achados = {
            chave: next((i for i, c in enumerate(normalizadas) if c in nomes), None)
            for chave, nomes in _CABECALHOS_IO.items()
        }
        tem_real_plano = achados["real"] is not None and achados["plano"] is not None

        if tem_real_plano or normalizadas[0] in ("classes de custo", "classe de custo"):
            # Cabeçalho de tabela. Tabelas sem Real/Plano (ex.: Req.compra/Pedido) são ignoradas.
            viu_cabecalho = True
            indices = achados if tem_real_plano else None
            continue

        if normalizadas[0] not in ("custos", "total custos", "custos totais"):
            continue

        if indices is not None:
            i_real, i_plano = indices["real"], indices["plano"]
            tabela_principal = indices["disponivel"] is not None
            if max(i_real, i_plano) >= len(colunas):
                raise ValueError("Linha Custos da IO com menos colunas que o cabeçalho; envie o TXT para ajuste.")
        elif viu_cabecalho:
            continue
        else:
            # Layout original sem cabeçalho: descrição + Real/Compromisso/Disposto/Plano/Disponível.
            if len(colunas) != 6:
                raise ValueError("TXT IO sem cabeçalho Real/Plano e fora do layout de cinco valores; envie o TXT para ajuste.")
            i_real, i_plano, tabela_principal = 1, 4, True

        real = _valor_celula_io(colunas[i_real], "Real")
        plano = _valor_celula_io(colunas[i_plano], "Plano")
        encontrados.append((tabela_principal, round(plano, 2), round(real, 2)))

    # Prefere a tabela Real/Compromisso/Disposto/Plano/disponível; outras só se ela não existir.
    principais = [e for e in encontrados if e[0]] or encontrados
    distintos = {(plano, real) for _, plano, real in principais}
    if len(distintos) != 1:
        raise ValueError("Linha Custos da IO ausente ou ambígua no TXT; envie o arquivo para ajuste.")

    plano, real = distintos.pop()
    return {"plano": plano, "real": real, "disponivel": round(plano - real, 2)}

# =====================================================
# REGRA
# =====================================================

def tem_verba(budget_disponivel):
    """Regra de saldo: a coluna Disponível no SAP não pode estar negativa (>= 0)."""
    return float(budget_disponivel) >= 0


def analisar(valor_pr, budget_disponivel=None):
    """Aprova quando a coluna Disponível no SAP não está negativa (>= 0)."""
    disponivel = valor_pr if budget_disponivel is None else budget_disponivel

    if tem_verba(disponivel):
        return RESULTADO_OK

    return RESULTADO_SEM_BUDGET


def analisar_io(plano, real):
    """IO (999): aprova quando existe Plano e Plano - Real não fica negativo.

    Ex.: Plano 5.056.566,81 - Real 1.751.048,65 = 3.305.518,16 -> Aprovar,
    mesmo com a coluna 'disponível' do SAP negativa por causa do Compromisso.
    """
    if float(plano) <= 0:
        return RESULTADO_SEM_BUDGET
    return analisar(None, float(plano) - float(real))


def analisar_tipo_g(budget_disponivel):
    """Classifica PRs de manutenção (tipo G) a partir do saldo disponível (>= 0)."""
    if tem_verba(budget_disponivel):
        return RESULTADO_TIPO_G_COM_VERBA
    return RESULTADO_TIPO_G_SEM_VERBA


def _nome_txt_seguro(nome):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(nome)).strip("_") or "analise"

# =====================================================
# PROCESSAR
# =====================================================

def processar():

    verificar_arquivo_livre()

    print("Lendo Excel...")

    df = pd.read_excel(ARQUIVO_EXCEL, dtype=str)

    col_pr = encontrar_coluna(df.columns, COLUNA_PR)
    col_comentario_nome = encontrar_coluna(df.columns, COLUNA_COMENTARIO, ("Comentarios", "Comentario"))
    col_tipo_ordem = encontrar_coluna(df.columns, COLUNA_TIPO_ORDEM, ("Tipo de ordem",))
    col_valor = encontrar_coluna(df.columns, COLUNA_VALOR)
    col_cc = encontrar_coluna(df.columns, COLUNA_CENTRO_CUSTO, ("Centro de custo", "CC"))
    col_classe = encontrar_coluna(df.columns, COLUNA_CLASSE_CUSTO, ("Classe de custo",))
    col_io = encontrar_coluna(
        df.columns, COLUNA_ORDEM_INTERNA,
        ("Ordem Interna", "Ordem interna", "IO", "Internal order"),
    )

    for nome_esperado, encontrada in (
        (COLUNA_PR, col_pr),
        (COLUNA_COMENTARIO, col_comentario_nome),
        (COLUNA_TIPO_ORDEM, col_tipo_ordem),
    ):
        if encontrada is None:
            raise Exception(
                f"Coluna '{nome_esperado}' não encontrada. "
                f"Colunas do arquivo: {list(df.columns)}"
            )

    print("COLUNAS:", list(df.columns))
    print("LINHAS:", len(df))

    # Workbook aberto para gravar direto no arquivo original
    wb = load_workbook(ARQUIVO_EXCEL)
    ws = wb.active

    cabecalhos_norm = {
        _normalizar_texto(c.value): c.column
        for c in ws[1] if c.value is not None
    }
    col_comentario = cabecalhos_norm[_normalizar_texto(col_comentario_nome)]

    try:
        pendentes_g = []
        pendentes_sem_io = []
        pendentes_demais = []

        # 1) Primeiro trata PRs tipo A sem precisar abrir o SAP e separa tipo G das demais
        for idx, row in df.iterrows():

            if not comentario_vazio(row[col_comentario_nome]):
                log.info(
                    f"PR {row[col_pr]} pulada (já tem comentário: "
                    f"{row[col_comentario_nome]})"
                )
                continue

            pr = limpar_codigo_excel(row[col_pr])

            if not pr:
                continue

            # linha no Excel: cabeçalho = 1, primeira PR = 2
            linha_excel = idx + 2
            tipo_ordem = row[col_tipo_ordem]

            if eh_tipo_a(tipo_ordem):
                log.info(
                    f"PR {pr} é tipo A ({tipo_ordem}) -> {RESULTADO_TIPO_A}"
                )
                ws.cell(row=linha_excel, column=col_comentario, value=RESULTADO_TIPO_A)
                salvar_excel(wb)
                continue

            if eh_tipo_g(tipo_ordem):
                pendentes_g.append((linha_excel, pr, row))
                continue

            if col_io is not None and not limpar_codigo_excel(row[col_io]):
                pendentes_sem_io.append((linha_excel, pr, row))
                continue

            pendentes_demais.append((linha_excel, pr, row))

        session = None

        def obter_session():
            nonlocal session
            if session is None:
                session = conectar_sap()
            return session

        # 2) PRs com IO (nem A nem G): fluxo padrão via ME53N -> 620 ou 999
        for linha_excel, pr, row in pendentes_demais:

            try:
                log.info(f"PR {pr}")
                sessao = obter_session()

                valor_pr = None
                if col_valor is not None:
                    try:
                        valor_pr = valor_planilha(row[col_valor])
                    except ValueError:
                        valor_pr = None

                abrir_pr(sessao, pr)
                abrir_aba_classcont(sessao)

                if DEBUG:
                    dump_tela(sessao)
                    input("\nPRESSIONE ENTER APÓS OLHAR A TELA")

                dados = ler_dados_me53n(sessao)

                if dados["tipo"] == "CC":

                    executar_620(sessao, dados["cc"], dados["conta"])

                    txt = exportar_txt(sessao, pr)
                    valores = ler_txt_cc(txt)

                    resultado = analisar(valor_pr, valores["disponivel"])

                    log.info(
                        f"Valor PR={valor_pr} | "
                        f"Budget disponível={valores['disponivel']}"
                    )

                    voltar(sessao)

                else:

                    status_io = abrir_norma(sessao)

                    tipo_norma = ler_tipo_norma(sessao)
                    especial = resultado_io_especial(tipo_norma, status_io, row[col_tipo_ordem])

                    if especial is not None:

                        resultado = especial
                        voltar(sessao)

                    elif tipo_norma != "CCS":

                        resultado = tipo_norma
                        voltar(sessao)

                    else:

                        executar_999(sessao, dados["ordem"])

                        txt = exportar_txt(sessao, pr)
                        valores = ler_txt_io(txt)

                        resultado = analisar_io(valores["plano"], valores["real"])

                        log.info(
                            f"Valor PR={valor_pr} | IO={dados['ordem']} | "
                            f"Plano={valores['plano']} | Real={valores['real']} | "
                            f"Plano - Real={valores['disponivel']}"
                        )

                        voltar(sessao)
                        voltar(sessao)

                log.info(f"Resultado={resultado}")

            except Exception as erro:

                log.exception(f"Erro PR {pr}")
                resultado = f"Erro: {erro}"

            # grava no próprio arquivo, a cada PR (não perde progresso)
            ws.cell(row=linha_excel, column=col_comentario, value=resultado)
            salvar_excel(wb)


        def exigir_colunas(qtd, descricao):
            faltando = [
                nome for nome, c in (
                    (COLUNA_CENTRO_CUSTO, col_cc),
                    (COLUNA_CLASSE_CUSTO, col_classe),
                ) if c is None
            ]
            if faltando:
                raise Exception(
                    f"Existem {qtd} {descricao}, mas faltam colunas no Excel: {', '.join(faltando)}. "
                    f"Colunas encontradas: {list(df.columns)}"
                )

        def gravar(linha_excel, valor):
            ws.cell(row=linha_excel, column=col_comentario, value=valor)

        # 3) PRs sem IO: todos os CCs e Classes de uma vez na 620 (Plano - Real - Compromisso)
        if pendentes_sem_io:
            exigir_colunas(len(pendentes_sem_io), "PRs sem Internal Order")
            itens = []
            for linha_excel, pr, row in pendentes_sem_io:
                cc = limpar_codigo_excel(row[col_cc])
                classe = limpar_codigo_excel(row[col_classe])
                if not cc or not classe:
                    gravar(linha_excel, "Erro: PR sem Centro de Custo ou Classe de Custo na planilha")
                    continue
                itens.append((linha_excel, pr, cc, classe))
            if itens:
                centros = sorted({i[2] for i in itens})
                classes = sorted({i[3] for i in itens})
                log.info(f"620 em lote (sem IO): {len(itens)} PRs, {len(centros)} CCs, {len(classes)} classes")
                try:
                    plano, real, compromisso = executar_620_lote_cc(obter_session(), centros, classes)
                    plano, real, compromisso = ler_txt_lote(plano), ler_txt_lote(real), ler_txt_lote(compromisso)
                    for linha_excel, pr, cc, classe in itens:
                        disp = disponivel_cc(plano, real, compromisso, cc, classe)
                        resultado = RESULTADO_NAO_ENCONTRADO if disp is None else analisar(None, disp)
                        log.info(f"PR {pr} | CC={cc} | Classe={classe} | Disponível={disp} -> {resultado}")
                        gravar(linha_excel, resultado)
                except Exception as erro:
                    log.exception("Erro na 620 em lote (PRs sem IO)")
                    for linha_excel, *_ in itens:
                        gravar(linha_excel, f"Erro: {erro}")
                salvar_excel(wb)

        # 4) PRs tipo G: todos os CCs na 620 com o grupo R5001-021 (Plano - Real)
        if pendentes_g:
            exigir_colunas(len(pendentes_g), "PRs tipo G")
            itens = []
            for linha_excel, pr, row in pendentes_g:
                cc = limpar_codigo_excel(row[col_cc])
                if not cc:
                    gravar(linha_excel, "Erro: PR tipo G sem Centro de Custo na planilha")
                    continue
                itens.append((linha_excel, pr, cc))
            if itens:
                centros = sorted({i[2] for i in itens})
                log.info(f"620 em lote (tipo G, {GRUPO_CLASSES_TIPO_G}): {len(itens)} PRs, {len(centros)} CCs")
                try:
                    plano, real = executar_620_lote_g(obter_session(), centros)
                    plano, real = ler_txt_lote(plano), ler_txt_lote(real)
                    for linha_excel, pr, cc in itens:
                        disp = disponivel_g(plano, real, cc)
                        resultado = RESULTADO_NAO_ENCONTRADO if disp is None else analisar_tipo_g(disp)
                        log.info(f"PR {pr} | Tipo G | CC={cc} | Disponível={disp} -> {resultado}")
                        gravar(linha_excel, resultado)
                except Exception as erro:
                    log.exception("Erro na 620 em lote (tipo G)")
                    for linha_excel, *_ in itens:
                        gravar(linha_excel, f"Erro: {erro}")
                salvar_excel(wb)

    finally:
        # grava sempre, mesmo se parar no meio (erro ou Ctrl+C)
        salvar_excel(wb, forcar=True)

    log.info(f"Resultado salvo em: {ARQUIVO_EXCEL}")

# =====================================================
# MAIN
# =====================================================

if __name__ == "__main__":

    try:

        print("=" * 60)
        print("INICIANDO AUTOMAÇÃO")
        print("=" * 60)

        processar()

        print("=" * 60)
        print("AUTOMAÇÃO FINALIZADA")
        print("=" * 60)

    except Exception as erro:

        import traceback

        print("\nERRO GERAL:\n")
        print(str(erro))
        traceback.print_exc()

    finally:

        input("\nPressione ENTER para encerrar...")
