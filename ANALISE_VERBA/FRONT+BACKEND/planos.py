"""Opções de plano, ano e códigos SAP usados pelo backend e pela tela Tkinter."""

import re
from datetime import datetime

OPCOES_PLANO: tuple[str, ...] = ("FC", "EA", "BP")

_MAPA_FIXO = {
    "FC": "5E1",
    "EA": "5E2",
}


def ano_atual() -> str:
    return str(datetime.now().year)


def validar_ano(ano: str | int | None) -> str:
    """Valida um ano com 4 dígitos (2000 a 2099) e devolve como texto."""
    texto = str("" if ano is None else ano).strip()
    if not re.fullmatch(r"\d{4}", texto):
        raise ValueError("Informe um ano válido com 4 dígitos (ex.: 2027).")
    numero = int(texto)
    if numero < 2000 or numero > 2099:
        raise ValueError("Informe um ano entre 2000 e 2099.")
    return texto


def plano_budget(ano: int | None = None) -> str:
    """Código SAP do budget: O + os dois últimos dígitos do ano (2027 -> O27)."""
    ano = datetime.now().year if ano is None else ano
    return f"O{ano % 100:02d}"


def codigo_sap(opcao: str, ano: str | int) -> str:
    """Converte o botão da tela (FC, EA, BP) + ano para o código enviado ao SAP."""
    chave = (opcao or "").strip().upper()
    ano_valido = validar_ano(ano)
    if chave in _MAPA_FIXO:
        return _MAPA_FIXO[chave]
    if chave == "BP":
        return plano_budget(int(ano_valido))
    raise ValueError("Escolha o tipo de plano (FC, EA ou BP).")


def plano_sap_valido(codigo: str) -> bool:
    """Aceita 5E1, 5E2 ou O + dois dígitos do ano (ex.: O26, O27)."""
    return codigo in ("5E1", "5E2") or re.fullmatch(r"O\d{2}", codigo or "") is not None


def normalizar_config_plano(tipo_salvo: str | None, ano_salvo: str | None = None) -> tuple[str, str]:
    """Converte configurações antigas (5E1/5E2/O26) para o formato atual (FC/EA/BP + ano)."""
    ano = ano_atual()
    if ano_salvo is not None:
        try:
            ano = validar_ano(ano_salvo)
        except ValueError:
            pass

    if not isinstance(tipo_salvo, str):
        return "", ano

    valor = tipo_salvo.strip().upper()
    if valor in OPCOES_PLANO:
        return valor, ano
    if valor == "5E1":
        return "FC", ano
    if valor == "5E2":
        return "EA", ano
    if re.fullmatch(r"O\d{2}", valor):
        seculo = ano[:2]
        return "BP", f"{seculo}{valor[1:]}"
    return "", ano


def tipos_plano(ano: int | None = None) -> tuple[str, ...]:
    return ("5E1", "5E2", plano_budget(ano))


def rotulo_plano(tipo_plano: str, ano: int | None = None) -> str:
    """Rótulo amigável para exibição a partir do código SAP."""
    valor = (tipo_plano or "").strip().upper()
    if valor == "5E1":
        return "FC"
    if valor == "5E2":
        return "EA"
    if re.fullmatch(r"O\d{2}", valor):
        return f"BP{valor[1:]}"
    return valor
