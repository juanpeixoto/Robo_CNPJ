from __future__ import annotations

from dataclasses import dataclass
import re

# Todos os 67 DDDs validos no Brasil (ANATEL)
DDDS_VALIDOS_BR: frozenset[str] = frozenset({
    "11", "12", "13", "14", "15", "16", "17", "18", "19",
    "21", "22", "24", "27", "28",
    "31", "32", "33", "34", "35", "37", "38",
    "41", "42", "43", "44", "45", "46",
    "47", "48", "49",
    "51", "53", "54", "55",
    "61", "62", "63", "64", "65", "66", "67", "68", "69",
    "71", "73", "74", "75", "77", "79",
    "81", "82", "83", "84", "85", "86", "87", "88", "89",
    "91", "92", "93", "94", "95", "96", "97", "98", "99",
})

PALAVRAS_EMAIL_CONTABILIDADE: tuple[str, ...] = (
    "CONTAB",
    "CONTADOR",
    "ESCRITORIO",
    "FISCAL",
    "TRIBUTAR",
)

SEQUENCIAS_FICTICIAS: frozenset[str] = frozenset({
    "12345678",
    "87654321",
    "23456789",
    "98765432",
    "12341234",
    "912345678",
    "987654321",
    "923456789",
})

PRIORIDADE_TIPO: dict[str, int] = {
    "celular": 3,
    "fixo": 2,
    "ficticio": 1,
    "invalido": 0,
}

# Quantidade minima de CNPJs distintos compartilhando o mesmo telefone
# para sinalizar possivel telefone de contabilidade / central compartilhada
LIMITE_REPETICOES_CONTABILIDADE = 3

_RE_NAO_DIGITOS = re.compile(r"\D+")


@dataclass(frozen=True)
class ResultadoTelefone:
    ddd: str
    numero_local: str
    telefone_normalizado: str
    whatsapp_e164: str
    tipo_telefone: str  # "celular" | "fixo" | "ficticio" | "invalido"
    motivo: str


def limpar_digitos(valor: object) -> str:
    """Extrai apenas digitos de qualquer valor (retorna '' para None/NaN)."""
    if valor is None:
        return ""
    texto = str(valor).strip()
    if not texto or texto.lower() == "nan":
        return ""
    return _RE_NAO_DIGITOS.sub("", texto)


def normalizar_ddd(ddd_bruto: object) -> str:
    """Remove zeros a esquerda e valida contra a tabela de DDDs brasileiros."""
    digitos = limpar_digitos(ddd_bruto).lstrip("0")
    if digitos in DDDS_VALIDOS_BR:
        return digitos
    return ""


def eh_numero_ficticio(numero_sem_ddd: str) -> bool:
    """Detecta numeros claramente ficticios (ex.: 99999999, 00000000, 01010101, 12345678)."""
    if len(numero_sem_ddd) < 7:
        return False
    if len(set(numero_sem_ddd)) <= 2:
        return True
    if numero_sem_ddd in SEQUENCIAS_FICTICIAS:
        return True
    return False


def eh_email_contabilidade(email: object) -> bool:
    """Indica se o e-mail sugere escritorio de contabilidade/assessoria fiscal."""
    if email is None:
        return False
    texto = str(email).strip().upper()
    if not texto or texto == "NAN":
        return False
    return any(palavra in texto for palavra in PALAVRAS_EMAIL_CONTABILIDADE)


def classificar_telefone(ddd_bruto: object, telefone_bruto: object) -> ResultadoTelefone:
    """Normaliza e classifica um par (DDD, telefone) da base da Receita Federal.

    Regras aplicadas:
    - Remove caracteres nao numericos e zeros a esquerda do DDD (ex.: '051' -> '51').
    - Aceita celulares de 8 digitos no formato legado da Receita (iniciados em 6-9)
      e adiciona o 9o digito obrigatorio -> +55DD9XXXXXXXX.
    - Aceita celulares ja com 9 digitos (iniciados em 96-99).
    - Separa telefones fixos (8 digitos iniciados em 2-5).
    - Marca numeros ficticios (baixa entropia / sequencias) e invalidos.
    """
    ddd = normalizar_ddd(ddd_bruto)
    tel = limpar_digitos(telefone_bruto)

    if not tel:
        return ResultadoTelefone(ddd, "", "", "", "invalido", "vazio")

    # Caso o telefone venha com DDI 55 embutido
    if len(tel) in (12, 13) and tel.startswith("55"):
        tel = tel[2:]

    # Caso o telefone venha com DDD embutido (10 ou 11 digitos)
    if len(tel) in (10, 11) and tel[:2] in DDDS_VALIDOS_BR:
        if not ddd:
            ddd = tel[:2]
        tel = tel[2:]

    if eh_numero_ficticio(tel):
        return ResultadoTelefone(ddd, tel, "", "", "ficticio", "numero_ficticio")

    if not ddd:
        return ResultadoTelefone("", tel, "", "", "invalido", "ddd_invalido")

    if len(tel) == 8:
        primeiro_digito = tel[0]
        if primeiro_digito in "6789":
            numero_local = f"9{tel}"
            e164 = f"+55{ddd}{numero_local}"
            return ResultadoTelefone(ddd, numero_local, e164, e164, "celular", "ok")
        if primeiro_digito in "2345":
            normalizado = f"+55{ddd}{tel}"
            return ResultadoTelefone(ddd, tel, normalizado, "", "fixo", "telefone_fixo")
        return ResultadoTelefone(ddd, tel, "", "", "invalido", "prefixo_invalido")

    if len(tel) == 9:
        if tel[0] == "9" and tel[1] in "6789":
            e164 = f"+55{ddd}{tel}"
            return ResultadoTelefone(ddd, tel, e164, e164, "celular", "ok")
        return ResultadoTelefone(ddd, tel, "", "", "invalido", "prefixo_invalido")

    return ResultadoTelefone(ddd, tel, "", "", "invalido", "comprimento_invalido")


def escolher_melhor_telefone(
    ddd_1: object,
    tel_1: object,
    ddd_2: object = None,
    tel_2: object = None,
) -> tuple[ResultadoTelefone, int]:
    """Escolhe o melhor telefone disponivel entre Telefone 1 e Telefone 2.

    Retorna (ResultadoTelefone, origem) onde origem e 1 ou 2.
    Prioridade: celular > fixo > ficticio > invalido.
    """
    res_1 = classificar_telefone(ddd_1, tel_1)
    if res_1.tipo_telefone == "celular" or not limpar_digitos(tel_2):
        return res_1, 1

    res_2 = classificar_telefone(ddd_2, tel_2)
    if PRIORIDADE_TIPO[res_2.tipo_telefone] > PRIORIDADE_TIPO[res_1.tipo_telefone]:
        return res_2, 2
    return res_1, 1
