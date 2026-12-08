from __future__ import annotations

import argparse
from datetime import datetime
import os
from pathlib import Path
import sqlite3
import sys

import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd

# Garante importacao do modulo telefone tanto via `python Scripts\processador.py`
# quanto via importacao como pacote.
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from telefone import (  # noqa: E402
    LIMITE_REPETICOES_CONTABILIDADE,
    eh_email_contabilidade,
    escolher_melhor_telefone,
    limpar_digitos,
)

# Caminhos relativos a raiz do projeto
BASE_DIR = SCRIPT_DIR.parent
PASTA_DADOS = BASE_DIR / "Dados_Receita"
BANCO_SAIDA = BASE_DIR / "Contatos_Oficiais.db"
EXCEL_SAIDA = BASE_DIR / "Contatos_CRM.xlsx"

CNAES_ALVO = {"8630504", "3250706"}  # Dentistas e Proteticos
MUNICIPIO_POA = "8801"
SITUACAO_ATIVA = "02"

COLUNAS_ESTABELE = [0, 1, 2, 4, 5, 11, 13, 14, 15, 16, 17, 18, 20, 21, 22, 23, 24, 27]

SQL_CREATE_TABLE = """
CREATE TABLE IF NOT EXISTS contatos (
    CNPJ TEXT PRIMARY KEY,
    CNAE_Principal TEXT,
    Nome_Fantasia TEXT,
    Logradouro TEXT,
    Numero TEXT,
    Complemento TEXT,
    Bairro TEXT,
    CEP TEXT,
    DDD TEXT,
    Telefone_Original TEXT,
    Telefone_Normalizado TEXT,
    WhatsApp_E164 TEXT,
    Tipo_Telefone TEXT NOT NULL,
    Motivo_Telefone TEXT,
    Email TEXT,
    Telefone_Duplicado INTEGER NOT NULL DEFAULT 0,
    Qtd_CNPJs_Telefone INTEGER NOT NULL DEFAULT 1,
    Possivel_Contabilidade INTEGER NOT NULL DEFAULT 0,
    Pronto_Disparo INTEGER NOT NULL DEFAULT 0,
    Ja_Falou TEXT NOT NULL DEFAULT 'N',
    Status_Envio TEXT NOT NULL DEFAULT 'pendente',
    Erro_Detalhe TEXT,
    Tentativas INTEGER NOT NULL DEFAULT 0,
    Ultimo_Envio_Em TEXT,
    Opt_Out INTEGER NOT NULL DEFAULT 0,
    Atualizado_Em TEXT NOT NULL
);
"""

SQL_UPSERT = """
INSERT INTO contatos (
    CNPJ, CNAE_Principal, Nome_Fantasia, Logradouro, Numero, Complemento,
    Bairro, CEP, DDD, Telefone_Original, Telefone_Normalizado, WhatsApp_E164,
    Tipo_Telefone, Motivo_Telefone, Email, Atualizado_Em
) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
ON CONFLICT(CNPJ) DO UPDATE SET
    CNAE_Principal = excluded.CNAE_Principal,
    Nome_Fantasia = excluded.Nome_Fantasia,
    Logradouro = excluded.Logradouro,
    Numero = excluded.Numero,
    Complemento = excluded.Complemento,
    Bairro = excluded.Bairro,
    CEP = excluded.CEP,
    DDD = excluded.DDD,
    Telefone_Original = excluded.Telefone_Original,
    Telefone_Normalizado = excluded.Telefone_Normalizado,
    WhatsApp_E164 = excluded.WhatsApp_E164,
    Tipo_Telefone = excluded.Tipo_Telefone,
    Motivo_Telefone = excluded.Motivo_Telefone,
    Email = excluded.Email,
    Atualizado_Em = excluded.Atualizado_Em;
"""


def _limpar_texto(valor: object) -> str:
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def garantir_coluna_erro_detalhe(conn: sqlite3.Connection) -> None:
    """Adiciona a coluna Erro_Detalhe sem alterar dados existentes caso ainda nao exista."""
    cur = conn.cursor()
    colunas = {row[1] for row in cur.execute("PRAGMA table_info(contatos)").fetchall()}
    if colunas and "Erro_Detalhe" not in colunas:
        cur.execute("ALTER TABLE contatos ADD COLUMN Erro_Detalhe TEXT")
        conn.commit()


def inicializar_banco(conn: sqlite3.Connection) -> None:
    """Cria o schema oficial e migra automaticamente a tabela legada (sem CNPJ)."""
    cur = conn.cursor()
    tabela_existe = cur.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='contatos'"
    ).fetchone()

    if tabela_existe:
        colunas = {row[1] for row in cur.execute("PRAGMA table_info(contatos)").fetchall()}
        if "CNPJ" not in colunas:
            contatados = cur.execute(
                "SELECT COUNT(*) FROM contatos WHERE COALESCE(Ja_Falou, 'N') != 'N'"
            ).fetchone()[0]
            if contatados > 0:
                backup_name = f"contatos_legado_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                print(
                    f"[AVISO] Tabela legada com {contatados} contatos ja acionados "
                    f"foi preservada como '{backup_name}'."
                )
                cur.execute(f'ALTER TABLE contatos RENAME TO "{backup_name}"')
            else:
                print("[INFO] Migrando tabela legada (sem CNPJ e sem envios registrados)...")
                cur.execute("DROP TABLE contatos")

    cur.execute(SQL_CREATE_TABLE)
    garantir_coluna_erro_detalhe(conn)
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_contatos_tel_norm ON contatos(Telefone_Normalizado)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_contatos_pronto ON contatos(Pronto_Disparo, Status_Envio)"
    )
    conn.commit()


def atualizar_flags_base(conn: sqlite3.Connection) -> None:
    """Recalcula duplicidade de telefone, sinalizacao de contabilidade e pronto para disparo."""
    cur = conn.cursor()

    # Conta quantos CNPJs compartilham o mesmo telefone normalizado
    contagens = dict(
        cur.execute(
            """
            SELECT Telefone_Normalizado, COUNT(*)
            FROM contatos
            WHERE Telefone_Normalizado != ''
            GROUP BY Telefone_Normalizado
            """
        ).fetchall()
    )

    linhas = cur.execute(
        """
        SELECT CNPJ, Telefone_Normalizado, WhatsApp_E164, Tipo_Telefone,
               Email, Ja_Falou, Status_Envio, Opt_Out
        FROM contatos
        """
    ).fetchall()

    atualizacoes = []
    for cnpj, tel_norm, wpp_e164, tipo_tel, email, ja_falou, status_envio, opt_out in linhas:
        qtd = contagens.get(tel_norm, 1) if tel_norm else 1
        duplicado = 1 if (tel_norm and qtd > 1) else 0
        contabilidade = 1 if (
            eh_email_contabilidade(email)
            or (tel_norm and qtd >= LIMITE_REPETICOES_CONTABILIDADE)
        ) else 0

        pronto = 1 if (
            tipo_tel == "celular"
            and bool(wpp_e164)
            and duplicado == 0
            and contabilidade == 0
            and opt_out == 0
            and ja_falou == "N"
            and status_envio == "pendente"
        ) else 0

        atualizacoes.append((duplicado, qtd, contabilidade, pronto, cnpj))

    cur.executemany(
        """
        UPDATE contatos
        SET Telefone_Duplicado = ?,
            Qtd_CNPJs_Telefone = ?,
            Possivel_Contabilidade = ?,
            Pronto_Disparo = ?
        WHERE CNPJ = ?
        """,
        atualizacoes,
    )
    conn.commit()


def exportar_excel_seguro(conn: sqlite3.Connection, caminho_excel: Path = EXCEL_SAIDA) -> Path:
    """Exporta Contatos_CRM.xlsx a partir do SQLite com substituicao atomica e fallback unico."""
    garantir_coluna_erro_detalhe(conn)
    query = """
    SELECT
        CNPJ,
        CNAE_Principal,
        Nome_Fantasia,
        Logradouro,
        Numero,
        Complemento,
        Bairro,
        CEP,
        DDD,
        Telefone_Original,
        WhatsApp_E164,
        Tipo_Telefone,
        Motivo_Telefone,
        Email,
        CASE WHEN Telefone_Duplicado = 1 THEN 'S' ELSE 'N' END AS Telefone_Duplicado,
        Qtd_CNPJs_Telefone,
        CASE WHEN Possivel_Contabilidade = 1 THEN 'S' ELSE 'N' END AS Possivel_Contabilidade,
        CASE WHEN Pronto_Disparo = 1 THEN 'S' ELSE 'N' END AS Pronto_Disparo,
        Ja_Falou,
        Status_Envio,
        Erro_Detalhe,
        Tentativas,
        Ultimo_Envio_Em,
        CASE WHEN Opt_Out = 1 THEN 'S' ELSE 'N' END AS Opt_Out
    FROM contatos
    ORDER BY
        Pronto_Disparo DESC,
        Tipo_Telefone ASC,
        CASE WHEN TRIM(COALESCE(Nome_Fantasia, '')) != '' THEN 0 ELSE 1 END ASC,
        Nome_Fantasia ASC,
        CNPJ ASC
    """
    df = pd.read_sql_query(query, conn)

    caminho_tmp = caminho_excel.parent / f".{caminho_excel.stem}.tmp{caminho_excel.suffix}"

    # Grava como texto para preservar zeros a esquerda (CNPJ, CEP, DDD, WhatsApp)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Contatos_CRM"

    colunas = list(df.columns)
    ws.append(colunas)

    colunas_texto = {"CNPJ", "CNAE_Principal", "CEP", "DDD", "Telefone_Original", "WhatsApp_E164"}
    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))

    # Ajusta formato de texto nas colunas criticas e largura automatica limitada
    for col_idx, col_name in enumerate(colunas, start=1):
        letra = get_column_letter(col_idx)
        max_len = len(col_name)
        for cell in ws[letra][1:]:
            if col_name in colunas_texto and cell.value is not None:
                cell.number_format = "@"
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letra].width = min(max_len + 3, 42)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(caminho_tmp)
    wb.close()

    caminho_fallback = caminho_excel.parent / f"{caminho_excel.stem}_pendente{caminho_excel.suffix}"

    try:
        os.replace(caminho_tmp, caminho_excel)
        if caminho_fallback.exists():
            try:
                caminho_fallback.unlink()
            except OSError:
                pass
        print(f"[OK] Planilha exportada com sucesso: {caminho_excel}")
        return caminho_excel
    except PermissionError:
        try:
            os.replace(caminho_tmp, caminho_fallback)
        except PermissionError:
            try:
                caminho_tmp.unlink()
            except OSError:
                pass
            print(
                f"\n[AVISO] '{caminho_excel.name}' e '{caminho_fallback.name}' estao abertos no Excel. "
                "O banco SQLite foi atualizado normalmente."
            )
            return caminho_fallback
        print(
            f"\n[AVISO] Nao foi possivel sobrescrever '{caminho_excel.name}' porque o arquivo "
            "esta aberto no Excel."
        )
        print("        O banco SQLite foi atualizado normalmente.")
        print(f"        Planilha atualizada no arquivo unico de fallback: {caminho_fallback.name}")
        print("        Feche o Excel e rode `python Scripts\\processador.py --apenas-exportar` para atualizar o arquivo principal.")
        return caminho_fallback


def imprimir_resumo(conn: sqlite3.Connection) -> None:
    cur = conn.cursor()
    total = cur.execute("SELECT COUNT(*) FROM contatos").fetchone()[0]
    por_tipo = cur.execute(
        "SELECT Tipo_Telefone, COUNT(*) FROM contatos GROUP BY Tipo_Telefone ORDER BY COUNT(*) DESC"
    ).fetchall()
    duplicados = cur.execute(
        "SELECT COUNT(*) FROM contatos WHERE Telefone_Duplicado = 1"
    ).fetchone()[0]
    contabilidade = cur.execute(
        "SELECT COUNT(*) FROM contatos WHERE Possivel_Contabilidade = 1"
    ).fetchone()[0]
    prontos = cur.execute(
        "SELECT COUNT(*) FROM contatos WHERE Pronto_Disparo = 1"
    ).fetchone()[0]
    celulares_totais = cur.execute(
        "SELECT COUNT(*) FROM contatos WHERE Tipo_Telefone = 'celular'"
    ).fetchone()[0]

    print("\n=== RESUMO DA BASE ===")
    print(f"Total de estabelecimentos (CNPJs unicos): {total}")
    for tipo, qtd in por_tipo:
        print(f"  - {tipo}: {qtd}")
    print(f"Celulares validos (total): {celulares_totais}")
    print(f"Registros com telefone duplicado: {duplicados}")
    print(f"Registros marcados como possivel contabilidade: {contabilidade}")
    print(f"Contatos PRONTOS para disparo (celular unico, nao-contabilidade, pendente): {prontos}")


def processar(apenas_exportar: bool = False) -> None:
    with sqlite3.connect(BANCO_SAIDA) as conn:
        inicializar_banco(conn)

        if not apenas_exportar:
            if not PASTA_DADOS.exists():
                print(f"[ERRO] Pasta de dados nao encontrada: {PASTA_DADOS}")
                return

            arquivos = sorted(
                p for p in PASTA_DADOS.iterdir()
                if p.is_file() and "ESTABELE" in p.name.upper()
            )
            if not arquivos:
                print(f"[ERRO] Nenhum arquivo ESTABELE encontrado em {PASTA_DADOS}")
                return

            agora = datetime.now().isoformat(timespec="seconds")
            total_processados = 0

            for arquivo in arquivos:
                print(f"Lendo: {arquivo.name}...")
                for chunk in pd.read_csv(
                    arquivo,
                    sep=";",
                    header=None,
                    usecols=COLUNAS_ESTABELE,
                    dtype=str,
                    chunksize=200000,
                    encoding="latin1",
                ):
                    tel1_ok = chunk[22].notna() & (chunk[22].str.strip() != "")
                    tel2_ok = chunk[24].notna() & (chunk[24].str.strip() != "")
                    mask = (
                        (chunk[5] == SITUACAO_ATIVA)
                        & (chunk[11].isin(CNAES_ALVO))
                        & (chunk[20] == MUNICIPIO_POA)
                        & (tel1_ok | tel2_ok)
                    )

                    dados = chunk[mask]
                    if dados.empty:
                        continue

                    lote = []
                    for row in dados.itertuples(index=False):
                        # Ordem de COLUNAS_ESTABELE:
                        # 0:cnpj_b, 1:cnpj_o, 2:cnpj_dv, 4:fantasia, 5:sit, 11:cnae,
                        # 13:tipo_logr, 14:logr, 15:num, 16:compl, 17:bairro, 18:cep,
                        # 20:mun, 21:ddd1, 22:tel1, 23:ddd2, 24:tel2, 27:email
                        cnpj = (
                            limpar_digitos(row[0]).zfill(8)
                            + limpar_digitos(row[1]).zfill(4)
                            + limpar_digitos(row[2]).zfill(2)
                        )
                        nome_fantasia = _limpar_texto(row[3])
                        cnae_principal = _limpar_texto(row[5])

                        tipo_logr = _limpar_texto(row[6])
                        logr = _limpar_texto(row[7])
                        logradouro = f"{tipo_logr} {logr}".strip()
                        numero = _limpar_texto(row[8])
                        complemento = _limpar_texto(row[9])
                        bairro = _limpar_texto(row[10])

                        cep_digitos = limpar_digitos(row[11])
                        cep = cep_digitos.zfill(8) if cep_digitos else ""

                        ddd1, tel1 = row[13], row[14]
                        ddd2, tel2 = row[15], row[16]
                        email = _limpar_texto(row[17])

                        res_tel, origem = escolher_melhor_telefone(ddd1, tel1, ddd2, tel2)
                        ddd_bruto = ddd1 if origem == 1 else ddd2
                        tel_bruto = tel1 if origem == 1 else tel2

                        ddd_final = res_tel.ddd or limpar_digitos(ddd_bruto)
                        tel_original = limpar_digitos(tel_bruto)

                        lote.append((
                            cnpj,
                            cnae_principal,
                            nome_fantasia,
                            logradouro,
                            numero,
                            complemento,
                            bairro,
                            cep,
                            ddd_final,
                            tel_original,
                            res_tel.telefone_normalizado,
                            res_tel.whatsapp_e164,
                            res_tel.tipo_telefone,
                            res_tel.motivo,
                            email,
                            agora,
                        ))

                    conn.executemany(SQL_UPSERT, lote)
                    total_processados += len(lote)

                conn.commit()

            print(f"\n[OK] {total_processados} registros processados com UPSERT no SQLite.")
            atualizar_flags_base(conn)

        exportar_excel_seguro(conn, EXCEL_SAIDA)
        imprimir_resumo(conn)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extrai e higieniza contatos da Receita Federal para SQLite e Excel."
    )
    parser.add_argument(
        "--apenas-exportar",
        action="store_true",
        help="Reexporta Contatos_CRM.xlsx a partir do banco sem reler Dados_Receita.",
    )
    args = parser.parse_args()
    processar(apenas_exportar=args.apenas_exportar)


if __name__ == "__main__":
    main()
