"""Banco SQLite do fechamento (um arquivo só, fsc.db, sem servidor).

Guarda os dados importados com a origem de cada linha (arquivo + hash SHA-256), para que todo número
do Resumo possa ser rastreado até o arquivo que veio do SAP/BI. Também registra cada execução
(quando, quem, hash dos parâmetros) e as exceções encontradas.
"""
from __future__ import annotations

import datetime as dt
import getpass
import sqlite3
from pathlib import Path

VERSAO_ESQUEMA = 1

ESQUEMA = """
CREATE TABLE IF NOT EXISTS info (chave TEXT PRIMARY KEY, valor TEXT);

CREATE TABLE IF NOT EXISTS arquivos (
    id INTEGER PRIMARY KEY,
    nome TEXT NOT NULL,
    caminho TEXT,
    fonte TEXT NOT NULL,              -- MB51 | ZPP12 | ZS69 | BI
    sha256 TEXT NOT NULL UNIQUE,
    bytes INTEGER,
    linhas INTEGER DEFAULT 0,
    linhas_repetidas INTEGER DEFAULT 0,
    chave_conteudo TEXT,              -- o que o arquivo cobre (ex.: ZPP12|BE01|2026-01|Klabin)
    substituido_por INTEGER REFERENCES arquivos(id),
    importado_em TEXT,
    importado_por TEXT,
    obs TEXT
);

CREATE TABLE IF NOT EXISTS movimentos (            -- MB51
    id INTEGER PRIMARY KEY,
    arquivo_id INTEGER NOT NULL REFERENCES arquivos(id) ON DELETE CASCADE,
    chave TEXT NOT NULL,              -- identifica a linha (doc. material, material, lote, quantidade...)
    ocorrencia INTEGER NOT NULL,      -- linhas idênticas dentro do mesmo arquivo são mantidas
    centro TEXT, unidade TEXT,
    ano INTEGER, mes INTEGER,         -- mês da extração (data de lançamento)
    data TEXT, hora TEXT,             -- Data de entrada / Hora do registro (digitação)
    tmv TEXT, material TEXT, grupo_mat TEXT, lote TEXT, maquina INTEGER, origem TEXT,
    grupo_cert TEXT, certificado INTEGER,
    deposito TEXT, quantidade REAL, um TEXT, doc_material TEXT, ordem TEXT, usuario TEXT,
    UNIQUE (chave, ocorrencia)
);
CREATE INDEX IF NOT EXISTS ix_mov_unid ON movimentos (unidade, ano, mes);

CREATE TABLE IF NOT EXISTS estoques (              -- ZPP12 (posição no último dia do mês)
    id INTEGER PRIMARY KEY,
    arquivo_id INTEGER NOT NULL REFERENCES arquivos(id) ON DELETE CASCADE,
    centro TEXT, unidade TEXT, ano INTEGER, mes INTEGER,
    material TEXT, grupo_mat TEXT, lote TEXT, maquina INTEGER, origem TEXT,
    grupo_cert TEXT, certificado INTEGER, deposito TEXT, peso REAL, qualidade TEXT
);
CREATE INDEX IF NOT EXISTS ix_est_unid ON estoques (unidade, ano, mes);

CREATE TABLE IF NOT EXISTS faturamento (           -- BI (chapas/embalagens) e ZS69 (outros)
    id INTEGER PRIMARY KEY,
    arquivo_id INTEGER NOT NULL REFERENCES arquivos(id) ON DELETE CASCADE,
    fonte TEXT, unidade TEXT, local TEXT, ano INTEGER, mes INTEGER,
    secao TEXT,                       -- Embalagens | Chapas | Outros
    item TEXT,                        -- grupo de produtos (BI) ou grupo da ZS69
    certificado INTEGER,              -- 1 sim, 0 não, NULL não atribuído / a classificar
    toneladas REAL
);
CREATE INDEX IF NOT EXISTS ix_fat_unid ON faturamento (unidade, ano, mes);

CREATE TABLE IF NOT EXISTS execucoes (
    id INTEGER PRIMARY KEY,
    inicio TEXT, fim TEXT, usuario TEXT, comando TEXT,
    ano INTEGER, parametros_hash TEXT, versao TEXT, resultado TEXT
);

CREATE TABLE IF NOT EXISTS excecoes (
    id INTEGER PRIMARY KEY,
    execucao_id INTEGER REFERENCES execucoes(id) ON DELETE CASCADE,
    gravidade TEXT,                   -- EXCEÇÃO (bloqueia publicar) | ATENÇÃO | INFO
    unidade TEXT, ano INTEGER, mes INTEGER, tipo TEXT, mensagem TEXT, toneladas REAL
);
"""


def agora() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def usuario() -> str:
    try:
        return getpass.getuser()
    except Exception:                                         # noqa: BLE001
        return "?"


def abrir(caminho: Path | str) -> sqlite3.Connection:
    caminho = Path(caminho)
    caminho.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(caminho))
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(ESQUEMA)
    con.execute("INSERT OR IGNORE INTO info VALUES ('versao_esquema', ?)", (str(VERSAO_ESQUEMA),))
    con.commit()
    return con


def iniciar_execucao(con, comando: str, ano: int | None, parametros_hash: str, versao: str = "") -> int:
    cur = con.execute("INSERT INTO execucoes (inicio, usuario, comando, ano, parametros_hash, versao) "
                      "VALUES (?, ?, ?, ?, ?, ?)", (agora(), usuario(), comando, ano, parametros_hash, versao))
    con.commit()
    return cur.lastrowid


def fechar_execucao(con, execucao_id: int, resultado: str):
    con.execute("UPDATE execucoes SET fim = ?, resultado = ? WHERE id = ?", (agora(), resultado, execucao_id))
    con.commit()


def gravar_excecoes(con, execucao_id: int, excecoes: list[dict]):
    con.executemany(
        "INSERT INTO excecoes (execucao_id, gravidade, unidade, ano, mes, tipo, mensagem, toneladas) "
        "VALUES (:execucao_id, :gravidade, :unidade, :ano, :mes, :tipo, :mensagem, :toneladas)",
        [dict({"unidade": None, "ano": None, "mes": None, "toneladas": None}, **e, execucao_id=execucao_id)
         for e in excecoes])
    con.commit()


def arquivos_ativos(con) -> list[sqlite3.Row]:
    return con.execute("SELECT * FROM arquivos WHERE substituido_por IS NULL ORDER BY fonte, nome").fetchall()
