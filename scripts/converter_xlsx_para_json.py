#!/usr/bin/env python3
"""
Converte todas as planilhas XLSX da pasta `xlsx/` em arquivos JSON estruturados
na pasta `json/`, preservando todas as abas, valores calculados, notas e metadados
cronológicos (sem exportar dados pessoais de revisão cega).

Uso:
    python scripts/converter_xlsx_para_json.py
"""

from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
XLSX_DIR = REPO_ROOT / "xlsx"
JSON_DIR = REPO_ROOT / "json"

# Catálogo cronológico real das versões (baseado nas datas internas e alterações)
CATALOGO_METADADOS: dict[str, dict[str, Any]] = {
    "Etapa2_Matriz_reclassificada_23-11-26.xlsx": {
        "ordem_cronologica": 1,
        "versao_curta": "Etapa 2 – v1 (23/11/2026)",
        "fase": "Etapa 2 – Reclassificação inicial",
        "data_referencia": "2026-11-23",
        "resumo_alteracoes": (
            "Primeira aplicação do quadro analítico reestruturado aos 9 documentos mantidos "
            "na Etapa 1 (25 classificações). Substitui 'regulação' por 'orientação normativa', "
            "inclui 'participação' (contribuição direta) e 'reconhecimento', define 'controle' "
            "pela obrigatoriedade e desloca 'legitimação' para dimensão transversal."
        ),
        "observacao_arquivo": (
            "Conteúdo substancialmente idêntico a Etapa2_Matriz_reclassificada_03-12-26.xlsx "
            "(cópia da mesma versão v1 criada em 23/11/2026 e reaberta em 06/12/2026)."
        ),
    },
    "Etapa2_Matriz_reclassificada_03-12-26.xlsx": {
        "ordem_cronologica": 2,
        "versao_curta": "Etapa 2 – v1 (cópia salva em 03/12/2026)",
        "fase": "Etapa 2 – Reclassificação inicial (cópia limpa)",
        "data_referencia": "2026-11-23",
        "data_arquivo_nome": "2026-12-03",
        "resumo_alteracoes": (
            "Cópia arquivística idêntica à versão v1 de 23/11/2026 (mesmas 4 abas e "
            "25 classificações; difere apenas por uma célula vazia em Legenda!B10)."
        ),
        "observacao_arquivo": (
            "Metadado interno de criação confirma origem em 23/11/2026 13:50:40Z; "
            "a data '03-12-26' no nome corresponde à data de exportação/cópia do arquivo."
        ),
    },
    "Etapa2_Matriz_reclassificada_v2_24-11-26.xlsx": {
        "ordem_cronologica": 3,
        "versao_curta": "Etapa 2 – v2 (24/11/2026)",
        "fase": "Etapa 2 – Revisão a partir das ressalvas do orientador",
        "data_referencia": "2026-11-24",
        "resumo_alteracoes": (
            "Responde às ressalvas do orientador à Etapa 1: retira 4 trechos sem relação "
            "demonstrada com atividades informacionais (Syllabus prop. 80; Magnifica Humanitas "
            "§§ 5, 9 e 24), localiza Pio XII (1951) no texto italiano oficial, inclui 11 novos "
            "trechos explicitamente informacionais (totalizando 32 classificações) e testa "
            "legitimação em 5 categorias."
        ),
    },
    "Etapa2_Matriz_reclassificada_v3_25-11-26.xlsx": {
        "ordem_cronologica": 4,
        "versao_curta": "Etapa 2 – v3 (25/11/2026)",
        "fase": "Etapa 2 – Consolidação das regras R1–R12 e revisão da legitimação",
        "data_referencia": "2026-11-25",
        "resumo_alteracoes": (
            "Responde às três questões do orientador: abandona as 5 categorias de legitimação "
            "(por sobreposição com disputa e reconhecimento) em favor de presença (Sim/Não) + "
            "caracterização em linguagem natural; adiciona coluna J (destinatários e caráter "
            "obrigatório); reclassifica 07a (reivindicação de direito) e 12g (diagnóstico) para "
            "'Não se enquadra'; formaliza as regras metodológicas R1–R12."
        ),
    },
    "Matriz_documental_consolidada_03-12-26.xlsx": {
        "ordem_cronologica": 5,
        "versao_curta": "Consolidada (03/12/2026)",
        "fase": "Consolidação para o artigo",
        "data_referencia": "2026-12-03",
        "resumo_alteracoes": (
            "Estrutura final de 8 abas (Apresentação, Corpus, Matriz, Legenda, Síntese, "
            "Dificuldades, Trechos retirados e Histórico). Renomeia o segundo eixo para "
            "'natureza da ação institucional'; ajusta redação de R3 (IA como registros) e R4 "
            "(ausência de sanção não implica ausência de obrigatoriedade); reavalia 07b e 12j "
            "de Firme para Provável (15 firmes, 15 prováveis, 2 duvidosas)."
        ),
    },
    "Matriz_documental_consolidada_06-12-26_v1.xlsx": {
        "ordem_cronologica": 6,
        "versao_curta": "Consolidada – rev. 06/12 v1",
        "fase": "Revisão de fontes e notas (06/12/2026)",
        "data_referencia": "2026-12-06",
        "resumo_alteracoes": (
            "Atualiza as fontes conferidas de Inter Mirifica (linhas 07a–07d), registrando que "
            "no artigo os trechos são citados pela versão oficial em português do vatican.va, "
            "conferida em 06/12/2026."
        ),
    },
    "Matriz_documental_consolidada_03-12-26_v2.xlsx": {
        "ordem_cronologica": 7,
        "versao_curta": "Consolidada – rev. 06/12 v2 (nomeado 03-12-26_v2)",
        "fase": "Revisão de fontes e notas (06/12/2026)",
        "data_referencia": "2026-12-06",
        "data_arquivo_nome": "2026-12-03",
        "resumo_alteracoes": (
            "Atualiza as fontes do discurso Un'ora de Pio XII (linhas 06a–06e) da reprodução "
            "em isidore.co para o texto oficial italiano no vatican.va (conferido em 06/12/2026) "
            "e corrige a localização da linha 06e (seção E, terceiro parágrafo, iniciado por "
            "«D'altra parte»)."
        ),
        "observacao_arquivo": (
            "Apesar do nome '03-12-26_v2', o metadado interno de modificação (06/12/2026 11:51:17Z) "
            "e o conteúdo cumulativo confirmam tratar-se da revisão v2 de 06/12/2026, situada "
            "cronologicamente entre 06-12-26_v1 (11:45:19Z) e 06-12-26_v3 (11:57:21Z)."
        ),
    },
    "Matriz_documental_consolidada_06-12-26_v3.xlsx": {
        "ordem_cronologica": 8,
        "versao_curta": "Consolidada – rev. 06/12 v3",
        "fase": "Revisão de fontes e notas (06/12/2026)",
        "data_referencia": "2026-12-06",
        "resumo_alteracoes": (
            "Acrescenta nota metodológica na aba Corpus (linha 23) esclarecendo que documentos "
            "de organismos da Cúria Romana (Communio et Progressio, Aetatis Novae, Antiqua et Nova) "
            "não foram avaliados por não atenderem ao critério C1 (autoria papal ou conciliar)."
        ),
    },
    "Matriz_documental_consolidada_06-12-26_v4.xlsx": {
        "ordem_cronologica": 9,
        "versao_curta": "Consolidada – rev. 06/12 v4 (versão mais recente)",
        "fase": "Revisão final de fontes oficiais (06/12/2026)",
        "data_referencia": "2026-12-06",
        "resumo_alteracoes": (
            "Substitui traduções intermediárias pelos textos oficiais do vatican.va na aba Matriz: "
            "Humani Generis (05a–05b) para português oficial; discurso de João Paulo II sobre "
            "Galileu (08a–08b) para italiano oficial; mensagem de João Paulo II sobre evolução "
            "(09a–09b) para francês oficial, com novas traduções de trabalho."
        ),
    },
}


def clean_val(v: Any) -> Any:
    if isinstance(v, datetime):
        return v.isoformat()
    if isinstance(v, float):
        # Mantém precisão limpa (ex.: 0.46875 -> 0.46875, 1.0 -> 1.0)
        return round(v, 6)
    return v


def read_sheet_rows(ws) -> list[list[Any]]:
    """Lê todas as linhas da aba, removendo Nones à direita."""
    rows: list[list[Any]] = []
    for r in range(1, ws.max_row + 1):
        vals = [clean_val(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        while vals and vals[-1] is None:
            vals.pop()
        rows.append(vals)
    return rows


def non_empty(row: list[Any]) -> bool:
    return any(v is not None and str(v).strip() != "" for v in row)


def parse_simple_table(rows: list[list[Any]], header_idx: int) -> tuple[list[str], list[dict[str, Any]], list[list[Any]]]:
    """Extrai cabeçalhos, registros e linhas restantes após a primeira linha em branco."""
    headers = [str(h).strip() if h is not None else f"Coluna_{i+1}" for i, h in enumerate(rows[header_idx])]
    records: list[dict[str, Any]] = []
    idx = header_idx + 1
    while idx < len(rows) and non_empty(rows[idx]):
        row = rows[idx]
        rec: dict[str, Any] = {}
        for i, h in enumerate(headers):
            val = row[i] if i < len(row) else None
            rec[h] = val
        records.append(rec)
        idx += 1
    trailing = [r for r in rows[idx:] if non_empty(r)]
    return headers, records, trailing


def parse_apresentacao(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    itens: dict[str, Any] = {}
    notas: list[str] = []
    for r in rows[1:]:
        if not non_empty(r):
            continue
        if len(r) >= 2 and r[0] is not None:
            itens[str(r[0]).strip()] = r[1]
        elif r[0] is not None:
            notas.append(str(r[0]))
    res: dict[str, Any] = {"tipo": "chave_valor", "titulo": titulo, "itens": itens}
    if notas:
        res["notas"] = notas
    return res


def parse_legenda(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    secoes: list[dict[str, Any]] = []
    notas: list[str] = []
    secao_atual: dict[str, Any] | None = None

    def is_section_header(r: list[Any]) -> bool:
        if not r or r[0] is None:
            return False
        s = str(r[0]).strip()
        # Cabeçalhos em MAIÚSCULAS (ex.: "EIXO 1 – ...", "MODO DE ATUAÇÃO", "GRAU DE SEGURANÇA")
        letters = [ch for ch in s if ch.isalpha()]
        return bool(letters) and all(ch.isupper() for ch in letters)

    for r in rows[1:]:
        if not non_empty(r):
            continue
        if is_section_header(r):
            desc = r[1] if len(r) >= 2 and r[1] not in (None, "") else None
            secao_atual = {"secao": str(r[0]).strip(), "descricao": desc, "itens": []}
            secoes.append(secao_atual)
        elif len(r) == 1:
            notas.append(str(r[0]))
        else:
            item = {"chave": str(r[0]).strip() if r[0] is not None else "", "valor": r[1]}
            if secao_atual is None:
                secao_atual = {"secao": "Geral", "descricao": None, "itens": []}
                secoes.append(secao_atual)
            secao_atual["itens"].append(item)

    res: dict[str, Any] = {"tipo": "secoes_chave_valor", "titulo": titulo, "secoes": secoes}
    if notas:
        res["notas"] = notas
    return res


def parse_sintese(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    tabelas: list[dict[str, Any]] = []
    i = 1
    while i < len(rows):
        if not non_empty(rows[i]):
            i += 1
            continue
        # Título de tabela numerada ("1. ...", "2. ...", etc.)
        if len(rows[i]) == 1 and re.match(r"^\d+\.\s", str(rows[i][0])):
            tab_titulo = str(rows[i][0]).strip()
            i += 1
            while i < len(rows) and not non_empty(rows[i]):
                i += 1
            if i >= len(rows):
                break
            headers = [str(h).strip() if h is not None else f"Coluna_{c+1}" for c, h in enumerate(rows[i])]
            i += 1
            registros: list[dict[str, Any]] = []
            notas_tab: list[str] = []
            while i < len(rows) and non_empty(rows[i]):
                r = rows[i]
                # Linha de conferência ("Conferência: linhas na Matriz ...")
                if r[0] is not None and str(r[0]).startswith("Conferência"):
                    non_nulls = [v for v in r[1:] if v is not None]
                    notas_tab.append(f"{r[0]}: {non_nulls[0]}" if non_nulls else str(r[0]))
                else:
                    rec = {headers[c]: (r[c] if c < len(r) else None) for c in range(len(headers))}
                    registros.append(rec)
                i += 1
            tab_obj: dict[str, Any] = {
                "titulo": tab_titulo,
                "colunas": headers,
                "registros": registros,
            }
            if notas_tab:
                tab_obj["notas"] = notas_tab
            tabelas.append(tab_obj)
        else:
            i += 1
    return {"tipo": "multi_tabela", "titulo": titulo, "tabelas": tabelas}


def parse_legitimacao_analise(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    subtitulo = rows[1][0] if len(rows) > 1 and rows[1] else None
    tabelas: list[dict[str, Any]] = []
    leitura: list[str] = []

    i = 2
    while i < len(rows):
        if not non_empty(rows[i]):
            i += 1
            continue
        first = str(rows[i][0]).strip()
        if first == "Leitura":
            i += 1
            while i < len(rows) and non_empty(rows[i]):
                leitura.append(str(rows[i][0]))
                i += 1
        elif len(rows[i]) == 1:
            tab_titulo = first
            i += 1
            if i < len(rows) and non_empty(rows[i]):
                headers = [str(h).strip() for h in rows[i]]
                i += 1
                registros = []
                while i < len(rows) and non_empty(rows[i]):
                    r = rows[i]
                    registros.append({headers[c]: (r[c] if c < len(r) else None) for c in range(len(headers))})
                    i += 1
                tabelas.append({"titulo": tab_titulo, "colunas": headers, "registros": registros})
        else:
            headers = [str(h).strip() for h in rows[i]]
            i += 1
            registros = []
            while i < len(rows) and non_empty(rows[i]):
                r = rows[i]
                registros.append({headers[c]: (r[c] if c < len(r) else None) for c in range(len(headers))})
                i += 1
            tabelas.append({"titulo": "Cruzamento Legitimação v2 × Modo", "colunas": headers, "registros": registros})

    return {
        "tipo": "analise_mista",
        "titulo": titulo,
        "subtitulo": subtitulo,
        "tabelas": tabelas,
        "leitura": leitura,
    }


def parse_dificuldades(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    secoes: list[dict[str, Any]] = []
    i = 1
    while i < len(rows):
        if not non_empty(rows[i]):
            i += 1
            continue
        sec_titulo = None
        if len(rows[i]) == 1:
            sec_titulo = str(rows[i][0]).strip()
            i += 1
            while i < len(rows) and not non_empty(rows[i]):
                i += 1
        if i >= len(rows):
            break
        headers = [str(h).strip() if h is not None else f"Coluna_{c+1}" for c, h in enumerate(rows[i])]
        i += 1
        registros = []
        while i < len(rows) and non_empty(rows[i]):
            r = rows[i]
            registros.append({headers[c]: (r[c] if c < len(r) else None) for c in range(len(headers))})
            i += 1
        secoes.append({
            "secao": sec_titulo or "Dificuldades",
            "colunas": headers,
            "registros": registros,
        })

    if len(secoes) == 1 and secoes[0]["secao"] == "Dificuldades":
        return {
            "tipo": "tabela",
            "titulo": titulo,
            "colunas": secoes[0]["colunas"],
            "registros": secoes[0]["registros"],
        }
    return {"tipo": "multi_tabela", "titulo": titulo, "tabelas": secoes}


def parse_standard_table_sheet(rows: list[list[Any]]) -> dict[str, Any]:
    titulo = rows[0][0] if rows and rows[0] else None
    subtitulo = None
    # Determinar linha do cabeçalho: se R2 não é vazia e tem 1 célula, é subtítulo
    header_idx = None
    for idx in range(1, len(rows)):
        if not non_empty(rows[idx]):
            continue
        if len(rows[idx]) == 1 and idx == 1:
            subtitulo = str(rows[idx][0])
            continue
        header_idx = idx
        break

    if header_idx is None:
        return {"tipo": "texto", "titulo": titulo, "linhas": [r for r in rows[1:] if non_empty(r)]}

    headers, registros, trailing = parse_simple_table(rows, header_idx)
    res: dict[str, Any] = {
        "tipo": "tabela",
        "titulo": titulo,
    }
    if subtitulo:
        res["subtitulo"] = subtitulo
    res["colunas"] = headers
    res["registros"] = registros

    if trailing:
        resumo: dict[str, Any] = {}
        notas: list[str] = []
        for tr in trailing:
            if len(tr) == 2 and tr[0] is not None and not isinstance(tr[1], str):
                resumo[str(tr[0]).strip()] = tr[1]
            elif len(tr) == 1:
                notas.append(str(tr[0]))
            else:
                notas.append(" | ".join(str(x) for x in tr if x is not None))
        if resumo:
            res["resumo"] = resumo
        if notas:
            res["notas"] = notas

    return res


def parse_sheet(sheet_name: str, ws) -> dict[str, Any]:
    rows = read_sheet_rows(ws)
    if sheet_name == "Apresentação":
        return parse_apresentacao(rows)
    if sheet_name == "Legenda":
        return parse_legenda(rows)
    if sheet_name == "Síntese":
        return parse_sintese(rows)
    if sheet_name == "Legitimação - análise":
        return parse_legitimacao_analise(rows)
    if sheet_name == "Dificuldades":
        return parse_dificuldades(rows)
    return parse_standard_table_sheet(rows)


def convert_workbook(xlsx_path: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    props = wb.properties
    cat = CATALOGO_METADADOS.get(xlsx_path.name, {})

    abas_json: dict[str, Any] = {}
    for sname in wb.sheetnames:
        abas_json[sname] = parse_sheet(sname, wb[sname])

    # Identifica a aba principal da matriz para estatísticas no catálogo
    matriz_key = next((k for k in wb.sheetnames if k.startswith("Matriz")), None)
    total_classificacoes = len(abas_json[matriz_key]["registros"]) if matriz_key else None

    metadados: dict[str, Any] = {
        "arquivo_origem": xlsx_path.name,
        "ordem_cronologica": cat.get("ordem_cronologica"),
        "versao_curta": cat.get("versao_curta"),
        "fase": cat.get("fase"),
        "data_referencia": cat.get("data_referencia"),
        "data_criacao_xlsx": props.created.isoformat() + "Z" if props.created else None,
        "data_modificacao_xlsx": props.modified.isoformat() + "Z" if props.modified else None,
        "total_abas": len(wb.sheetnames),
        "abas": list(wb.sheetnames),
        "total_classificacoes": total_classificacoes,
        "resumo_alteracoes": cat.get("resumo_alteracoes"),
    }
    if "data_arquivo_nome" in cat:
        metadados["data_arquivo_nome"] = cat["data_arquivo_nome"]
    if "observacao_arquivo" in cat:
        metadados["observacao_arquivo"] = cat["observacao_arquivo"]

    payload = {
        "metadados": metadados,
        "abas": abas_json,
    }
    return payload, metadados


def main() -> None:
    JSON_DIR.mkdir(parents=True, exist_ok=True)
    xlsx_files = sorted(XLSX_DIR.glob("*.xlsx"))
    if not xlsx_files:
        raise SystemExit(f"Nenhum arquivo .xlsx encontrado em {XLSX_DIR}")

    catalogo_lista: list[dict[str, Any]] = []
    for xlsx_path in xlsx_files:
        payload, meta = convert_workbook(xlsx_path)
        json_name = xlsx_path.with_suffix(".json").name
        out_path = JSON_DIR / json_name
        out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        entry = dict(meta)
        entry["caminho_xlsx"] = f"xlsx/{xlsx_path.name}"
        entry["caminho_json"] = f"json/{json_name}"
        catalogo_lista.append(entry)
        print(f"OK: {xlsx_path.name} -> json/{json_name} ({meta['total_abas']} abas, {meta['total_classificacoes']} classificações)")

    catalogo_lista.sort(key=lambda x: (x.get("ordem_cronologica") or 999, x["arquivo_origem"]))
    catalogo_payload = {
        "titulo": "Catálogo cronológico das matrizes documentais — Mediação da Informação na Igreja Católica (600–2026)",
        "artigo": (
            "Formas de atuação institucional sobre atividades informacionais: "
            "proposta de um instrumento de análise documental aplicado ao caso da Igreja Católica"
        ),
        "autoria": "[Autoria omitida para avaliação cega]",
        "total_versoes_arquivadas": len(catalogo_lista),
        "versao_mais_recente": catalogo_lista[-1]["arquivo_origem"],
        "versoes": catalogo_lista,
    }
    cat_path = JSON_DIR / "catalogo_versoes.json"
    cat_path.write_text(json.dumps(catalogo_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"\nCatálogo salvo em: {cat_path}")


if __name__ == "__main__":
    main()
