import os
import re
from glob import glob
from datetime import datetime
from collections import defaultdict

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.patches import Patch

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ===================== CONFIGURAÇÕES GERAIS =====================

AVALIACOES_DISPONIBILIZADAS = "15/11/2025 a 30/11/2025"
PERIODO_ESPERADO = "20252"

CAMPUS_MAP = {
    "nivelv": "Mantida A",
    "nivelf": "Mantida B",

}

DISCIPLINA_MAP = {
    "992517": "Informática Básica",
    "992517F": "Informática Básica",


}

# CSV de progresso - Busco número total de alunos na disciplina
CSV_PADRAO  = "progress*.csv"

# Planilhas de notas
XLSX_PADRAO = "*[Oo]pta*[Tt]_[Nn]ivel*.xlsx"

CSV_NOME_COL_IDX = 0
XLSX_NOME_COL_IDX = 0
XLSX_NOTA_COL_IDX = 7  # fallback (col H)

# ===================== FUNÇÕES AUXILIARES =====================

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.first_child_found_in("w:tcBorders")

    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)

    for edge in ("top", "left", "bottom", "right"):
        if edge in kwargs:
            edge_data = kwargs.get(edge)
            element = borders.find(qn(f"w:{edge}"))
            if element is None:
                element = OxmlElement(f"w:{edge}")
                borders.append(element)
            for attr, value in edge_data.items():
                element.set(qn(f"w:{attr}"), str(value))


def ajustar_largura_tabela_avaliacoes(tabela):
    # 7 colunas: Avaliações, Turma, Inscritos, Realizadas, % Concluídas, Aptos, % Aptos
    larguras_cm = [4.5, 1.5, 2.5, 2.8, 3.0, 2.5, 3.0]
    for row in tabela.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = Cm(larguras_cm[idx])


def format_percent(valor: float) -> str:
    return f"{valor:.2f}%".replace(".", ",")


def nome_disciplina(cod_disc: str) -> str:
    if cod_disc in DISCIPLINA_MAP:
        return DISCIPLINA_MAP[cod_disc]
    if len(cod_disc) == 7 and cod_disc[:6] in DISCIPLINA_MAP:
        return DISCIPLINA_MAP[cod_disc[:6]]
    return cod_disc


def normalizar_nota_series(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    s = s.replace({"": None, "nan": None, "None": None})
    s = s.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


# ===================== PARSE DE NOMES =====================

def parse_nome_csv(filename: str):
    base = os.path.basename(filename)
    padrao = re.compile(
        r"^progress\.opta?t?_"
        r"(nivel[vsfm])"           # campus
        r"(?:_([a-z]))?"           # turma (opcional)
        r"_([0-9]{6}[A-Za-z]?)"    # código disciplina
        r"_([0-9]{5})"
        r"\.csv$"
    )
    m = padrao.match(base)
    if not m:
        raise ValueError(f"Nome de CSV inválido: {base}")
    campus_code, turma, cod_disc, periodo = m.groups()
    return campus_code, turma, cod_disc, periodo


def parse_nome_xlsx(filename: str):
    """
    Aceita nomes como:
      Opta_NivelV_A_992518_20252-Alguma coisa-notas.xlsx
      Optat_NivelV_A_992518_20252-Alguma coisa-notas.xlsx
    """
    base = os.path.basename(filename)
    padrao = re.compile(
        r"^Opta?t_"              # Opta_ ou Optat_
        r"(Nivel[VSFM])"         # campus (NivelV, NivelS, NivelM, NivelF)
        r"(?:_([A-Z]))?"         # turma opcional (A, B, C, ...)
        r"_([0-9]{6}[A-Za-z]?)"  # código da disciplina
        r"_([0-9]{5})"           # período (ex.: 20252)
        r".*\.xlsx$",            # qualquer sufixo até .xlsx
        re.IGNORECASE,
    )
    m = padrao.match(base)
    if not m:
        raise ValueError(f"Nome de XLSX inválido: {base}")
    campus_raw, turma, cod_disc, periodo = m.groups()
    campus_code = campus_raw.lower()  # NivelV -> nivelv
    return campus_code, turma, cod_disc, periodo


# ===================== PROCESSAMENTO =====================

def processar_csv_inscritos(caminho_csv):
    campus_code, turma, cod_disc, periodo = parse_nome_csv(caminho_csv)
    mtime = os.path.getmtime(caminho_csv)

    try:
        df = pd.read_csv(caminho_csv, sep="\t", encoding="utf-16")
    except Exception:
        df = pd.read_csv(caminho_csv, sep="\t", encoding="utf-8-sig")
    
    df = df.dropna(axis=1, how="all").dropna(how="all")

    # Primeira coluna geralmente é o nome
    nomes = df.iloc[:, 0].astype(str).str.strip()
    
    # Filtro: Remove apenas o que for claramente cabeçalho ou média
    def eh_aluno(n):
        n_low = n.lower()
        if n == "" or n == "nan": return False
        if n_low == "nome": return False
        if "média geral" in n_low: return False
        if "total" in n_low: return False
        return True

    nomes_validos = nomes[nomes.apply(eh_aluno)]
    inscritos = len(nomes_validos)
    
    turma_norm = turma.upper() if turma not in (None, "", "-") else "-"
    return campus_code, cod_disc, turma_norm, inscritos, mtime


def processar_xlsx_avaliacoes(caminho_xlsx):
    """
    Lê XLSX de notas:
      - avalia 'avaliados' e 'aptos'
      - ignora SEMPRE a ÚLTIMA LINHA (média geral)
      - usa também a turma do nome do arquivo
    """
    campus_code, turma, cod_disc, periodo = parse_nome_xlsx(caminho_xlsx)
    turma_norm = turma.upper() if turma not in (None, "", "-") else "-"

    df = pd.read_excel(caminho_xlsx)
    df = df.dropna(how="all")

    # Identificar alunos
    nomes = df.iloc[:, 0].astype(str).str.strip()
    
    def eh_aluno_xlsx(n):
        n_low = n.lower()
        if n == "" or n == "nan": return False
        if n_low == "sobrenome": return False
        if "média geral" in n_low: return False
        return True

    mask_validos = nomes.apply(eh_aluno_xlsx)
    df_validos = df.loc[mask_validos].copy()

    avaliados = len(df_validos)
    if avaliados == 0:
        return campus_code, cod_disc, turma_norm, 0, 0

    # Localizar coluna de nota
    nota_series = None
    for col in df_validos.columns:
        col_str = str(col).lower()
        if "avaliar" in col_str or "nota" in col_str:
            nota_series = df_validos[col]
            break

    if nota_series is None:
        nota_series = df_validos.iloc[:, -1]

    notas = normalizar_nota_series(nota_series)
    aptos = int((notas >= 7.0).sum())

    return campus_code, cod_disc, turma_norm, avaliados, aptos


# ===================== GRÁFICO – NOVO MODELO (3 BARRAS POR DISCIPLINA) =====================

def gerar_grafico_campus(campus_nome, registros, pasta_saida):
    """
    NOVO MODELO:
      - 3 barras por disciplina (uma embaixo da outra):
          azul    = Alunos inscritos
          vermelho= Avaliações realizadas
          verde   = Alunos aptos
      - eixo X: apenas total de alunos
      - números dentro da barra (branco/negrito)
      - caixas de % ao lado da barra vermelha (concluídas) e verde (aptos)
      - legenda em imagem separada (mantido)
    """
    if not registros:
        return None, None

    os.makedirs(pasta_saida, exist_ok=True)

    # Ordena por disciplina e turma
    regs = sorted(registros, key=lambda r: (r["disciplina"], r["turma"]))

    def label_disc_turma(r):
        return r["disciplina"] if r["turma"] in (None, "", "-") else f"{r['disciplina']} ({r['turma']})"

    labels     = [label_disc_turma(r) for r in regs]
    inscritos  = np.array([r["inscritos"] for r in regs], dtype=float)
    realizados = np.array([r["avaliados"] for r in regs], dtype=float)
    aptos      = np.array([r["aptos"] for r in regs], dtype=float)
    pct_conc   = np.array([r["pct_concluidas"] for r in regs], dtype=float)
    pct_aptos  = np.array([r["pct_aptos"] for r in regs], dtype=float)

    n = len(labels)
    y_base = np.arange(n)

    # Layout: 3 barras por disciplina
    bar_h = 0.22
    gap = 0.06
    y_ins = y_base - (bar_h + gap)
    y_rea = y_base
    y_apt = y_base + (bar_h + gap)

    altura_fig = max(4.0, 0.65 * n + 1.5)
    fig, ax = plt.subplots(figsize=(11, altura_fig))

    azul     = "#4F81BD"
    vermelho = "#C0504D"
    verde    = "#37832a"

    ax.barh(y_ins, inscritos,  height=bar_h, color=azul)
    ax.barh(y_rea, realizados, height=bar_h, color=vermelho)
    ax.barh(y_apt, aptos,      height=bar_h, color=verde)

    ax.set_yticks(y_base)
    ax.set_yticklabels(labels)
    ax.invert_yaxis()
    ax.set_xlabel("Quantidade de alunos")
    ax.set_title(campus_nome, fontsize=22, fontweight="bold", pad=20)
    ax.grid(axis="x", linestyle="--", alpha=0.3)

    max_x = float(max(inscritos.max(initial=0), realizados.max(initial=0), aptos.max(initial=0)))
    desloc = max_x * 0.015 if max_x > 0 else 1

    def texto_dentro(valor, y_pos):
        if valor <= 0:
            return
        ax.text(
            valor / 2,
            y_pos,
            str(int(valor)),
            va="center",
            ha="center",
            fontsize=8,
            color="white",
            fontweight="bold",
        )

    for i in range(n):
        texto_dentro(inscritos[i],  y_ins[i])
        texto_dentro(realizados[i], y_rea[i])
        texto_dentro(aptos[i],      y_apt[i])

        # % Concluídas ao lado da barra vermelha
        ax.text(
            realizados[i] + desloc,
            y_rea[i],
            format_percent(pct_conc[i]),
            va="center",
            ha="left",
            fontsize=8,
            color="white",
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.25", facecolor=vermelho, edgecolor="none"),
        )

        # % Aptos ao lado da barra verde
        ax.text(
            aptos[i] + desloc,
            y_apt[i],
            format_percent(pct_aptos[i]),
            va="center",
            ha="left",
            fontsize=8,
            color="white",
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.25", facecolor=verde, edgecolor="none"),
        )

    # ---------- LEGENDA EM FIGURA SEPARADA ----------
    handles = [
        Patch(color=azul,     label="Alunos inscritos por disciplina"),
        Patch(color=vermelho, label="Avaliações realizadas"),
        Patch(facecolor=vermelho, edgecolor="none", label="% de Avaliações Concluídas"),
        Patch(facecolor=verde, edgecolor="none", label="Alunos Aptos / % de Alunos Aptos"),
    ]

    plt.tight_layout()

    img_path_grafico = os.path.join(pasta_saida, f"Grafico_Avaliacoes_{campus_nome}.png")
    fig.savefig(img_path_grafico, dpi=200)
    plt.close(fig)

    fig_leg = plt.figure(figsize=(6, 1.4))
    fig_leg.legend(
        handles,
        [h.get_label() for h in handles],
        loc="center right",
        ncol=2,
        fontsize=8,
    )
    plt.axis("off")
    img_path_legenda = os.path.join(pasta_saida, f"Legenda_Avaliacoes_{campus_nome}.png")
    fig_leg.savefig(img_path_legenda, dpi=400, bbox_inches="tight", transparent=True)
    plt.close(fig_leg)

    return img_path_grafico, img_path_legenda


# ===================== DOCX =====================

def gerar_docx_campus(campus_code, registros, mtime_csv_campus, pasta_saida):
    campus_nome = CAMPUS_MAP.get(campus_code, campus_code.upper())
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)

    # Cabeçalho
    p = doc.add_paragraph()
    r = p.add_run(f"AVALIAÇÕES DISCIPLINAS DIGITAIS {campus_nome}")
    r.bold = True
    r.font.size = Pt(23)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p = doc.add_paragraph()
    r = p.add_run(f"Avaliações Disponibilizadas: {AVALIACOES_DISPONIBILIZADAS}")
    r.font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if mtime_csv_campus is not None:
        data_csv = datetime.fromtimestamp(mtime_csv_campus).strftime("%d/%m/%Y")
    else:
        data_csv = datetime.now().strftime("%d/%m/%Y")

    p = doc.add_paragraph()
    r = p.add_run(f"Dados em: {data_csv}")
    r.font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")

    p = doc.add_paragraph()
    r = p.add_run(campus_nome)
    r.bold = True
    r.font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")

    # Tabela
    tabela = doc.add_table(rows=1, cols=7)

    cabecalhos = [
        "Avaliações",
        "Turma",
        "Alunos inscritos",
        "Avaliações Realizadas",
        "% de Avaliações Concluídas",
        "Alunos Aptos",
        "% de Alunos Aptos",
    ]

    hdr = tabela.rows[0].cells
    for cell, texto in zip(hdr, cabecalhos):
        p = cell.paragraphs[0]
        r = p.add_run(texto)
        r.bold = True
        r.font.size = Pt(11)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        set_cell_border(
            cell,
            top={"sz": 12, "val": "single"},
            bottom={"sz": 12, "val": "single"},
            left={"sz": 12, "val": "single"},
            right={"sz": 12, "val": "single"},
        )

    # ordenar por disciplina e turma
    registros_ordenados = sorted(registros, key=lambda r: (r["disciplina"], r["turma"]))

    for reg in registros_ordenados:
        row = tabela.add_row().cells

        dados = [
            reg["disciplina"],
            reg["turma"] if reg["turma"] not in (None, "", "-") else "",
            str(reg["inscritos"]),
            str(reg["avaliados"]),
            format_percent(reg["pct_concluidas"]),
            str(reg["aptos"]),
            format_percent(reg["pct_aptos"]),
        ]

        for idx, (cell, texto) in enumerate(zip(row, dados)):
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(texto)
            r.font.size = Pt(11)

            set_cell_border(
                cell,
                top={"sz": 12, "val": "single"},
                bottom={"sz": 12, "val": "single"},
                left={"sz": 12, "val": "single"},
                right={"sz": 12, "val": "single"},
            )

    ajustar_largura_tabela_avaliacoes(tabela)

    for row in tabela.rows:
        row.height = Cm(0.8)

    doc.add_paragraph("")
    img_graf, img_leg = gerar_grafico_campus(campus_nome, registros_ordenados, pasta_saida)

    # Gráfico
    if img_graf and os.path.exists(img_graf):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(img_graf, width=Cm(16))
        doc.add_paragraph("")

    # Legenda
    if img_leg and os.path.exists(img_leg):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(img_leg, width=Cm(12))
        doc.add_paragraph("")

    os.makedirs(pasta_saida, exist_ok=True)
    nome_arq = f"Avaliacoes_Disciplinas_Digitais_{campus_nome}_{data_csv.replace('/', '.')}.docx"
    caminho_docx = os.path.join(pasta_saida, nome_arq)
    doc.save(caminho_docx)
    print(f"[OK] Gerado: {caminho_docx}")


# ===================== MAIN =====================

def main():
    pasta = os.path.dirname(os.path.abspath(__file__))

    # ---- CSVs ----
    csv_paths = glob(os.path.join(pasta, CSV_PADRAO))
    csv_info = defaultdict(lambda: {"inscritos": 0, "mtimes": []})  # key: (campus, cod_disc, turma)

    for csv_path in csv_paths:
        try:
            campus_code, cod_disc, turma_norm, inscritos, mtime = processar_csv_inscritos(csv_path)
        except Exception as e:
            print(f"[ERRO CSV] {os.path.basename(csv_path)} -> {e}")
            continue

        chave = (campus_code, cod_disc, turma_norm)
        csv_info[chave]["inscritos"] += inscritos
        csv_info[chave]["mtimes"].append(mtime)

    # ---- XLSX ----
    xlsx_paths = glob(os.path.join(pasta, XLSX_PADRAO))
    xlsx_info = defaultdict(lambda: {"avaliados": 0, "aptos": 0})  # key: (campus, cod_disc, turma)

    for xlsx_path in xlsx_paths:
        try:
            campus_code, cod_disc, turma_norm, avaliados, aptos = processar_xlsx_avaliacoes(xlsx_path)
        except Exception as e:
            print(f"[ERRO XLSX] {os.path.basename(xlsx_path)} -> {e}")
            continue

        chave = (campus_code, cod_disc, turma_norm)
        xlsx_info[chave]["avaliados"] += avaliados
        xlsx_info[chave]["aptos"] += aptos

    # ---- Agregar por (campus, NOME_DISCIPLINA, turma) ----
    agregado = defaultdict(lambda: {
        "inscritos": 0,
        "avaliados": 0,
        "aptos": 0,
        "cod_disc_ref": None,
    })

    campus_mtime = defaultdict(lambda: None)

    # CSV -> inscritos + mtimes
    for (campus_code, cod_disc, turma_norm), info in csv_info.items():
        disciplina = nome_disciplina(cod_disc)
        chave2 = (campus_code, disciplina, turma_norm)
        agg = agregado[chave2]
        agg["inscritos"] += info["inscritos"]
        if agg["cod_disc_ref"] is None:
            agg["cod_disc_ref"] = cod_disc

        if info["mtimes"]:
            max_m = max(info["mtimes"])
            if campus_mtime[campus_code] is None or max_m > campus_mtime[campus_code]:
                campus_mtime[campus_code] = max_m

    # XLSX -> avaliados + aptos
    for (campus_code, cod_disc, turma_norm), info in xlsx_info.items():
        disciplina = nome_disciplina(cod_disc)
        chave2 = (campus_code, disciplina, turma_norm)
        agg = agregado[chave2]
        agg["avaliados"] += info["avaliados"]
        agg["aptos"] += info["aptos"]
        if agg["cod_disc_ref"] is None:
            agg["cod_disc_ref"] = cod_disc

    # ---- Montar registros por campus ----
    campus_registros = defaultdict(list)

    for (campus_code, disciplina, turma_norm), agg in agregado.items():
        inscritos = agg["inscritos"]
        avaliados = agg["avaliados"]
        aptos = agg["aptos"]

        if inscritos == 0 and avaliados == 0:
            continue

        pct_concluidas = (avaliados / inscritos * 100) if inscritos > 0 else 0.0
        pct_aptos = (aptos / avaliados * 100) if avaliados > 0 else 0.0

        registro = {
            "campus": campus_code,
            "disciplina": disciplina,
            "cod_disc": agg["cod_disc_ref"],
            "turma": turma_norm,
            "inscritos": inscritos,
            "avaliados": avaliados,
            "pct_concluidas": pct_concluidas,
            "aptos": aptos,
            "pct_aptos": pct_aptos,
        }

        campus_registros[campus_code].append(registro)

    pasta_saida = os.path.join(pasta, "relatorios_avaliacoes")
    os.makedirs(pasta_saida, exist_ok=True)

    for campus_code, regs in campus_registros.items():
        gerar_docx_campus(
            campus_code,
            regs,
            campus_mtime.get(campus_code),
            pasta_saida,
        )

    print("\nProcesso concluído.")


if __name__ == "__main__":
    main()
