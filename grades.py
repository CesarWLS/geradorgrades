import streamlit as st
import pandas as pd
import docx
from docx.shared import Pt
import io
import json
import os
import re

# ==========================================
# CONFIGURAÇÕES E CONSTANTES
# ==========================================
ARQUIVO_UNIDADES = "unidades.json"

ESPECIALIDADES_OPCOES = [
    "",
    "Fisioterapia",
    "Fonoaudiologia",
    "Terapia Ocupacional",
    "Psicomotricidade",
    "Musicoterapia",
    "Nutrição",
    "Psicologia ABA",
    "Psicopedagogia",
    "Psicologia"
]

SIGLAS_MAPA = {
    "Fisioterapia": "FISIO",
    "Fonoaudiologia": "FONO",
    "Terapia Ocupacional": "TO",
    "Psicomotricidade": "PSICOMOTRICIDADE",
    "Musicoterapia": "MUSICA",
    "Nutrição": "NUTRI",
    "Psicologia ABA": "ABA",
    "Psicopedagogia": "PSICOPEDAGOGIA",
    "Psicologia": "PSICOLOGIA"
}

HORARIOS_PADRAO = [
    "08:00 às 08:50",
    "09:00 às 09:50",
    "10:00 às 10:50",
    "11:00 às 11:50",
    "13:00 às 13:50",
    "14:00 às 14:50",
    "15:00 às 15:50",
    "16:00 às 16:50",
    "17:00 às 17:50",
    "18:00 às 18:50",
    "19:00 às 19:50"
]

DIAS_SEMANA = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta"]

# ==========================================
# FUNÇÕES AUXILIARES
# ==========================================
def carregar_unidades():
    if os.path.exists(ARQUIVO_UNIDADES):
        try:
            with open(ARQUIVO_UNIDADES, 'r', encoding='utf-8') as f:
                return list(json.load(f).keys())
        except Exception:
            pass
    return ["Bangu", "Campo Grande", "Barra da Tijuca", "Outra"]

def criar_df_grade_vazia():
    dados = {"Horário": HORARIOS_PADRAO}
    for dia in DIAS_SEMANA:
        dados[dia] = [""] * len(HORARIOS_PADRAO)
    return pd.DataFrame(dados)

def criar_df_profissionais_vazio():
    return pd.DataFrame([
        {"Especialidade": "Fisioterapia", "Nome e Conselho": ""},
        {"Especialidade": "Fonoaudiologia", "Nome e Conselho": ""},
        {"Especialidade": "Terapia Ocupacional", "Nome e Conselho": ""},
        {"Especialidade": "Psicomotricidade", "Nome e Conselho": ""}
    ])

def limpar_especialidade_base(texto):
    """Remove observações entre parênteses (ex: 'Fisioterapia (Psicologia)' -> 'Fisioterapia')"""
    if not texto or not isinstance(texto, str):
        return ""
    return re.sub(r'\(.*?\)', '', texto).strip()

def extrair_especialidades_da_grade(df_grade):
    """Retorna o conjunto de especialidades únicas preenchidas na grade."""
    especialidades = set()
    for dia in DIAS_SEMANA:
        if dia in df_grade.columns:
            for val in df_grade[dia]:
                espec = limpar_especialidade_base(str(val))
                if espec:
                    especialidades.add(espec)
    return especialidades

def gerar_docx_padrao(paciente, carteirinha, unidade, turno, df_grade, df_profissionais):
    """
    Gera o arquivo .docx seguindo exatamente o contrato de leitura do Gerador de Listas de Presença.
    """
    doc = docx.Document()

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)

    # 1. Cabeçalho (O primeiro parágrafo DEVE conter o nome do paciente)
    p_pac = doc.add_paragraph()
    p_pac.add_run("Paciente: ").bold = True
    p_pac.add_run(paciente.strip())

    p_cart = doc.add_paragraph()
    p_cart.add_run("Carteirinha: ").bold = True
    p_cart.add_run(carteirinha.strip())

    p_unid = doc.add_paragraph()
    p_unid.add_run("Unidade: ").bold = True
    p_unid.add_run(unidade.strip())

    if turno.strip():
        p_turno = doc.add_paragraph()
        p_turno.add_run("Turno: ").bold = True
        p_turno.add_run(turno.strip())

    # 2. Tabela de Horários (6 colunas: Horário | Segunda | Terça | Quarta | Quinta | Sexta)
    colunas = ["Horário"] + DIAS_SEMANA
    tabela = doc.add_table(rows=1, cols=len(colunas))
    tabela.style = 'Table Grid'

    hdr_cells = tabela.rows[0].cells
    for idx, col_nome in enumerate(colunas):
        hdr_cells[idx].text = col_nome
        for run in hdr_cells
