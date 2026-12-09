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
        for run in hdr_cells[idx].paragraphs[0].runs:
            run.bold = True

    for _, row in df_grade.iterrows():
        horario = str(row.get("Horário", "")).strip()
        if not horario:
            continue
        row_cells = tabela.add_row().cells
        row_cells[0].text = horario
        for idx, dia in enumerate(DIAS_SEMANA, start=1):
            val = row.get(dia, "")
            row_cells[idx].text = str(val).strip() if pd.notna(val) else ""

    doc.add_paragraph()  # Espaço visual

    # 3. Bloco de Profissionais (Palavra-chave 'PROFISSIONAIS' seguida de 'SIGLA Nome - Conselho')
    p_prof_titulo = doc.add_paragraph()
    p_prof_titulo.add_run("PROFISSIONAIS").bold = True

    for _, row in df_profissionais.iterrows():
        espec = str(row.get("Especialidade", "")).strip()
        nome_conselho = str(row.get("Nome e Conselho", "")).strip()
        if espec and nome_conselho:
            sigla = SIGLAS_MAPA.get(espec, espec.upper())
            doc.add_paragraph(f"{sigla} {nome_conselho}")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# INICIALIZAÇÃO DO ESTADO (SESSION STATE)
# ==========================================
if "paciente" not in st.session_state:
    st.session_state["paciente"] = ""
if "carteirinha" not in st.session_state:
    st.session_state["carteirinha"] = ""
if "turno" not in st.session_state:
    st.session_state["turno"] = "Tarde"
if "df_grade" not in st.session_state:
    st.session_state["df_grade"] = criar_df_grade_vazia()
if "df_profissionais" not in st.session_state:
    st.session_state["df_profissionais"] = criar_df_profissionais_vazio()

# ==========================================
# INTERFACE STREAMLIT
# ==========================================
st.set_page_config(page_title="Padronizador de Grades", layout="wide")
st.title("Padronizador e Criador de Grades de Faturamento")

aba_criar, aba_converter = st.tabs([
    "📝 Criar / Editar Grade (Padrão)",
    "🔄 Tradutor de Grades (Em breve)"
])

with aba_criar:
    col_limpar, _ = st.columns([2, 8])
    with col_limpar:
        if st.button("🗑️ Limpar Formulário", use_container_width=True):
            st.session_state["paciente"] = ""
            st.session_state["carteirinha"] = ""
            st.session_state["turno"] = "Tarde"
            st.session_state["df_grade"] = criar_df_grade_vazia()
            st.session_state["df_profissionais"] = criar_df_profissionais_vazio()
            st.session_state.pop("docx_pronto", None)
            st.rerun()

    st.subheader("1. Dados do Paciente")
    c1, c2, c3, c4 = st.columns([4, 3, 2, 2])
    paciente = c1.text_input("Nome Completo do Paciente *", key="paciente", placeholder="Ex: Valentina Coutinho de Lima Franco")
    carteirinha = c2.text_input("Número da Carteirinha *", key="carteirinha", placeholder="Ex: 05170972202300009")
    
    unidades_disponiveis = carregar_unidades()
    unidade = c3.selectbox("Unidade *", options=unidades_disponiveis, index=0)
    turno = c4.selectbox("Turno", options=["Manhã", "Tarde", "Integral", "Noite"], key="turno")

    st.divider()
    st.subheader("2. Grade de Horários Semanais")
    st.caption("Selecione a especialidade em cada horário ou adicione novas linhas abaixo.")

    config_colunas_grade = {
        "Horário": st.column_config.TextColumn("Horário", width="medium", required=True),
    }
    for dia in DIAS_SEMANA:
        config_colunas_grade[dia] = st.column_config.SelectboxColumn(
            dia,
            options=ESPECIALIDADES_OPCOES,
            width="medium"
        )

    df_grade_editado = st.data_editor(
        st.session_state["df_grade"],
        column_config=config_colunas_grade,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="editor_grade"
    )

    st.divider()
    st.subheader("3. Profissionais Responsáveis")
    st.caption("Cadastre os terapeutas que atendem as especialidades marcadas acima (incluindo o conselho profissional).")

    config_colunas_prof = {
        "Especialidade": st.column_config.SelectboxColumn(
            "Especialidade",
            options=[e for e in ESPECIALIDADES_OPCOES if e],
            width="medium",
            required=True
        ),
        "Nome e Conselho": st.column_config.TextColumn(
            "Nome Completo e Conselho",
            width="large",
            placeholder="Ex: Carina da Silva Moreira - CRFª 15056"
        )
    }

    df_prof_editado = st.data_editor(
        st.session_state["df_profissionais"],
        column_config=config_colunas_prof,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="editor_profissionais"
    )

    st.divider()

    # Validação e Geração do DOCX
    if st.button("Gerar Grade Padronizada (.docx)", type="primary"):
        especialidades_na_grade = extrair_especialidades_da_grade(df_grade_editado)

        if not paciente.strip():
            st.error("⚠️ Por favor, preencha o **Nome do Paciente** antes de gerar o arquivo.")
        elif not especialidades_na_grade:
            st.error("⚠️ A grade está vazia. Selecione pelo menos um horário de atendimento na tabela.")
        else:
            profs_cadastrados = set()
            for _, r in df_prof_editado.iterrows():
                if str(r.get("Nome e Conselho", "")).strip():
                    profs_cadastrados.add(str(r.get("Especialidade", "")).strip())

            faltando_prof = [e for e in especialidades_na_grade if e not in profs_cadastrados]
            if faltando_prof:
                st.warning(f"Atenção: As seguintes especialidades estão na grade mas estão sem profissional cadastrado: **{', '.join(faltando_prof)}**. O arquivo será gerado mesmo assim.")

            buffer_docx = gerar_docx_padrao(
                paciente=paciente,
                carteirinha=carteirinha,
                unidade=unidade,
                turno=turno,
                df_grade=df_grade_editado,
                df_profissionais=df_prof_editado
            )

            nome_arquivo_limpo = re.sub(r'[\\/*?:_\|\[\]]', '', paciente).strip().upper()
            st.session_state["docx_pronto"] = {
                "data": buffer_docx.getvalue(),
                "file_name": f"Grade de Faturamento {nome_arquivo_limpo}.docx"
            }

    if "docx_pronto" in st.session_state:
        st.success("✅ Grade padronizada gerada com sucesso! Ela já está pronta para ser usada no Gerador de Listas de Presença.")
        st.download_button(
            label="⬇️ Baixar Grade Padronizada (.docx)",
            data=st.session_state["docx_pronto"]["data"],
            file_name=st.session_state["docx_pronto"]["file_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary"
        )

with aba_converter:
    st.info("Aqui vamos plugar o leitor para converter os arquivos fora do padrão direto para a aba ao lado.")
