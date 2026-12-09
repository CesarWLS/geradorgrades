import streamlit as st
import pandas as pd
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from copy import deepcopy
import openpyxl
from google import genai
from google.genai import types
import io
import json
import os
import re
import time

# ==========================================
# CONFIGURAÇÕES E CONSTANTES
# ==========================================
ARQUIVO_UNIDADES = "unidades.json"
ARQUIVO_CORPO_CLINICO = "corpo_clinico.json"
MODELO_GRADE_NOME = "MODELO_GRADE.docx"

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
# FUNÇÕES AUXILIARES DE ESTILO E XML (DOCX)
# ==========================================
def definir_cor_fundo_celula(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def definir_bordas_tabela(table, cor="000000", tamanho="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'<w:bottom w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'<w:left w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'<w:right w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'<w:insideH w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'<w:insideV w:val="single" w:sz="{tamanho}" w:space="0" w:color="{cor}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def escrever_celula_preservando_estilo(cell, texto, is_header=False):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        for p_extra in cell.paragraphs[1:]:
            p_extra._element.getparent().remove(p_extra._element)

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15

    for r in p.runs:
        r._element.getparent().remove(r._element)

    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = Pt(11)
    if is_header:
        run.bold = True

def formatar_paragrafo_cabecalho(p, rotulo, valor):
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(f"{rotulo}: {valor.strip()}")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(12)

# ==========================================
# FUNÇÕES AUXILIARES DE DADOS
# ==========================================
def carregar_corpo_clinico():
    if os.path.exists(ARQUIVO_CORPO_CLINICO):
        try:
            with open(ARQUIVO_CORPO_CLINICO, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            st.error(f"Erro ao ler '{ARQUIVO_CORPO_CLINICO}': {e}")
    return {}

def carregar_unidades(corpo_clinico_dict):
    if os.path.exists(ARQUIVO_UNIDADES):
        try:
            with open(ARQUIVO_UNIDADES, 'r', encoding='utf-8') as f:
                return list(json.load(f).keys())
        except Exception:
            pass
    if corpo_clinico_dict:
        return list(corpo_clinico_dict.keys())
    return ["Barra", "Bangu", "Campo Grande", "Caxias", "Recreio", "Santa Cruz"]

def criar_df_grade_vazia():
    dados = {"Horário": HORARIOS_PADRAO}
    for dia in DIAS_SEMANA:
        dados[dia] = [""] * len(HORARIOS_PADRAO)
    return pd.DataFrame(dados)

def limpar_especialidade_base(texto):
    if not texto or not isinstance(texto, str):
        return ""
    return re.sub(r'\(.*?\)', '', texto).strip()

def extrair_especialidades_da_grade(df_grade):
    especialidades = set()
    for dia in DIAS_SEMANA:
        if dia in df_grade.columns:
            for val in df_grade[dia]:
                espec = limpar_especialidade_base(str(val))
                if espec:
                    especialidades.add(espec)
    return sorted(list(especialidades))

def buscar_dados_unidade_corpo_clinico(corpo_clinico_dict, unidade_selecionada):
    if not corpo_clinico_dict:
        return {}
    dados_unidade = corpo_clinico_dict.get(unidade_selecionada)
    if not dados_unidade:
        for chave_unidade, valor in corpo_clinico_dict.items():
            if chave_unidade.lower() in unidade_selecionada.lower() or unidade_selecionada.lower() in chave_unidade.lower():
                dados_unidade = valor
                break
    return dados_unidade or {}

def buscar_profissionais_filtrados(corpo_clinico_dict, unidade_selecionada, especialidade):
    dados_unidade = buscar_dados_unidade_corpo_clinico(corpo_clinico_dict, unidade_selecionada)
    return dados_unidade.get(especialidade, [])

# ==========================================
# EXTRATORES E MOTOR IA (GEMINI) - ABA 2
# ==========================================
def extrair_conteudo_arquivo(uploaded_file):
    """Lê texto e tabelas de arquivos .docx ou .xlsx para enviar ao tradutor."""
    nome = uploaded_file.name.lower()
    if nome.endswith(".docx"):
        doc = docx.Document(uploaded_file)
        linhas = []
        for p in doc.paragraphs:
            if p.text.strip():
                linhas.append(p.text.strip())
        for idx, table in enumerate(doc.tables):
            linhas.append(f"\n--- TABELA {idx + 1} ---")
            for row in table.rows:
                vals = [c.text.strip().replace("\n", " ") for c in row.cells]
                linhas.append(" | ".join(vals))
        return "\n".join(linhas)

    elif nome.endswith(".xlsx"):
        wb = openpyxl.load_workbook(uploaded_file, data_only=True)
        linhas = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            linhas.append(f"\n--- ABA: {sheet_name} ---")
            for row in ws.iter_rows(values_only=True):
                vals = [str(v).strip() if v is not None else "" for v in row]
                if any(vals):
                    linhas.append(" | ".join(vals))
        return "\n".join(linhas)

    return ""

def traduzir_grade_com_gemini(api_key, conteudo_texto, arquivo_pdf_bytes, unidade_alvo, corpo_clinico_unidade):
    """Chama a API do Gemini com fallback automático entre modelos caso ocorra erro 503/429."""
    client = genai.Client(api_key=api_key.strip())

    prompt_sistema = f"""
Você é um assistente especialista em padronização de grades de terapia de uma clínica multidisciplinar.
Sua tarefa é ler o documento/texto fornecido e extrair os dados estruturados no formato JSON exato especificado.

REGRAS DE EXTRAÇÃO E PADRONIZAÇÃO:
1. **Paciente, Carteirinha, CPF, Nascimento:** Extraia se estiverem presentes. Se não constar algum campo, retorne string vazia "".
2. **Especialidades Permitidas:** Use EXCLUSIVAMENTE um destes nomes exatos para as especialidades na grade e nos profissionais:
   - "Fisioterapia" (ex: FISIO, Fisioterapia)
   - "Fonoaudiologia" (ex: FONO, Fonoaudiologia)
   - "Terapia Ocupacional" (ex: TO, T.O., Terapia Ocupacional)
   - "Psicomotricidade" (ex: PSICO MOT, Psicomotricidade)
   - "Musicoterapia" (ex: MUS, MUSICA, Musicoterapia)
   - "Nutrição" (ex: NUTRI, Nutrição)
   - "Psicologia ABA" (ex: ABA, Psicologia ABA)
   - "Psicopedagogia" (ex: PSICOPED, Psicopedagogia)
   - "Psicologia" (ex: PSI, Psicologia)
3. **Padronização de Horários:** Converta todos os horários para o formato `"HH:00 às HH:50"` (ex: `"13H"` -> `"13:00 às 13:50"`, `"8H ÁS 9H"` -> `"08:00 às 08:50"`, `"11H A 12H"` -> `"11:00 às 11:50"`).
4. **Expansão de Blocos / Intervalos:**
   - Se o texto disser `"DIÁRIO 13H AS 17H"`, isso significa de Segunda a Sexta, nos horários `"13:00 às 13:50"`, `"14:00 às 14:50"`, `"15:00 às 15:50"` e `"16:00 às 16:50"` (4 sessões de 1h cada, encerrando às 17h).
   - Se disser `"TERÇAS E QUARTAS 17H"`, preencha Terça e Quarta no horário `"17:00 às 17:50"`.
   - Se houver blocos de resumo/laudo no final (ex: "LAUDO", "ABA 20H SEMANAIS", "FONO 2X", "remover 1to..."), IGNORE-OS na montagem da grade, usando apenas os horários agendados.
5. **Cruzamento com Corpo Clínico (Unidade {unidade_alvo}):**
   Abaixo está a lista oficial de profissionais da unidade {unidade_alvo}:
   {json.dumps(corpo_clinico_unidade, ensure_ascii=False)}

   Quando o texto mencionar apenas o primeiro nome ou nome parcial de um terapeuta (ex: "VICTOR", "CARLA", "Tatiana Pereira", "Calorayne"), localize o profissional correspondente na lista oficial acima daquela especialidade e retorne a string EXATA da lista (com nome completo e conselho). Se não encontrar correspondência na lista, retorne o nome como aparece no documento.

Retorne APENAS um objeto JSON válido com a seguinte estrutura:
{{
  "paciente": "NOME DO PACIENTE",
  "carteirinha": "",
  "cpf": "",
  "nascimento": "",
  "grade": [
    {{
      "Horário": "08:00 às 08:50",
      "Segunda": "",
      "Terça": "",
      "Quarta": "",
      "Quinta": "",
      "Sexta": ""
    }}
  ],
  "profissionais": {{
    "Fonoaudiologia": "Nome Completo - CRFª 00000"
  }}
}}
"""

    contents = [prompt_sistema]
    if arquivo_pdf_bytes:
        contents.append(
            types.Part.from_bytes(data=arquivo_pdf_bytes, mime_type="application/pdf")
        )
    if conteudo_texto:
        contents.append(f"CONTEÚDO DO DOCUMENTO:\n{conteudo_texto}")

    modelos_fallback = [
        "gemini-3.5-flash-lite",
        "gemini-3-flash-preview",
        "gemini-2.5-flash-lite"
    ]

    ultimo_erro = None
    for modelo in modelos_fallback:
        for tentativa in range(2):
            try:
                response = client.models.generate_content(
                    model=modelo,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.1
                    )
                )
                return json.loads(response.text)
            except Exception as e:
                ultimo_erro = e
                erro_str = str(e)
                if "503" in erro_str or "429" in erro_str or "UNAVAILABLE" in erro_str:
                    time.sleep(2)
                    continue
                elif "404" in erro_str or "NOT_FOUND" in erro_str:
                    break
                else:
                    raise e

    raise ultimo_erro

def aplicar_resultado_traducao_no_estado(resultado_json, unidade_selecionada, corpo_clinico_dict):
    """Preenche o st.session_state ANTES da criação dos widgets na tela."""
    st.session_state["paciente"] = resultado_json.get("paciente", "").strip()
    st.session_state["carteirinha"] = resultado_json.get("carteirinha", "").strip()
    st.session_state["cpf"] = resultado_json.get("cpf", "").strip()
    st.session_state["nascimento"] = resultado_json.get("nascimento", "").strip()
    st.session_state["unidade_selecionada"] = unidade_selecionada
    st.session_state.pop("docx_pronto", None)
    st.session_state.pop("editor_grade", None)

    for k in list(st.session_state.keys()):
        if k.startswith("prof_sel_") or k.startswith("prof_manual_"):
            st.session_state.pop(k, None)

    mapa_horarios = {h: {d: "" for d in DIAS_SEMANA} for h in HORARIOS_PADRAO}
    for linha in resultado_json.get("grade", []):
        h = linha.get("Horário", "").strip()
        if not h:
            continue
        if h not in mapa_horarios:
            mapa_horarios[h] = {d: "" for d in DIAS_SEMANA}
        for dia in DIAS_SEMANA:
            val = linha.get(dia, "").strip()
            if val:
                mapa_horarios[h][dia] = val

    def chave_ordem_horario(h_str):
        m = re.search(r'(\d{1,2}):(\d{2})', h_str)
        return (int(m.group(1)), int(m.group(2))) if m else (99, 99)

    linhas_df = []
    for h in sorted(mapa_horarios.keys(), key=chave_ordem_horario):
        row_dict = {"Horário": h}
        row_dict.update(mapa_horarios[h])
        linhas_df.append(row_dict)

    st.session_state["df_grade"] = pd.DataFrame(linhas_df)

    profs_extraidos = resultado_json.get("profissionais", {})
    for espec, nome_prof in profs_extraidos.items():
        if not nome_prof or not nome_prof.strip():
            continue
        lista_oficial = buscar_profissionais_filtrados(corpo_clinico_dict, unidade_selecionada, espec)
        chave_select = f"prof_sel_{unidade_selecionada}_{espec}"
        chave_manual = f"prof_manual_{espec}"

        if nome_prof in lista_oficial:
            st.session_state[chave_select] = nome_prof
        else:
            match_encontrado = None
            for item_oficial in lista_oficial:
                if nome_prof.lower() in item_oficial.lower() or item_oficial.lower() in nome_prof.lower():
                    match_encontrado = item_oficial
                    break
            if match_encontrado:
                st.session_state[chave_select] = match_encontrado
            else:
                st.session_state[chave_select] = "Outro (Digitar manualmente)"
                st.session_state[chave_manual] = nome_prof.strip()

# ==========================================
# GERADOR DO DOCX FINAL (PADRÃO CLÍNICA)
# ==========================================
def gerar_docx_padrao(paciente, carteirinha, cpf, nascimento, unidade, df_grade, mapa_profissionais):
    linhas_validas = []
    for _, row in df_grade.iterrows():
        horario = str(row.get("Horário", "")).strip()
        tem_sessao = any(
            pd.notna(row.get(dia)) and str(row.get(dia)).strip() != ""
            for dia in DIAS_SEMANA
        )
        if horario and tem_sessao:
            linhas_validas.append(row)

    itens_cabecalho = [
        ("Paciente", paciente),
        ("Carteirinha", carteirinha),
    ]
    if cpf.strip():
        itens_cabecalho.append(("CPF", cpf))
    if nascimento.strip():
        itens_cabecalho.append(("Nascimento", nascimento))
    itens_cabecalho.append(("Unidade", unidade))

    if os.path.exists(MODELO_GRADE_NOME):
        doc = docx.Document(MODELO_GRADE_NOME)

        for p in list(doc.paragraphs):
            if not p.text.strip():
                p._element.getparent().remove(p._element)

        tabela = doc.tables[0]

        for rotulo, valor in itens_cabecalho:
            p_novo = doc.add_paragraph()
            formatar_paragrafo_cabecalho(p_novo, rotulo, valor)
            tabela._tbl.addprevious(p_novo._p)

        p_espaco_topo = doc.add_paragraph()
        p_espaco_topo.paragraph_format.space_before = Pt(0)
        p_espaco_topo.paragraph_format.space_after = Pt(4)
        tabela._tbl.addprevious(p_espaco_topo._p)

        qtd_linhas_dados_modelo = len(tabela.rows) - 1
        qtd_necessaria = len(linhas_validas)

        if qtd_necessaria > qtd_linhas_dados_modelo:
            linha_molde_tr = tabela.rows[-1]._tr
            for _ in range(qtd_necessaria - qtd_linhas_dados_modelo):
                nova_tr = deepcopy(linha_molde_tr)
                tabela._tbl.append(nova_tr)
        elif qtd_necessaria < qtd_linhas_dados_modelo:
            for _ in range(qtd_linhas_dados_modelo - qtd_necessaria):
                tr_remover = tabela.rows[-1]._tr
                tabela._tbl.remove(tr_remover)

        for idx_linha, row_data in enumerate(linhas_validas):
            row_cells = tabela.rows[idx_linha + 1].cells
            escrever_celula_preservando_estilo(row_cells[0], str(row_data.get("Horário", "")).strip())
            for idx_dia, dia in enumerate(DIAS_SEMANA, start=1):
                val = row_data.get(dia, "")
                texto_celula = str(val).strip() if pd.notna(val) else ""
                escrever_celula_preservando_estilo(row_cells[idx_dia], texto_celula)

    else:
        doc = docx.Document()
        for section in doc.sections:
            section.top_margin = Cm(2.54)
            section.bottom_margin = Cm(2.54)
            section.left_margin = Cm(2.54)
            section.right_margin = Cm(2.54)

        for rotulo, valor in itens_cabecalho:
            p_novo = doc.add_paragraph()
            formatar_paragrafo_cabecalho(p_novo, rotulo, valor)

        p_espaco = doc.add_paragraph()
        p_espaco.paragraph_format.space_after = Pt(4)

        colunas = ["Horário"] + DIAS_SEMANA
        larguras = [Cm(3.02), Cm(3.52), Cm(3.62), Cm(3.62), Cm(3.62), Cm(3.81)]
        tabela = doc.add_table(rows=1, cols=len(colunas))
        tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
        tabela.autofit = False
        definir_bordas_tabela(tabela)

        for idx, col_nome in enumerate(colunas):
            cell = tabela.rows[0].cells[idx]
            cell.width = larguras[idx]
            definir_cor_fundo_celula(cell, "93C47D")
            escrever_celula_preservando_estilo(cell, col_nome, is_header=True)

        for row_data in linhas_validas:
            nova_linha = tabela.add_row()
            nova_linha.height = Cm(0.75)
            nova_linha.cells[0].width = larguras[0]
            escrever_celula_preservando_estilo(nova_linha.cells[0], str(row_data.get("Horário", "")).strip())
            for idx_dia, dia in enumerate(DIAS_SEMANA, start=1):
                val = row_data.get(dia, "")
                texto_celula = str(val).strip() if pd.notna(val) else ""
                nova_linha.cells[idx_dia].width = larguras[idx_dia]
                escrever_celula_preservando_estilo(nova_linha.cells[idx_dia], texto_celula)

    p_espaco_rodape = doc.add_paragraph()
    p_espaco_rodape.paragraph_format.space_before = Pt(6)
    p_espaco_rodape.paragraph_format.space_after = Pt(2)

    p_prof_titulo = doc.add_paragraph()
    p_prof_titulo.paragraph_format.space_before = Pt(2)
    p_prof_titulo.paragraph_format.space_after = Pt(2)
    p_prof_titulo.paragraph_format.line_spacing = 1.15
    run_titulo = p_prof_titulo.add_run("PROFISSIONAIS")
    run_titulo.bold = True
    run_titulo.font.name = "Arial"
    run_titulo.font.size = Pt(11)

    for espec, nome_conselho in mapa_profissionais.items():
        if espec and nome_conselho.strip():
            sigla = SIGLAS_MAPA.get(espec, espec.upper())
            p_item = doc.add_paragraph()
            p_item.paragraph_format.space_before = Pt(0)
            p_item.paragraph_format.space_after = Pt(2)
            p_item.paragraph_format.line_spacing = 1.15
            run_item = p_item.add_run(f"{sigla} {nome_conselho.strip()}")
            run_item.font.name = "Arial"
            run_item.font.size = Pt(11)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# INTERFACE STREAMLIT & INICIALIZAÇÃO SEGURA
# ==========================================
st.set_page_config(page_title="Padronizador de Grades", layout="wide")

corpo_clinico_dict = carregar_corpo_clinico()
unidades_disponiveis = carregar_unidades(corpo_clinico_dict)

# Aplica tradução pendente ANTES de instanciar qualquer widget na tela
if "dados_pendentes_traducao" in st.session_state:
    pendente = st.session_state.pop("dados_pendentes_traducao")
    aplicar_resultado_traducao_no_estado(
        pendente["resultado"],
        pendente["unidade"],
        corpo_clinico_dict
    )
    st.session_state["aviso_traducao_sucesso"] = True

if "paciente" not in st.session_state:
    st.session_state["paciente"] = ""
if "carteirinha" not in st.session_state:
    st.session_state["carteirinha"] = ""
if "cpf" not in st.session_state:
    st.session_state["cpf"] = ""
if "nascimento" not in st.session_state:
    st.session_state["nascimento"] = ""
if "df_grade" not in st.session_state:
    st.session_state["df_grade"] = criar_df_grade_vazia()
if "unidade_selecionada" not in st.session_state:
    st.session_state["unidade_selecionada"] = unidades_disponiveis[0]

st.title("Padronizador e Criador de Grades de Faturamento")

if st.session_state.pop("aviso_traducao_sucesso", False):
    st.success("✅ Grade traduzida com sucesso! Os dados já foram carregados na aba **'📝 Criar / Editar Grade (Padrão)'** para você revisar e baixar.")

aba_criar, aba_converter = st.tabs([
    "📝 Criar / Editar Grade (Padrão)",
    "🔄 Tradutor Inteligente de Grades"
])

# ==========================================
# ABA 1: CRIAR / EDITAR GRADE PADRÃO
# ==========================================
with aba_criar:
    col_limpar, _ = st.columns([2, 8])
    with col_limpar:
        if st.button("🗑️ Limpar Formulário", use_container_width=True):
            for k in ["paciente", "carteirinha", "cpf", "nascimento", "df_grade", "docx_pronto", "editor_grade"]:
                st.session_state.pop(k, None)
            for k in list(st.session_state.keys()):
                if k.startswith("prof_sel_") or k.startswith("prof_manual_"):
                    st.session_state.pop(k, None)
            st.rerun()

    st.subheader("1. Dados do Paciente")
    c1, c2 = st.columns([3, 2])
    paciente = c1.text_input("Nome Completo do Paciente *", key="paciente", placeholder="Ex: Fulano Ficticio da Silva")
    carteirinha = c2.text_input("Número da Carteirinha *", key="carteirinha", placeholder="Ex: 05170972202300009")

    c3, c4, c5 = st.columns([2, 2, 2])
    cpf = c3.text_input("CPF (opcional)", key="cpf", placeholder="Ex: 000.000.000-00")
    nascimento = c4.text_input("Data de Nascimento (opcional)", key="nascimento", placeholder="Ex: 15/05/2018")
    unidade = c5.selectbox("Unidade *", options=unidades_disponiveis, key="unidade_selecionada")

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

    especialidades_na_grade = extrair_especialidades_da_grade(df_grade_editado)
    mapa_profissionais_selecionados = {}

    if not especialidades_na_grade:
        st.info("👆 Selecione pelo menos uma especialidade na grade acima para escolher os profissionais correspondentes.")
    else:
        st.caption(f"Exibindo terapeutas cadastrados na unidade **{unidade}** para as especialidades marcadas na grade:")
        for espec in especialidades_na_grade:
            lista_profs = buscar_profissionais_filtrados(corpo_clinico_dict, unidade, espec)
            opcoes_select = ["Selecione o profissional..."] + lista_profs + ["Outro (Digitar manualmente)"]

            col_esp, col_sel = st.columns([2, 5])
            with col_esp:
                st.markdown(f"**{espec}**")
            with col_sel:
                escolha = st.selectbox(
                    f"Profissional de {espec}",
                    options=opcoes_select,
                    key=f"prof_sel_{unidade}_{espec}",
                    label_visibility="collapsed"
                )

                if escolha == "Outro (Digitar manualmente)":
                    nome_manual = st.text_input(
                        f"Digite o nome e conselho ({espec})",
                        placeholder="Ex: Nome Completo - CREFITO 000000-F",
                        key=f"prof_manual_{espec}",
                        label_visibility="collapsed"
                    )
                    mapa_profissionais_selecionados[espec] = nome_manual
                elif escolha != "Selecione o profissional...":
                    mapa_profissionais_selecionados[espec] = escolha
                else:
                    mapa_profissionais_selecionados[espec] = ""

    st.divider()

    if st.button("Gerar Grade Padronizada (.docx)", type="primary"):
        if not paciente.strip():
            st.error("⚠️ Por favor, preencha o **Nome do Paciente** antes de gerar o arquivo.")
        elif not especialidades_na_grade:
            st.error("⚠️ A grade está vazia. Selecione pelo menos um horário de atendimento na tabela.")
        else:
            faltando_prof = [e for e in especialidades_na_grade if not mapa_profissionais_selecionados.get(e, "").strip()]
            if faltando_prof:
                st.warning(f"Atenção: As seguintes especialidades estão sem profissional selecionado: **{', '.join(faltando_prof)}**. O arquivo será gerado mesmo assim.")

            buffer_docx = gerar_docx_padrao(
                paciente=paciente,
                carteirinha=carteirinha,
                cpf=cpf,
                nascimento=nascimento,
                unidade=unidade,
                df_grade=df_grade_editado,
                mapa_profissionais=mapa_profissionais_selecionados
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

# ==========================================
# ABA 2: TRADUTOR INTELIGENTE DE GRADES
# ==========================================
with aba_converter:
    st.subheader("Converter Grade Fora do Padrão")
    st.caption("Envie um arquivo (.docx, .xlsx, .pdf) ou cole o texto da grade abaixo. O sistema vai interpretar os horários, cruzar os terapeutas com o corpo clínico e preencher a Aba 1 automaticamente para você revisar.")

    api_key_secret = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    if not api_key_secret:
        api_key_usuario = st.text_input(
            "Chave da API do Gemini (Google AI Studio):",
            type="password",
            help="Configure GEMINI_API_KEY nos Secrets do Streamlit Cloud para não precisar digitar aqui."
        )
    else:
        api_key_usuario = api_key_secret

    col_u_conv, _ = st.columns([2, 4])
    unidade_conversao = col_u_conv.selectbox(
        "Unidade do Paciente (para localizar os terapeutas):",
        options=unidades_disponiveis,
        index=unidades_disponiveis.index(st.session_state["unidade_selecionada"]) if st.session_state["unidade_selecionada"] in unidades_disponiveis else 0,
        key="unidade_conversao"
    )

    col_up, col_txt = st.columns(2)
    with col_up:
        arquivo_baguncado = st.file_uploader(
            "Opção A: Envie o arquivo da grade (.docx, .xlsx ou .pdf)",
            type=["docx", "xlsx", "pdf"]
        )
    with col_txt:
        texto_colado = st.text_area(
            "Opção B: Ou cole o texto da grade (ex: 'SEGUNDA TO 14H VICTOR' e etc)",
            height=150,
            placeholder="Cole aqui o texto com horários, terapias e nomes dos profissionais..."
        )

    if st.button("✨ Traduzir e Carregar na Aba de Edição", type="primary"):
        if not api_key_usuario:
            st.error("⚠️ Chave da API do Gemini não encontrada. Configure `GEMINI_API_KEY` nos Secrets ou insira acima.")
        elif not arquivo_baguncado and not texto_colado.strip():
            st.error("⚠️ Envie um arquivo ou cole um texto antes de traduzir.")
        else:
            with st.spinner("Lendo grade, interpretando horários e cruzando profissionais..."):
                try:
                    texto_extraido = ""
                    pdf_bytes = None

                    if arquivo_baguncado:
                        if arquivo_baguncado.name.lower().endswith(".pdf"):
                            pdf_bytes = arquivo_baguncado.getvalue()
                        else:
                            texto_extraido = extrair_conteudo_arquivo(arquivo_baguncado)

                    if texto_colado.strip():
                        texto_extraido += f"\n\nTEXTO COLADO PELO USUÁRIO:\n{texto_colado.strip()}"

                    corpo_unidade = buscar_dados_unidade_corpo_clinico(corpo_clinico_dict, unidade_conversao)

                    resultado = traduzir_grade_com_gemini(
                        api_key=api_key_usuario,
                        conteudo_texto=texto_extraido,
                        arquivo_pdf_bytes=pdf_bytes,
                        unidade_alvo=unidade_conversao,
                        corpo_clinico_unidade=corpo_unidade
                    )

                    st.session_state["dados_pendentes_traducao"] = {
                        "resultado": resultado,
                        "unidade": unidade_conversao
                    }
                    st.rerun()

                except Exception as e:
                    except Exception as e:
                    erro_str = str(e)
                    if "503" in erro_str or "UNAVAILABLE" in erro_str or "429" in erro_str:
                        st.warning("⏳ **O serviço de inteligência artificial está temporariamente ocupado no momento.** Não há nenhum problema com o seu arquivo — aguarde alguns segundinhos e clique em **'✨ Traduzir e Carregar na Aba de Edição'** novamente.")
                    else:
                        st.error(f"Erro ao traduzir a grade: {e}")
