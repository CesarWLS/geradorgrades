import streamlit as st
import pandas as pd
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from copy import deepcopy
import io
import json
import os
import re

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
    """Escreve o texto na célula mantendo a formatação do MODELO_GRADE.docx."""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        # Remove parágrafos extras se houver
        for p_extra in cell.paragraphs[1:]:
            p_extra._element.getparent().remove(p_extra._element)

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15

    # Limpa runs antigos e insere novo run padronizado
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
    """Remove observações entre parênteses (ex: 'Fisioterapia (Psicologia)' -> 'Fisioterapia')"""
    if not texto or not isinstance(texto, str):
        return ""
    return re.sub(r'\(.*?\)', '', texto).strip()

def extrair_especialidades_da_grade(df_grade):
    """Retorna a lista ordenada de especialidades únicas preenchidas na grade."""
    especialidades = set()
    for dia in DIAS_SEMANA:
        if dia in df_grade.columns:
            for val in df_grade[dia]:
                espec = limpar_especialidade_base(str(val))
                if espec:
                    especialidades.add(espec)
    return sorted(list(especialidades))

def buscar_profissionais_filtrados(corpo_clinico_dict, unidade_selecionada, especialidade):
    if not corpo_clinico_dict:
        return []

    dados_unidade = corpo_clinico_dict.get(unidade_selecionada)
    if not dados_unidade:
        for chave_unidade, valor in corpo_clinico_dict.items():
            if chave_unidade.lower() in unidade_selecionada.lower() or unidade_selecionada.lower() in chave_unidade.lower():
                dados_unidade = valor
                break

    if not dados_unidade:
        return []

    return dados_unidade.get(especialidade, [])

def gerar_docx_padrao(paciente, carteirinha, cpf, nascimento, unidade, df_grade, mapa_profissionais):
    """
    Utiliza o MODELO_GRADE.docx como base visual para manter 100% da formatação da tabela,
    inserindo o cabeçalho acima dela e os profissionais abaixo.
    """
    linhas_validas = []
    for _, row in df_grade.iterrows():
        horario = str(row.get("Horário", "")).strip()
        if horario:
            linhas_validas.append(row)

    # Monta a lista de linhas do cabeçalho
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

        # Limpa parágrafos vazios existentes antes da tabela para evitar espaços em branco no topo
        for p in list(doc.paragraphs):
            if not p.text.strip():
                p._element.getparent().remove(p._element)

        tabela = doc.tables[0]

        # 1. Insere o cabeçalho imediatamente ACIMA da tabela do modelo
        for rotulo, valor in itens_cabecalho:
            p_novo = doc.add_paragraph()
            formatar_paragrafo_cabecalho(p_novo, rotulo, valor)
            tabela._tbl.addprevious(p_novo._p)

        # Pequeno espaço visual entre o cabeçalho e a tabela
        p_espaco_topo = doc.add_paragraph()
        p_espaco_topo.paragraph_format.space_before = Pt(0)
        p_espaco_topo.paragraph_format.space_after = Pt(4)
        tabela._tbl.addprevious(p_espaco_topo._p)

        # 2. Ajusta a quantidade de linhas da tabela do modelo conforme os horários preenchidos
        qtd_linhas_dados_modelo = len(tabela.rows) - 1  # Desconta o cabeçalho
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

        # Preenche as células preservando toda a estrutura XML do MODELO_GRADE.docx
        for idx_linha, row_data in enumerate(linhas_validas):
            row_cells = tabela.rows[idx_linha + 1].cells
            escrever_celula_preservando_estilo(row_cells[0], str(row_data.get("Horário", "")).strip())
            for idx_dia, dia in enumerate(DIAS_SEMANA, start=1):
                val = row_data.get(dia, "")
                texto_celula = str(val).strip() if pd.notna(val) else ""
                escrever_celula_preservando_estilo(row_cells[idx_dia], texto_celula)

    else:
        # Plano B caso MODELO_GRADE.docx não esteja presente na pasta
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

    # 3. Bloco de Profissionais logo abaixo da tabela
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
# INICIALIZAÇÃO DO ESTADO (SESSION STATE)
# ==========================================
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

# ==========================================
# INTERFACE STREAMLIT
# ==========================================
st.set_page_config(page_title="Padronizador de Grades", layout="wide")
st.title("Padronizador e Criador de Grades de Faturamento")

corpo_clinico_dict = carregar_corpo_clinico()
unidades_disponiveis = carregar_unidades(corpo_clinico_dict)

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
            st.session_state["cpf"] = ""
            st.session_state["nascimento"] = ""
            st.session_state["df_grade"] = criar_df_grade_vazia()
            st.session_state.pop("docx_pronto", None)
            for k in list(st.session_state.keys()):
                if k.startswith("prof_sel_") or k.startswith("prof_manual_"):
                    st.session_state.pop(k, None)
            st.rerun()

    st.subheader("1. Dados do Paciente")
    c1, c2 = st.columns([3, 2])
    paciente = c1.text_input("Nome Completo do Paciente *", key="paciente", placeholder="Ex: Valentina Coutinho de Lima Franco")
    carteirinha = c2.text_input("Número da Carteirinha *", key="carteirinha", placeholder="Ex: 05170972202300009")

    c3, c4, c5 = st.columns([2, 2, 2])
    cpf = c3.text_input("CPF (opcional)", key="cpf", placeholder="Ex: 000.000.000-00")
    nascimento = c4.text_input("Data de Nascimento (opcional)", key="nascimento", placeholder="Ex: 15/05/2018")
    unidade = c5.selectbox("Unidade *", options=unidades_disponiveis, index=0)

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

    # Validação e Geração do DOCX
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

with aba_converter:
    st.info("Aqui vamos plugar o leitor para converter os arquivos fora do padrão direto para a aba ao lado.")
