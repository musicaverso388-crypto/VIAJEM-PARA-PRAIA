
import streamlit as st
from supabase import create_client, Client
from datetime import date
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import re

st.set_page_config(
    page_title="Cadastro de Funcionários e Convidados",
    page_icon="📋",
    layout="wide"
)

# =====================================================
# VISUAL
# =====================================================

st.markdown("""
<style>
    .stApp { background: #f4f6f9; }
    [data-testid="stHeader"] { background: transparent; }
    .main-title {
        font-size: 1.8rem;
        font-weight: 750;
        color: #172554;
    }
    .sub-title {
        color: #64748b;
        margin-top: -8px;
    }
    div[data-testid="stForm"] {
        background: white;
        padding: 22px;
        border-radius: 12px;
        border: 1px solid #e2e8f0;
    }
    div[data-testid="stExpander"] {
        background: white;
        border-radius: 10px;
        border: 1px solid #e2e8f0;
    }
</style>
""", unsafe_allow_html=True)

st.markdown(
    '<div class="main-title">Cadastro de Funcionários e Convidados</div>',
    unsafe_allow_html=True
)
st.markdown(
    '<div class="sub-title">Registro e consulta de funcionários e seus convidados.</div>',
    unsafe_allow_html=True
)

# =====================================================
# SEGURANÇA
# =====================================================

try:
    senha_configurada = st.secrets["APP_PASSWORD"]
except Exception:
    st.error("Configure APP_PASSWORD em Settings → Secrets no Streamlit Cloud.")
    st.stop()

if not st.session_state.get("autorizado", False):
    with st.form("acesso_app"):
        senha_digitada = st.text_input(
            "Senha de acesso",
            type="password"
        )
        entrar = st.form_submit_button(
            "Entrar",
            type="primary",
            use_container_width=True
        )

    if entrar:
        if senha_digitada == senha_configurada:
            st.session_state["autorizado"] = True
            st.rerun()
        else:
            st.error("Senha incorreta.")

    st.stop()

# =====================================================
# SUPABASE
# =====================================================

@st.cache_resource
def conectar_supabase() -> Client:
    try:
        url = st.secrets["SUPABASE_URL"]
        key = st.secrets["SUPABASE_SERVICE_ROLE_KEY"]
    except Exception:
        st.error(
            "Configure SUPABASE_URL e "
            "SUPABASE_SERVICE_ROLE_KEY nos Secrets."
        )
        st.stop()

    return create_client(url, key)


supabase = conectar_supabase()


# =====================================================
# FUNÇÕES
# =====================================================

def somente_numeros(valor):
    return re.sub(r"\D", "", valor or "")


def validar_cpf(cpf, descricao):
    numeros = somente_numeros(cpf)

    if len(numeros) != 11:
        st.error(f"{descricao}: informe os 11 dígitos do CPF.")
        return False

    if numeros == numeros[0] * 11:
        st.error(f"{descricao}: CPF inválido.")
        return False

    return True


def buscar_funcionarios():
    resposta = (
        supabase.table("funcionarios")
        .select(
            "id, matricula, cpf, tempo_servico, "
            "nome_guerra, funcao, created_at"
        )
        .order("created_at", desc=True)
        .execute()
    )

    return resposta.data or []


def buscar_convidados(funcionario_id):
    resposta = (
        supabase.table("convidados")
        .select(
            "id, nome, idade, cpf, grau_parentesco, "
            "data_nascimento, created_at"
        )
        .eq("funcionario_id", funcionario_id)
        .order("created_at", desc=True)
        .execute()
    )

    return resposta.data or []


def buscar_todos_convidados():
    resposta = (
        supabase.table("convidados")
        .select(
            "id, funcionario_id, nome, idade, cpf, "
            "grau_parentesco, data_nascimento, created_at"
        )
        .order("created_at", desc=False)
        .execute()
    )

    return resposta.data or []


# =====================================================
# EXPORTAÇÃO EXCEL
# =====================================================

def gerar_excel():
    funcionarios = buscar_funcionarios()
    convidados = buscar_todos_convidados()

    convidados_por_funcionario = {}

    for convidado in convidados:
        funcionario_id = convidado["funcionario_id"]

        if funcionario_id not in convidados_por_funcionario:
            convidados_por_funcionario[funcionario_id] = []

        convidados_por_funcionario[funcionario_id].append(convidado)

    wb = Workbook()
    ws = wb.active
    ws.title = "Funcionários e Convidados"

    cabecalho = [
        "Matrícula",
        "Funcionário",
        "Nome do convidado",
        "Idade",
        "Parentesco"
    ]

    ws.append(cabecalho)

    # Cabeçalho
    for celula in ws[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill(
            "solid",
            fgColor="1E3A8A"
        )
        celula.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Funcionários e convidados agrupados
    for funcionario in funcionarios:

        lista = convidados_por_funcionario.get(
            funcionario["id"], []
        )

        if lista:
            for indice, convidado in enumerate(lista):

                # Matrícula e funcionário somente na primeira linha
                if indice == 0:
                    ws.append([
                        funcionario["matricula"],
                        funcionario["nome_guerra"],
                        convidado.get("nome") or "",
                        convidado.get("idade") or "",
                        convidado.get("grau_parentesco") or ""
                    ])
                else:
                    ws.append([
                        "",
                        "",
                        convidado.get("nome") or "",
                        convidado.get("idade") or "",
                        convidado.get("grau_parentesco") or ""
                    ])

        else:
            ws.append([
                funcionario["matricula"],
                funcionario["nome_guerra"],
                "",
                "",
                ""
            ])

        # Linha vazia separando cada funcionário
        ws.append(["", "", "", "", ""])

    # Largura das colunas
    larguras = [18, 25, 30, 12, 22]

    for indice, largura in enumerate(larguras, start=1):
        ws.column_dimensions[
            get_column_letter(indice)
        ].width = largura

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{max(ws.max_row - 1, 1)}"

    arquivo = BytesIO()
    wb.save(arquivo)
    arquivo.seek(0)

    return arquivo.getvalue()


# =====================================================
# ABAS
# =====================================================

aba_cadastro, aba_consulta = st.tabs([
    "➕ Novo cadastro",
    "🔎 Consultar cadastros"
])


# =====================================================
# NOVO CADASTRO
# =====================================================

with aba_cadastro:

    st.subheader("Dados do funcionário")

    if "quantidade_convidados" not in st.session_state:
        st.session_state["quantidade_convidados"] = 1

    if st.button("➕ Adicionar outro convidado"):
        st.session_state["quantidade_convidados"] += 1
        st.rerun()

    with st.form("form_novo_funcionario", clear_on_submit=True):

        c1, c2 = st.columns(2)

        with c1:
            matricula = st.text_input("Matrícula do funcionário *")
            cpf_funcionario = st.text_input(
                "CPF do funcionário *",
                max_chars=14,
                placeholder="000.000.000-00"
            )
            tempo_servico = st.text_input(
                "Tempo de serviço *",
                placeholder="Ex.: 2 anos e 6 meses"
            )

        with c2:
            nome_guerra = st.text_input("Nome de guerra *")
            funcao = st.text_input("Função *")

        st.divider()
        st.subheader("Convidados")

        st.caption(
            "Você pode adicionar quantos convidados forem necessários."
        )

        for i in range(st.session_state["quantidade_convidados"]):

            with st.expander(
                f"👤 Convidado {i + 1}",
                expanded=True
            ):

                g1, g2 = st.columns(2)

                with g1:
                    nome_convidado = st.text_input(
                        "Nome do convidado",
                        key=f"cad_nome_{i}"
                    )

                    idade = st.number_input(
                        "Idade",
                        min_value=0,
                        max_value=120,
                        value=18,
                        step=1,
                        key=f"cad_idade_{i}"
                    )

                    cpf = st.text_input(
                        "CPF do convidado",
                        max_chars=14,
                        key=f"cad_cpf_{i}"
                    )

                with g2:
                    parentesco = st.text_input(
                        "Grau de parentesco",
                        placeholder="Ex.: Esposa, Filho, Filha",
                        key=f"cad_parentesco_{i}"
                    )

                    nascimento = st.date_input(
                        "Data de nascimento",
                        value=None,
                        min_value=date(1900, 1, 1),
                        max_value=date.today(),
                        key=f"cad_nascimento_{i}"
                    )

        salvar = st.form_submit_button(
            "Salvar cadastro",
            type="primary",
            use_container_width=True
        )

    if salvar:

        campos_ok = all([
            matricula.strip(),
            cpf_funcionario.strip(),
            tempo_servico.strip(),
            nome_guerra.strip(),
            funcao.strip()
        ])

        if not campos_ok:
            st.error(
                "Preencha todos os campos obrigatórios do funcionário."
            )

        elif not validar_cpf(
            cpf_funcionario,
            "CPF do funcionário"
        ):
            pass

        else:

            dados_convidados = []
            erro_convidado = False

            # Valida todos os convidados antes de salvar
            for i in range(st.session_state["quantidade_convidados"]):

                nome = st.session_state.get(
                    f"cad_nome_{i}", ""
                ).strip()

                cpf = st.session_state.get(
                    f"cad_cpf_{i}", ""
                ).strip()

                parentesco = st.session_state.get(
                    f"cad_parentesco_{i}", ""
                ).strip()

                nascimento = st.session_state.get(
                    f"cad_nascimento_{i}"
                )

                idade = st.session_state.get(
                    f"cad_idade_{i}", 18
                )

                iniciado = bool(
                    nome or cpf or parentesco or nascimento is not None
                )

                if not iniciado:
                    continue

                if not nome or not cpf or not parentesco or nascimento is None:
                    st.error(
                        f"Preencha todos os campos do Convidado {i + 1}."
                    )
                    erro_convidado = True
                    break

                if not validar_cpf(
                    cpf,
                    f"CPF do Convidado {i + 1}"
                ):
                    erro_convidado = True
                    break

                dados_convidados.append({
                    "nome": nome,
                    "idade": int(idade),
                    "cpf": somente_numeros(cpf),
                    "grau_parentesco": parentesco,
                    "data_nascimento": nascimento.isoformat()
                })

            if not erro_convidado:

                try:

                    funcionario = {
                        "matricula": matricula.strip(),
                        "cpf": somente_numeros(cpf_funcionario),
                        "tempo_servico": tempo_servico.strip(),
                        "nome_guerra": nome_guerra.strip(),
                        "funcao": funcao.strip()
                    }

                    insercao = (
                        supabase.table("funcionarios")
                        .insert(funcionario)
                        .execute()
                    )

                    funcionario_criado = insercao.data[0]

                    # Todos os convidados vinculados ao mesmo funcionário
                    if dados_convidados:

                        registros = []

                        for convidado in dados_convidados:
                            registros.append({
                                "funcionario_id": funcionario_criado["id"],
                                **convidado
                            })

                        supabase.table("convidados").insert(
                            registros
                        ).execute()

                    st.success(
                        f"Funcionário cadastrado com sucesso! "
                        f"Convidados cadastrados: {len(dados_convidados)}."
                    )

                    st.session_state["quantidade_convidados"] = 1

                    st.rerun()

                except Exception as exc:

                    mensagem = str(exc)

                    if (
                        "duplicate key" in mensagem.lower()
                        or "23505" in mensagem
                    ):
                        st.error(
                            "Já existe um funcionário cadastrado "
                            "com essa matrícula ou CPF."
                        )
                    else:
                        st.error(
                            f"Não foi possível salvar. Detalhe: {mensagem}"
                        )


# =====================================================
# CONSULTA
# =====================================================

with aba_consulta:

    st.subheader("Funcionários cadastrados")

    try:

        funcionarios = buscar_funcionarios()

        if not funcionarios:

            st.info("Ainda não há funcionários cadastrados.")

        else:

            # EXPORTAÇÃO
            st.markdown("### Exportação")

            excel = gerar_excel()

            st.download_button(
                label="📥 Baixar Excel de funcionários e convidados",
                data=excel,
                file_name="funcionarios_e_convidados.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

            st.divider()

            opcoes = {
                f'{f["matricula"]} — {f["nome_guerra"]} ({f["funcao"]})': f
                for f in funcionarios
            }

            selecionado_label = st.selectbox(
                "Selecione um funcionário",
                list(opcoes.keys())
            )

            funcionario = opcoes[selecionado_label]

            a, b, c = st.columns(3)

            a.metric(
                "Matrícula",
                funcionario["matricula"]
            )

            b.metric(
                "Nome de guerra",
                funcionario["nome_guerra"]
            )

            c.metric(
                "Função",
                funcionario["funcao"]
            )

            st.write(f'**CPF:** {funcionario["cpf"]}')

            st.write(
                f'**Tempo de serviço:** {funcionario["tempo_servico"]}'
            )

            st.divider()

            st.markdown("### Convidados vinculados")

            convidados = buscar_convidados(funcionario["id"])

            if convidados:

                for i, convidado in enumerate(convidados, start=1):

                    with st.container(border=True):

                        x, y = st.columns(2)

                        x.write(
                            f'**Convidado {i}: {convidado.get("nome") or "Sem nome"}**'
                        )

                        x.write(
                            f'Idade: {convidado["idade"]}'
                        )

                        x.write(
                            f'CPF: {convidado["cpf"]}'
                        )

                        y.write(
                            f'Parentesco: {convidado["grau_parentesco"]}'
                        )

                        y.write(
                            f'Data de nascimento: {convidado["data_nascimento"]}'
                        )

            else:

                st.info(
                    "Este funcionário ainda não possui convidado cadastrado."
                )

            # ADICIONAR CONVIDADO A FUNCIONÁRIO EXISTENTE
            with st.expander(
                "➕ Adicionar outro convidado para este funcionário"
            ):

                with st.form(
                    "form_outro_convidado",
                    clear_on_submit=True
                ):

                    d1, d2 = st.columns(2)

                    with d1:

                        novo_nome = st.text_input(
                            "Nome do convidado"
                        )

                        nova_idade = st.number_input(
                            "Idade do convidado",
                            min_value=0,
                            max_value=120,
                            value=18,
                            step=1
                        )

                        novo_cpf = st.text_input(
                            "CPF do convidado",
                            max_chars=14
                        )

                    with d2:

                        novo_parentesco = st.text_input(
                            "Grau de parentesco"
                        )

                        novo_nascimento = st.date_input(
                            "Data de nascimento",
                            value=None,
                            min_value=date(1900, 1, 1),
                            max_value=date.today(),
                            key="novo_nascimento"
                        )

                    adicionar = st.form_submit_button(
                        "Adicionar convidado",
                        type="primary"
                    )

                if adicionar:

                    if (
                        not novo_nome.strip()
                        or not novo_cpf.strip()
                        or not novo_parentesco.strip()
                        or novo_nascimento is None
                    ):

                        st.error(
                            "Preencha todos os campos do convidado."
                        )

                    elif not validar_cpf(
                        novo_cpf,
                        "CPF do convidado"
                    ):
                        pass

                    else:

                        try:

                            supabase.table("convidados").insert({
                                "funcionario_id": funcionario["id"],
                                "nome": novo_nome.strip(),
                                "idade": int(nova_idade),
                                "cpf": somente_numeros(novo_cpf),
                                "grau_parentesco": novo_parentesco.strip(),
                                "data_nascimento": novo_nascimento.isoformat()
                            }).execute()

                            st.success(
                                "Convidado adicionado com sucesso."
                            )

                            st.rerun()

                        except Exception as exc:

                            st.error(
                                f"Erro ao adicionar convidado: {exc}"
                            )

            st.divider()

            st.caption(
                f"Total de funcionários cadastrados: {len(funcionarios)}"
            )

    except Exception as exc:

        st.error(
            f"Não foi possível consultar os cadastros: {exc}"
        )
