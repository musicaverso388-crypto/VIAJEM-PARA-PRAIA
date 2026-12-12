
import streamlit as st
from supabase import create_client, Client
from datetime import date
import re

st.set_page_config(
    page_title="Cadastro de Funcionários e Convidados",
    page_icon="📋",
    layout="wide"
)

st.markdown("""
<style>
    .stApp { background: #f4f6f9; }
    [data-testid="stHeader"] { background: transparent; }
    .main-title {
        font-size: 1.8rem;
        font-weight: 750;
        color: #172554;
    }
    .sub-title { color: #64748b; margin-top: -8px; }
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

# AUTENTICAÇÃO
try:
    senha_configurada = st.secrets["APP_PASSWORD"]
except Exception:
    st.error("Configure APP_PASSWORD em Settings → Secrets no Streamlit Cloud.")
    st.stop()

if not st.session_state.get("autorizado", False):
    with st.form("acesso_app"):
        senha_digitada = st.text_input("Senha de acesso", type="password")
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


# CONEXÃO SUPABASE
@st.cache_resource
def conectar_supabase() -> Client:
    try:
        url = st.secrets["SUPABASE_URL"]
        key = st.secrets["SUPABASE_SERVICE_ROLE_KEY"]
    except Exception:
        st.error(
            "Configure SUPABASE_URL e SUPABASE_SERVICE_ROLE_KEY "
            "em Settings → Secrets no Streamlit Cloud."
        )
        st.stop()

    return create_client(url, key)


supabase = conectar_supabase()


# FUNÇÕES
def somente_numeros(valor: str) -> str:
    return re.sub(r"\D", "", valor or "")


def validar_cpf(cpf: str, descricao: str) -> bool:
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


# ABAS
aba_cadastro, aba_consulta = st.tabs([
    "➕ Novo cadastro",
    "🔎 Consultar cadastros"
])


# ==================================================
# ABA NOVO CADASTRO
# ==================================================
with aba_cadastro:

    st.subheader("Dados do funcionário")

    if "quantidade_convidados" not in st.session_state:
        st.session_state.quantidade_convidados = 1

    # BOTÃO PARA ADICIONAR OUTRO CONVIDADO
    if st.button("➕ Adicionar outro convidado"):
        st.session_state.quantidade_convidados += 1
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
        st.subheader("👥 Convidados")

        st.caption(
            "O cadastro de convidados é opcional. "
            "Você pode adicionar quantos convidados precisar."
        )

        convidados_formulario = []

        for i in range(st.session_state.quantidade_convidados):

            with st.expander(
                f"👤 Convidado {i + 1}",
                expanded=(i == 0)
            ):

                g1, g2 = st.columns(2)

                with g1:
                    nome_convidado = st.text_input(
                        "Nome do convidado *",
                        key=f"nome_convidado_{i}"
                    )

                    idade_convidado = st.number_input(
                        "Idade",
                        min_value=0,
                        max_value=120,
                        value=18,
                        step=1,
                        key=f"idade_convidado_{i}"
                    )

                    cpf_convidado = st.text_input(
                        "CPF do convidado *",
                        max_chars=14,
                        placeholder="000.000.000-00",
                        key=f"cpf_convidado_{i}"
                    )

                with g2:
                    parentesco = st.text_input(
                        "Grau de parentesco *",
                        placeholder="Ex.: cônjuge, filho, irmão",
                        key=f"parentesco_{i}"
                    )

                    nascimento = st.date_input(
                        "Data de nascimento *",
                        value=None,
                        min_value=date(1900, 1, 1),
                        max_value=date.today(),
                        key=f"nascimento_{i}"
                    )

                convidados_formulario.append({
                    "nome": nome_convidado,
                    "idade": idade_convidado,
                    "cpf": cpf_convidado,
                    "parentesco": parentesco,
                    "nascimento": nascimento
                })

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
            st.error("Preencha todos os campos obrigatórios do funcionário.")

        elif not validar_cpf(cpf_funcionario, "CPF do funcionário"):
            pass

        else:

            # VALIDAR CONVIDADOS ANTES DE SALVAR
            convidados_validos = []
            erro_convidado = False

            for i, convidado in enumerate(convidados_formulario):

                nome = convidado["nome"].strip()
                cpf = convidado["cpf"].strip()
                parentesco = convidado["parentesco"].strip()
                nascimento = convidado["nascimento"]

                iniciado = any([
                    nome,
                    cpf,
                    parentesco,
                    nascimento is not None
                ])

                # BLOCO TOTALMENTE VAZIO É IGNORADO
                if not iniciado:
                    continue

                if not nome or not cpf or not parentesco or nascimento is None:
                    st.error(
                        f"Preencha todos os campos do Convidado {i + 1}."
                    )
                    erro_convidado = True
                    break

                if not validar_cpf(cpf, f"CPF do Convidado {i + 1}"):
                    erro_convidado = True
                    break

                convidados_validos.append({
                    "nome": nome,
                    "idade": int(convidado["idade"]),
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

                    # SALVAR TODOS OS CONVIDADOS
                    if convidados_validos:

                        registros = []

                        for convidado in convidados_validos:
                            registro = {
                                "funcionario_id": funcionario_criado["id"],
                                "nome": convidado["nome"],
                                "idade": convidado["idade"],
                                "cpf": convidado["cpf"],
                                "grau_parentesco": convidado["grau_parentesco"],
                                "data_nascimento": convidado["data_nascimento"]
                            }

                            registros.append(registro)

                        supabase.table("convidados").insert(
                            registros
                        ).execute()

                        st.success(
                            f"Funcionário cadastrado com sucesso! "
                            f"{len(registros)} convidado(s) incluído(s)."
                        )

                    else:
                        st.success("Funcionário cadastrado com sucesso!")

                    st.session_state.quantidade_convidados = 1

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
                            "Não foi possível salvar. "
                            f"Verifique a conexão e a tabela no Supabase. "
                            f"Detalhe: {mensagem}"
                        )


# ==================================================
# ABA CONSULTA
# ==================================================
with aba_consulta:

    st.subheader("Funcionários cadastrados")

    try:

        funcionarios = buscar_funcionarios()

        if not funcionarios:

            st.info("Ainda não há funcionários cadastrados.")

        else:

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

            a.metric("Matrícula", funcionario["matricula"])
            b.metric("Nome de guerra", funcionario["nome_guerra"])
            c.metric("Função", funcionario["funcao"])

            st.write(f'**CPF:** {funcionario["cpf"]}')
            st.write(f'**Tempo de serviço:** {funcionario["tempo_servico"]}')

            st.divider()

            st.markdown("**Convidados vinculados**")

            convidados = buscar_convidados(funcionario["id"])

            if convidados:

                for i, convidado in enumerate(convidados, start=1):

                    with st.container(border=True):

                        x, y = st.columns(2)

                        x.write(f'**Convidado {i}: {convidado["nome"]}**')
                        x.write(f'Idade: {convidado["idade"]}')
                        x.write(f'CPF: {convidado["cpf"]}')

                        y.write(
                            f'Parentesco: {convidado["grau_parentesco"]}'
                        )

                        y.write(
                            f'Data de nascimento: '
                            f'{convidado["data_nascimento"]}'
                        )

            else:

                st.info(
                    "Este funcionário ainda não possui convidado cadastrado."
                )

            # ADICIONAR CONVIDADO DEPOIS DO CADASTRO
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
                            "Nome do convidado *"
                        )

                        nova_idade = st.number_input(
                            "Idade",
                            min_value=0,
                            max_value=120,
                            value=18,
                            step=1
                        )

                        novo_cpf = st.text_input(
                            "CPF do convidado *",
                            max_chars=14
                        )

                    with d2:

                        novo_parentesco = st.text_input(
                            "Grau de parentesco *"
                        )

                        novo_nascimento = st.date_input(
                            "Data de nascimento *",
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

                    if not all([
                        novo_nome.strip(),
                        novo_cpf.strip(),
                        novo_parentesco.strip(),
                        novo_nascimento is not None
                    ]):

                        st.error(
                            "Preencha todos os campos obrigatórios do convidado."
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
                                "Convidado adicionado com sucesso!"
                            )

                            st.rerun()

                        except Exception as exc:

                            st.error(
                                f"Erro ao adicionar convidado: {exc}"
                            )

            st.divider()

            st.caption(
                f'Total de funcionários cadastrados: {len(funcionarios)}'
            )

    except Exception as exc:

        st.error(
            f"Não foi possível consultar os cadastros: {exc}"
        )
