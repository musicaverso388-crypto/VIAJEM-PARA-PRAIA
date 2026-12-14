import streamlit as st
from supabase import create_client, Client
from datetime import date
from io import BytesIO
import re

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# =====================================================
# CONFIGURAÇÃO DA PÁGINA
# =====================================================

st.set_page_config(
    page_title="Cadastro de Funcionários e Convidados",
    page_icon="📋",
    layout="wide"
)

st.markdown("""
<style>
    .stApp {
        background: #f4f6f9;
    }

    [data-testid="stHeader"] {
        background: transparent;
    }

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
# CONEXÃO SUPABASE
# =====================================================

@st.cache_resource
def conectar_supabase() -> Client:

    try:
        url = st.secrets["SUPABASE_URL"]
        key = st.secrets["SUPABASE_SERVICE_ROLE_KEY"]

    except Exception:
        st.error(
            "Configure SUPABASE_URL e "
            "SUPABASE_SERVICE_ROLE_KEY "
            "em Settings → Secrets no Streamlit Cloud."
        )
        st.stop()

    return create_client(url, key)


supabase = conectar_supabase()


# =====================================================
# FUNÇÕES AUXILIARES
# =====================================================

def somente_numeros(valor):
    return re.sub(r"\D", "", str(valor or ""))


def formatar_nome(valor):
    """Padroniza nomes com a primeira letra de cada palavra maiúscula."""
    return " ".join(
        palavra.capitalize()
        for palavra in str(valor or "").strip().split()
    )


def normalizar_campo_nome(chave):
    st.session_state[chave] = formatar_nome(st.session_state.get(chave, ""))


def formatar_data_br(valor):
    if not valor:
        return ""
    try:
        return date.fromisoformat(str(valor)[:10]).strftime("%d/%m/%Y")
    except (TypeError, ValueError):
        return str(valor)


def validar_cpf(cpf, descricao):

    numeros = somente_numeros(cpf)

    if len(numeros) != 11:
        st.error(
            f"{descricao}: informe os 11 dígitos do CPF."
        )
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

    todos = []
    inicio = 0
    limite = 1000

    while True:

        resposta = (
            supabase.table("convidados")
            .select(
                "funcionario_id, nome, idade, cpf, "
                "grau_parentesco, data_nascimento, created_at"
            )
            .range(inicio, inicio + limite - 1)
            .execute()
        )

        lote = resposta.data or []
        todos.extend(lote)

        if len(lote) < limite:
            break

        inicio += limite

    return todos


# =====================================================
# EXPORTAÇÃO PARA EXCEL
# =====================================================

def gerar_excel(funcionarios):

    wb = Workbook()
    ws = wb.active
    ws.title = "Funcionários e Convidados"

    cabecalhos = [
        "Matrícula",
        "CPF Funcionário",
        "Tempo de Serviço",
        "Nome de Guerra",
        "Função",
        "Nome do Convidado",
        "Idade do Convidado",
        "CPF do Convidado",
        "Grau de Parentesco",
        "Data de Nascimento"
    ]

    ws.append(cabecalhos)

    for celula in ws[1]:

        celula.font = Font(
            bold=True,
            color="FFFFFF"
        )

        celula.fill = PatternFill(
            start_color="172554",
            end_color="172554",
            fill_type="solid"
        )

        celula.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    todos_convidados = buscar_todos_convidados()

    convidados_por_funcionario = {}

    for convidado in todos_convidados:

        funcionario_id = convidado["funcionario_id"]

        convidados_por_funcionario.setdefault(
            funcionario_id, []
        ).append(convidado)

    for funcionario in funcionarios:

        convidados = convidados_por_funcionario.get(
            funcionario["id"], []
        )

        if not convidados:
            convidados = [None]

        for indice_convidado, convidado in enumerate(convidados):

            # Dados do funcionário aparecem somente na primeira linha.
            ws.append([
                funcionario.get("matricula", "") if indice_convidado == 0 else "",
                funcionario.get("cpf", "") if indice_convidado == 0 else "",
                funcionario.get("tempo_servico", "") if indice_convidado == 0 else "",
                funcionario.get("nome_guerra", "") if indice_convidado == 0 else "",
                funcionario.get("funcao", "") if indice_convidado == 0 else "",
                convidado.get("nome", "") if convidado else "",
                convidado.get("idade", "") if convidado else "",
                convidado.get("cpf", "") if convidado else "",
                convidado.get("grau_parentesco", "") if convidado else "",
                formatar_data_br(convidado.get("data_nascimento")) if convidado else ""
            ])

        # Uma linha totalmente vazia separa um funcionário do próximo.
        ws.append([None] * len(cabecalhos))

    # Remove a linha separadora excedente após o último funcionário.
    if funcionarios and ws.max_row > 1:
        ws.delete_rows(ws.max_row)

    larguras = [
        16, 20, 20, 22, 22,
        30, 18, 20, 22, 20
    ]

    for indice, largura in enumerate(larguras, start=1):

        coluna = ws.cell(
            row=1,
            column=indice
        ).column_letter

        ws.column_dimensions[coluna].width = largura

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    arquivo = BytesIO()
    wb.save(arquivo)
    arquivo.seek(0)

    return arquivo.getvalue()


# =====================================================
# ABAS PRINCIPAIS
# =====================================================

aba_cadastro, aba_consulta = st.tabs([
    "➕ Novo cadastro",
    "🔎 Consultar cadastros"
])


# =====================================================
# ABA NOVO CADASTRO - ACESSO LIVRE
# =====================================================

with aba_cadastro:

    st.subheader("Dados do funcionário")

    c1, c2 = st.columns(2)

    with c1:

        matricula = st.text_input(
            "Matrícula do funcionário *",
            key="matricula_func"
        )

        cpf_funcionario = st.text_input(
            "CPF do funcionário *",
            max_chars=14,
            placeholder="000.000.000-00",
            key="cpf_func"
        )

        tempo_servico = st.text_input(
            "Tempo de serviço *",
            placeholder="Ex.: 2 anos e 6 meses",
            key="tempo_func"
        )

    with c2:

        nome_guerra = st.text_input(
            "Nome de guerra *",
            key="nome_guerra_func",
            on_change=normalizar_campo_nome,
            args=("nome_guerra_func",)
        )

        funcao = st.text_input(
            "Função *",
            key="funcao_func"
        )

    st.divider()

    st.subheader("Convidados")

    st.caption(
        "O cadastro de convidados é opcional. "
        "Você pode adicionar um ou vários convidados."
    )

    if "quantidade_convidados" not in st.session_state:
        st.session_state.quantidade_convidados = 1

    dados_convidados = []

    for i in range(st.session_state.quantidade_convidados):

        with st.expander(
            f"👤 Convidado {i + 1}",
            expanded=True
        ):

            incluir = st.checkbox(
                "Cadastrar este convidado",
                key=f"incluir_convidado_{i}"
            )

            if incluir:

                g1, g2 = st.columns(2)

                with g1:

                    nome_convidado = st.text_input(
                        "Nome do convidado *",
                        key=f"nome_convidado_{i}",
                        on_change=normalizar_campo_nome,
                        args=(f"nome_convidado_{i}",)
                    )

                    idade_convidado = st.number_input(
                        "Idade *",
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

                    parentesco = st.selectbox(
                        "Grau de parentesco *",
                        ["Esposa", "Marido", "Filho", "Mãe", "Pai"],
                        index=None,
                        placeholder="Selecione o parentesco",
                        key=f"parentesco_convidado_{i}"
                    )

                    nascimento = st.date_input(
                        "Data de nascimento *",
                        value=date.today(),
                        min_value=date(1900, 1, 1),
                        max_value=date.today(),
                        format="DD/MM/YYYY",
                        key=f"nascimento_convidado_{i}"
                    )

                dados_convidados.append({
                    "nome": nome_convidado.strip(),
                    "idade": int(idade_convidado),
                    "cpf": cpf_convidado.strip(),
                    "parentesco": str(parentesco or "").strip(),
                    "nascimento": nascimento
                })

    col_add, col_info = st.columns([1, 3])

    with col_add:

        if st.button(
            "➕ Adicionar outro convidado",
            use_container_width=True
        ):

            st.session_state.quantidade_convidados += 1
            st.rerun()

    with col_info:

        st.caption(
            f"Quantidade de blocos de convidados: "
            f"{st.session_state.quantidade_convidados}"
        )

    st.divider()

    salvar = st.button(
        "💾 Salvar cadastro",
        type="primary",
        use_container_width=True
    )

    if salvar:

        campos_funcionario_ok = all([
            matricula.strip(),
            cpf_funcionario.strip(),
            tempo_servico.strip(),
            nome_guerra.strip(),
            funcao.strip()
        ])

        if not campos_funcionario_ok:

            st.error(
                "Preencha todos os campos obrigatórios do funcionário."
            )

        elif not validar_cpf(
            cpf_funcionario,
            "CPF do funcionário"
        ):

            pass

        else:

            convidados_validos = True

            for i, convidado in enumerate(
                dados_convidados,
                start=1
            ):

                if not all([
                    convidado["nome"],
                    convidado["cpf"],
                    convidado["parentesco"],
                    convidado["nascimento"]
                ]):

                    st.error(
                        f"Preencha todos os campos do Convidado {i}."
                    )

                    convidados_validos = False
                    break

                if not validar_cpf(
                    convidado["cpf"],
                    f"CPF do Convidado {i}"
                ):

                    convidados_validos = False
                    break

            if convidados_validos:

                try:

                    funcionario = {
                        "matricula": matricula.strip(),
                        "cpf": somente_numeros(cpf_funcionario),
                        "tempo_servico": tempo_servico.strip(),
                        "nome_guerra": formatar_nome(nome_guerra),
                        "funcao": funcao.strip()
                    }

                    insercao = (
                        supabase.table("funcionarios")
                        .insert(funcionario)
                        .execute()
                    )

                    funcionario_criado = insercao.data[0]

                    registros_convidados = []

                    for convidado in dados_convidados:

                        registros_convidados.append({
                            "funcionario_id": funcionario_criado["id"],
                            "nome": formatar_nome(convidado["nome"]),
                            "idade": convidado["idade"],
                            "cpf": somente_numeros(convidado["cpf"]),
                            "grau_parentesco": convidado["parentesco"],
                            "data_nascimento": convidado["nascimento"].isoformat()
                        })

                    if registros_convidados:

                        (
                            supabase.table("convidados")
                            .insert(registros_convidados)
                            .execute()
                        )

                    st.success(
                        "Funcionário cadastrado com sucesso!"
                    )

                    if registros_convidados:

                        st.success(
                            f"{len(registros_convidados)} "
                            "convidado(s) cadastrado(s) com sucesso."
                        )

                    for chave in [
                        "matricula_func",
                        "cpf_func",
                        "tempo_func",
                        "nome_guerra_func",
                        "funcao_func"
                    ]:

                        st.session_state.pop(chave, None)

                    for i in range(
                        st.session_state.quantidade_convidados
                    ):

                        for prefixo in [
                            "incluir_convidado",
                            "nome_convidado",
                            "idade_convidado",
                            "cpf_convidado",
                            "parentesco_convidado",
                            "nascimento_convidado"
                        ]:

                            st.session_state.pop(
                                f"{prefixo}_{i}",
                                None
                            )

                    st.session_state.quantidade_convidados = 1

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
                            "Não foi possível salvar o cadastro. "
                            f"Detalhe: {mensagem}"
                        )


# =====================================================
# ABA CONSULTA - ACESSO SOMENTE ADMINISTRADOR
# =====================================================

with aba_consulta:

    if not st.session_state.get(
        "administrador_autorizado",
        False
    ):

        st.warning(
            "🔒 Somente o administrador pode acessar esta área."
        )

        try:

            senha_configurada = st.secrets["APP_PASSWORD"]

        except Exception:

            st.error(
                "Configure APP_PASSWORD em Settings → Secrets "
                "no Streamlit Cloud."
            )

            st.stop()

        with st.form("login_administrador"):

            senha_digitada = st.text_input(
                "Senha do administrador",
                type="password"
            )

            acessar = st.form_submit_button(
                "Acessar consulta",
                type="primary",
                use_container_width=True
            )

        if acessar:

            if senha_digitada == senha_configurada:

                st.session_state[
                    "administrador_autorizado"
                ] = True

                st.rerun()

            else:

                st.error("Senha incorreta.")

    else:

        # ---------------------------------------------
        # ÁREA AUTORIZADA DO ADMINISTRADOR
        # ---------------------------------------------

        topo1, topo2 = st.columns([4, 1])

        with topo1:

            st.success(
                "Acesso autorizado. Área administrativa."
            )

        with topo2:

            if st.button(
                "🔒 Sair",
                use_container_width=True
            ):

                st.session_state[
                    "administrador_autorizado"
                ] = False

                st.rerun()

        st.subheader("Funcionários cadastrados")

        try:

            funcionarios = buscar_funcionarios()

            if not funcionarios:

                st.info(
                    "Ainda não há funcionários cadastrados."
                )

            else:

                # -------------------------------------
                # EXPORTAÇÃO EXCEL
                # -------------------------------------

                st.divider()

                st.subheader("📊 Exportação de dados")

                st.caption(
                    "Exporte todos os funcionários e convidados "
                    "em uma planilha Excel."
                )

                arquivo_excel = gerar_excel(funcionarios)

                st.download_button(
                    label="📥 Exportar todos os cadastros para Excel",
                    data=arquivo_excel,
                    file_name="funcionarios_e_convidados.xlsx",
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    type="primary",
                    use_container_width=True
                )

                st.divider()

                # -------------------------------------
                # SELEÇÃO DO FUNCIONÁRIO
                # -------------------------------------

                opcoes = {
                    (
                        f'{f["matricula"]} — '
                        f'{f["nome_guerra"]} ({f["funcao"]})'
                    ): f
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

                st.write(
                    f'**CPF:** {funcionario["cpf"]}'
                )

                st.write(
                    f'**Tempo de serviço:** '
                    f'{funcionario["tempo_servico"]}'
                )

                st.divider()

                # -------------------------------------
                # CONVIDADOS VINCULADOS
                # -------------------------------------

                st.markdown("**Convidados vinculados**")

                convidados = buscar_convidados(
                    funcionario["id"]
                )

                if convidados:

                    for i, convidado in enumerate(
                        convidados,
                        start=1
                    ):

                        with st.container(border=True):

                            x, y = st.columns(2)

                            x.write(
                                f'**Convidado {i}: '
                                f'{convidado.get("nome", "")}**'
                            )

                            x.write(
                                f'Idade: {convidado["idade"]}'
                            )

                            x.write(
                                f'CPF: {convidado["cpf"]}'
                            )

                            y.write(
                                f'Parentesco: '
                                f'{convidado["grau_parentesco"]}'
                            )

                            y.write(
                                f'Data de nascimento: '
                                f'{formatar_data_br(convidado["data_nascimento"])}'
                            )

                else:

                    st.info(
                        "Este funcionário ainda não possui "
                        "convidado cadastrado."
                    )

                # -------------------------------------
                # ADICIONAR OUTRO CONVIDADO
                # -------------------------------------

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
                                "Idade *",
                                min_value=0,
                                max_value=120,
                                value=18,
                                step=1
                            )

                            novo_cpf = st.text_input(
                                "CPF do convidado *",
                                max_chars=14,
                                placeholder="000.000.000-00"
                            )

                        with d2:

                            novo_parentesco = st.selectbox(
                                "Grau de parentesco *",
                                ["Esposa", "Marido", "Filho", "Mãe", "Pai"],
                                index=None,
                                placeholder="Selecione o parentesco"
                            )

                            novo_nascimento = st.date_input(
                                "Data de nascimento *",
                                value=date.today(),
                                min_value=date(1900, 1, 1),
                                max_value=date.today(),
                                format="DD/MM/YYYY",
                                key="novo_nascimento"
                            )

                        adicionar = st.form_submit_button(
                            "Adicionar convidado",
                            type="primary",
                            use_container_width=True
                        )

                    if adicionar:

                        campos_ok = all([
                            novo_nome.strip(),
                            novo_cpf.strip(),
                            str(novo_parentesco or "").strip(),
                            novo_nascimento
                        ])

                        if not campos_ok:

                            st.error(
                                "Preencha todos os campos do convidado."
                            )

                        elif validar_cpf(
                            novo_cpf,
                            "CPF do convidado"
                        ):

                            try:

                                novo_registro = {
                                    "funcionario_id": funcionario["id"],
                                    "nome": formatar_nome(novo_nome),
                                    "idade": int(nova_idade),
                                    "cpf": somente_numeros(novo_cpf),
                                    "grau_parentesco": str(novo_parentesco or "").strip(),
                                    "data_nascimento": novo_nascimento.isoformat()
                                }

                                (
                                    supabase.table("convidados")
                                    .insert(novo_registro)
                                    .execute()
                                )

                                st.success(
                                    "Convidado adicionado com sucesso!"
                                )

                                st.rerun()

                            except Exception as exc:

                                st.error(
                                    "Não foi possível adicionar o convidado: "
                                    f"{exc}"
                                )

        except Exception as exc:

            st.error(
                "Não foi possível consultar os cadastros. "
                f"Detalhe: {exc}"
            )
