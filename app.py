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
        background: linear-gradient(180deg, #e7f8f7 0%, #f8f4e8 48%, #fffaf0 100%);
        color: #163b46;
    }
    [data-testid="stHeader"] { background: rgba(231, 248, 247, .75); }
    [data-testid="stSidebar"] { background: linear-gradient(180deg, #d8f1ed, #f5ead2); }
    .main-title {
        font-size: 2rem;
        font-weight: 850;
        color: #07566a;
        letter-spacing: -.5px;
    }
    .sub-title { color: #52727a; margin-top: -7px; margin-bottom: 18px; }
    .hero-strip {
        background: linear-gradient(105deg, #087e8b, #20a6a1 58%, #f0a66b);
        color: white;
        padding: 17px 22px;
        border-radius: 16px;
        margin: 12px 0 22px 0;
        box-shadow: 0 7px 18px rgba(7, 86, 106, .13);
    }
    .hero-strip strong { font-size: 1.08rem; }
    div[data-testid="stForm"] {
        background: rgba(255,255,255,.92);
        padding: 22px;
        border-radius: 15px;
        border: 1px solid #d7e9e5;
        box-shadow: 0 4px 14px rgba(24, 76, 80, .05);
    }
    div[data-testid="stExpander"] {
        background: rgba(255,255,255,.88);
        border-radius: 13px;
        border: 1px solid #d7e9e5;
    }
    div[data-testid="stVerticalBlockBorderWrapper"] {
        border-color: #d4e8e3 !important;
        border-radius: 14px !important;
        background: rgba(255,255,255,.72);
    }
    .stButton > button, .stDownloadButton > button {
        border-radius: 10px;
        font-weight: 650;
        border-color: #0b8290;
    }
    .stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
        background: linear-gradient(90deg, #087e8b, #159e9a);
        border: 0;
    }
    h1, h2, h3 { color: #07566a; }
    [data-testid="stMetric"] {
        background: rgba(255,255,255,.82);
        border: 1px solid #d7e9e5;
        padding: 12px;
        border-radius: 13px;
    }
</style>
""", unsafe_allow_html=True)

st.markdown(
    '<div class="main-title">🌴 Cadastro de Funcionários e Convidados</div>',
    unsafe_allow_html=True
)
st.markdown(
    '<div class="sub-title">Organização dos cadastros para sua viagem à praia.</div>',
    unsafe_allow_html=True
)
st.markdown(
    '<div class="hero-strip"><strong>☀️ Planeje, organize e aproveite!</strong><br>'
    'Mantenha os dados dos funcionários e convidados reunidos em um só lugar.</div>',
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

                # -------------------------------------
                # EDITAR OU EXCLUIR FUNCIONÁRIO
                # -------------------------------------
                with st.expander("✏️ Editar dados do funcionário"):
                    with st.form(f"editar_funcionario_{funcionario['id']}"):
                        ed1, ed2 = st.columns(2)
                        with ed1:
                            edit_matricula = st.text_input(
                                "Matrícula *", value=str(funcionario.get("matricula", "")),
                                key=f"edit_mat_{funcionario['id']}"
                            )
                            edit_cpf = st.text_input(
                                "CPF do funcionário *", value=str(funcionario.get("cpf", "")),
                                key=f"edit_cpf_{funcionario['id']}"
                            )
                            edit_tempo = st.text_input(
                                "Tempo de serviço *", value=str(funcionario.get("tempo_servico", "")),
                                key=f"edit_tempo_{funcionario['id']}"
                            )
                        with ed2:
                            edit_nome = st.text_input(
                                "Nome de guerra *", value=str(funcionario.get("nome_guerra", "")),
                                key=f"edit_nome_{funcionario['id']}"
                            )
                            edit_funcao = st.text_input(
                                "Função *", value=str(funcionario.get("funcao", "")),
                                key=f"edit_funcao_{funcionario['id']}"
                            )
                        salvar_edicao_funcionario = st.form_submit_button(
                            "💾 Salvar alterações", type="primary", use_container_width=True
                        )
                    if salvar_edicao_funcionario:
                        if not all([edit_matricula.strip(), edit_cpf.strip(), edit_tempo.strip(), edit_nome.strip(), edit_funcao.strip()]):
                            st.error("Preencha todos os campos do funcionário.")
                        elif validar_cpf(edit_cpf, "CPF do funcionário"):
                            try:
                                supabase.table("funcionarios").update({
                                    "matricula": edit_matricula.strip(),
                                    "cpf": somente_numeros(edit_cpf),
                                    "tempo_servico": edit_tempo.strip(),
                                    "nome_guerra": formatar_nome(edit_nome),
                                    "funcao": edit_funcao.strip()
                                }).eq("id", funcionario["id"]).execute()
                                st.success("Dados do funcionário atualizados.")
                                st.rerun()
                            except Exception as exc:
                                st.error(f"Não foi possível editar o funcionário: {exc}")

                if st.button(
                    "🗑️ Excluir funcionário e todos os convidados",
                    key=f"pedir_exclusao_func_{funcionario['id']}",
                    use_container_width=True
                ):
                    st.session_state["confirmar_exclusao_funcionario_id"] = funcionario["id"]

                if st.session_state.get("confirmar_exclusao_funcionario_id") == funcionario["id"]:
                    st.warning("Atenção: esta ação excluirá o funcionário e todos os convidados vinculados. Não poderá ser desfeita.")
                    conf1, conf2 = st.columns(2)
                    if conf1.button("Confirmar exclusão", type="primary", key=f"confirmar_func_{funcionario['id']}"):
                        try:
                            supabase.table("convidados").delete().eq("funcionario_id", funcionario["id"]).execute()
                            supabase.table("funcionarios").delete().eq("id", funcionario["id"]).execute()
                            st.session_state.pop("confirmar_exclusao_funcionario_id", None)
                            st.success("Funcionário e convidados excluídos.")
                            st.rerun()
                        except Exception as exc:
                            st.error(f"Não foi possível excluir o funcionário: {exc}")
                    if conf2.button("Cancelar", key=f"cancelar_func_{funcionario['id']}"):
                        st.session_state.pop("confirmar_exclusao_funcionario_id", None)
                        st.rerun()

                st.divider()

                # -------------------------------------
                # CONVIDADOS VINCULADOS
                # -------------------------------------

                st.markdown("**Convidados vinculados**")

                convidados = buscar_convidados(
                    funcionario["id"]
                )

                if convidados:

                    for i, convidado in enumerate(convidados, start=1):

                        with st.container(border=True):
                            x, y = st.columns(2)
                            x.write(f'**Convidado {i}: {convidado.get("nome", "")}**')
                            x.write(f'Idade: {convidado.get("idade", "")}')
                            x.write(f'CPF: {convidado.get("cpf", "")}')
                            y.write(f'Parentesco: {convidado.get("grau_parentesco", "")}')
                            y.write(f'Data de nascimento: {formatar_data_br(convidado.get("data_nascimento"))}')

                            convidado_id = convidado["id"]
                            with st.expander(f"✏️ Editar convidado {i}"):
                                parentescos = ["Esposa", "Marido", "Filho", "Mãe", "Pai"]
                                parentesco_atual = convidado.get("grau_parentesco")
                                indice_parentesco = parentescos.index(parentesco_atual) if parentesco_atual in parentescos else None
                                try:
                                    nascimento_atual = date.fromisoformat(str(convidado.get("data_nascimento"))[:10])
                                except (TypeError, ValueError):
                                    nascimento_atual = date.today()

                                with st.form(f"editar_convidado_{convidado_id}"):
                                    gc1, gc2 = st.columns(2)
                                    with gc1:
                                        edit_convidado_nome = st.text_input(
                                            "Nome do convidado *", value=str(convidado.get("nome", "")),
                                            key=f"edit_guest_nome_{convidado_id}"
                                        )
                                        edit_convidado_idade = st.number_input(
                                            "Idade *", min_value=0, max_value=120,
                                            value=int(convidado.get("idade") or 0), step=1,
                                            key=f"edit_guest_idade_{convidado_id}"
                                        )
                                        edit_convidado_cpf = st.text_input(
                                            "CPF do convidado *", value=str(convidado.get("cpf", "")),
                                            key=f"edit_guest_cpf_{convidado_id}"
                                        )
                                    with gc2:
                                        edit_convidado_parentesco = st.selectbox(
                                            "Grau de parentesco *", parentescos,
                                            index=indice_parentesco,
                                            placeholder="Selecione o parentesco",
                                            key=f"edit_guest_parentesco_{convidado_id}"
                                        )
                                        edit_convidado_nascimento = st.date_input(
                                            "Data de nascimento *", value=nascimento_atual,
                                            min_value=date(1900, 1, 1), max_value=date.today(),
                                            format="DD/MM/YYYY",
                                            key=f"edit_guest_nascimento_{convidado_id}"
                                        )
                                    salvar_edicao_convidado = st.form_submit_button(
                                        "💾 Salvar alterações do convidado", type="primary",
                                        use_container_width=True
                                    )

                                if salvar_edicao_convidado:
                                    if not all([edit_convidado_nome.strip(), edit_convidado_cpf.strip(), str(edit_convidado_parentesco or "").strip()]):
                                        st.error("Preencha todos os campos do convidado.")
                                    elif validar_cpf(edit_convidado_cpf, "CPF do convidado"):
                                        try:
                                            supabase.table("convidados").update({
                                                "nome": formatar_nome(edit_convidado_nome),
                                                "idade": int(edit_convidado_idade),
                                                "cpf": somente_numeros(edit_convidado_cpf),
                                                "grau_parentesco": str(edit_convidado_parentesco or "").strip(),
                                                "data_nascimento": edit_convidado_nascimento.isoformat()
                                            }).eq("id", convidado_id).execute()
                                            st.success("Convidado atualizado com sucesso.")
                                            st.rerun()
                                        except Exception as exc:
                                            st.error(f"Não foi possível editar o convidado: {exc}")

                            if st.button("🗑️ Excluir convidado", key=f"pedir_exclusao_guest_{convidado_id}"):
                                st.session_state["confirmar_exclusao_convidado_id"] = convidado_id

                            if st.session_state.get("confirmar_exclusao_convidado_id") == convidado_id:
                                st.warning("Confirma a exclusão deste convidado? Esta ação não poderá ser desfeita.")
                                cg1, cg2 = st.columns(2)
                                if cg1.button("Confirmar", type="primary", key=f"confirmar_guest_{convidado_id}"):
                                    try:
                                        supabase.table("convidados").delete().eq("id", convidado_id).execute()
                                        st.session_state.pop("confirmar_exclusao_convidado_id", None)
                                        st.success("Convidado excluído.")
                                        st.rerun()
                                    except Exception as exc:
                                        st.error(f"Não foi possível excluir o convidado: {exc}")
                                if cg2.button("Cancelar", key=f"cancelar_guest_{convidado_id}"):
                                    st.session_state.pop("confirmar_exclusao_convidado_id", None)
                                    st.rerun()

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
