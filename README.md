# Cadastro de Funcionários e Convidados

Aplicação independente feita com Streamlit + Supabase.

## Arquivos
- `app.py`: aplicação.
- `requirements.txt`: dependências.
- `supabase.sql`: criação das tabelas `funcionarios` e `convidados`.
- `.streamlit/secrets.toml.example`: modelo de configuração.

## 1. Criar o banco
1. Crie um projeto novo no Supabase (não use o projeto do Financeiro Pro nem o de Coletores).
2. Abra **SQL Editor**.
3. Cole o conteúdo de `supabase.sql` e clique em **Run**.

## 2. Configurar o Streamlit
Em Streamlit Cloud → app → **Settings → Secrets**, configure:

```toml
APP_PASSWORD = "CRIE_UMA_SENHA_FORTE_PARA_ACESSAR_O_APP"
SUPABASE_URL = "https://SEU-PROJETO.supabase.co"
SUPABASE_SERVICE_ROLE_KEY = "SUA_CHAVE_SECRET_DO_SUPABASE"
```

Use a chave `service_role`/`secret` somente nos Secrets do servidor. Nunca coloque essa chave no `app.py`, GitHub público, navegador ou envie em conversas.

## 3. Publicar
Envie `app.py`, `requirements.txt` e a pasta `.streamlit` (o arquivo de exemplo pode ser renomeado para `secrets.toml` apenas localmente; não publique secrets) para um repositório GitHub e conecte o repositório ao Streamlit Cloud.

## Observações
- O app solicita uma senha compartilhada definida em `APP_PASSWORD`. Compartilhe o endereço e a senha somente com pessoas autorizadas.
- A matrícula e o CPF do funcionário são únicos.
- Um funcionário pode ter vários convidados.
- O bloco de convidado no cadastro inicial é opcional e fica recolhido até ser aberto.
- É possível adicionar outros convidados na aba de consulta.
- A idade é registrada conforme informada no cadastro.
- O sistema não oferece login por usuário nesta primeira versão. Proteja o acesso ao app no Streamlit Cloud e mantenha a chave secreta fora do GitHub.
