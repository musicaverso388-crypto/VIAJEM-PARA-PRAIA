-- Execute este script no Supabase: SQL Editor → New query → Run.
-- Cria somente tabelas novas deste projeto. Não altera tabelas de outros projetos.

create extension if not exists pgcrypto;

create table if not exists public.funcionarios (
    id uuid primary key default gen_random_uuid(),
    matricula text not null unique,
    cpf text not null unique,
    tempo_servico text not null,
    nome_guerra text not null,
    funcao text not null,
    created_at timestamptz not null default now(),
    constraint funcionarios_cpf_11_digitos check (cpf ~ '^[0-9]{11}$')
);

create table if not exists public.convidados (
    id uuid primary key default gen_random_uuid(),
    funcionario_id uuid not null references public.funcionarios(id) on delete cascade,
    idade integer not null check (idade between 0 and 120),
    cpf text not null,
    grau_parentesco text not null,
    data_nascimento date not null,
    created_at timestamptz not null default now(),
    constraint convidados_cpf_11_digitos check (cpf ~ '^[0-9]{11}$')
);

create index if not exists idx_convidados_funcionario_id
    on public.convidados(funcionario_id);

-- RLS fica ativado. A aplicação usa a chave service_role somente no servidor
-- Streamlit (Secrets), que não deve ser colocada no código nem compartilhada.
alter table public.funcionarios enable row level security;
alter table public.convidados enable row level security;

-- Não crie políticas para anon/authenticated: a aplicação usa service_role.
-- A service_role ignora RLS. Mantenha essa chave exclusivamente em Streamlit Secrets.
