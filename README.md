# OrgEduc — Gestão de Redes

Site em Flask + PostgreSQL (Neon) para inventário de cabeamento: salas, pontos de rede, patch panels, switches, máquinas,
testes de certificação PASS/FAIL, etiquetas, topologia e relatórios. Tema claro/escuro, login por e-mail e senha,
perfis **administrador** (cria/edita/exclui, gerencia usuários) e **usuário comum** (somente consulta).

## Rodar no seu computador (sem banco externo)
```
py -m pip install flask openpyxl
py app.py
```
Abra http://127.0.0.1:5001 — sem `DATABASE_URL` o site usa um arquivo SQLite local (`orgeduc_v3.db`).
A primeira conta criada vira administradora.

## Banco no Neon
1. Em https://neon.tech crie um projeto e copie a **connection string** (use a versão *pooled*; termina em `?sslmode=require`).
2. Defina a variável de ambiente `DATABASE_URL` com essa string. As tabelas são criadas sozinhas na primeira execução.

## Publicar no Render (link https)
1. Suba esta pasta para um repositório no GitHub (o `.gitignore` já ignora o banco local).
2. No Render: *New → Web Service* → escolha o repositório.
   - Build: `pip install -r requirements.txt`
   - Start: `gunicorn app:app`
3. Em *Environment* adicione:
   - `DATABASE_URL` = string do Neon
   - `SECRET_KEY` = um texto longo e aleatório
   - (opcional) `ADMIN_EMAIL`, `ADMIN_PASSWORD`, `ADMIN_NOME` = cria o administrador automaticamente se ainda não houver usuários
4. Depois de publicado, entre com a conta de administrador e, em **Configurações › Usuários**, promova o professor a administrador.

Nunca coloque a `DATABASE_URL`, senhas ou a `SECRET_KEY` dentro do código ou do GitHub.
