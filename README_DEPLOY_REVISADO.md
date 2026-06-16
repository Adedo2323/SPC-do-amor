# SPC do Amor — publicar com login + Supabase

Esta versão usa:

- React/Vite para o app.
- Supabase para login por e-mail/senha e banco de dados.
- Cloudflare Pages ou Vercel para publicar.

## Arquivos importantes

- `src/SPC_App.jsx`: app principal.
- `src/supabase.js`: conexão com Supabase.
- `src/db.js`: camada que salva, busca, limpa e escuta alterações do banco.
- `schema.sql`: script para criar as tabelas no Supabase.
- `.env.example`: modelo das variáveis de ambiente.

## Passo 1 — criar o banco no Supabase

1. Acesse o Supabase e crie um projeto.
2. Vá em **SQL Editor**.
3. Abra o arquivo `schema.sql`, copie tudo e clique em **Run**.
4. Vá em **Authentication > Users**.
5. Crie os usuários: você, sua mãe e seu sócio.
6. Em **Authentication > Providers > Email**, deixe Email ligado. No começo, pode desligar confirmação de e-mail para facilitar os testes.
7. Vá em **Settings > API** e copie:
   - Project URL
   - anon public key

## Passo 2 — rodar local

1. Renomeie `.env.example` para `.env`.
2. Coloque suas chaves:

```env
VITE_SUPABASE_URL=https://SEU-PROJETO.supabase.co
VITE_SUPABASE_ANON_KEY=sua-anon-public-key-aqui
```

3. Instale e rode:

```bash
npm install
npm run dev
```

4. Abra o link local e faça login com um usuário criado no Supabase.

## Passo 3 — importar o backup antigo

1. Entre no app publicado/local.
2. Vá em **Dados**.
3. Clique em **Importar backup JSON**.
4. Escolha o backup que você baixou da versão anterior.
5. Os dados serão enviados para o Supabase.

Depois disso, você e seu sócio, cada um no seu computador, verão a mesma base.

## Passo 4 — publicar

### Opção Cloudflare Pages

1. Crie um repositório no GitHub e suba esta pasta.
2. No Cloudflare, vá em **Workers & Pages > Create > Pages > Connect to Git**.
3. Escolha o repositório.
4. Build settings:
   - Framework preset: `Vite`
   - Build command: `npm run build`
   - Build output directory: `dist`
5. Em Environment variables, adicione:
   - `VITE_SUPABASE_URL`
   - `VITE_SUPABASE_ANON_KEY`
6. Clique em deploy.

### Opção Vercel

1. Suba esta pasta no GitHub.
2. Importe o repositório na Vercel.
3. Framework: Vite.
4. Build command: `npm run build`.
5. Output directory: `dist`.
6. Adicione as mesmas variáveis de ambiente.
7. Faça deploy.

## Checklist de teste antes de usar em produção

- Login funciona.
- Criar detetive funciona.
- Criar operação funciona.
- Designar detetive nos dias funciona.
- Marcar entrada/restante recebido funciona.
- Marcar repasse funciona.
- Baixar backup JSON funciona.
- Exportar Excel funciona.
- Abrir em dois navegadores/PCs e ver se atualiza para os dois.

## Observação importante

Por enquanto todos os usuários logados têm acesso total. A Bia/equipamentos fica para uma fase 2 com permissões por papel.
