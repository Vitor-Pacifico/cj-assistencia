# CJ Assistência

Registro de serviços (máquina de lavar e geladeira). React + Vite + Firebase, plano gratuito.

Proprietário e responsável pelo projeto: Vitor.

## 1. Firebase (console.firebase.google.com)
1. Criar um projeto (pode desativar o Google Analytics).
2. **Authentication > Sign-in method**: ativar **E-mail/senha**.
3. **Authentication > Users > Add user**: criar o login do seu pai (e-mail e senha). Não há tela de cadastro no site de propósito: só quem você criar aqui entra.
4. **Firestore Database > Criar banco de dados** (modo produção, região `southamerica-east1`).
5. **Firestore > Regras**: colar o conteúdo de `firestore.rules` e publicar.
6. **Configurações do projeto > Seus aplicativos > Web (</>)**: registrar o app e copiar a configuração.

## 2. Rodar no VS Code
```bash
npm install
cp .env.example .env   # preencha com os dados do passo 6
npm run dev
```

## 3. Publicar na Vercel
1. Subir a pasta para um repositório no GitHub (o `.env` não vai junto, está no `.gitignore`).
2. Vercel > **Add New Project** > importar o repositório (Vite é detectado sozinho).
3. Em **Environment Variables**, cadastrar as 4 variáveis `VITE_FIREBASE_*` do `.env`.
4. Deploy. Depois, em **Firebase > Authentication > Settings > Authorized domains**, adicionar o domínio da Vercel (ex.: `cj-assistencia.vercel.app`).

## Relatórios
- **Baixar relatório (TXT)** exporta os serviços que correspondem aos filtros de mês e busca.
- O seletor **Layout dos arquivos PDF e Excel** controla o layout dos relatórios e das ordens individuais:
  - Para o relatório geral, **Celular** usa Excel vertical e PDF A5 em blocos; **Computador** usa Excel tabular e PDF A4 horizontal.
  - Para ordens individuais, **Celular** usa formatos verticais; **Computador** usa um formulário Excel e PDF A4 retrato.
- O relatório geral inclui os serviços filtrados pelo mês e pela busca.
- Cada serviço na lista também tem ações **Ordem PDF** e **Ordem Excel**, que baixam somente a ordem daquele cliente. Elas usam o layout selecionado e incluem os dados do cliente, aparelho, serviço, data, valor e espaços para assinatura.
- **Compartilhar PDF** tenta abrir o menu nativo de compartilhamento do aparelho. Se o navegador não aceitar compartilhar arquivos, baixa o PDF e informa que ele pode ser compartilhado pelo gerenciador de arquivos.

No cabeçalho do site, a logo fica alinhada à esquerda e é dimensionada para telas menores.

## Dica para o celular
Abrir o site no Chrome > menu ⋮ > **Adicionar à tela inicial**.
