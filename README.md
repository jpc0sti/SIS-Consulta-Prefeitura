# Automação SIS RI e PREF

Consulta automática de processos no portal Atende.net (Prefeitura de São Bento do Sul).
Lê os processos da planilha `dados/SIS RI e PREF.xlsx` (aba **Prefeitura**, a partir da linha 3),
consulta cada um no site e grava de volta na planilha:

- Coluna **G**: data do último andamento
- Coluna **I**: observação do último andamento

## Pré-requisitos

- **Windows**
- **Node.js 18+** — https://nodejs.org (instalar a versão LTS)
- **Google Chrome** instalado no caminho padrão:
  `C:\Program Files\Google\Chrome\Application\chrome.exe`
  (se estiver em outro lugar, ajuste `executablePath` em `src/stealth_config.js`)

## Instalação (primeira vez)

1. Baixar o projeto:
   ```
   git clone <URL-DO-REPOSITORIO>
   cd projeto-automação
   ```
2. Instalar as dependências:
   ```
   npm install
   ```
3. Colocar a planilha **`SIS RI e PREF.xlsx`** dentro da pasta `dados\`
   (a planilha não vem no Git — cada máquina usa a sua).

## Uso no dia a dia

1. Abrir `dados\SIS RI e PREF.xlsx`, preencher/atualizar os processos.
2. **Salvar (Ctrl+S) e fechar o Excel.**
3. Dar duplo clique em **`dados\ATUALIZAR PROCESSOS.bat`**.
   - Se o Excel ainda estiver aberto, ele avisa e para — feche e rode de novo.
   - O Chrome abre sozinho e faz as consultas.
4. Ao terminar, conferir a planilha (colunas G e I preenchidas).

Alternativa pela linha de comando, na raiz do projeto:
```
npm start
```

## O que NÃO vai para o Git

- `node_modules/` — recriado com `npm install`
- `dados_sessao/` — perfil/cache do Chrome
- `dados/*.xlsx` — as planilhas de dados

## Estrutura

```
src/index.js            Fluxo principal da automação
src/stealth_config.js   Configuração do navegador (Puppeteer + stealth)
dados/                  Planilha de entrada/saída + atalho .bat
```
