# Controle Financeiro

Painel pessoal de controle financeiro, ligado a uma planilha do Google Sheets.
O app é um Web App do **Google Apps Script** (acesso "Somente eu"). A página da raiz deste repositório
só abre esse app em tela cheia e permite instalá-lo como app, com a logo.

## Estrutura

```
index.html              Página-casca (GitHub Pages): abre o app em tela cheia
manifest.webmanifest    Dados do app instalável (nome, cores, ícones)
logo-192.png / logo-512.png / apple-touch-icon.png / logo.svg
apps-script/
  Web.gs                Backend: lê e grava na planilha
  Index.html            Interface do app (roda dentro do Apps Script)
  appsscript.json       Configuração (fuso, acesso "somente eu")
```

## Como usar

1. **Apps Script** (na planilha: Extensões → Apps Script): crie os arquivos `Web` e `Index` com o conteúdo de `apps-script/Web.gs` e `apps-script/Index.html`.
   Implantar → Gerenciar implantações → Editar → Nova versão → Implantar (executar como **Eu**, acesso **Somente eu**).
2. **Página-casca:** no `index.html` da raiz, troque `COLE_AQUI_A_URL_EXEC` pela URL do app (a que termina em `/exec`).
3. **GitHub Pages:** Settings → Pages → Deploy from a branch → `main` e `/ (root)`.

Os dados ficam só na planilha. Quem abrir a página pública vê a tela de login do Google e não entra.
