# WordSpLash 1.0

Editor de texto responsivo em HTML, CSS e JavaScript, preparado para navegadores móveis e WebView Android.

## Executar

Requer Node.js 20 ou superior.

```bash
npm install
npm run dev
```

Para validar o bundle de produção: `npm run build`. Gere os arquivos estáticos na pasta `dist/` com `npm run build`.

O workflow `.github/workflows/deploy-pages.yml` publica a aplicação no GitHub Pages ao atualizar `main`. **Antes do primeiro deploy, habilite Pages uma vez** em `Settings → Pages → Build and deployment → Source: GitHub Actions` (a autorização GitHub disponível nesta sessão não permite alterar essa configuração administrativa). Em seguida, execute `Deploy WordSpLash to GitHub Pages` em `Actions → Run workflow`. Após o workflow concluir com sucesso, acesse `https://lleonardo553.github.io/WORDSPLASH-/`. O repositório de código (`github.com/lleonardo553/WORDSPLASH-`) não é, por si só, a interface executável do app.

## Manuais em TXT

Os cinco manuais de uso são distribuídos como arquivos na página de [Releases](https://github.com/lleonardo553/WORDSPLASH-/releases/tag/manuals-v1.0), separados do código-fonte do editor. Abra o release “Manuais WordSpLash 1.0” e baixe os arquivos `.txt` na seção **Assets**.

## Modelos de documento

Na tela inicial há modelos de carta, currículo, ata de reunião e trabalho escolar. As frases em cinza são instruções editáveis para orientar o preenchimento; enquanto permanecerem intactas, não aparecem em DOCX, HTML, texto ou impressão/PDF. Ao alterar uma frase, ela passa a ser conteúdo normal e é mantida na exportação. Deixe os campos em branco se não for usá-los.

## Tutorial rápido

1. Na tela inicial, toque em **Novo documento** ou **Abrir arquivo**. A lista **Recentes** permite abrir, renomear, duplicar e excluir arquivos locais.
2. Toque na folha branca para escrever. Selecione um trecho e use a barra superior para mudar fonte, tamanho, estilo, alinhamento, listas e cores. No celular, deslize a barra horizontalmente para encontrar mais ferramentas.
3. Use ☺ e Ω para emoji e símbolos; ▦ para tabela; ▧ para imagem; ↵ para quebra de página; e a lupa para localizar/substituir.
4. As alterações são salvas automaticamente no dispositivo. O ponto ao lado do status fica laranja enquanto há alterações pendentes. `Ctrl+S` salva manualmente; voltar à tela inicial também salva.
5. No menu `•••`, exporte DOCX/HTML/texto ou abra a impressão/PDF do navegador. DOC legado não é suportado.
6. `?` abre o tutorial dentro do app. Atalhos: `Ctrl+B/I/U`, `Ctrl+Z/Y`, `Ctrl+F`, `Ctrl+S` e `Ctrl+P`.

## Funcionalidades implementadas

- Biblioteca local de documentos em IndexedDB: criar, abrir, renomear, duplicar e excluir; salvamento automático e manual.
- Editor `contenteditable`, formatação, listas, alinhamento, cores, fontes, desfazer/refazer, localizar/substituir, emojis, símbolos, tabelas, imagens, cabeçalho/rodapé, quebra manual, zoom, contagem de palavras e caracteres.
- Fontes TTF/OTF carregadas pela FontFace API e guardadas localmente no navegador.
- Importação DOCX com Mammoth; exportação DOCX com `docx`; exportação de HTML e texto; impressão/PDF pelo mecanismo de impressão do navegador.
- Tema claro/escuro, tamanho da interface, preferências de salvamento, atalhos e compartilhamento via Web Share API quando disponível.

## Formatos e limites reais

- **DOCX:** a importação transforma o conteúdo para HTML semântico; recursos OOXML avançados podem não ser preservados integralmente. Exportação converte os parágrafos, formatação inline simples e tabelas. Valide documentos complexos no Word/LibreOffice.
- **PDF:** use “Exportar → PDF” ou “Imprimir”; o destino “Salvar como PDF”, seleção de impressora, cópias e páginas depende do navegador/serviço de impressão do Android.
- **DOC legado:** não é lido nem escrito pelo app. A extensão DOC não é um HTML disfarçado; converta-o para DOCX em um editor compatível antes de importar.
- Impressoras USB, Bluetooth ou Wi‑Fi precisam estar instaladas no sistema. A WebView não oferece controle universal de protocolos ou drivers.
- Os documentos e fontes são locais ao perfil do navegador. Exporte cópias antes de limpar os dados do app/navegador.

## Integração Android nativa opcional

A tela detecta a ponte `window.WordSpLashAndroid.printDocument(json)` quando uma aplicação hospedeira a fornece. Para integração robusta, configure um projeto Android com `WebView`, `WebView.setWebChromeClient`, `WebViewAssetLoader`, serviço Android `PrintManager` (`WebView.createPrintDocumentAdapter`) e um `@JavascriptInterface` restrito ao conteúdo local do app. Implemente também o compartilhamento com `ACTION_SEND` / `FileProvider` e permissões de arquivo/SAF. Não exponha uma ponte JavaScript a origens remotas nem presuma suporte a uma impressora específica.

## Organização principal

- `index.html`: estrutura da aplicação e dos diálogos.
- `style.css`: interface responsiva e regras de impressão.
- `script.js`: editor, armazenamento, importação/exportação e integrações Web.
- `package.json` / `package-lock.json`: bibliotecas de DOCX e ferramenta de build.
