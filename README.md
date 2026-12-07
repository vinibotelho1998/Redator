<p align="center">
  <img src="app/icons/redator.png" width="96" alt="Ícone do Redator">
</p>

<h1 align="center">Redator</h1>

<p align="center">
  Editor de documentos gratuito com a cara do Word.<br>
  Abre, edita e salva <b>.docx</b>, <b>.md</b>, <b>.odt</b>, <b>.rtf</b>, <b>.html</b> e <b>.txt</b>,<br>
  abre o <b>.doc</b> antigo e exporta <b>PDF</b>.
</p>

<p align="center">
  <a href="https://github.com/vinibotelho1998/Redator/actions/workflows/release.yml"><img src="https://github.com/vinibotelho1998/Redator/actions/workflows/release.yml/badge.svg" alt="Build"></a>
  <img src="https://img.shields.io/badge/Electron-44-47848F?logo=electron&logoColor=white" alt="Electron 44">
  <img src="https://img.shields.io/badge/editor-ProseMirror-6f42c1" alt="ProseMirror">
  <img src="https://img.shields.io/badge/plataforma-Linux%20x86--64-555" alt="Linux x86-64">
  <img src="https://img.shields.io/badge/plataforma-Windows%2010%2F11%20x64-0078D6?logo=windows&logoColor=white" alt="Windows 10/11 x64">
  <img src="https://img.shields.io/badge/licen%C3%A7a-MIT-2ea44f" alt="Licença MIT">
</p>

[Baixar para Linux x86-64 (.tar.gz)](https://github.com/vinibotelho1998/Redator/releases/latest/download/Redator-linux-x64.tar.gz) · [Baixar para Windows (.exe)](https://github.com/vinibotelho1998/Redator/releases/latest/download/Redator-Setup.exe)

<p align="center">
  <img src="docs/imagens/documento.png" alt="Relatório de exemplo aberto no Redator" width="920">
</p>

## O que ele faz

**Word de verdade na tela.** Faixa de opções, régua, zoom e painel de navegação
no mesmo lugar do Word. As páginas quebram como no Word, com cabeçalho, rodapé,
numeração "Página X de Y", notas de rodapé, sumário com pontilhado, tabelas com
estilos prontos, listas numeradas em vários níveis e imagens redimensionáveis.

**Preserva recursos do original.** O `.docx` é gravado em cima do pacote original,
mantendo partes que o editor não reconstrói. Gráficos, SmartArt, revisões e campos
têm suporte parcial; confira documentos complexos no aplicativo de origem.
ODT e OTT salvos sem alterações mantêm os bytes originais. Após edição, o Redator
avisa sobre recursos identificados que a conversão pode perder.

**Markdown sem diff fantasma.** Salvar um `.md` sem editar não muda nenhum byte.
Editar um parágrafo reescreve só as linhas dele, com o recuo, o marcador da lista
e a citação de antes. Entende o Obsidian: propriedades no topo, `[[links]]` que
abrem a nota com Ctrl+clique, anexos `![[imagem.png]]` e callouts coloridos.

**Rápido com arquivo grande.** Um log de 10 MB, com 170 mil linhas, abre e pagina
em poucos segundos, e a digitação continua fluida em documentos de centenas de
páginas.

**Corretor do Windows.** O sublinhado e as sugestões vêm do dicionário do próprio
sistema, em português, no clique com o botão direito.

**PDF que dá para editar.** Abre PDF como documento editável, igual o Word faz:
parágrafos, títulos com nível de estrutura, fontes, cores, links, listas, imagens e
tabelas com as bordas e o sombreamento, e o cabeçalho e o rodapé repetidos em cada
página voltam para o cabeçalho e o rodapé do documento, com o número da página.
Slides aparecem como imagens fiéis. PDF escaneado abre como imagem e o Redator
oferece reconhecer o texto com o OCR do próprio Windows, sem instalar nada e sem
mandar nada para fora do PC. Salvar grava um `.docx` ao lado do PDF.

**PDF e impressão.** Exporta PDF com as mesmas quebras de página da tela e imprime
pela janela de impressão do Windows.

**Recuperação automática.** Enquanto há alterações não salvas, o Redator guarda
periodicamente uma cópia com conteúdo e metadados no mesmo arquivo, com checksum.
Na abertura seguinte a uma interrupção, oferece as cópias disponíveis. A edição
feita durante um salvamento continua pendente até ser gravada. Alterações externas
no arquivo são conferidas antes de substituir o original.

**Teclado e unidades.** Menus, abas, botões divididos e diálogos aceitam navegação
por teclado; os diálogos mantêm o foco na janela aberta. Centímetros, polegadas
e pontos são usados nos campos e na régua conforme a preferência. Margens,
orientação, tabulação padrão e opções de cabeçalho entram no desfazer e refazer.

<table>
  <tr>
    <td width="50%"><img src="docs/imagens/markdown.png" alt="Nota do Obsidian com callouts"></td>
    <td width="50%"><img src="docs/imagens/arquivo.png" alt="Tela Arquivo com modelos e recentes"></td>
  </tr>
  <tr>
    <td align="center">Nota do Obsidian com propriedades, links e callouts</td>
    <td align="center">Tela Arquivo com modelos, inclusive ABNT, e recentes</td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/imagens/paragrafo.png" alt="Caixa de diálogo Parágrafo"></td>
    <td width="50%" valign="top">

**Atalhos do Word, nos dois padrões.** O padrão internacional usa Ctrl+B, Ctrl+I e
Ctrl+S. Quem vem do Word em português troca em Arquivo, Opções para Ctrl+N
negrito, Ctrl+S sublinhado e Ctrl+B salvar.

**Arquivos de texto intocados.** `.txt`, `.log`, JSON, XML, YAML, INI, SQL,
scripts e código-fonte voltam com a mesma codificação, o mesmo fim de linha e
as mesmas tabulações. O `.csv` abre como tabela e volta byte a byte igual.

**Leitor padrão.** O instalador registra o Redator no "Abrir com" do Windows e em
Aplicativos padrão, para `.docx`, `.doc`, `.pdf`, `.odt`, `.md`, `.rtf`, `.txt`,
`.epub`, `.eml`, `.mht`, `.csv` e arquivos de configuração. Como o Windows 11
não traz mais o WordPad, ele também serve para abrir os `.rtf` que sobraram.

</td>
  </tr>
</table>

## Formatos

| Formato | Abre | Salva |
|---|:---:|:---:|
| Documento do Word `.docx` `.docm` `.dotx` `.dotm` | ✅ | ✅ `.docx` |
| Texto OpenDocument `.odt` e modelo `.ott` | ✅ | ✅ |
| OpenDocument plano `.fodt` | ✅ | como `.odt` |
| Markdown `.md` `.markdown` | ✅ | ✅ |
| Página da Web `.html` `.htm` `.xhtml` | ✅ | ✅ |
| Página da Web em arquivo único `.mht` `.mhtml` | ✅ | como `.docx` |
| Rich Text `.rtf` | ✅ | ✅ |
| Word 97-2003 `.doc` `.dot` | ✅ | como `.docx` |
| PDF `.pdf` | ✅ editável | ✅ |
| Livro digital `.epub` | ✅ | como `.docx` |
| E-mail `.eml` | ✅ | como `.docx` |
| CSV `.csv` `.tsv` | ✅ como tabela | ✅ |
| Planilha do Excel `.xlsx` `.xlsm` | ✅ para ver | como `.docx` |
| Texto `.txt` `.log` e código: `.json` `.xml` `.yaml` `.ini` `.sql` `.ps1` `.py` `.js` e outros | ✅ | ✅ |

O `.doc` antigo abre em modo de compatibilidade, com títulos numerados, listas,
tabelas com células mescladas, imagens, links, sumário, notas de rodapé e
cabeçalho. PDF, EPUB, MHT, e-mail e OpenDocument plano abrem convertidos. Nos
dois casos, salvar grava um arquivo novo ao lado e não toca no original.

A planilha do Excel abre no Layout da Web, uma tabela por aba visível, com as
letras das colunas, os números das linhas e os valores já calculados no formato
de cada célula. Abas, linhas e colunas ocultas ficam de fora.

## Linux

Baixe **Redator-linux-x64.tar.gz** e **Redator-linux-x64.sha256** na
[última release](https://github.com/vinibotelho1998/Redator/releases/latest).
Na pasta dos downloads, confira o checksum, extraia e abra o aplicativo.

```sh
sha256sum -c Redator-linux-x64.sha256
tar -xzf Redator-linux-x64.tar.gz
cd Redator
./Iniciar-Redator.sh
```

O pacote contém o Electron. Para abrir um arquivo, passe seu caminho como argumento.
Para registrar no menu de aplicativos e em **Abrir com**, execute `./instalar-menu.sh`
depois de colocar a pasta no local definitivo. O registro usa Python 3.

O OCR local usa Tesseract e os dados de idioma português (`por`). O Redator usa
Fontconfig para listar as fontes instaladas e ImageMagick para imagens TIFF.
A leitura de WMF/EMF depende dos formatos habilitados no ImageMagick da distribuição.
Documentos, exportação e edição funcionam sem essas ferramentas opcionais.
A ortografia usa os dicionários do Chromium. As preferências e a recuperação
ficam no diretório de configuração do usuário (`$XDG_CONFIG_HOME/Redator` ou
`~/.config/Redator`).

Em sistemas que restringem a criação de namespaces pelo Chromium, como algumas
configurações do Ubuntu, a inicialização pode pedir que um administrador
configure o auxiliar `chrome-sandbox`. Nesses casos instale a distribuição
em uma pasta controlada por root (por exemplo `/opt/Redator`) e faça o auxiliar
`out/Redator-linux-x64/chrome-sandbox` pertencer a `root:root` com modo `4755`.

Para recompilar em Linux com Node 22.13+ e npm, rode `npm ci`, `npm run package`
e `npm run test:packaged` numa sessão gráfica. O executável fica dentro de
`out/Redator-linux-x64` em máquinas x86-64.

## Instalação no Windows

Baixe o **Redator-Setup.exe** da [última release](https://github.com/vinibotelho1998/Redator/releases/latest)
e execute. Não pede administrador, não precisa de Node e nem do repositório.

O Windows não deixa um programa se declarar padrão sozinho. Para abrir documentos
com o Redator com dois cliques, clique com o botão direito num `.docx` ou `.md`,
escolha **Abrir com**, **Escolher outro aplicativo**, marque o **Redator** e
**Sempre**. Repita uma vez para cada extensão.

## Rodar a partir do código-fonte

Precisa do Node 22.13 ou mais novo em Windows ou Linux.

```
npm install
npm start
```

## Testes

```
npm test
```

A bateria sobe o próprio Redator em modo de teste e confere, com arquivos de
exemplo em `tests/fixtures`:

- `.md` salvo sem edição igual byte a byte, inclusive com CRLF e BOM;
- `.md` editado mudando só as linhas editadas, e relido com a mesma estrutura;
- propriedades, callouts, `[[links]]` e anexos do Obsidian;
- `.txt` em Windows-1252 com tabulações voltando igual, e salvo como `.docx` com
  o estilo de texto simples;
- página da web salva abrindo sem botões, scripts e partes escondidas;
- PDF convertido na ordem de leitura, com títulos, tabela com as cores, gráfico e
  lista, e salvo como `.docx` válido;
- PDF escaneado reconhecido como imagem e, com o OCR do Windows, virando texto;
- CSV abrindo como tabela, com aspas, separador e quebra de linha dentro da
  célula, voltando igual sem edição e mudando só a linha editada;
- EPUB com capítulos em páginas próprias, imagens e links; página `.mht` com a
  imagem de dentro; e-mail com assunto, remetente, corpo, imagem e anexo;
  OpenDocument plano com a imagem embutida;
- `.rtf` no formato do Word com acentos, listas, tabela, imagem, link, nota de
  rodapé, cabeçalho e rodapé, e a ida e volta mantendo texto e estrutura;
- recuperação automática devolvendo `.md`, `.rtf` e `.txt` com a edição, e a
  cópia apagada ao salvar;
- `.docx` gravado sem XML inválido e estável em ida e volta;
- exportação para `.odt`, `.html`, `.txt`, `.md` e `.rtf`;
- paginação e digitação num documento longo;
- botões da faixa de opções e caixas de diálogo sem erro.

Também cobre gravações concorrentes, falhas de disco e substituição, anexos com
caminhos inválidos, recuperação corrompida, validação do remetente IPC,
preferências inválidas, falhas dos auxiliares Windows, colagem entre documentos,
notas de tabelas, histórico de página e interação real por teclado.

`npm run test:unit` executa os testes de serviços e estado; `npm run test:electron`
executa a integração. Depois de `npm run package`, `npm run test:packaged` repete
a integração no executável distribuído. Diagnósticos ficam em `tests-results/`.

## CI/CD

O workflow em `.github/workflows/release.yml` roda em pull requests e pushes na
`main`, em tags `v*` e por acionamento manual. O job Linux usa Ubuntu 24.04,
Node 24, OCR em português e Xvfb para testar o editor e o binário. O job Windows
executa a suíte e gera o instalador com Inno Setup. Os dois jobs precisam passar
para publicar. Um push na `main` incrementa a versão patch e cria a tag. Para
publicar uma tag explícita, use `v` seguido da versão de `package.json`. A
release reúne o instalador Windows, o tar.gz Linux x86-64 e os checksums SHA-256.

## Gerar o instalador Windows

```
BUILD.bat
```

Sai em `out\Redator-Setup.exe`. O CI verifica pull requests e gera um instalador
a cada push na `main`. A publicação cria uma tag por versão, conserva as releases
anteriores e inclui `SHA256SUMS.txt`. A versão na branch só é incrementada depois
de o build, os testes do pacote e o instalador terem sido concluídos.

## Limitações e próximos passos

O layout ainda usa uma geometria de seção global. Documentos com várias seções,
cabeçalhos diferentes entre seções, linhas de tabela maiores que uma página e
cabeçalhos de tabela repetidos exigem evolução do modelo e da paginação. A edição
de ODT reconstrói o arquivo; a preservação integral só se aplica ao arquivo intacto.

O [plano de refinamento](docs/plano-refinamento.md) registra as mudanças entregues,
os critérios de validação e o trabalho restante. A comparação com Word e
LibreOffice, testes com leitor de tela e instalação em Windows limpo continuam
necessárias para ampliar as garantias em documentos complexos.

## Como funciona

- **Electron** para a janela, com a barra de título no azul do Word e o menu de
  contexto nativo do corretor ortográfico.
- **ProseMirror** para a edição. O modelo do documento espelha o WordprocessingML:
  propriedades de parágrafo e de caractere viram atributos e marcas, e o XML que
  não tem representação no editor fica guardado para voltar ao arquivo.
- **Layout de páginas próprio.** Mede as linhas de cada parágrafo e insere quebras
  de página com controle de linhas viúvas e órfãs, "manter com o próximo",
  cabeçalho, rodapé e notas de rodapé.
- **Markdown com mapa de origem.** Cada bloco lido guarda de que linhas veio. Na
  gravação, o que não mudou volta como estava e só o que mudou é reescrito.

## Onde ficam os dados

Preferências, arquivos recentes, tamanho da janela, palavras adicionadas ao
dicionário e as cópias da recuperação automática ficam em `%APPDATA%\Redator`.
O desinstalador pergunta antes de apagar.

## Licença

MIT. Veja [LICENSE](LICENSE).

O Redator usa Electron, ProseMirror, markdown-it e JSZip, cada um sob a própria
licença MIT.
