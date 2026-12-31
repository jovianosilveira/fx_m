<p align="center">
  <img src="capa.jpg" alt="Funções prontas de Power Query para copiar, colar e usar no Excel ou no Power BI">
</p>

# fx_m: funções prontas de Power Query

[![](https://img.shields.io/badge/Autor-Joviano_Silveira-red.svg)](https://www.joviano.com/)
[![](https://img.shields.io/badge/Mentoria-F%C3%A1brica_de_Apps-orange.svg)](https://link.joviano.com/gh-fx-m)
[![](https://img.shields.io/badge/Power_Query-linguagem_M-yellow.svg)](https://learn.microsoft.com/pt-br/powerquery-m/)
[![](https://img.shields.io/badge/Excel-green.svg)](https://www.microsoft.com/pt-br/microsoft-365/excel)
[![](https://img.shields.io/badge/Power_BI-yellow.svg)](https://www.microsoft.com/pt-br/power-platform/products/power-bi)
[![](https://img.shields.io/badge/Linkedin-blue.svg)](https://www.linkedin.com/in/jovianosilveira/)
[![](https://img.shields.io/badge/Youtube-red.svg)](https://www.youtube.com/@jovianosilveira)
[![](https://img.shields.io/badge/Instagram-blueviolet.svg)](https://www.instagram.com/jovi.silveira/)
[![](https://img.shields.io/badge/TikTok-black.svg)](https://www.tiktok.com/@jovi.silveira)

Funções de Power Query, escritas na linguagem M, para colar no Excel ou no Power BI e reaproveitar. Cada arquivo `.txt` é uma função. A maioria traz a documentação embutida (nome, descrição e exemplo), que aparece quando você invoca a função.

Faz parte do [ia-projetos](https://github.com/jovianosilveira/ia-projetos), o índice dos projetos abertos do Joviano Silveira.

## As funções

| Função | O que faz |
|---|---|
| [ConcatenaLinhasEmUnicoTexto](ConcatenaLinhasEmUnicoTexto.txt) | Junta as linhas de uma tabela num texto só, com o separador que você escolher. |
| [Erro](Erro.txt) | Recebe uma lista de tabelas e devolve OK, ou ERRO se alguma linha tiver erro. |
| [ExplodeTabelaDaColuna](ExplodeTabelaDaColuna.txt) | Expande uma coluna com tabelas aninhadas, como o `det.imposto.ICMS` do XML de nota fiscal. |
| [IdentificaTipoDadosCadaColunaTabela](IdentificaTipoDadosCadaColunaTabela.txt) | Lista o tipo de dado de cada coluna, com filtro opcional por tipo. |
| [JoinLinhasDeUmaColuna](JoinLinhasDeUmaColuna.txt) | Junta os valores de uma coluna num texto, um valor por linha. |
| [KardexPorDia](KardexPorDia.txt) | Kardex por dia, de produtos e armazéns, consultando o banco do Protheus (TOTVS) no SQL Server. |
| [LimparLinhasAntesCabecalho](LimparLinhasAntesCabecalho.txt) | Descarta as linhas que vêm antes do cabeçalho e promove o cabeçalho certo. |
| [ListaUmaDataPorPeriodo](ListaUmaDataPorPeriodo.txt) | Lista uma data por período entre duas datas: início ou fim de mês, trimestre ou ano. |
| [PreparaTabelaInsert](PreparaTabelaInsert.txt) | Monta os comandos `INSERT INTO` de SQL a partir de uma tabela. |
| [RecursividadeEstrutura](RecursividadeEstrutura.txt) | Explode a estrutura de produto até o último nível: a lista de materiais para fazer cada produto. A tabela precisa das colunas PRODUTO, COMPONENTE e QTD. |
| [SomaDoisNumeros](SomaDoisNumeros.txt) | O exemplo mínimo de função: soma dois números. |
| [SomaDoisNumeros_ComMetadados_Documentada](SomaDoisNumeros_ComMetadados_Documentada.txt) | O mesmo exemplo, com a documentação embutida. |
| [SubstituirPalavras_Simples](SubstituirPalavras_Simples.txt) | Troca palavras de um texto a partir de uma tabela de/para. |
| [fxAlteraPrimeiraLinhaTabela](fxAlteraPrimeiraLinhaTabela.txt) | Altera o valor de um campo só na primeira linha da tabela. Serve para acertar arredondamento. |
| [fxExplodeDataFlow](fxExplodeDataFlow.txt) | Busca uma tabela de um fluxo de dados (dataflow) pelo nome do workspace, do fluxo e da tabela, sem o ID. Se o fluxo for apagado e republicado, os relatórios continuam funcionando. |
| [fxMonthsDif](fxMonthsDif.txt) | Diferença em meses entre duas datas. |

Em [`trash/`](trash) fica uma consulta antiga de exemplo, da base Contoso.

## Como usar

1. Abra o arquivo da função aqui no GitHub e copie o texto.
2. No Power Query, do Excel ou do Power BI: **Nova Fonte**, **Consulta Nula**, **Editor Avançado**. Cole e dê à consulta o nome da função.
3. Invoque a função e preencha os parâmetros.

Para puxar a função direto daqui, sem copiar, use [`_InvocarFormulaSalvaGITHUB_XLSX`](_InvocarFormulaSalvaGITHUB_XLSX.txt) no Excel ou [`_InvocarFormulaSalvaGITHUB_PBIX`](_InvocarFormulaSalvaGITHUB_PBIX.txt) no Power BI, trocando o link pelo da função que você quer. `ListaUmaDataPorPeriodo` e `SubstituirPalavras_Simples` falham quando puxadas assim: use copiando e colando.

## Fábrica de Apps

<p align="center">
  <a href="https://link.joviano.com/gh-fx-m"><img src="https://raw.githubusercontent.com/jovianosilveira/img/master/fabrica-de-apps/propaganda.jpg" alt="Fábrica de Apps, mentoria com Joviano Silveira: construa o seu app com IA, do problema real até o ar, com o método GENESIS"></a>
</p>

Hoje o Joviano Silveira ensina na **Fábrica de Apps**, a mentoria dele. Lá você constrói o seu próprio sistema com IA e com o **método GENESIS**, do problema real até o app no ar, com aulas ao vivo, Hot Seat, grupo e apoio individual. Não precisa saber programar: precisa querer construir.

**[Conheça a mentoria Fábrica de Apps](https://link.joviano.com/gh-fx-m)**

### Quem criou a Fábrica de Apps

<img src="https://raw.githubusercontent.com/jovianosilveira/img/master/fabrica-de-apps/joviano-redondo.png" alt="Joviano Silveira, o Jovi" width="140" align="left">

**Joviano Silveira, o Jovi** · educador, criador, sempre aprendiz

Trabalha com dados de contabilidade desde 2006, entre indústria, auditoria e controladoria. Fundou a Black Eagle, escola de Excel, Power Query, SQL, Power BI e Python, e é Microsoft MVP em Data Platform desde 2022. Em 2026 criou a Mentoria Fábrica de Apps e o método GENESIS, para construir sistemas com IA.

[![](https://img.shields.io/badge/Mentoria-F%C3%A1brica_de_Apps-orange.svg)](https://link.joviano.com/gh-fx-m)
[![](https://img.shields.io/badge/Nossa_hist%C3%B3ria-joviano.com-red.svg)](https://www.joviano.com/sobre)
[![](https://img.shields.io/badge/Linkedin-blue.svg)](https://www.linkedin.com/in/jovianosilveira/)
[![](https://img.shields.io/badge/Youtube-red.svg)](https://www.youtube.com/@jovianosilveira)
[![](https://img.shields.io/badge/Instagram-blueviolet.svg)](https://www.instagram.com/jovi.silveira/)
[![](https://img.shields.io/badge/TikTok-black.svg)](https://www.tiktok.com/@jovi.silveira)

<br clear="left">

## Licença

Código aberto, sob a [licença MIT](LICENSE): pode usar, copiar, mudar e distribuir, inclusive em projeto comercial, desde que mantenha o aviso de autoria.
