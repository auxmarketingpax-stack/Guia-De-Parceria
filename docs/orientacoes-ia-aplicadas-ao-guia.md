# Orientacoes Da IA Aplicadas Ao Guia

Este arquivo consolida as orientacoes recebidas em `ORIENTAÇÕES.docx` e define como elas devem ser aplicadas no programa e nas automacoes do guia.

## Regra Geral

Nunca alterar estilos, estrutura visual, espacamentos, hierarquia ou logica do guia sem antes respeitar o padrao ja existente no arquivo oficial.

O sistema deve:

1. analisar o padrao atual do arquivo
2. reutilizar estilos existentes
3. manter consistencia visual
4. evitar quebras ruins
5. atualizar apenas o que precisa

## Objetivo Principal

Padronizar o guia no InDesign usando os estilos oficiais ja existentes, mantendo:

1. hierarquia correta das informacoes
2. sumario atualizado
3. paginas organizadas
4. estrutura visual consistente

## Estrutura Obrigatoria Do Guia

A ordem do guia deve ser sempre:

1. cidade
2. segmentos em ordem alfabetica
3. parceiros em ordem alfabetica

Dentro de cada parceiro, a ordem deve ser:

1. nome do parceiro
2. desconto / vantagem / beneficio
3. endereco
4. telefone / contato

Nem todos os parceiros terao todos os campos, mas a estrutura deve tentar seguir isso sempre.

## Regra Obrigatoria De Quebra De Linha

Quando um nome composto ocupar duas linhas, a automacao deve transformar a quebra visual em quebra manual, removendo o espaco entre as palavras e separando corretamente em linhas.

Essa regra vale para:

1. cidades
2. segmentos
3. parceiros
4. titulos em geral

Objetivo:

1. manter alinhamento visual correto
2. evitar espacamento estranho
3. respeitar o padrao grafico ja usado

## Estilos

Nao criar estilos novos.

Sempre reutilizar os estilos ja existentes no arquivo oficial.

Mapeamento esperado:

### Cidade

1. linha principal: caractere `GUIA/TITULO`, paragrafo `GUIA/PADRAO`
2. segunda linha: caractere `GUIA/2 TITULO`, paragrafo `GUIA/2 LINHA`

### Segmento

1. com cidade acima: caractere `GUIA/SUBTITULO COM TITULO`, paragrafo `GUIA/PADRAO`
2. sem cidade acima: caractere `GUIA/SUBTITULO SEM TITULO`, paragrafo `GUIA/PADRAO`
3. segunda linha: caractere `GUIA/2 SUBTITULO`, paragrafo `GUIA/2 LINHA`

### Nome Do Parceiro

1. com segmento acima: caractere `GUIA/NOME COM SUBTITULO`, paragrafo `GUIA/PADRAO`
2. sem segmento acima: caractere `GUIA/NOME SEM SUBTITULO`, paragrafo `GUIA/PADRAO`
3. segunda linha: caractere `GUIA/2 NOME`, paragrafo `GUIA/PADRAO`

### Desconto

1. linha principal: caractere `GUIA/DESCONTO`, paragrafo `GUIA/DESCONTO`
2. segunda linha: caractere `GUIA/DESCONTO`, paragrafo `GUIA/2 LINHA`

### Endereco

1. linha principal: caractere `GUIA/ENDERECO`, paragrafo `GUIA/ENDERECO`
2. segunda linha: caractere `GUIA/ENDERECO`, paragrafo `GUIA/2 LINHA`

### Contato

1. linha principal: caractere `GUIA/CONTATO`, paragrafo `GUIA/CONTATO`
2. segunda linha: caractere `GUIA/CONTATO`, paragrafo `GUIA/2 LINHA`

## Regra Do Indice E Sumario

O indice e o sumario devem seguir exatamente o padrao original do arquivo do InDesign.

### Regras

1. os estilos do indice ficam na pasta `CAPA`
2. a automacao deve apenas identificar o estilo correto existente
3. nao criar estilo novo
4. nao reformatar o texto da abertura
5. nao alterar alinhamento nem espacamento da abertura

### O que pode ser ajustado no comeco do documento

1. numero da pagina da cidade no sumario
2. versao

### O que nao pode ser alterado no comeco do documento

1. capa
2. indice
3. sumario
4. textos de abertura
5. hierarquia visual da abertura

## Controle De Quebra De Pagina

Se o bloco nao couber bem na pagina, mover o bloco inteiro para a proxima pagina.

Isso vale quando nao estiver totalmente visivel:

1. nome da cidade
2. segmento
3. parceiro ate o desconto

Nunca deixar:

1. titulo orfao
2. segmento sozinho
3. parceiro quebrado entre paginas
4. desconto separado do parceiro

## Fontes

O sistema deve localizar as fontes usadas no guia atual e copiar para uma pasta `fonts`, sem trocar fonte desnecessariamente.

## Logo Oficial

Usar sempre a versao oficial mais atual da logo da Pax Rio Verde no local indicado pela empresa.

## Padrao De Versao

Formato obrigatorio:

`XX.MM.AAAA`

Onde:

1. `XX` = numero da versao do mes
2. `MM` = mes
3. `AAAA` = ano

Quando houver nova atualizacao no mesmo mes:

1. incrementar apenas o primeiro numero

## Automacao Do Sumario

O guia possui 4 cidades.

A automacao deve:

1. identificar automaticamente cada cidade
2. localizar a pagina correta
3. atualizar somente o numero da pagina no sumario

Sem alterar:

1. estilo
2. alinhamento
3. espacamento
4. formatacao

## Limpeza De Paginas Vazias

Antes do caca-palavras, verificar paginas vazias ou paginas com apenas fundo / padrao grafico e remover automaticamente.

Essa limpeza nunca deve apagar paginas de abertura antes do inicio real do corpo do guia.

## Regras Que Nunca Podem Ser Quebradas

Nunca:

1. criar estilos novos
2. alterar estilos originais
3. mudar identidade visual
4. mudar margens
5. mudar espacamentos padronizados
6. trocar fontes sem necessidade
7. alterar hierarquia visual

Sempre:

1. analisar o padrao existente primeiro
2. reutilizar estilos existentes
3. manter consistencia visual absoluta
4. seguir a hierarquia oficial do guia

## Prioridades

As prioridades maximas da automacao sao:

1. legibilidade
2. padronizacao
3. consistencia visual
4. organizacao automatica
5. evitar quebras ruins
6. manter o padrao oficial atual

## Ordem Das Tarefas

A ordem correta deve ser:

1. Alterado
2. PABX
3. Digital

## Regra Do Digital

No arquivo Digital:

1. manter o padrao atual
2. posicionar fotos nos lugares certos
3. manter numeracao correta
4. respeitar o visual existente
5. revisar organizacao das informacoes
6. atualizar paginas e sumario quando necessario

## Regra Do PABX

O PABX nao segue a mesma logica do Digital.

O processo correto e:

1. abrir o arquivo PABX
2. dobrar a altura da pagina de `148,5 mm` para `297 mm`
3. manter o conteudo original na metade superior
4. duplicar o mesmo conteudo para a metade inferior
5. usar deslocamento vertical de `148,5 mm`
6. preservar alinhamento, estilos, espacamentos, imagens e formatacao original

O PABX nao deve reorganizar o layout como se fosse o Digital.

## Aplicacao No Programa

Essas orientacoes devem refletir no programa e nas automacoes assim:

1. a aba `Alterar no guia` deve editar conteudo existente sem quebrar a hierarquia
2. o importador deve preservar a abertura do documento
3. o formatador deve atuar apenas no corpo do guia
4. o sumario deve sofrer apenas atualizacao de numero
5. a versao deve seguir o padrao oficial
6. o PABX deve continuar com duplicacao vertical propria
7. a exportacao final deve sair pronta para PDF sem alteracao manual grande
