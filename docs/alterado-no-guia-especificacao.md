# Especificacao Oficial Do Guia

Este arquivo registra, de forma curta e objetiva, as regras combinadas para o programa e para as automacoes do guia.

## Regra Geral

1. Sempre preservar o padrao oficial do arquivo.
2. Nunca criar estilo novo sem necessidade.
3. Nunca reformatar por conta propria o que ja esta correto.
4. Alterar apenas o que foi pedido e no lugar certo.

## Escopo Por Arquivo

### Alterado

No `Alterado` pode:

1. incluir parceiro
2. excluir parceiro
3. excluir segmento
4. alterar parceiro
5. alterar segmento
6. aplicar estilos, ajustes de conteudo, quebras e organizacao do corpo

### PABX

No `PABX` vale a logica propria dele:

1. mover todo o conteudo para `y = 10 mm`
2. dobrar a altura da pagina de `148,5 mm` para `297 mm`
3. manter o original em cima
4. duplicar o mesmo conteudo para baixo com deslocamento vertical de `148,5 mm`
5. preservar alinhamento, estilos, espacamentos e imagens

### Digital

No `Digital`:

1. manter o padrao visual atual
2. ajustar fotos e paginas nos lugares corretos
3. atualizar sumario e versao quando necessario
4. nao aplicar automaticamente regras do `Alterado` nem do `PABX`

## Aba Alterar No Guia

### Alterar Parceiro

Fluxo correto:

1. escolher `Cidade`
2. listar apenas os `Segmentos` da cidade
3. escolher `Segmento`
4. listar apenas os `Parceiros` daquela cidade e daquele segmento
5. escolher `Parceiro`
6. carregar nome, desconto, endereco e contato atuais
7. salvar na fila como `ALTERAR PARCEIRO`

Regras:

1. parceiro nunca pode vir de outra cidade
2. parceiro nunca pode vir de outro segmento
3. se cidade ou segmento mudar, limpar a selecao anterior
4. a fila dessa aba mostra so alteracoes

### Alterar Segmento

Fluxo correto:

1. escolher `Cidade`
2. listar apenas os `Segmentos` da cidade
3. escolher `Segmento`
4. carregar o texto atual
5. salvar na fila como `ALTERAR SEGMENTO`

## Pesquisa No App

Os combos continuam digitaveis.

Comportamento obrigatorio:

1. filtrar enquanto digita
2. manter exatamente o texto digitado
3. manter o cursor no fim
4. nao selecionar o texto para substituir sozinho
5. nao digitar e apagar sozinho
6. nao travar ao digitar rapido
7. ao clicar em um item, a selecao deve permanecer visivel
8. a lista nao pode ignorar o clique

## Persistencia

1. se o app fechar sem querer, manter o que estava preenchido e a fila pendente
2. ao reabrir, restaurar esses dados
3. quando a atualizacao terminar com sucesso, limpar o rascunho

## Estrutura Do Guia

Ordem obrigatoria:

1. cidade
2. segmentos em ordem alfabetica
3. parceiros em ordem alfabetica

Dentro do parceiro:

1. nome
2. desconto / beneficio
3. endereco
4. contato

## Estilos Do Corpo

Reutilizar os estilos existentes do arquivo oficial:

1. cidade principal = `GUIA/TITULO`
2. segunda linha da cidade = `GUIA/2 TITULO`
3. segmento com cidade acima = `GUIA/SUBTITULO COM TITULO`
4. segmento sem cidade acima = `GUIA/SUBTITULO SEM TITULO`
5. segunda linha do segmento = `GUIA/2 SUBTITULO`
6. nome com segmento acima = `GUIA/NOME COM SUBTITULO`
7. nome sem segmento acima = `GUIA/NOME SEM SUBTITULO`
8. segunda linha do nome = `GUIA/2 NOME`
9. desconto = `GUIA/DESCONTO`
10. endereco = `GUIA/ENDERECO`
11. contato = `GUIA/CONTATO`

## Quebras E Paginacao

1. quando uma linha quebrar mal, transformar a quebra visual em quebra manual
2. remover o espaco entre as palavras antes da quebra manual
3. isso vale para cidade, segmento, parceiro e titulos
4. quando houver dois telefones, usar um por linha
5. se um bloco nao couber bem, mover o bloco inteiro para a proxima pagina
6. nao deixar cidade, segmento ou parceiro quebrado de forma ruim
7. paginas realmente vazias no corpo podem ser apagadas

## Abertura, Indice E Sumario

Sempre preservar capa, indice, sumario e textos de abertura.

No arquivo `Alterado`, nao rodar automacao para atualizar abertura, indice ou sumario.
O `Alterado` deve manter essa parte como esta no arquivo-base.

Na abertura, so pode alterar:

1. numero da pagina das cidades no sumario
2. versao

Nao pode alterar:

1. texto
2. espacamento
3. alinhamento
4. estilos
5. ordem visual
6. espacos existentes entre palavras e blocos da abertura

Mapeamento da primeira pagina do indice:

1. `Indice` = EC `INDICE` e EP `PARAGRAFO BASICO`
2. sumario das cidades = EC `PAGINAS` e EP `NORMAL`
3. `Acesse nossas Redes Sociais:` = EC `REDES` e EP `PADRAO`
4. `@paxrioverde` e `@paxmontividiu` = EC `@` e EP `PADRAO`
5. `E fique por dentro de todas as nossas parcerias!` = EC `ITALICO` e EP `PADRAO`
6. `WhatsApp - Convenios` = EC `WHATSAPP` e EP `WHATSAPP`
7. telefone = EC `TELEFONE` e EP `PADRAO`
8. `Versao 1.01.2026` = EC `VERSAO` e EP `PADRAO`
9. `*sujeito a alteracao sem aviso previo` = EC `NENHUM` e EP `PADRAO`

## Fontes

1. manter uma pasta `fonts` na pasta oficial do guia do ano
2. copiar para la as fontes usadas no guia atual
3. nao trocar fonte sem necessidade

## Ordem Do Processo

1. Alterado
2. PABX
3. Digital

## Referencia Word 08.01

Para a geracao em `Word`, a referencia oficial atual eh a pasta:

`G:\Marketing\Material Gráfico e Artes\Materiais gráficos\Guia digital e convênios\Guia Atualizado\2026\08.01`

Regras obrigatorias dessa referencia:

1. o `Guia Para Alteracao` dessa pasta eh o modelo oficial do miolo em Word
2. nao sobrescrever esse `Guia Para Alteracao` quando ele ja estiver pronto
3. o `PABX` em Word deve reaproveitar exatamente o mesmo miolo do `Guia Para Alteracao`
4. no `PABX` em Word nao aplicar a duplicacao vertical do InDesign
5. o `Digital` em Word deve reaproveitar exatamente o mesmo miolo do `Guia Para Alteracao`
6. no `Digital`, inserir `4` fotos no inicio e `4` fotos no final
7. essas fotos do `Digital` devem ocupar a pagina inteira, como capa e contracapa
8. as fotos do `Digital` nao podem reformatar o miolo nem alterar estilos do texto
9. a ordem editorial do miolo continua identica: `cidade -> segmentos em ordem alfabetica -> parceiros em ordem alfabetica`
10. dentro do parceiro, manter `nome -> desconto -> endereco -> contato`

O que o programa deve aprender dessa referencia:

1. preservar o mesmo padrao de estilos, tamanhos e separacao do `Guia Para Alteracao`
2. manter indice, sumario, abertura e corpo no mesmo padrao visual do arquivo oficial
3. usar o `Alterado` pronto como fonte do `PABX` e do miolo do `Digital`
4. tratar as fotos do `Digital` como paginas de capa, nao como parte do texto do miolo

## Regra De Substituicao

Sempre que houver atualizacao:

1. alterar os arquivos do projeto
2. validar
3. executar a substituicao completa
4. manter os mesmos nomes dos arquivos anteriores
5. confirmar que a copia instalada foi atualizada

Substituicao completa significa:

1. rodar o instalador
2. sobrescrever a copia instalada com os arquivos atualizados
3. confirmar a instalacao final
