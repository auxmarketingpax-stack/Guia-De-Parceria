# Padrao de Estilos do Guia

## Tipo de informacao

| Tipo de texto | Estilo de caractere | Quando usar |
| --- | --- | --- |
| Nome da cidade | `Titulo` | Primeira linha do nome da cidade |
| Continuacao da cidade | `2 Titulo` | Segunda linha do nome da cidade, quando quebrar |
| Segmento abaixo da cidade | `Subtitulo Com Titulo` | Segmento que abre a secao logo apos a cidade |
| Segmento comum | `Subtitulo Sem Titulo` | Segmento fora da abertura da cidade |
| Continuacao do segmento | `2 Subtitulo` | Segunda linha do segmento, quando quebrar |
| Nome da empresa apos segmento | `Nome Com Subtitulo` | Primeira linha do nome da empresa, quando existe segmento logo acima |
| Nome da empresa sem segmento | `Nome Sem Subtitulo` | Primeira linha do nome da empresa, quando nao existe segmento logo acima |
| Continuacao do nome da empresa | `2 Nome` | Segunda linha ou demais quebras do nome da empresa |
| Texto do desconto | `Desconto` | Texto da oferta, beneficio ou condicao comercial |
| Endereco | `Endereco` | Rua, shopping, clinica, local, unidade, bairro |
| Contato | `Contato` | Telefone, celular ou WhatsApp |
| Espaco tecnico | `Space` | Espacamento interno; nao representa informacao editorial |

## Ordem editorial do bloco

`Cidade` -> `Segmento` -> `Nome da empresa` -> `Desconto` -> `Endereco` -> `Contato`

## Regras praticas

- Se o texto for o primeiro nome da empresa depois do segmento, use `Nome Com Subtitulo`.
- Se nao houver segmento antes da empresa, use `Nome Sem Subtitulo`.
- Se o nome da empresa quebrar em mais de uma linha, a primeira linha fica no estilo principal e as demais em `2 Nome`.
- Quando o segmento quebrar em duas linhas, a primeira linha usa `Subtitulo Com Titulo` ou `Subtitulo Sem Titulo`, e a segunda usa `2 Subtitulo`.
- Quando a cidade quebrar em duas linhas, a primeira usa `Titulo` e a segunda `2 Titulo`.
