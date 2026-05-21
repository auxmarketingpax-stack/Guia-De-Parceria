# Guia de Parceria

Automacoes para manter os tres formatos do guia no Adobe InDesign.

## Tipos de arquivo

- `Guia Para Alteracao - DD.MM.AAAA`
- `Guia Completo PABX - DD.MM.AAAA`
- `Guia Completo Cartao Digital com Capa - DD.MM.AAAA`

## Scripts

- [scripts/Format-GuiaParceria.ps1](scripts/Format-GuiaParceria.ps1)
  Aplica o padrao de estilos no `Guia Para Alteracao`.
- [scripts/Guia.WordImport.ps1](scripts/Guia.WordImport.ps1)
  Importa inclusões do Word para o `Guia Para Alteração`, encaixando cada empresa na cidade/segmento correto e removendo empresas marcadas para exclusão.
- [scripts/New-GuiaReleaseFolder.ps1](scripts/New-GuiaReleaseFolder.ps1)
  Cria a nova pasta `dd.MM` dentro do ano, copia a ultima versao anterior e renomeia os arquivos para a nova data.
- [scripts/Build-GuiaPABX.ps1](scripts/Build-GuiaPABX.ps1)
  Gera o `Guia Completo PABX` a partir do `Guia Para Alteracao`.
- [scripts/Build-GuiaCartaoDigital.ps1](scripts/Build-GuiaCartaoDigital.ps1)
  Gera o `Guia Completo Cartao Digital com Capa` a partir do `Guia Para Alteracao`, usando as 4 paginas iniciais e 4 finais do modelo.
- [scripts/Export-GuiaPdfs.ps1](scripts/Export-GuiaPdfs.ps1)
  Exporta PDF dos tres `.indd` da pasta da release.
- [scripts/Build-AllGuiaOutputs.ps1](scripts/Build-AllGuiaOutputs.ps1)
  Executa PABX, Cartao Digital e exportacao dos PDFs em sequencia.
- [scripts/Invoke-GuiaPaxRioVerdeWorkflow.ps1](scripts/Invoke-GuiaPaxRioVerdeWorkflow.ps1)
  Executa o fluxo completo: cria a release, importa o Word, formata, gera os derivados e exporta os PDFs.

## Aplicativo local

- [app/GuiaPaxRioVerde.ps1](app/GuiaPaxRioVerde.ps1)
  Interface desktop em PowerShell/WPF para a equipe operar o processo sem usar linha de comando nem montar Word manualmente.
- [app/Install-GuiaPaxRioVerde.ps1](app/Install-GuiaPaxRioVerde.ps1)
  Copia o aplicativo para `%LOCALAPPDATA%\Guia Pax Rio Verde` e cria atalhos no desktop e no menu Iniciar.

Importante:
- O atalho do aplicativo executa a cópia instalada em `%LOCALAPPDATA%\Guia Pax Rio Verde`, não o arquivo dentro do repositório.
- Sempre que houver mudanças no app ou nos scripts usados pelo app, sincronize a instalação por cima antes de testar pelo atalho.
- O jeito padrão de fazer isso neste projeto é rerodar o instalador abaixo.
- O instalador apaga e recria `app`, `scripts`, `docs`, `README.md` e os atalhos da instalação local antes de copiar tudo de novo.
- Os textos da interface e das mensagens do app devem permanecer em português do Brasil com acentuação correta.

Para instalar:

```powershell
powershell -ExecutionPolicy Bypass -File .\app\Install-GuiaPaxRioVerde.ps1
```

Para abrir sem instalar:

```powershell
powershell -ExecutionPolicy Bypass -File .\app\GuiaPaxRioVerde.ps1
```

## Operação no app

- O fluxo principal agora pode ser feito inteiramente dentro do aplicativo.
- Use `Carregar base` para listar segmentos e parceiros do guia atual.
- Na aba `Busca e Excluir`, pesquise e marque parceiros ou segmentos para exclusão.
- Na aba `Incluir`, informe `Cidade`, `Segmento` e os dados do parceiro; o app organiza a ordem alfabética sozinho.
- Ao clicar em `Atualizar guia`, o app gera internamente o arquivo de operações e executa o fluxo completo.

## Formato esperado do Word

- O Word não precisa conter o guia inteiro.
- O padrão recomendado é usar as seções `INCLUIR`, `EXCLUIR EMPRESAS` e `EXCLUIR SEGMENTOS`.
- Cada inclusão deve vir como um bloco próprio, repetindo `Cidade`, `Segmento` e os dados da empresa.
- O `Segmento` deve estar em maiúsculas ou terminar com `:`.
- Se houver várias inclusões para a mesma cidade/segmento, repita a cidade e o segmento em cada bloco.
- A ordem das `Cidades` é mantida como já existe no guia.
- Dentro de cada cidade, os `Segmentos` ficam em ordem alfabética.
- Dentro de cada segmento, os `Parceiros` ficam em ordem alfabética.
- Em `EXCLUIR EMPRESAS`, cada linha será tratada como uma empresa a remover.
- Em `EXCLUIR SEGMENTOS`, use uma linha por segmento no formato `CIDADE > SEGMENTO`.
- Também funciona usar linhas como `[EXCLUIR] Nome da Empresa`.

Exemplo:

```text
INCLUIR

RIO VERDE
ODONTOLOGIA
Clinica Exemplo
15% de desconto em consultas
Rua Exemplo, 123 - Centro
WhatsApp: (64) 99999-0000

RIO VERDE
ODONTOLOGIA
Outra Clinica
20% de desconto
Avenida Modelo, 456
Telefone: (64) 3333-4444

EXCLUIR EMPRESAS
Clinica Antiga

EXCLUIR SEGMENTOS
RIO VERDE > NUTRICAO
```

Modelo pronto:

- [docs/modelo-word-guia-pax-rio-verde.txt](docs/modelo-word-guia-pax-rio-verde.txt)

## Fluxo recomendado

1. Criar a pasta da nova release:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\New-GuiaReleaseFolder.ps1 -ReleaseDate '2026-05-12'
```

2. Abrir o `Guia Para Alteracao` no InDesign.
3. Se aparecer `Problemas com vinculos`, clicar em `Atualizar vinculos modificados`.
4. Aplicar ou revisar os estilos:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Format-GuiaParceria.ps1 -UseActiveDocument -ReportOnly
```

5. Quando estiver correto, salvar no InDesign e gerar os derivados:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Build-AllGuiaOutputs.ps1 -ReleaseFolderPath 'G:\Marketing\Material Gráfico e Artes\Materiais gráficos\Guia digital e convênios\Guia Atualizado\2026\12.05'
```

## Regras importantes

- O `Guia Completo PABX` sai do `Guia Para Alteração` com a altura dobrada e o conteúdo duplicado na metade de baixo.
- O `Guia Completo Cartao Digital com Capa` usa o `Guia Para Alteracao` como miolo e adiciona 4 paginas no inicio e 4 no final.
- No `Cartao Digital com Capa`, a numeracao logica recomeça na pagina fisica 5. O sumario precisa começar na pagina 1.
- A exportacao de PDF usa o preset `[Impressão de alta qualidade]` quando ele existe.

## Observacoes

- O parser de estilos ja funciona bem no padrao principal do guia, mas blocos muito irregulares ainda pedem revisao humana.
- A importacao automatica do Word trabalha em modo incremental: ela usa o guia base copiado para a release, adiciona os novos blocos e remove as empresas listadas em `EXCLUIR`.
- Se a estrutura visual do PABX ou das capas mudar, os offsets e referências dos scripts vão precisar de ajuste.
