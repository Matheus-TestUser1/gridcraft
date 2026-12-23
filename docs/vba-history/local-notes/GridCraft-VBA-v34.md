# GridCraft VBA v34 — Borders

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Range.Borders retorna uma coleção Borders. Item(Index), a chamada padrão e Range.Borders(Index) retornam Border. Os oito índices públicos 5 a 12 abrangem diagonais, contorno e divisões internas. Count e For Each cobrem as quatro bordas do contorno. Há Application, Parent, Color, ColorIndex, Weight, LineStyle e Value, sendo Value equivalente a LineStyle.

As atribuições usam os estilos e a transação de edição existentes do GridCraft. Bordas internas alteram os dois lados das células adjacentes dentro do intervalo. As bordas externas atingem somente as células do contorno. Linhas diagonais são aplicadas a cada célula. Atribuir à coleção altera os quatro lados de todas as células, incluindo divisões internas. As diagonais são configuradas por seus índices.

Estilos incluem contínuo, nenhum, tracejado, pontilhado, duplo, traço-ponto, traço-ponto-ponto e traço-ponto inclinado. Espessuras incluem hairline, thin, medium e thick. O modelo existente combina estilo e espessura em um único enum. Combinações sem representação própria normalizam para o estilo disponível. Double, Dotted e SlantDashDot têm espessura determinada pelo estilo. Cor e Weight tornam visível uma borda anteriormente ausente. ColorIndexNone remove a borda.

Color usa o inteiro RGB do VBA. ColorIndex usa a paleta padrão 1 a 56, Automatic e None. Cores fora da paleta geram erro ao consultar ColorIndex. Leituras com propriedades diferentes retornam Null. Até 100.000 células por operação.

O checkpoint 17 preserva Border e Borders entre chamadas. O leitor aceita os checkpoints 15 e 16. Host e interpretador devem ser atualizados juntos.

## Validação

242 testes unitários e 7 integrações do interpretador, 82 testes VBA do host e 27 da ponte passaram. O teste de Borders exercita geometria, For Each, identidade de tipo, propriedades, persistência entre chamadas, desfazer, rollback de macro com erro, proteção e roundtrip XLSM.

Fonte e executáveis Windows x64 fazem parte da entrega. As conferências PE64, importações e hashes constam de windows-artifacts.json e SHA256.json. Execução nativa Windows e comparação no Microsoft Excel permanecem pendentes. Clippy usa as mesmas supressões de avisos novos do Rust 1.100 documentadas na v33.

## Limites e continuidade

Esta revisão cobre Borders em um intervalo contíguo. Para intervalos descontínuos, percorra Areas. ThemeColor, TintAndShade e BorderAround permanecem pendentes. As propriedades de borda de Style, FormatCondition, gráficos e formas não são abrangidas.

Impressão será integrada aos comandos e ao sistema de impressão existentes do GridCraft, conforme orientação do usuário. Workbooks.Open/Add, operações entre arquivos, gráficos e tabelas dinâmicas completos continuam pendentes.

Consulte RESUME-v34.json e validation/v34 para retomar desta revisão.

## Referências públicas

https://learn.microsoft.com/en-us/office/vba/api/excel.borders
https://learn.microsoft.com/en-us/office/vba/api/excel.border
https://learn.microsoft.com/en-us/office/vba/api/excel.xlbordersindex
https://learn.microsoft.com/en-us/office/vba/api/excel.xlborderweight
