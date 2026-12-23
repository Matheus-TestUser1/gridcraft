# GridCraft VBA v57 — formatação condicional pelo VBA

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base: v56; núcleo 0.20.0; runtime/checkpoint 22. Recompile o GridCraft e o interpretador desta entrega juntos. O pacote contém fontes, não um instalador Windows.

## Usar a demonstração

1. Abra uma pasta de trabalho nova e acesse **Automatizar → VBA**.
2. Crie um módulo e cole `validation/v57/Conditions57.bas` inteiro.
3. Salve o módulo, selecione `Exemplo` e execute com F5.
4. Os valores 75, 100 e 125 de A4:A6 recebem fundo verde e fonte em negrito. Os textos correspondentes em B4:B6 recebem fundo amarelo.
5. E1 mostra duas regras, E2 mostra a prioridade da regra numérica e E3 mostra seu intervalo. Execute novamente: a demonstração substitui as regras apenas em A2:B6.
6. Salve como XLSM, feche e reabra. A aceitação real no Excel/Windows ainda precisa ser feita.

O exemplo é original deste projeto. Não utiliza arquivos de terceiros nem faz acesso à rede.

## Superfície implementada

| Objeto | Recursos desta versão |
| --- | --- |
| `Range.FormatConditions` | `Add`, `Item`, índice padrão começando em 1, `Count`, `For Each`, `Delete`, `Parent`, `Application` |
| `FormatCondition` | `Modify`, `Delete`, `Type`, `Operator`, `Formula1`, `Formula2`, `AppliesTo`, `ModifyAppliesToRange`, `Priority`, `SetFirstPriority`, `SetLastPriority`, `StopIfTrue`, `NumberFormat`, `Font`, `Interior` |
| `Font` condicional | `Bold`, `Italic`, `Strikethrough`, `Underline`, `Color`, `ColorIndex`, `Parent`, `Application` |
| `Interior` condicional | `Color`, `ColorIndex`, `Pattern` sólido ou sem preenchimento, `Parent`, `Application` |

`Add` e `Modify` implementam `xlCellValue` e `xlExpression`. Os oito operadores de comparação existentes são aceitos. `Type` é obrigatório, inclusive em `Modify`. Em expressões, `Operator` e `Formula2` são ignorados; para comparações simples, `Formula2` é ignorado. `Between`/`NotBetween` exigem os dois operandos. Valores numéricos trafegam sem depender da vírgula decimal de `CStr` em pt-BR. Fórmulas seguem a sintaxe do motor, com nomes de funções em inglês e referências A1.

Novas regras assumem a primeira prioridade da planilha. As prioridades consideram todas as regras da planilha, inclusive as de outros intervalos. `StopIfTrue` começa em `True`, conforme o contrato VBA. `Modify` conserva o estilo, a identidade e a ordem da regra. Propriedades não aplicáveis ou operações fora deste subconjunto retornam erro, sem converter regras avançadas em regras simples.

Excluir pela coleção retira a formatação apenas das células do intervalo consultado, conservando a parte restante da regra e reajustando suas referências relativas. Excluir pelo objeto `FormatCondition` remove a regra inteira. `AppliesTo` pode ler várias áreas remanescentes; nesta entrega `ModifyAppliesToRange` aceita um intervalo retangular da mesma planilha.

## Identidade, desfazer e arquivos

Cada regra usa uma identidade interna seguindo o mecanismo já usado por planilhas e gráficos. Ela acompanha edições e reordenações, os snapshots de desfazer/refazer e checkpoints do interpretador, sem ser gravada como conteúdo JSON ou atributo OOXML. Uma referência excluída falha em vez de apontar para outra regra recém-criada. A cópia de um bloco de células recebe novas identidades. Transferências nativas que dividem ou recriam regras podem invalidar referências antigas; consulte novamente a coleção depois dessas operações.

As mudanças usam as transações do motor. Planilhas protegidas bloqueiam alterações; falhas não tratadas revertem a macro inteira; o desfazer agrupa a macro. Regras, fórmulas, cores e estilos são escritos pelos leitores/gravadores nativos de XLSM. Referências VBA a objetos não são mantidas entre o fechamento e a reabertura do aplicativo.

Foi necessário corrigir também a composição de fontes condicionais: `False` explícito para negrito/itálico/tachado e a remoção explícita do sublinhado devem prevalecer sobre regras inferiores e o formato da célula, inclusive na impressão. Esses estados são conservados no formato diferencial do XLSM.

## Limites

- Criação e alteração de regras avançadas (`AddColorScale`, `AddDataBar`, `AddIconSetCondition`, `AddTop10`, `AddAboveAverage`, `AddUniqueValues`) continuam pendentes. As regras nativas existentes entram na contagem, enumeração, prioridade e exclusão; não são convertidas por uma tentativa de `Modify` sem suporte.
- `Borders` condicional, cores de tema/tint, preenchimentos com outros padrões e os demais membros da API continuam pendentes. RGB e os 56 índices de paleta são suportados. Uma cor RGB fora da paleta não tem um `ColorIndex` válido: consulte `Color`.
- Não há criação de coleção a partir de `Union`/seleção com várias áreas. A consulta de `AppliesTo` lê múltiplas áreas existentes, mas a alteração aceita um retângulo.
- `General`, cor automática e ausência de preenchimento seguem a representação diferencial do motor; isso não estabelece paridade completa com todos os formatos herdados do Excel.
- Limites da ponte: 4.096 regras por planilha, 1.024 áreas por regra e 8.192 bytes por fórmula recebida. São verificados antes da edição.
- O editor mantém seu visual e ganha sugestões e assinaturas para os novos objetos. A documentação de todos os membros ainda é parcial.
- Continua pendente a execução interativa no Windows e a comparação em uma instalação real do Excel. Não confundir `cargo check` para Windows com execução nativa ou geração de instalador.

## Verificação

Na seleção principal passaram **541 testes**: 321 unitários e 14 de processo do interpretador, 139 de integração VBA do motor e 67 da interface VBA. Os 10 casos novos do motor passaram também em pt-BR, fora dessa soma. Os comandos, verificações mais amplas e resultados efetivamente executados estão em `validation/v57/RESULTADOS.md`. O script `validation/v57/run-checks.sh` reproduz as verificações principais. Os testes live precisam do interpretador correspondente indicado por `GRIDCRAFT_TEST_VBA`. O broker de testes é uma simulação de COM.

## Referências de comportamento

Consultadas apenas como documentação pública da API, sem código de outro produto:

- [FormatConditions.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.formatconditions.add)
- [FormatCondition.Modify](https://learn.microsoft.com/en-us/office/vba/api/excel.formatcondition.modify)
- [FormatCondition.ModifyAppliesToRange](https://learn.microsoft.com/en-us/office/vba/api/excel.formatcondition.modifyappliestorange)
- [FormatCondition.StopIfTrue](https://learn.microsoft.com/en-us/office/vba/api/excel.formatcondition.stopiftrue)

## Continuidade

Ampliar a ponte para regras avançadas e bordas, com testes de preservação e tipos próprios. Depois, retomar `Worksheet.Shapes` e os demais itens de `RESUME-v57.json`. Não reconstruir o editor nem reimplementar a base já existente.
