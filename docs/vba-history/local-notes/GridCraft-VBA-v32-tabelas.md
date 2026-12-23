# GridCraft VBA v32 — objetos Excel: tabelas

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Implementados Worksheet.ListObjects, ListObject, ListRows/ListRow e
ListColumns/ListColumn. Criação, consulta, renomeação, edição, totais, filtros,
Resize, Delete e Unlist usam o motor nativo. Inclui Range.ListObject, enumeração,
argumentos nomeados/posicionais, referências entre macros e autocompletar.

Referências acompanham renomeações e recusam tabelas excluídas/recriadas.
Membros posicionais são invalidados quando a estrutura correspondente muda.
Há testes de abas inativas, proteção, erros capturados, rollback, Undo,
eventos e persistência XLSM.

Validação: 237 testes do interpretador, 79 do host VBA, duas verificações
do editor, suítes das bibliotecas afetadas e gates estáticos/WASM aprovados.
Windows x64 compilado; execução no Windows e aceitação no Excel não realizadas.
Exemplo original Tables-v32-Demo.xlsm executado, salvo e reaberto.

O modelo Excel continua parcial. Filtros permitem uma região ativa por aba;
fontes externas/XML, mudar ShowHeaders e estilos personalizados não são
implementados. Oculte totais antes de Resize. Detalhes e limites em
docs/vba-tables-v32.md e VALIDATION-v32.md.

Runtime checkpoint 15, UserForms 14, eventos de documento 2, depurador 4.
Feche a versão anterior e atualize todos os executáveis juntos.
