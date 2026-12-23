# GridCraft VBA v31 — objetos Excel

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Entregue: Union/Intersect, intervalos com várias áreas, Address A1/R1C1/externo,
Names/Name e AutoFilter/Filters/Filter. Font e Interior escrevem em todas as áreas.
Offset/Resize preservam várias áreas; agregadores visitam todas elas. Nomes
definidos têm escopo, enumeração, RefersToRange, visibilidade, comentário e Delete.
Filtros podem ser lidos, limpos e reaplicados em uma aba inativa sem trocar a seleção.
O editor conhece os novos membros e assinaturas.

Operações sem suporte a várias áreas são recusadas, evitando agir silenciosamente
só na primeira. A álgebra é limitada e não expande colunas inteiras em milhões de
objetos. Referências preservam a grafia real da aba para acompanhar sua identidade.

Validação: 237 testes do interpretador e 71 testes VBA aprovados nesta retomada;
checagens estáticas e WASM aprovadas; Windows recompilado. Na execução anterior,
3.662 testes gerais e os dois testes novos do editor passaram. Veja VALIDATION-v31.md
para a distinção entre resultados anteriores e logs atuais.

Checkpoint 14, documentEvents 2, debugger 4, UserForms 14. Feche a versão anterior
e atualize os componentes juntos. O portable inclui inicializador, exemplos,
fontes de demonstração, relatórios, logs e manifestos SHA-256.

O modelo inteiro do Excel permanece parcial: múltiplos workbooks, ListObjects,
Charts/PivotTables completos, impressão VBA e outras APIs avançadas continuam
fora do contrato. Name é vinculado por escopo/nome: renomeação e identidade após
excluir/recriar não estão completas. Detalhes: docs/vba-objects-v31.md.

Não houve execução nativa Windows nem teste de aceitação no Excel neste ambiente.
