# GridCraft VBA v55 — Tabelas Dinâmicas no VBA (PivotCaches, PivotTables, PivotFields e PivotItems)

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Esta entrega implementa a camada VBA de Tabelas Dinâmicas (`PivotCaches`, `PivotCache`, `PivotTables`, `PivotTable`, `PivotFields`, `PivotField`, `PivotItems`, `PivotItem`, `CalculatedFields`, `Range.PivotTable` e `Workbook.RefreshAll`) diretamente sobre o motor nativo de tabelas dinâmicas do GridCraft (`gridcraft/crates/engine/src/pivot.rs` e `cmd/pivot.rs`), mantendo o formato de runtime **22** (compatível com checkpoints v15–v22), transações atômicas de undo/rollback e recusa em planilhas protegidas.

## O que mudou na v55

### 1. Ponte nativa no motor (`gridcraft/crates/engine/src/cmd/vba/pivots.rs` e `cmd/vba.rs`)
- Despacho dedicado `pivots` nos alvos `Target::Workbook` e `Target::Sheet(si)`, reutilizando `crate::pivot` (`read_source`, `refresh`, `index_cells`, `clear_output`, `distinct_labels`) e os comandos `insert.pivotTable`, `data.refreshAll`, `pivot.calculatedField` e `pivot.changeSource`.
- Toda mutação valida proteção da planilha (`sh.is_protected()`) antes de alterar o documento e executa dentro do grupo de undo da macro para rollback completo em caso de erro de execução.
- Suporte a `GetPivotData` usando `PivotLookup::find` (reconstruindo `data_index` via `pv::index_cells` quando necessário) e retornando o endereço da célula resultante como `Range`.
- Persistência nativa em `.xlsm` preservada pelo serializador existente de `Sheet.pivots`.

### 2. Objetos Excel VBA (`craft-vba/src/excel/pivots.rs`, `excel.rs` e `excel/books.rs`)
- **`Workbook.PivotCaches` / `PivotCaches` / `PivotCache`**: `Create`/`Add` (com `SourceType:=xlDatabase`, `SourceData` como `Range` ou texto), `Count`, `Item`, `For Each`, `CreatePivotTable` (com `TableDestination`, `TableName`), `Refresh`, `SourceData` (leitura/escrita), `SourceType`, `RecordCount`, `MemoryUsed`.
- **`Workbook.RefreshAll`**: atualiza todas as tabelas dinâmicas da pasta de trabalho respeitando proteção de planilhas.
- **`Worksheet.PivotTables` / `Application.PivotTables` / `Range.PivotTable`**: `Count`, `Item` (por índice ou nome), `For Each`, localização da tabela dinâmica que contém uma célula/intervalo.
- **`PivotTable`**: `Name`, `SourceData`, `PivotCache`, `TableRange1`, `TableRange2`, `RowGrand`, `ColumnGrand`, `EnableDrilldown`, `TableStyle2`, `CompactLayoutRowHeader`, `CompactLayoutColumnHeader`, `NullString`, `AddDataField`, `AddFields`, `GetPivotData`, `RefreshTable`, `ClearTable`, `RowAxisLayout`, `ShowTableStyleRowHeaders`, `ShowTableStyleColumnHeaders`, `PivotFields`, `RowFields`, `ColumnFields`, `PageFields`, `DataFields`, `HiddenFields`, `VisibleFields`, `CalculatedFields`.
- **`PivotFields` / `CalculatedFields` / `PivotField`**: `Count`, `Item`, `For Each`, `CalculatedFields.Add`, `Name`, `SourceName`, `Caption`, `Orientation`, `Position`, `Function`, `Calculation`, `NumberFormat`, `CurrentPage`, `ClearAllFilters`, `AutoSort`, `AutoSortOrder`, `AutoSortField`, `Subtotals(1)` (total automático), `RepeatLabels`, `PivotItems`, `VisibleItems`, `HiddenItems`, `Formula`, `Delete`.
- **`PivotItems` / `PivotItem`**: `Count`, `Item`, `For Each`, `Name`, `Value`, `Caption`, `Visible` (com erro 1004 ao tentar ocultar o último item visível), `ShowDetail`, `SourceName`.
- **Relocação de planilhas**: `XlObj::sheet_index` e `XlObj::set_sheet` atualizados em `excel/books.rs` para `PivotTables` e `Pivot` acompanharem movimentação/renomeação de planilhas.

### 3. Interpretador, constantes, tipos estáticos e checkpoint (`craft-vba/src/vba/`)
- **`builtins.rs`**: constantes `xlDatabase`, `xlExternal`, `xlConsolidation`, `xlScenario`, `xlPivotTable`, `xlHidden`, `xlRowField`, `xlColumnField`, `xlPageField`, `xlDataField`, `xlSum`, `xlCount`, `xlAverage`, `xlMax`, `xlMin`, `xlProduct`, `xlCountNums`, `xlStDev`, `xlStDevP`, `xlVar`, `xlVarP`, `xlUnknown`, `xlCompactRow`, `xlTabularRow`, `xlOutlineRow`, `xlNoAdditionalCalculation`, `xlRunningTotal`, `xlPercentOfRow`, `xlPercentOfColumn`, `xlPercentOfTotal`, `xlRankLargestToSmallest`, `xlRankDecending`, `xlManual`, `xlDoNotRepeatLabels`, `xlRepeatLabels` e `xlPivotTableVersion*`.
- **`interp.rs`**: preservação de referência de objetos (`Range`, `PivotField`) em `PivotCaches.Create/Add`, `PivotCache.CreatePivotTable`, `PivotTable.AddDataField` e atribuição `SourceData = Range(...)`.
- **`interp/state.rs`**: serialização/desserialização em checkpoint v22 para `pivotcaches`, `pivotcache`, `pivottables` e `pivot` (mantendo compatibilidade retroativa v15–v22).
- **`interp/expression_types.rs`**: declarações de tipo estático de host para todos os objetos e coleções de tabela dinâmica.

### Limitações conhecidas da v55
- Apenas fontes `xlDatabase` (intervalos de planilha ou nomes resolvidos pelo motor nativo) são suportadas; fontes externas/OLAP (`xlExternal`, `xlConsolidation`, `xlScenario`), Slicers/Timelines, `PivotField.LabelFilters`/`ValueFilters` avançados, agrupamento manual `Range.Group` em campo dinâmico e `Subtotals(2..12)` além do automático (`Subtotals(1)`) permanecem recusados explicitamente com erro 1004.
- `x86_64-w64-mingw32-gcc` não estava instalado neste host Ubuntu; nenhum `.exe` Windows foi vinculado nesta entrega. O alvo `x86_64-pc-windows-gnu` foi validado via `cargo +1.100.1 check --locked --target x86_64-pc-windows-gnu --all-targets` (0 avisos, 0 erros).
- Execução nativa no Windows, validação interativa na interface gráfica (abrir/executar macro/salvar/reabrir XLSM) e comparação direta com Microsoft Excel continuam pendentes.

## Validação executada no Ubuntu Linux (Rust 1.100.1)

Logs sanitizados salvos em `validation/v55/`:

- `cargo +1.100.1 fmt --manifest-path craft-vba/Cargo.toml -- --check`: **ok**.
- `cargo +1.100.1 clippy --locked --manifest-path craft-vba/Cargo.toml --all-targets -- -D warnings -A clippy::chunks_exact_to_as_chunks -A clippy::needless_range_loop -A clippy::manual_range_patterns` (`validation/v55/clippy-vba.log`): **ok** (0 avisos, 0 erros).
- `cargo +1.100.1 clippy --locked --manifest-path gridcraft/Cargo.toml -p gridcraft-engine --lib --no-deps -- -D warnings -A clippy::chunks_exact_to_as_chunks -A clippy::needless_range_loop` (`validation/v55/clippy-engine.log`): **ok** (0 avisos, 0 erros).
- `GRIDCRAFT_VBA_LOCALE=en-US cargo +1.100.1 test --locked --manifest-path craft-vba/Cargo.toml` (`validation/v55/test.log`): **321 unitários** + **14 integração de processo** = **335 aprovados**, 0 falhas (inclui 2 novos unitários em `excel::pivots::tests`).
- `GRIDCRAFT_VBA_LOCALE=pt-BR cargo +1.100.1 test --locked --manifest-path craft-vba/Cargo.toml --lib vba::interp::text_io` (`validation/v55/files55.log`): **4 aprovados**, 0 falhas.
- `GRIDCRAFT_VBA_LOCALE=pt-BR` na suíte unitária em cópia descartável com `validation/v55/fixtures-pt-BR.patch` (`validation/v55/ptlog.log`): **321 aprovados**, 0 falhas.
- `cargo +1.100.1 check --locked --manifest-path craft-vba/Cargo.toml --target x86_64-pc-windows-gnu --all-targets` (`validation/v55/wcheck.log`): **ok** (0 avisos, 0 erros).
- `gridcraft-com-broker --example test_broker` + `cargo +1.100.1 test --locked -p gridcraft-engine --lib cmd::vba::tests:: -- --include-ignored` (`validation/v55/live.log`): **123 aprovados**, 0 falhas (120 existentes + 3 novos testes live em `cmd::vba::tests::pivots_v55` cobrindo criação, campos, `AddDataField`, layout/estilo, `GetPivotData`, `For Each`, roundtrip XLSM, `PivotItems`/`CurrentPage`/`AutoSort`/`ShowDetail`/`Caption`/`CalculatedFields`/`Function`/`Calculation`/`RefreshTable`/`RefreshAll`, persistência em checkpoint v22, `ClearTable`, rollback em erro e recusa em planilha protegida).
- Macro de demonstração adicionada em `validation/v55/Pivot55.bas`.
