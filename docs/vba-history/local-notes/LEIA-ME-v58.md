# GridCraft VBA v58

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Comece por [GridCraft-VBA-v58.md](GridCraft-VBA-v58.md). Novas regras condicionais,
bordas e formas geométricas no VBA; macro em `validation/v58/Advanced58.bas`.
Recompile aplicativo e interpretador juntos. Resultados reais em
`validation/v58/RESULTADOS.md`. Esta entrega contém fontes, não instalador Windows.

## Histórico

# GridCraft VBA v57

Continue por [GridCraft-VBA-v57.md](GridCraft-VBA-v57.md). Esta entrega adiciona formatação condicional clássica pelo VBA, com macro original em `validation/v57/Conditions57.bas`. Recompile o aplicativo e o interpretador juntos. Fontes e validação: `validation/v57/RESULTADOS.md`. Não inclui instalador Windows.

## Histórico anterior

# GridCraft VBA v56 — editor e objetos de célula

Leia primeiro [GridCraft-VBA-v56.md](GridCraft-VBA-v56.md) e RESUME-v56.json (historical bundle reference: `RESUME-v56.json`). Use os fontes desta versão para compilar o aplicativo e o interpretador juntos. Abra **Automatizar → VBA**. A macro de teste está em `validation/v56/Cells56.bas`.

## Histórico até a v55.1

# v55.1 — Correções de tabelas dinâmicas

Leia GridCraft-VBA-v55.1.md. Recompile o GridCraft e o craft-vba da mesma versão. Execute a demonstração apenas em uma pasta de trabalho vazia.

# v55 — Tabelas Dinâmicas no VBA

Leia GridCraft-VBA-v55.md antes das notas históricas.

# v54 — Horário civil local, CStr de datas e Format/Format$

Leia GridCraft-VBA-v54.md antes das notas históricas.

# v53 — Datas e números regionais

Leia GridCraft-VBA-v53.md antes das notas históricas.

# v52 — DoEvents

Leia GridCraft-VBA-v52.md para a execução e os testes. As seções seguintes são históricas.

# v51 — GoTo e Resume

Leia GridCraft-VBA-v51.md primeiro. O restante registra as versões anteriores.

# v50 — StrConv regional

Leia GridCraft-VBA-v50.md primeiro. Abaixo está o histórico da v49 e anteriores.

# Atualização v49 — núcleo atual do GridCraft

Núcleo atualizado para `main` fixado em `894b418bf24f4366c83e35a964567c876cfe6df1` (0.20.0), preservando a camada VBA v48 e runtime 22. Leia GridCraft-VBA-v49.md, VALIDATION-v49.md, RESUME-v49.json e UPSTREAM-v49.json primeiro. Rust 1.100.1. Os textos abaixo são históricos e não substituem o relatório atual.

# Atualização v48 — Lock/Unlock (2026-12-11)

Leia GridCraft-VBA-v48.md, VALIDATION-v48.md e RESUME-v48.json primeiro. Lock/Unlock aceitam bytes Binary, registros Random e arquivo inteiro em modos textuais. Runtime **22**. Use os executáveis desta entrega juntos. O relatório distingue o protocolo cooperativo Unix da implementação nativa Windows e registra os limites. Os textos abaixo são históricos.

# Atualização v47 — gráficos VBA (2026-12-10)

Leia GridCraft-VBA-v47.md, VALIDATION-v47.md e RESUME-v47.json primeiro. ChartObjects/Chart/SeriesCollection agora usam o modelo nativo. Runtime **22**, com leitura de estados anteriores 15–21. Mantenha os quatro executáveis juntos. Os textos abaixo são históricos. PivotCaches/PivotTables e a superfície completa de gráficos VBA continuam pendentes.

# Atualização v46 — chamadas dinâmicas (2026-12-10)

Leia GridCraft-VBA-v46.md, VALIDATION-v46.md e RESUME-v46.json primeiro. CallByName Method/Get/Let/Set, propriedades indexadas, referências/Nothing, interfaces e GetObject ativo/nova instância/arquivo autorizado foram implementados. Runtime 21. Os textos das versões abaixo são históricos. A execução nativa de COM/Excel no Windows permanece pendente.

# Atualização v44

Cinco correções do bloco textual da v43. Leia GridCraft-VBA-v44.md, VALIDATION-v44.md e RESUME-v44.json. Runtime 21. O próximo foco é linguagem VBA. Os avisos abaixo são históricos.

# Atualização v43

Arquivos textuais completos: Input #, Write # e Width # implementados, e as opções Shared/Lock do Open agora têm efeito real (compatibilidade por caminho e trava advisory no SO). Runtime permanece 21. Leia RESUME-v43.json, VALIDATION-v43.md e GridCraft-VBA-v43-auditoria.md. Os avisos abaixo são históricos.

# Atualização v42

Transferências e eventos entre workbooks implementados no escopo de VALIDATION-v42.md. Leia RESUME-v42.json e GridCraft-VBA-v42-auditoria.md. Runtime permanece 21; atualize todos os executáveis juntos. Os avisos abaixo são históricos.

# Atualização v41

Leia VALIDATION-v41.md e RESUME-v41.json. Núcleo de múltiplos workbooks implementado: Add/Open/Activate, referências por documento, Copy explícito de Range entre arquivos, Save/Close e ReadOnly. Runtime checkpoint 21: atualize todos os executáveis juntos. O modelo Excel completo continua parcial; veja GridCraft-VBA-v41-auditoria.md. Os avisos abaixo são históricos.

# Atualização v40

Leia VALIDATION-v40.md e RESUME-v40.json. PageSetup básico, impressão integrada, paleta personalizada e Rows/Columns com intervalos textuais estão implementados. O modelo Excel completo ainda é parcial; consulte GridCraft-VBA-v40-auditoria.md. Runtime checkpoint 20: atualize todos os executáveis juntos. Os avisos das versões abaixo são históricos.

# Atualização v39

Leia VALIDATION-v39.md e RESUME-v39.json. StrConv, Print # e Line Input # estão implementados nos limites descritos no relatório. Checkpoint 19: atualize todos os executáveis juntos. O pacote inclui os cinco executáveis recompilados, exemplo XLSM, texto e código-fonte da macro. Os avisos abaixo sobre versões anteriores são históricos.

# Atualização v38

Consulte VALIDATION-v38.md e RESUME-v38.json. Esta versão implementa LSet, RSet e On expressão GoTo/GoSub. Checkpoint 18. A cópia de UDTs por LSet usa o formato próprio documentado no relatório. Use craft-vba.exe e o executável de testes desta entrega com os binários do host incluídos. As instruções seguintes das versões anteriores são históricas.

# Atualização v37

Consulte VALIDATION-v37.md e RESUME-v37.json. Esta versão implementa IsNumeric(Date), Randomize/Rnd e DateAdd/DateDiff/DatePart gregorianos. O checkpoint permanece 18, com randomState opcional. Use craft-vba.exe e o executável de testes desta entrega junto aos binários do host v36 incluídos. As instruções seguintes das versões anteriores são históricas.

# Atualização v36

Consulte VALIDATION-v36.md e RESUME-v36.json. Runtime checkpoint 18. Esta versão inclui promoção de Variant, comparações por tipo declarado e lógica de Null, além dos recursos anteriores. Use o conjunto completo de executáveis v36. Os comandos e protocolos citados abaixo são históricos da v32.

# Atualização v35

Consulte VALIDATION-v35.md e RESUME-v35.json. Runtime checkpoint 18. Esta versão inclui Variant/Error e CVErr, além dos recursos anteriores. Use o conjunto completo de executáveis v35. Os comandos e protocolos citados abaixo são históricos da v32.

# Atualização v34

Consulte VALIDATION-v34.md e RESUME-v34.json. Runtime checkpoint 17. Esta versão inclui Borders, Byte e propriedades Font/Interior. Use o conjunto completo de executáveis v34. Os comandos e protocolos citados abaixo são históricos da v32.

# Atualização v34

Consulte VALIDATION-v34.md e RESUME-v34.json. Runtime checkpoint 17. Esta versão inclui Borders, Byte e propriedades Font/Interior. Use o conjunto completo de executáveis v34. Os comandos e protocolos citados abaixo são históricos da v32.

# Atualização v33

Consulte VALIDATION-v33.md e RESUME-v33.json. Runtime checkpoint 16. Esta versão inclui Byte e propriedades Font/Interior. Use o conjunto completo de executáveis v33. Os comandos e protocolos citados abaixo são históricos da v32.

# GridCraft VBA v32

Extraia todo o portable e execute Abrir-GridCraft.cmd. Exemplo original:
examples/Tables-v32-Demo.xlsm; fonte: examples/TablesV32Demo.bas.

A v32 adiciona objetos VBA de tabelas. Consulte docs/vba-tables-v32.md e
VALIDATION-v32.md para o contrato e as verificações. O modelo Excel é parcial.

Atualize os executáveis juntos e feche a versão anterior antes de substituir.
Runtime checkpoint 15; UserForms 14; eventos de documento 2; depurador 4.
Windows x64 compilado; execução nativa Windows não realizada neste ambiente.
