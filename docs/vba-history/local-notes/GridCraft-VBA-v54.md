# GridCraft VBA v54 — horário civil local, CStr de datas e Format/Format$

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base v53, estado VBA 22, núcleo GridCraft 0.20.0 (`UPSTREAM-v49.json`), Rust 1.100.1.

## Reprodução prévia dos defeitos da v53

Antes da correção, o binário `craft-vba` da v53 foi executado para reproduzir os achados da auditoria (`GridCraft-v53-auditoria-real.md`):

1. **Horário civil local (`Now`, `Date`, `Time`, `Timer`)**: com `TZ=America/Recife` e `TZ=UTC` (horário real 09:31 em Recife / 12:31 UTC), ambos os perfis devolveram `Hour=12 TimerHr=12 Time=12:31:41 PM Date=12/21/2026`, confirmando uso direto de UTC sem fuso local.
2. **`CStr(Value::Date)` em `en-US`**: com `GRIDCRAFT_VBA_LOCALE=en-US`, `CStr(DateSerial(2026, 12, 31))` devolveu `"46387"`, `CStr(TimeSerial(17, 8, 9))` devolveu `"0.713993055555556"` e `CStr(DateSerial(2026, 4, 3) + TimeSerial(17, 8, 9))` devolveu `"46115.7139930556"`.
3. **`Format` moeda nomeada em `pt-BR`**: `Format(1234.56, "Currency")` devolveu `"$1,234.56"` em vez de `"R$ 1.234,56"`.

## Alterações implementadas

### 1. Horário civil local (`Now`, `Date`, `Date$`, `Time`, `Time$`, `Timer`)
- Habilitado o recurso `clock` da dependência `chrono` (`=0.4.45`, já presente no projeto e no núcleo GridCraft; dependências transitivas MIT/Apache-2.0 fixadas em `craft-vba/Cargo.lock`), mantendo `unsafe_code = "forbid"`.
- `now()`, `Now`, `Date`, `Date$`, `Time`, `Time$` e `Timer` em `craft-vba/src/vba/builtins.rs` (e `Randomize` sem argumento em `craft-vba/src/vba/random.rs`) passam a derivar do relógio civil local do sistema (`chrono::Local`), respeitando fuso horário, horário de verão (DST) e mudança de dia sem deslocamento fixo.
- `Timer` calcula segundos desde a meia-noite local diretamente de `num_seconds_from_midnight() + nanosecond / 1e9` (com contenção para segundo bissexto em `[0, 86400)`), preservando precisão sub-segundo sem perda de bits por subtração do serial de dia.
- Idioma regional (`GRIDCRAFT_VBA_LOCALE` / locale) e fuso horário (`TZ` / SO) permanecem independentes.

### 2. `CStr` e conversão textual de `Value::Date`
- Removida a restrição `if brazil()` no caminho de `CStr` para `Value::Date` em `craft-vba/src/vba/builtins.rs`.
- `Value::to_str()` em `craft-vba/src/vba/value.rs` agora delega `Value::Date` para `regional::format_date_general`, corrigindo também concatenação (`&`), atribuição implícita a `String` e `Format(dt)` sem máscara tanto em `en-US` quanto em `pt-BR`.
- Datas puras formatam como data curta (`12/31/2026` / `31/12/2026`), horas puras e época `0` formatam como hora longa (`5:08:09 PM` / `17:08:09`, `12:00:00 AM` / `00:00:00`) e data+hora formatam ambos.
- Preservadas sem alteração: serialização interna do checkpoint v22 (`["date", serial]` em `interp/state.rs`), escrita universal de `Write #` (`#yyyy-mm-dd hh:mm:ss#` em `interp/text_io.rs`) e gravação binária/aleatória (`f64` IEEE-754).

### 3. Expansão de `Format` e `Format$`
Novo módulo `craft-vba/src/vba/format.rs`, com argumentos nomeados (`Expression`, `Format`, `FirstDayOfWeek`, `FirstWeekOfYear`) em `craft-vba/src/vba/strings.rs` e tipagem de `Format$` em `interp/expression_types.rs`.

Cobertura implementada nesta versão:
- **Formato vazio/omitido**: formatação geral coerente com o perfil ativo (`en-US` ou `pt-BR`).
- **Formatos nomeados numéricos (9)**: `General Number`, `Currency` (regional: `$1,234.56` / `($1,234.56)` em `en-US`; `R$ 1.234,56` / `-R$ 1.234,56` em `pt-BR`), `Fixed`, `Standard`, `Percent`, `Scientific`, `Yes/No`, `True/False`, `On/Off`.
- **Formatos nomeados de data/hora (7)**: `General Date`, `Long Date`, `Medium Date` (`dd-mmm-yy` regional), `Short Date`, `Long Time`, `Medium Time` (`hh:mm AM/PM`), `Short Time`.
- **Máscaras numéricas personalizadas**:
  - 1 a 4 seções separadas por `;` (`positivo;negativo;zero;nulo`), com fallback de seções vazias para a seção positiva conforme documentação Microsoft Learn (`$#,##0;;\Z\e\r\o`).
  - Placeholders `0`, `#`, `.` (separador decimal regional), `,` (agrupamento regional de milhares e escala por vírgulas finais `/1000` por vírgula), `%`, notação científica (`E+`, `E-`, `e+`, `e-`), literais com `"..."`, `\c` e literais embutidos/prefixo/sufixo.
  - Precisão decimal exata para `Currency`, `Decimal` e `LongLong` em máscaras decimais não científicas.
- **Máscaras de data/hora personalizadas (tokenizador de passada única)**:
  - `c`, `d`, `dd`, `ddd`, `dddd`, `ddddd`, `dddddd`, `w`, `ww`, `m`, `mm`, `mmm`, `mmmm` (com regra contextual VBA: `m`/`mm` após `h`/`hh` ou antes de `s`/`ss` formata minutos), `q`, `y`, `yy`, `yyyy`, `h`, `hh` (12h quando há marcador AM/PM, 24h caso contrário), `n`, `nn`, `s`, `ss`, `ttttt`, `AM/PM`, `am/pm`, `A/P`, `a/p`, `AMPM`, `/`, `:`, literais `"..."` e `\c`.
  - `FirstDayOfWeek` (`1..=7`) e `FirstWeekOfYear` (`1..=3`) reutilizando as regras de semana de `dates.rs` (`vbUseSystem` = `0` segue rejeitado explicitamente com erro 5).
- **Máscaras básicas de texto**: `<`, `>`, `@`, `&`, `!` e segunda seção para vazio/`Null`.

### Limitações conhecidas de `Format` e da entrega v54
- Não cobre personalizações individuais do painel regional do Windows (NLS), tags de cor/condição em máscaras (`[Red]`, `[>100]`), calendários não gregorianos nem perfis regionais além de `en-US` e `pt-BR`.
- Comparação textual (`Option Compare Text`, `StrComp`, `InStr`) segue baseada em minúsculas Unicode, sem colação linguística regional completa do Windows.
- O compilador MinGW-w64 (`x86_64-w64-mingw32-gcc`) não estava instalado neste host Linux; portanto nenhum executável `.exe` Windows foi vinculado nesta entrega. O alvo `x86_64-pc-windows-gnu` foi validado via `cargo +1.100.1 check --locked --target x86_64-pc-windows-gnu --all-targets` (0 avisos, 0 erros).
- Execução nativa no Windows, interface gráfica (abrir/executar macro/salvar/reabrir XLSM) e comparação direta com Microsoft Excel continuam pendentes.

## Validação executada no Ubuntu Linux (Rust 1.100.1)

Logs sanitizados salvos em `validation/v54/`:

- `cargo +1.100.1 fmt --manifest-path craft-vba/Cargo.toml --check`: **ok**.
- `cargo +1.100.1 clippy --locked --manifest-path craft-vba/Cargo.toml --all-targets -- -D warnings -A clippy::chunks_exact_to_as_chunks -A clippy::needless_range_loop -A clippy::manual_range_patterns`: **ok** (0 avisos, 0 erros).
- `GRIDCRAFT_VBA_LOCALE=en-US cargo +1.100.1 test --locked --manifest-path craft-vba/Cargo.toml` (`validation/v54/test.log`): **319 unitários** + **14 integração de processo** = **333 aprovados**, 0 falhas. Inclui testes com instante controlado `2026-12-21T01:30:00.250Z` em `America/Recife` (`20/12/2026 22:30:00`, `Timer = 81000.25`), `UTC` (`21/12/2026 01:30:00`) e `America/New_York` (EST inverno, EDT verão e transições DST de primavera/outono), combinando `en-US` e `pt-BR` independentemente.
- `GRIDCRAFT_VBA_LOCALE=pt-BR` nos 4 testes de `Write #`/`Input #` e texto regional (`validation/v54/files54.log`): **4 aprovados**, 0 falhas.
- `GRIDCRAFT_VBA_LOCALE=pt-BR` na suíte unitária em cópia descartável com `validation/v54/fixtures-pt-BR.patch` (`validation/v54/ptlog.log`): **319 aprovados**, 0 falhas.
- `cargo +1.100.1 check --locked --manifest-path craft-vba/Cargo.toml --target x86_64-pc-windows-gnu --all-targets` (`validation/v54/wcheck.log`): **ok** (0 avisos, 0 erros).
- `gridcraft-com-broker --example test_broker` + `cargo +1.100.1 test --locked -p gridcraft-engine --lib cmd::vba::tests:: -- --include-ignored` (`validation/v54/live.log`): **120 aprovados**, 0 falhas (1.533 testes de outras áreas do motor filtrados, como na v53).
- Macro de demonstração adicionada em `validation/v54/Regional54.bas`.
