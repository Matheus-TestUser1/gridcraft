# GridCraft VBA v33

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Byte integrado e testado junto ao host. A entrega também acrescenta ColorIndex da paleta padrão 1–56 e Parent a Font/Interior, preservando Null em leituras de formatação mista.

Passaram 357 testes. Foram 242 unitários e 7 integrações do interpretador, 81 do host VBA e 27 da ponte. A macro original de demonstração foi executada, salva em XLSM, reaberta e executada novamente. Formatação Rust passou. Clippy passou com dois avisos novos do Rust 1.100 suprimidos em código anterior desta revisão, chunks_exact_to_as_chunks e needless_range_loop.

O pacote Windows x64 foi recompilado com Rust stable 1.100.1 e MinGW GCC 14. A configuração usa opt-level 2 e LTO desativado. PE64, importações, ausência de DLL de runtime MinGW externa e SHA-256 são conferidos no pacote. A execução nativa Windows e a comparação no Microsoft Excel estão pendentes.

A migração aceita checkpoint 15, preserva nomes de abas e valores Variant antigos, e exporta versão 16. Os executáveis devem ser atualizados juntos.

O fonte inclui RESUME-v33.json, logs atuais em validation/v33, patch relativo à v32 e a demonstração samples/Byte-v33-Demo.xlsm. Pode ser usado para retomar diretamente desta versão.

## Escopo restante

Os objetos Excel receberam o incremento de Font/Interior desta entrega. Workbooks.Open/Add, operações entre arquivos, Borders, ChartObjects/PivotTables completos, impressão e paleta personalizada ainda estão pendentes. Veja VALIDATION-v33.md para os limites, incluindo a normalização de cores duplicadas e cores RGB fora da paleta.

A conversão String/Byte usa UTF-16LE. Byte final incompleto é descartado e unidades UTF-16 inválidas viram ?. Alocações seguem o orçamento existente do interpretador. A aceitação deste conjunto não representa compatibilidade integral com a linguagem VBA.
