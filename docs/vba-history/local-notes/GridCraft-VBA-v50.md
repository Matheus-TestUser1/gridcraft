# GridCraft VBA v50 — StrConv

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Esta versão amplia o interpretador da v49 final. A base do GridCraft permanece em 894b418b (0.20.0), o protocolo e o estado VBA continuam em 22. O aplicativo, a CLI e o broker COM são os binários da v49 verificados por SHA-256. Apenas craft-vba.exe precisa ser substituído em uma instalação v49. Para evitar misturar arquivos, extraia o ZIP portátil em uma pasta nova.

## Comportamento

No Windows, quando o LCID é omitido, zero ou 1024, o interpretador usa GetUserDefaultLCID para o idioma e GetACP para os bytes. Para LCIDs explícitos consulta GetLocaleInfoW com LOCALE_IDEFAULTANSICODEPAGE. Fora do Windows há uma tabela de localidades e o padrão permanece 1033/1252. Para resultados previsíveis use um LCID explícito. O idioma da interface não configura o StrConv.

O conversor usa encoding_rs para as páginas 874, 932, 936, 949, 950, 1250 a 1258 e 65001. A leitura respeita a página selecionada mesmo quando os primeiros bytes parecem um BOM. Há tratamento de sigma grego no fim das palavras, i turco e azeri e conversão de katakana de meia largura com sinal sonoro para hiragana. O exemplo em validation/v50/Regional.bas escreve nas células A1 a A3 da planilha ativa. Use uma cópia de teste.

## Validação e limites

Rust 1.100.1. Em craft-vba, cargo test --locked passou em 303 testes unitários e 7 de processo no Linux, incluindo cinco novos testes. A macro de integração executou no interpretador com planilha simulada. A verificação para Windows usa cargo check --tests --locked --target x86_64-pc-windows-gnu. O executável foi compilado em release para esse alvo com MinGW-w64, nível 1, LTO desligado e 32 unidades de geração de código. Os testes não foram executados no Windows ou no Excel. Os resultados da v49 são históricos.

Não há paridade de todas as regras linguísticas do Windows. Os mapeamentos da biblioteca podem divergir do Windows em caracteres específicos. Páginas sem suporte, dados inválidos e caracteres não representáveis continuam retornando erro 5 em vez de uma substituição silenciosa. O limite de tamanho anterior foi mantido. A revisão não altera datas, números, fluxo de controle ou DoEvents.

Referência da linguagem em https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/strconv-function
