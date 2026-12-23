# GridCraft VBA v53 — datas e números

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base v52, estado VBA 22. Extraia o pacote inteiro e abra gridcraft.exe. O novo craft-vba.exe foi compilado para Windows x64. Os outros três executáveis são os da v52, conferidos por SHA-256. Os binários são de teste, sem otimizações. O atualizador oficial pode substituir esta variante.

## Perfil

O interpretador escolhe pt-BR quando o Windows informa o idioma regional português do Brasil. Em outros sistemas consulta LC_ALL, LC_NUMERIC e LANG nessa ordem. A alternativa padrão é en-US. Para forçar o perfil brasileiro, feche o GridCraft e execute no PowerShell na pasta extraída.

```powershell
$env:GRIDCRAFT_VBA_LOCALE = 'pt-BR'
.\gridcraft.exe
```

Use en-US para macros que recebem textos no padrão americano. O perfil afeta a interpretação de texto. Por exemplo, 1.234 representa mil duzentos e trinta e quatro no Brasil e uma fração em inglês americano. No código VBA, os literais numéricos continuam usando ponto. Val mantém o ponto decimal. A conversão verifica grupos de milhares. O perfil não lê personalizações individuais do painel regional do Windows.

## Teste em uma planilha vazia

Cole Regional53.bas em um módulo e execute Main em uma cópia de teste. Em pt-BR, A1 contém o número 12,5. A2 a A4 recebem 1.234,56, R$ 1.234,56 e 12,5%. A5 a A8 recebem 31/12/2026, quinta-feira, 31 de dezembro de 2026, 17:08 e 17:08:09, respectivamente.

CDate, DateValue, TimeValue e IsDate compartilham a leitura de datas numéricas, horários e ISO. DateValue descarta o horário. FormatDateTime aceita os cinco modos de vbGeneralDate a vbShortTime. FormatNumber, FormatCurrency e FormatPercent aceitam casas decimais, zero à esquerda, parênteses para negativos e agrupamento, inclusive por argumentos nomeados. A implementação preserva a precisão decimal de Currency e Decimal na formatação. Máscaras avançadas de Format e outros perfis regionais ficam para uma próxima etapa.

## Validação

No Linux, 314 testes unitários com a referência en-US, 12 de processo incluindo cinco casos regionais e 120 do motor VBA passaram. Os registros estão em validation/v53. Para repetir, defina GRIDCRAFT_VBA_LOCALE=en-US, rode cargo test --locked em craft-vba e siga as instruções de integração de validation/v49. O teste de processo escolhe o perfil de cada macro.

Uma execução adicional dos testes unitários originais forçada para pt-BR teve 20 falhas por entradas e expectativas americanas. Por exemplo, um dos testes exigia que R$ 1,25 fosse recusado. Em uma cópia com os dados de teste localizados, os mesmos 314 testes passaram. Para reproduzir essa rodada, na raiz de uma cópia descartável aplique `git apply --unidiff-zero validation/v53/fixtures-pt-BR.patch`, depois execute `GRIDCRAFT_VBA_LOCALE=pt-BR cargo test --locked --manifest-path craft-vba/Cargo.toml --lib` no Linux. O patch de testes não faz parte da implantação.

O interpretador foi compilado para Windows GNU x64 com Rust 1.100.1 e os testes desse alvo foram verificados com cargo check. A execução nativa da interface, detecção regional do Windows e comparação com Excel continuam pendentes.
