# GridCraft VBA v43 — arquivos textuais

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


5 de dezembro de 2026. Continuação da v42. Primeiro bloco pendente da linguagem implementado sobre o backend de arquivos autorizados da v39: `Input #`, `Write #`, `Width #` e as opções `Shared`/`Lock` do `Open`. `Print #` e `Line Input #` seguem com a semântica v39, sem mudanças. Nenhum comportamento foi inventado: as regras vêm do [MS-VBAL] e do Office VBA Language Reference, e cada divergência entre as duas fontes está registrada como pendência de comparação no Excel.

## Entregue

| Frente | Comportamento |
|---|---|
| `Write #` | Mesma output-list de `Print #` (expressões, `Spc`, `Tab`, `,`/`;`); strings cercadas de aspas, sem dobrar aspas embutidas; `#TRUE#`/`#FALSE#`, `#NULL#`, `#ERROR n#`; datas no formato universal `#yyyy-mm-dd hh:mm:ss#` escrevendo só a parte fornecida; números com `.` decimal, sem espaços; vírgula entre itens; `\r\n` no fim salvo se o último item termina em `;`/`,`; `Write #n,` escreve linha em branco |
| `Input #` | Leitura dirigida pelo tipo declarado ([MS-VBAL] 5.4.5.10): `String` lê entre aspas ou até `,`/fim de linha; `Boolean` aceita `#TRUE#`/`#FALSE#` e recusa dado numérico com erro 6; `Date` exige literal `#…#`, senão erro 6; tipos numéricos fazem a coerção do texto numérico e recebem 0 em dado não-numérico; `Variant` recebe aspas, `#NULL#`, `#ERROR n#` e datas; campo entre aspas em tipo não-String recebe o valor padrão; EOF no meio do campo é erro 62; arrays/objetos inteiros e UDTs completos são recusados em compilação |
| `Width #` | Largura 0–255 (erro 5 fora da faixa, erro 6 no overflow do Integer antes); `0` = ilimitado, padrão; sem efeito em canais Binary/Random ([MS-VBAL] 5.4.5.7); estado por canal, aplicado a `Print #` e `Write #`: a linha quebra quando atinge a largura, `Spc` reduz por módulo e mantém o resto, `Tab(n)` além da largura reduz por módulo |
| `Open` locks | `Shared` (padrão quando omitido), `Lock Read`, `Lock Write`, `Lock Read Write`; todo `Open` do mesmo caminho nesta instância é verificado contra as travas existentes (erro 70); a trava também é real no SO: o host toma a trava advisory no handle autorizado (`std::fs::File::try_lock`/`try_lock_shared`) e outros processos a observam; modos `Output`/`Append` mantêm associação exclusiva com o caminho entre todos os workbooks (erro 55) |

A leitura de `Input #` é por variável: o host lê o campo sem avançar o cursor (op `field`), o interpretador mapeia o campo ao tipo declarado, `store` faz a Let-coerção e só então o cursor avança (op `advanceField`) — o mesmo padrão peek/advance da v39, então uma coerção que falha não consome o campo. A plataforma oferece dois tipos de trava advisory; `Lock Read` mapeia para a exclusiva (a única forma de negar leitores cooperativos também nega escritores — aproximação documentada), `Lock Write` para a compartilhada.

## Validação

Passaram **439 testes selecionados**, sem falhas: 287 unitários e 7 integrações do interpretador (v42: 284+7), 109 testes VBA do host incluindo o novo caso vivo v43 (v42: 108), 9 do backend de arquivos (v42: 5) e 27 da ponte. Não há dupla contagem dos testes focados.

Os casos novos cobrem: formatação exata de `Write #` (aspas, `#NULL#`, `#ERROR 2001#`, datas universais com hora/data/época, `Empty` como `""`); `Input #` por tipo declarado com aspas, literais `#…#`, campos vazios e campo entre aspas em tipo numérico; erro 62 no EOF e em aspas/literais não terminados; erro 7 em campo além de 1 MiB; erro 6 de Boolean com dado numérico e de Date sem `#`; `Width #` quebrando expressão caractere a caractere e `Spc`/`Tab` com módulo; trava de SO real observada por um segundo handle no teste; conflitos 70 entre workbooks no mesmo arquivo; erro 55 entre modos sequenciais em grants diferentes; isolamento de canal para largura; e regressão de `Print #`/`Line Input #`, Binary/Random, Get/Put e múltiplos workbooks nas suítes existentes.

A demonstração usa o CLI real (`tools/build-text-v43-demo.py`): round-trip `Write #`/`Input #` com data universal e `CVErr`, `Width #` com o exemplo documentado de 5 colunas por linha, travas com erro 70/55 capturados pela macro, salvar/reabrir/reexecutar XLSM e bytes Windows-1252 conferidos em disco.

Rustfmt e Clippy passaram, mantidas somente as duas supressões históricas do Rust 1.100 (chunks_exact_to_as_chunks e needless_range_loop). O engine passou em `cargo check` para wasm32-unknown-unknown. Quatro dos cinco executáveis Windows foram recompilados e verificados como PE64 com importações (craft-vba.exe, gridcraft-cli.exe, gridcraft-com-broker.exe e o executável de testes do interpretador, com llvm-mingw no link e libgcc do MinGW-w64 para -lgcc/-lgcc_eh); o gridcraft.exe não foi compilado nesta revisão: o aplicativo exige mais memória de link/compilação do que este ambiente oferece e a tentativa terminou por falta de memória. Ele não foi reutilizado da v42: o pacote portable traz apenas os quatro executáveis desta compilação. Não houve execução nativa Windows, comparação no Microsoft Excel ou teste de impressora física. A suíte integral de todas as outras áreas do GridCraft não foi executada.

## Exemplo e continuidade

- samples/Text-v43-Demo.xlsm e samples/Text-v43-Demo.txt: macros Text43.Main, Text43.Wrap e Text43.Locks.
- gridcraft/examples/vba/text_v43/TextFilesDemo.bas: módulo original.
- tools/build-text-v43-demo.py: reprodução pelo CLI, com GRIDCRAFT_CLI e GRIDCRAFT_VBA_EXECUTABLE definidos.
- docs/vba-text-files-v43.md: contrato detalhado, fontes e divergências registradas.
- RESUME-v43.json: ponto de continuação, testes e pendências.

O formato do runtime continua **21**: largura e trava são estado de canal por sessão e não entram no checkpoint do interpretador. Os formatos 15–21 anteriores continuam aceitos. Instale os executáveis da entrega juntos.

## Limites explícitos

- Aspas embutidas não são dobradas por `Write #` nem reprocessadas por `Input #`: as duas fontes Microsoft documentam exatamente esse round-trip quebrado; evitar strings com aspas em `Input #`.
- `Write #` de `Empty` escreve `""` (MS-VBAL); a página do Office diz que nada é escrito — registrado para comparação no Excel.
- `Input #` em `Variant` com campo numérico sem aspas recebe a String dos caracteres (MS-VBAL: concatena e Let-coerce ao tipo declarado); a página do Office sugere atribuição "sem modificação" — registrado para comparação no Excel.
- Campo numérico lê a área inteira até `,`/fim de linha (necessário para o "não-numérico → 0" do Office); o MS-VBAL posiciona o cursor no primeiro caractere não-numérico — registrado para comparação no Excel.
- `Lock Read` mapeia para a trava exclusiva do SO: negar leitores cooperativos também nega escritores; a plataforma não oferece trava só de negação de leitura.
- As travas são advisory: processos cooperativos as observam. `Lock #`/`Unlock #` (declarações de intervalo de bytes em arquivo aberto) seguem pendentes, como na v39.
- `Input #` aceita múltiplas `Open` compatíveis do mesmo caminho (padrão `Shared`); a leitura é sequencial por campo, sem reentrada de handler durante um `Input #`.
- Localidade: `Write #` é todo em `.` decimal e data universal; a localidade regional de impressão da v39 (documento já registrado) permanece pendente para `Print #` de datas.
- Os limites da v42 continuam: um arquivo autorizado por workbook, arquivos comuns até 8 MiB, campos e linhas até 1 MiB, números de arquivo 1–511 por workbook.

## Contratos públicos

- https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/writestatement
- https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/inputstatement
- https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/widthstatement
- https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/open-statement
- MS-VBAL 5.4.5.1, 5.4.5.7, 5.4.5.8, 5.4.5.9, 5.4.5.10 (v20140424)

Implementação e exemplos originais a partir do código do projeto e das especificações públicas.
