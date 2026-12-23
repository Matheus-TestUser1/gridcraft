# GridCraft VBA v35 — Variant/Error

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Este incremento da linguagem implementa CVErr e o subtipo Error de Variant. O código de erro é armazenado como valor e preservado em funções, variáveis, arrays Variant, coleções e checkpoints. IsError identifica o subtipo, VarType retorna vbError (10) e TypeName retorna Error. Criar um valor com CVErr não altera Err.Number.

CVErr recebe Expression, inclusive por argumento nomeado. Um Error recebido como argumento é devolvido com o mesmo código. Outros valores são convertidos a Long e o código precisa estar entre 0 e 65535. Fora dessa faixa, o erro é 5. Erros de conversão, incluindo Null e overflow de Long, mantêm o erro correspondente. Arredondamento usa o caminho numérico existente.

Atribuição implícita a número ou String e uso em operadores levantam erro 13. As conversões explícitas CByte, CInt, CLng, CLngLng/CLngPtr, CSng, CDbl, CDec, CCur e CBool usam o código numérico e respeitam os limites do tipo de destino. CStr retorna Error seguido de espaço e do código. Debug.Print e o inspetor do depurador mostram o código sem executar propriedades.

A ponte de células reconhece #NULL!, #DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A, #GETTING_DATA e #SPILL!, com suas constantes xlErr correspondentes. A atribuição de Error à célula mantém um erro real. Uma String com texto #N/A continua texto. WorksheetFunction.IfError recebe os erros de célula mapeados.

O leitor de runtime aceita versões 15 a 18, com migração Byte da versão 15. Exporta versão 18. Valores Error inválidos em checkpoints são rejeitados sem modificar o estado atual. Host e interpretador devem ser atualizados juntos.

O editor inclui sugestões e assinaturas para CVErr e IsError. A implementação usa os tipos, armazenamento, cópias e limites existentes do interpretador.

## Testes executados

O teste inicial na v34 falhou porque CVErr não estava definido. O log está em validation/v35/before.log.

Passaram 363 testes. Foram 246 unitários e 7 integrações do interpretador, 83 testes VBA do host e 27 da ponte. A suíte cobre identidade do subtipo, limites, arredondamento, conversões explícitas, falha de conversões implícitas, funções, arrays, coleções, checkpoints válidos e forjados, visualização do depurador, erros de célula e rollback de macro.

A demonstração original foi executada, salva em XLSM, reaberta e executada novamente. Foram conferidos valores calculados e armazenamento XML de uma célula com erro. Os logs atuais estão em validation/v35.

Formatação Rust passou. Clippy passou com as duas supressões de avisos novos do Rust 1.100 já documentadas na v33, chunks_exact_to_as_chunks e needless_range_loop.

Os executáveis Windows x64 foram recompilados e os PE64, importações e hashes conferidos. A execução nativa Windows e a comparação no Microsoft Excel permanecem pendentes.

## Limites

Esta entrega fecha o primeiro incremento de Variant/Error. Promoção aritmética de Variant, comparação que depende do tipo declarado, lógica de Null e coerções regionais ainda exigem trabalho.

Códigos de erro definidos pelo usuário, como 2001, são preservados na linguagem e no runtime. Sua gravação como erro de célula é recusada quando não existe representação suportada na planilha. A integração de Error em Put/Get binário, COM/ADO e controles de UserForm não foi ampliada. A propagação de erros em todos os agregadores e funções de planilha continua pendente.

Os limites existentes de objetos Excel permanecem. A impressão será integrada ao sistema de impressão do GridCraft. Consulte RESUME-v35.json para continuar deste ponto.

## Fontes públicas

https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/cverr-function
https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/7a7facef-2f52-4d08-918e-63bf6a9261ed
https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/c5c2f77f-10e8-4a81-8eac-2ea15c13db8b
https://learn.microsoft.com/en-us/office/vba/api/excel.xlcverror
