# GridCraft VBA v52 — DoEvents

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base v51, núcleo 0.20.0 e estado VBA 22. Use os quatro executáveis juntos.

## Teste manual

Extraia o pacote e abra gridcraft.exe. Em uma pasta de trabalho de teste, copie DoEvents.bas para um módulo padrão. Execute Main pelo editor. A1 deve avançar até 100, B1 deve receber 0 e C1 deve mostrar OK. Execute novamente e cancele durante a contagem. As células devem voltar aos valores anteriores à segunda execução. O cancelamento da planilha não desfaz efeitos externos, como arquivos já gravados. Autorize apenas macros confiáveis.

## Escopo

O interpretador processa eventos de documento pendentes e envia as alterações ao host. Em execução cooperativa, inclusive nos eventos de documento iniciados pela interface, o motor aguarda a próxima consulta vba.poll para responder. A interface solicita uma nova atualização. A sessão continua ocupada e impede uma segunda macro. A espera é independente da fila de formulários modais.

DoEvents aceita zero argumentos e retorna o inteiro 0. Argumentos inválidos geram o erro 450. A execução síncrona vba.run e hosts sem a opção cooperativeEvents cedem a execução ao agendador do sistema, sem aguardar a interface. A integração não bombeia diretamente a fila Win32 nem permite a reentrada arbitrária de macros. Os limites de tempo e instruções continuam ativos. Em laços grandes, chame DoEvents periodicamente, pois cada chamada cooperativa espera uma nova consulta.

## Reprodução

Em craft-vba, execute cargo test --locked. Para o motor, siga a seção de integração Linux de validation/v49/README.md com os caminhos desta versão. O teste live_v52_doevents_yields_flushes_and_can_cancel utiliza o processo real. O script de compilação Windows em validation/v49 compila a árvore atual e usa o nome histórico na pasta de saída.

Os binários Windows desta entrega foram compilados no Linux com Rust 1.100.1 e MinGW x64, perfil release sem otimizações e sem LTO para reduzir o consumo de memória da compilação. O desempenho pode diferir da compilação otimizada. A execução gráfica nativa e a comparação com o Excel permanecem pendentes.

## Resultados no Linux

Passaram 314 testes unitários do interpretador, 7 de processo e 120 da seleção VBA do motor, incluindo os testes de integração habilitados explicitamente. A seleção excluiu 1.533 testes de outras áreas do motor. O caso da v52 confirmou duas pausas com os valores intermediários 1 e 2, retorno zero, bloqueio de uma segunda macro, cancelamento com reversão e conclusão síncrona. Os registros ficam em validation/v52.
