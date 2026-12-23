# GridCraft VBA v51 — saltos entre blocos

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


A atualização parte do código final da v50. O núcleo continua em 0.20.0 (894b418b) e o formato do estado VBA permanece em 22. Somente craft-vba.exe foi recompilado. O aplicativo, a CLI e o broker COM foram conferidos com os hashes da distribuição v50.

## Comportamento

- GoTo, GoSub, On … GoTo, On … GoSub e On Error GoTo encontram rótulos em blocos internos da mesma rotina. O parser verifica referências inexistentes e duplicatas, inclusive em ramos não executados.
- Resume com destino procura o rótulo a partir do bloco da falha, preservando laços e objetos With ainda ativos. Resume 0 repete a instrução que falhou e Resume Next continua disponível.
- Um salto que entra em If ou Select Case não executa as condições nem as instruções anteriores ao destino. Em Do e While, os testes voltam a ocorrer nas iterações seguintes.
- Entrar em For ou For Each sem executar a inicialização e atingir Next produz erro 92. Uma referência a membro de um With que não foi inicializado produz erro 91. GoSub e o tratador executam em contexto separado, com restauração do With do chamador no retorno. Não há garantia de equivalência ao Excel para todas as combinações de saltos que atravessam blocos sem inicialização.

## Reprodução

Em craft-vba, com Rust 1.100.1, execute `cargo test --locked`. Para rodar apenas os casos novos, use `cargo test --locked v51_`. Os registros ficam em validation/v51. Foram aprovados 311 testes unitários e 7 de processo em Linux. Os oito testes novos cobrem os saltos entre ramos, tratamento de erro, validação dos rótulos e repetição de 2.000 saltos. A macro Fluxo.bas soma 6 à célula A1 da planilha ativa, que deve começar vazia. Use uma cópia de teste.

A compilação cruzada usou x86_64-pc-windows-gnu e MinGW-w64. O alvo Windows passou por cargo check --tests e compilação de release. A execução no Windows e a comparação com o Excel continuam pendentes. Os testes da aplicação gráfica da v49 não foram repetidos. A próxima frente proposta é DoEvents integrado à interface.
