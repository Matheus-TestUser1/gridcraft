# GridCraft VBA v55.1 — correção sobre a v55

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Use o ZIP completo ou aplique o patch externo na raiz da v55 original com `git apply gridcraft-vba-v55.1-from-v55.patch`. Recompile o GridCraft e o craft-vba em conjunto. A nova operação de leitura `cacheSource` requer o motor atualizado. O estado VBA continua no formato 22.

## O que mudou

- Atribuir um intervalo a `PivotCache.SourceData` atualiza a referência e suas cópias feitas com `Set` após a validação do motor. A primeira criação de tabela associa ao cache o identificador nativo. A leitura da fonte, a contagem de registros, a atualização e a criação de outra tabela usam a fonte vigente. Referências expiradas geram erro. Uma atribuição inválida preserva a fonte anterior.
- A macro `validation/v55/Pivot55.bas` grava sete linhas com vetores simples. O tratamento geral de matrizes em `Range.Value` foi preservado.
- O motor agora recebe `Worksheets.Add` sem argumentos e executa `home.insertSheet` antes da aba ativa, usando as verificações nativas. A demonstração renomeia a aba para PivotSummary.

## Evidência de regressão

Na v55 original com os dois testes novos, a contagem ficou em 6 após a redução para 3 registros e a demonstração gerou erro 13. Com as linhas separadas, a execução revelou também o erro 1004 na criação da aba. Os registros de reprodução estão em `validation/v55.1/antes.log` e `intermediario.log`.

Depois da correção, a troca de intervalo muda o total de East de 350 para 550. O teste cobre um segundo identificador VBA, outra consulta à coleção, troca direta por PivotTable, intervalo inválido e retomada em uma segunda execução. O outro teste executa o corpo do .bas distribuído sem o atributo de nome do módulo que cabe ao importador. Em uma pasta vazia, BuildSalesPivotDemo grava os dados em A1:D7 da aba ativa e produz 550 em PivotSummary!H1 e 30 em H2. Use uma pasta descartável para evitar sobrescrever dados.

## Validação no Linux

Rust 1.100.1 em Debian 13 x86-64. As variáveis e os comandos principais estão no AGENTS.md. A compilação de teste do motor usou os parâmetros `--config 'profile.test.package."*".opt-level=0' --config 'profile.test.opt-level=0'` do Cargo para reduzir o tempo de compilação, sem alterar os manifestos. O broker de teste simula COM.

| Execução | Resultado |
|---|---|
| craft-vba em en-US | 321 unitários e 14 de processo aprovados |
| gridcraft-engine, cmd::vba::tests:: com --include-ignored | 125 aprovados, incluindo 5 de tabelas dinâmicas |
| pt-BR, sem alterar os testes | 4 de text_io e 5 de tabelas dinâmicas aprovados |
| pt-BR, cópia temporária com validation/v55/fixtures-pt-BR.patch | 321 unitários aprovados |
| cargo check de craft-vba para x86_64-pc-windows-gnu --all-targets | Aprovado |
| Clippy do interpretador e do motor | Aprovado com os parâmetros de lint do AGENTS.md |
| rustfmt | Aprovado nos arquivos Rust modificados |

A validação não inclui execução gráfica, binários Windows ou comparação com o Excel. A ponte continua usando uma tabela nativa por identidade de cache. Reutilizar o objeto para criar outra tabela copia a origem vigente. Não há sincronização automática posterior entre várias tabelas como em um cache compartilhado completo do Excel. A correção de Worksheets.Add cobre a chamada sem argumentos da demonstração.
