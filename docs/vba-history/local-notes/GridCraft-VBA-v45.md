# GridCraft VBA v45 — Chamadas dinâmicas (código-fonte para validação)

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base: **v44**, runtime/checkpoint **21**, sem refazer as implementações anteriores. O pacote é uma alteração de código-fonte, **não** um build de Windows validado.

## O que foi implementado

- Intrínseco `CallByName`: constantes `vbMethod=1`, `vbGet=2`, `vbLet=4`, `vbSet=8`, validação dos três parâmetros obrigatórios, despacho por nome e argumentos posicionais. Reutiliza `member`/`member_assign` existentes (classes do projeto, Excel, UserForms, Dictionary, ADO etc.). Em classes do projeto diferencia `Sub/Function` de `Property Get`; atribuições seguem `Property Let`/`Property Set` existentes.
- Chamadas COM `CallByName(...,vbMethod/vbGet)` propagam explicitamente a intenção ao processo intermediário. O broker Windows passa a escolher `IDispatch::invoke_method` ou `invoke_get`, em vez de depender do fallback do despacho genérico.
- `GetObject(, "Prog.ID")` consulta a **ROT do Windows** por `GetActiveObject` e retorna a referência COM existente. Não cria objeto quando a classe não está ativa. O ProgID precisa ter autorização explícita `vba.com` na sessão do documento.
- `GetObject("", "Prog.ID")` cria uma instância nova usando a infraestrutura `CreateObject`/COM existente, de acordo com a semântica do VBA. `GetObject()` acusa argumento obrigatório ausente.
- O servidor COM mantém o protocolo da versão 1 e exige o mesmo escopo e autorizações para `attach` que para `create`.

## Limitações transparentes

- `GetObject("caminho", "Prog.ID")` e `GetObject("caminho")` **ainda não ativam arquivos por moniker**. O interpretador retorna um erro explícito 445, pois a associação de arquivos do Windows pode ativar classes diferentes das que foram autorizadas na configuração COM. Não existe bypass da lista de ProgIDs autorizados.
- A atribuição COM `vbSet` (`PROPERTYPUTREF`) e atribuições indexadas COM continuam restritas, como na v44. `CallByName` aceita argumentos posicionais; nomeados são rejeitados com diagnóstico 448 neste primeiro corte. A ponte de ADO e objetos de host preserva as limitações existentes; não foi declarada paridade geral.
- A seleção entre método e propriedade é rigorosa nas classes VBA e no COM Windows; outros adaptadores recebem a invocação pelos caminhos existentes. Passagem completa ByRef, `ParamArray` avançado e todos os diagnósticos regionais continuam sujeitos a testes contra o Excel.

## Validação

Adicionados testes unitários de `CallByName` com Dictionary, Range e classe VBA, além de guardas para `GetObject` e testes do protocolo `attach` no broker. **Esses testes ainda não foram executados:** o ambiente de trabalho não possui `cargo`/`rustc` (o workspace requer Rust 1.90/1.95). A contagem **446** é a baseline da v44, não uma nova contagem v45. Build Windows, COM ROT em Windows e comparação com Microsoft Excel pendentes.

Arquivos centrais: `craft-vba/src/vba/interp/dynamic.rs`, `craft-vba/src/vba/interp.rs`, `craft-vba/src/vba/builtins.rs`, `craft-vba/src/com.rs`, `gridcraft/crates/engine/src/vba/com.rs`, `gridcraft/crates/vba-bridge/src/automation.rs`, `gridcraft/apps/com-broker/src/windows.rs`.
