# GridCraft VBA v56

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Versão baseada na v55.1, núcleo GridCraft 0.20.0 e runtime 22. A entrega altera o editor egui e a ponte entre o interpretador e a pasta de trabalho. Recompile os dois juntos.

## Como usar

1. Abra uma pasta vazia e acesse **Automatizar → VBA**.
2. Abra ou crie um módulo. Para testar, copie de `Option Explicit` até `End Sub` em Cells56.bas (historical bundle reference: `validation/v56/Cells56.bas`). O exemplo grava dados de A1 até D5. Use uma pasta nova a cada execução para evitar uma nota ou regra duplicada.
3. Salve o módulo, selecione `Exemplo` e use F5. Confira em D1 a nota, em D2 o endereço do link, em D3 a lista de opções e em D4 o estado de ShowError.
4. Salve a pasta em XLSM. Reabra e confira a nota em A1, o link em B1 e a lista em C2 até C5.

## Editor

A barra lateral alterna projeto, propriedades, saída, código, formulários, navegador e permissões. As abas mostram extensão e alterações pendentes. Os seletores navegam entre módulos e procedimentos. A navegação em rascunhos utiliza as declarações em linhas simples. O editor destaca a linha ativa, usa fonte VBA de 15 pontos lógicos e mostra linha e coluna no rodapé. As cores acompanham o tema do aplicativo.

Use Ctrl+Espaço para completar, Ctrl+Shift+Espaço para ver parâmetros e F2 para navegar pelos objetos. O IntelliSense usa análise local e tipos conhecidos. Não executa a macro para sugerir membros. Prioriza membros comuns, preserva até 512 sugestões e mostra os detalhes ao lado quando há espaço. As descrições em português cobrem os membros principais. A documentação e a inferência de tipos ainda são parciais.

## Objetos e limites

- Notas clássicas com Range.Comment, AddComment, ClearComments, Worksheet.Comments, Item, Count, For Each, Author, Text, Visible, Parent e Delete. A edição ignora conversas encadeadas e impede a substituição de uma conversa por nota.
- Hyperlinks em planilhas e intervalos, com Add, Item, Count, For Each, Address, SubAddress, ScreenTip, TextToDisplay, Range, Delete e ClearHyperlinks. Use endereço externo ou destino interno por link. Uma âncora de intervalo usa a primeira célula. Sem links em formas ou abertura automática de URLs.
- Range.Validation com Add, Modify, Delete, Type, Operator, AlertStyle, Formula1, Formula2, IgnoreBlank, InCellDropdown, ShowInput, ShowError, títulos e mensagens. A alteração exige uma regra que cubra o intervalo. A leitura usa a primeira célula. O motor normaliza fórmulas e listas. Essas operações não garantem paridade completa com o Excel.
- As referências dos novos objetos acompanham o escopo da pasta e compartilham o formato de estado 22. Para continuar uma sessão que usa esses objetos, mantenha os binários da v56 juntos.

## Verificação

Foram aprovados **529 testes** no Linux x86-64 com Rust 1.100.1. Confira os registros (historical bundle reference: `validation/v56/`). A contagem soma 321 unitários e 14 de processo de craft-vba, 129 de integração VBA do motor e 65 da interface VBA. Os quatro testes novos do motor passaram também em pt-BR, fora da soma. O teste de interface usa egui_kittest com renderização por wgpu e seleciona Value com o mouse. A validação de XLSM usa o leitor e o gravador do GridCraft. A suíte de todo o aplicativo e a comparação no Excel para Windows continuam pendentes. O cargo check para Windows GNU cobre o interpretador e não produz um instalador.

### Reprodução

Na raiz dos fontes, com Rust 1.100.1, suporte a wgpu e as dependências Linux do projeto, execute os comandos abaixo. O diretório de destino precisa ser absoluto. No ambiente de teste foi usado o adaptador Vulkan por software e um perfil de desenvolvimento sem otimizações, sem informações de depuração e sem compilação incremental. O broker de teste simula COM.

```bash
set -eu
export CARGO_TARGET_DIR="$PWD/../target"
export RUST_MIN_STACK=33554432 GRIDCRAFT_VBA_LOCALE=en-US
export GRIDCRAFT_TEST_VBA="$CARGO_TARGET_DIR/debug/craft-vba"
export GRIDCRAFT_TEST_COM_BROKER="$CARGO_TARGET_DIR/debug/examples/test_broker"
export GRIDCRAFT_TEST_NATIVE_PROJECT="$PWD/validation/v33/fixtures/native.bin"
export GRIDCRAFT_TEST_UNSUPPORTED_PROJECT="$PWD/validation/v33/fixtures/unsupported.bin"
export GRIDCRAFT_TEST_FRM_FRX_DIR="$PWD/validation/v33/fixtures/containers"
export GRIDCRAFT_EDITOR_PNG="$PWD/../GridCraft-VBA-v56.png"
cargo fmt --manifest-path craft-vba/Cargo.toml -- --check
cargo test --locked --manifest-path craft-vba/Cargo.toml
cargo build --locked --manifest-path craft-vba/Cargo.toml
cargo clippy --locked --manifest-path craft-vba/Cargo.toml --all-targets -- -D warnings -A clippy::chunks_exact_to_as_chunks -A clippy::needless_range_loop -A clippy::manual_range_patterns
# Opcional, se o alvo estiver instalado
cargo check --locked --manifest-path craft-vba/Cargo.toml --target x86_64-pc-windows-gnu --all-targets
cd gridcraft
cargo build --locked -p gridcraft-com-broker --example test_broker
cargo test --locked -p gridcraft-engine --lib cmd::vba::tests:: -- --include-ignored --test-threads=3
GRIDCRAFT_VBA_LOCALE=pt-BR cargo test --locked -p gridcraft-engine --lib cmd::vba::tests::features_v56:: -- --include-ignored
cargo test --locked -p gridcraft-ui-egui --lib vba_ui:: -- --include-ignored --test-threads=1
GRIDCRAFT_VBA_EXECUTABLE="$GRIDCRAFT_TEST_VBA" cargo run --locked -p gridcraft
```

## Continuidade

A v57 deve começar por Range.FormatConditions. Restam formas, gráficos avançados, filtros de tabelas dinâmicas, mais cobertura de eventos COM e UserForms e comparação de arquivos complexos com o Excel. Consulte RESUME-v56.json.
