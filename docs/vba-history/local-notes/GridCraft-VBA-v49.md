# GridCraft VBA v49

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


A base do GridCraft passou de 0.16.0 para 0.20.0. A revisão integrada da branch [main](https://github.com/storytold/gridcraft/commit/894b418bf24f4366c83e35a964567c876cfe6df1) é de 19 de dezembro de 2026. A v49 é a versão desta distribuição com VBA. O formato do estado do interpretador permanece em 22.

## O que mudou

- O Excel pode guardar cores como índices da paleta. A fonte agora mantém esse vínculo depois de salvar e reabrir. O arquivo também conserva os estilos de tabela personalizados do núcleo.
- A cópia e a movimentação de folhas usam a atualização nativa das dependências dos nomes definidos. O atributo de visibilidade dos nomes criados via VBA é preservado.
- Os eventos de salvar e fechar respeitam o cancelamento da macro durante o fluxo de confirmação. Uma cópia salva com outro nome continua protegendo o arquivo original reservado para leitura.
- A impressão usa o renderizador, a seleção de páginas e o destino nativos. As dimensões de ajuste desativadas e a opção preto e branco podem coexistir.
- O interpretador externo, o editor, o depurador, os formulários suportados, os gráficos, as múltiplas pastas de trabalho e os bloqueios de arquivo da v48 foram mantidos.

## Usar e verificar

Para compilar no Windows, abra o PowerShell na raiz do código extraído e execute o comando de validation/v49/README.md. Abra gridcraft.exe com os outros três executáveis da mesma versão na pasta. Trabalhe primeiro com uma cópia de um XLSM conhecido e só habilite macros de origem confiável. O atualizador oficial distribui o GridCraft original e pode substituir esta variante.

O ZIP completo é autossuficiente quanto ao código desta variante. O Cargo baixa as dependências fixadas durante a compilação. O patch é opcional e se aplica na raiz extraída da v48, onde estão gridcraft e craft-vba. Confira a base pelo SHA-256 em UPSTREAM-v49.json. Execute primeiro `git apply --check caminho-do-patch` e em seguida `git apply --binary caminho-do-patch`, sempre numa cópia limpa. Não aplique o patch ao ZIP da v49.

## Limites

Há suporte parcial à linguagem VBA e aos objetos do Excel. A atualização das funções regionais do núcleo não completa as conversões regionais do interpretador. Continuam pendentes casos de saltos entre blocos aninhados, integração completa de DoEvents, PivotCaches/PivotTables via VBA e partes dos objetos de gráficos e COM. Em automação com diretórios restritos, o ADO SQLite baseado em arquivo fica bloqueado e o modo em memória continua disponível.

Veja VALIDATION-v49.md para os resultados e limites dos testes. UPSTREAM-v49.json registra as revisões. Os relatórios e manifestos de versões anteriores são históricos.
