# GridCraft VBA v44 — correções do bloco textual

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base: v43, sem refazer incrementos anteriores. Runtime permanece 21.

Correções: abertura recusada não trunca nem publica canais; compartilhamento simétrico entre processos participantes; Width preserva CR/LF/CRLF; Input não aceita campo não delimitado no EOF. O conteúdo e o cursor são preservados na recusa da leitura.

O protocolo de compartilhamento v1 usa arquivos auxiliares vazios no diretório temporário do sistema. Cada modo de acesso/restrição mantém uma trava compartilhada durante a vida do canal, e um gate serializa a verificação de conflitos e a publicação. Não usa PIDs ou registros persistentes como prova de liveness. Ao encerrar um processo, o SO libera as travas; fechar um canal não remove o registro de outros. Os auxiliares não são apagados em Close para evitar que processos travem inodes diferentes. Há no máximo 24 modos e um gate por caminho de arquivo utilizado. Um gate ocupado é tentado por até 64 intervalos de 1 ms antes de retornar erro 70.

As identidades são caminhos canônicos, com chave estável; aliases por hard links, namespaces temporários diferentes e clientes anteriores à v44 não compartilham necessariamente o mesmo protocolo. Os locks são cooperativos. Aplicativos que não usam o protocolo não estão sujeitos à matriz completa; uma trava exclusiva externa no arquivo de dados é verificada antes da abertura. Não é uma implementação dos comandos Lock # / Unlock # por intervalos de bytes.

No Windows, uma trava compartilhada no arquivo de dados também impede escrita pelo próprio dono. Por isso os modos compatíveis usam essa trava como verificação breve; a matriz permanece garantida pelos auxiliares. Lock Read Write mantém a trava exclusiva do arquivo. Em Unix, o arquivo permanece com trava compartilhada nos modos compatíveis. Não há troca de trava dos canais existentes para tentar uma nova abertura.

Fontes públicas consultadas: Microsoft Learn Open/Input e MS-VBAL 5.4.5.1/5.4.5.10; Rust std::fs::File; Microsoft LockFileEx. A compatibilidade com o Excel nos pontos de divergência já descritos na v43 continua pendente. Nenhuma alegação de paridade VBA completa.

Próxima frente: somente linguagem VBA. Lock #/Unlock #; StrConv/NLS/BSTR; CallByName/GetObject; DoEvents e integração de eventos; coerções regionais de datas. Objetos Excel não são o próximo bloco desta revisão.

As restrições do protocolo pressupõem participantes cooperativos v44. Para reprodução da validação e avisos de Clippy preexistentes, veja VALIDATION-v44.md. A compilação Windows usa o GCC MinGW posix 14 com CRT estático e as fontes padrão do egui/sistema. A execução nativa do pacote ainda requer verificação no Windows.

Entrega: 446 testes aprovados, seis reproduções anteriores corrigidas e quatro executáveis Windows compilados a partir destas fontes. Detalhes em VALIDATION-v44.md e windows-artifacts.json. Abra Abrir-GridCraft.cmd no portable.
