# GridCraft VBA v46 — chamadas dinâmicas

> Archived local milestone note, imported from the v58 source bundle. Its version,
> binary instructions, test counts and pending-work statements describe that earlier
> snapshot. Use the [current README](../../../README.md) and
> [v63 inventory](../../vba-community-status.md) for current support and build steps.
> Relative links were rebased where targets exist; unavailable bundle files are
> identified as historical references. No historical tests were rerun for this archive.


Base v45, checkpoint 21. Implementação de CallByName e GetObject ampliada e testada.

CallByName distingue Method/Get/Let/Set em classes e COM, aceita propriedades indexadas e referências COM/Nothing, preserva contratos de interfaces e não expõe membros privados. Inclui VBA.CallByName, VBA.GetObject e declaração As VbCallType. Argumentos nomeados de CallByName não são aceitos (contrato com ParamArray); GetObject aceita pathname/class nomeados. Adaptadores de objetos de host mantêm sua superfície existente.

GetObject sem pathname consulta objetos ativos através de GetActiveObject, sem fallback de criação. Pathname vazio usa criação explícita. Arquivos reais usam GetClassFile para verificar a classe, CreateFileMoniker/BindToObject para a classe de arquivo e IPersistFile.Load quando uma classe alternativa é explicitamente pedida.

Autorizações de sessão: vba.com recebe {progIds:[...], files:[...]}. files é opcional, limitado a 32 arquivos regulares e canonizados. O host e o broker verificam classe/caminho; GetObject(path) pode inferir a classe registrada somente dentro das classes autorizadas. Monikers arbitrários de rede/serviços e sufixos !parte não fazem parte deste bloco. A alternativa de classe requer IPersistFile; não há fallback para um objeto vazio quando Load falha.

O SDK em vendor/winsafe é um fork local declarado da versão 0.0.29, licença MIT preservada. Acrescenta wrappers de GetActiveObject/GetClassFile, atribuição indexada PUT/PUTREF e representação segura de Nothing. A aplicação mantém unsafe_code=forbid; a FFI permanece no SDK. Não se trata de uma versão nova publicada pelo upstream.

Testes nativos Linux: 295 unitários do interpretador + 7 integrações; 111 engine VBA; 15 arquivos; 30 bridge = 458 aprovados. O teste integrado COM usa um backend explicitamente sintético; ele não comprova execução de COM/ROT em Windows. O broker foi verificado por compilação para Windows. Os quatro executáveis foram recompilados em release para Windows x64 (LTO desativado; fontes egui/sistema), com inspeção PE/imports e hashes. Aceitação Windows/Excel continua pendente. Veja VALIDATION-v46.md e BUILD.md.

COM opcional Missing/ByRef, arrays e Null/Date/Decimal permanecem limitados pelo codec anterior. VBA completo e paridade integral de Excel não são alegados.
