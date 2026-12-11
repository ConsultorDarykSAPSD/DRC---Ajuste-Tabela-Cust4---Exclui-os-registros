# J_1BNFE_CUST3: alterar o Tipo de ambiente (TPAMB)

Arquivo: `Alterar_TPAMB_CUST3.xlsm` (304 registros, macro `AlterarTPAMB_CUST3`).

| Valor | Significado |
|---|---|
| **2** | Homologação / Qualidade |
| **1** | Produção |

## Como usar

1. Abra o SAP GUI logado no ambiente/mandante correto (scripting habilitado).
2. Abra o `.xlsm`, habilite edição e macros.
3. Aba **Painel**:
   - **C6**: escolha na lista o novo Tipo de ambiente (2 ou 1).
   - **C7**: request de customizing (se vazia, a macro pergunta).
4. Aba **Data**, coluna **F (Alterar?)**: `S` altera a linha, `N` não mexe. Pode apagar linhas que não quer alterar.
5. Recomendado:
   - **Diagnóstico**: só lê o SAP e escreve na aba **Log** os nós da estrutura de diálogo e as colunas da grade. Não altera nada.
   - **Teste 1 registro**: altera um único registro (empresa / filial / modelo). Confira no SAP.
6. **START**: a macro lê cada registro na tela (empresa, filial, modelo, válido desde), troca o Tipo de ambiente só nas linhas da aba Data, grava (com a request) e relê a tela para confirmar.
7. Status por linha na aba **Data** (G a J) e histórico na aba **Log**. Pode clicar START de novo: linhas OK com o mesmo valor são puladas.

## Modos de navegação (Painel C8)

- **SPRO** (padrão): mesmo caminho do SPRO usado na CUST4: empresa > filial > estrutura de diálogo > nó da CUST3 (visão `J_1BNFE_CUST3_1V`). Com **C10 = AUTO** a macro procura o nó pelo texto (“Conexões”/“Connections”). Se não achar, o erro (e o Diagnóstico) lista os nós, e você escreve a chave do nó em C10 (ex.: `03`). Grava 1 vez por filial.
- **SM30**: abre a visão de **C9** (`J_1BNFE_CUST3_1V`) direto na SM30, com todos os registros, e grava 1 vez no final. Use se o SPRO não funcionar.

## Segurança

- Não cria e não exclui registros: só muda o campo Tipo de ambiente.
- Só altera a linha da tela que bate com empresa + filial + modelo + válido desde da aba Data.
- Se o SAP já estiver com o valor escolhido, marca `OK (ja estava X)`.
- Só marca `OK` depois de gravar e reler o valor na tela.

`AlterarTPAMB_CUST3.bas` é o mesmo código do módulo, para importar manualmente se precisar.
