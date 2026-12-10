# Renovação J_1BNFE_CUST4: 01.09.2026 → 01.12.2026

Arquivo: `Renovar_CUST4_01122026.xlsm` (318 registros, macro `RenovarCUST4`).

1. Abra o SAP GUI logado no ambiente/mandante correto (scripting habilitado).
2. Abra o `.xlsm`, habilite edição e macros, preencha a request em **Painel!C8**.
3. Recomendado: botão **Teste 1 filial** e conferir no SAP.
4. Botão **START**:
   - Etapa 1: para cada linha, "Criar com cópia" do registro 01.09.2026 do modelo e grava com 01.12.2026 (salva linha a linha).
   - Etapa 2: só se todas as linhas da Etapa 1 estiverem OK, exclui os registros 01.09.2026 (salva uma vez por empresa).
5. Status por linha na aba **Data** (J–M) e histórico na aba **Log**. Pode clicar START de novo: linhas OK são puladas.

Com **Validar na grade = SIM** a macro lê modelo + data na grade antes de copiar/excluir, não duplica registro que já existe com a nova data e só exclui o antigo se o novo do mesmo modelo existir.
Se a leitura da grade falhar no seu layout, mude para NÃO: aí usa a posição calculada (2·k), como no ciclo anterior.

`RenovarCUST4.bas` é o mesmo código do módulo, para importar manualmente se precisar.
