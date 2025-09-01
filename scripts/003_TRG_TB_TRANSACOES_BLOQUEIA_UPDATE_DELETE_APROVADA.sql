CREATE TRIGGER TRG_TB_TRANSACOES_BLOQUEIA_UPDATE_DELETE_APROVADA
ON TB_TRANSACOES
AFTER UPDATE, DELETE
AS
BEGIN
    SET NOCOUNT ON;

    -- Bloqueia atualização de registros já aprovados
    IF EXISTS (
        SELECT 1
        FROM deleted d
        WHERE d.Status_Transacao = 'Aprovada'
    )
    BEGIN
        RAISERROR('Não é permitido editar ou excluir transações com status Aprovada.', 16, 1);
        ROLLBACK TRANSACTION;
        RETURN;
    END
END;