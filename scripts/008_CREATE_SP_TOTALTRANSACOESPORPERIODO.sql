USE XYZADMINISTRADORA;
GO

CREATE OR ALTER PROCEDURE dbo.sp_TotalTransacoesPorPeriodo
    @Data_Inicial VARCHAR(20) = NULL, 
    @Data_Final   VARCHAR(20) = NULL, 
    @Status_Transacao VARCHAR(50)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @DtIni DATETIME = NULL, 
            @DtFim DATETIME = NULL;

    IF @Data_Inicial IS NOT NULL
        SET @DtIni = CONVERT(DATETIME, @Data_Inicial, 103);

    IF @Data_Final IS NOT NULL
        SET @DtFim = CONVERT(DATETIME, @Data_Final, 103);

    SELECT 
        Numero_Cartao,
        SUM(Valor_Transacao) AS Valor_Total,
        COUNT(*) AS Quantidade_Transacoes,
        Status_Transacao
    FROM TB_TRANSACOES
    WHERE Status_Transacao = @Status_Transacao
      AND (@DtIni IS NULL OR Data_Transacao >= @DtIni)
      AND (@DtFim IS NULL OR Data_Transacao <= @DtFim)
    GROUP BY Numero_Cartao, Status_Transacao;
END;
GO
