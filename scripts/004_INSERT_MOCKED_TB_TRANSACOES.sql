USE [XYZADMINISTRADORA];
GO

DECLARE @N INT = 100;
DECLARE @i INT = 1;

WHILE @i <= @N
BEGIN
    INSERT INTO [dbo].[TB_TRANSACOES]
           ([Numero_Cartao]
           ,[Valor_Transacao]
           ,[Data_Transacao]
           ,[Descricao]
           ,[Status_Transacao])
    VALUES
           (
               RIGHT(CONCAT(REPLICATE('0',16), CAST(ABS(CHECKSUM(NEWID())) + @i AS BIGINT)),16),
               CAST(10 + (RAND(CHECKSUM(NEWID())) * (10000.99 - 10)) AS DECIMAL(18,2)),
               CAST(DATEADD(DAY, ABS(CHECKSUM(NEWID())) % DATEDIFF(DAY,'2025-01-01','2025-10-19') + 1, '2025-01-01') AS DATE),
               'Transação gerada automaticamente',
               'Pendente'
           );

    SET @i += 1;
END

DECLARE @CountRepetir INT = @N / 2;

WITH CTE_Selecionados AS (
    SELECT TOP (@CountRepetir) Numero_Cartao
    FROM [dbo].[TB_TRANSACOES]
    ORDER BY NEWID()
)
INSERT INTO [dbo].[TB_TRANSACOES]
       ([Numero_Cartao]
       ,[Valor_Transacao]
       ,[Data_Transacao]
       ,[Descricao]
       ,[Status_Transacao])
SELECT 
    c.Numero_Cartao,
    CAST(RAND(CHECKSUM(NEWID())) * 50000.99 AS DECIMAL(18,2)),
    CAST(DATEADD(DAY, ABS(CHECKSUM(NEWID())) % DATEDIFF(DAY,'2025-01-01','2025-10-19') + 1, '2025-01-01') AS DATE),
    'Transação repetida gerada automaticamente',
    'Pendente'
FROM CTE_Selecionados AS c
CROSS APPLY (
    SELECT TOP (1 + CAST(RAND(CHECKSUM(NEWID())) * 3 AS INT)) 1 AS x
    FROM sys.objects o1 CROSS JOIN sys.objects o2
) AS Repeticoes;
GO
