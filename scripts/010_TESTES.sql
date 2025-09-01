USE XYZADMINISTRADORA
GO

--Scalar function:
SELECT [dbo].[fn_CategoriaTransacao] (50)
SELECT [dbo].[fn_CategoriaTransacao] (500)
SELECT [dbo].[fn_CategoriaTransacao] (1000)
SELECT [dbo].[fn_CategoriaTransacao] (2000)
SELECT [dbo].[fn_CategoriaTransacao] (10000)

--Table-valued function:
SELECT *
FROM dbo.fn_TransacoesCategorizadas('2025-05-01', '2026-01-31')

--Stored procedure:
EXEC dbo.sp_TotalTransacoesPorPeriodo '01/01/2025', '31/10/2025', 'Pendente';

--View:
SELECT Categoria,
       COUNT(*) AS Qtde,
       SUM(Valor_Transacao) AS Total
FROM vw_TransacoesConsolidadas
WHERE TRY_CONVERT(date, Data_Transacao, 120) BETWEEN '2025-01-01' AND '2025-12-31'
GROUP BY Categoria;