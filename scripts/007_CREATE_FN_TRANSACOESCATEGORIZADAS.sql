USE XYZADMINISTRADORA
GO

CREATE FUNCTION dbo.fn_TransacoesCategorizadas
(
    @DataInicio DATE,
    @DataFim DATE
)
RETURNS TABLE
AS
RETURN
(
    SELECT 
        t.Id_Transacao,
        t.Numero_Cartao,
        t.Valor_Transacao,
        dbo.fn_CategoriaTransacao(t.Valor_Transacao) AS Categoria,
        t.Data_Transacao,
        t.Status_Transacao,
        t.Descricao
    FROM TB_TRANSACOES t
    WHERE t.Data_Transacao >= @DataInicio
      AND t.Data_Transacao <= @DataFim
)
GO