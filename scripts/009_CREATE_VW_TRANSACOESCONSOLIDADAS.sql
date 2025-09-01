USE XYZADMINISTRADORA
GO

CREATE VIEW vw_TransacoesConsolidadas AS
SELECT
    t.Id_Transacao,
    t.Numero_Cartao,
    t.Valor_Transacao,
    dbo.fn_CategoriaTransacao(t.Valor_Transacao) AS Categoria,
    t.Data_Transacao,
	CONVERT(VARCHAR(10), Data_Transacao, 103) AS Data_Transacao_BR,
    t.Descricao,
    t.Status_Transacao
FROM TB_TRANSACOES t;
GO