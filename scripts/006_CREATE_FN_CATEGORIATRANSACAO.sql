USE XYZADMINISTRADORA
GO

CREATE FUNCTION dbo.fn_CategoriaTransacao (@Valor DECIMAL(18,2))
RETURNS VARCHAR(20)
AS
BEGIN
    DECLARE @Categoria VARCHAR(20)

    IF @Valor > 2000
        SET @Categoria = 'Premium'
    ELSE IF @Valor >= 1000 AND @Valor <= 2000
        SET @Categoria = 'Alta'
    ELSE IF @Valor >= 500 AND @Valor < 1000
        SET @Categoria = 'Média'
    ELSE
        SET @Categoria = 'Baixa'

    RETURN @Categoria
END
GO