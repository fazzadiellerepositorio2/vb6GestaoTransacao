USE XYZADMINISTRADORA

--Cria a tabela principal
CREATE TABLE TB_TRANSACOES (
    Id_Transacao INT IDENTITY(1,1) PRIMARY KEY,
    Numero_Cartao CHAR(16) NOT NULL,
    Valor_Transacao DECIMAL(18,2) NOT NULL CHECK (Valor_Transacao > 0),
    Data_Transacao DATETIME NULL,
    Descricao VARCHAR(255) NULL,
    Status_Transacao VARCHAR(20) NOT NULL 
        CHECK (Status_Transacao IN ('Aprovada', 'Pendente', 'Cancelada'))
);