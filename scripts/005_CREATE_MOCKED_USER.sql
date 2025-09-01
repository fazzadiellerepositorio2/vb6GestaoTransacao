USE master;

IF NOT EXISTS (SELECT * FROM sys.server_principals WHERE name = 'supervisor')
BEGIN
    CREATE LOGIN supervisor WITH PASSWORD = 'Sdert32@#';
END

USE XYZADMINISTRADORA;

IF NOT EXISTS (SELECT * FROM sys.database_principals WHERE name = 'supervisor')
BEGIN
    CREATE USER supervisor FOR LOGIN supervisor;
END

ALTER ROLE db_owner ADD MEMBER supervisor;