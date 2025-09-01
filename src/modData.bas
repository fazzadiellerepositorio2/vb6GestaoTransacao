Attribute VB_Name = "modData"
Option Explicit

Public conn As ADODB.Connection

Public Sub MFConectarBanco()
    On Error GoTo ErroHandler

    ''Err.Raise Number:=1001, Description:="Erro de teste no VB6"

    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then
            conn.Close
        End If
        Set conn = Nothing
    End If
    
    ''Feito com senha hardcoded porque é projeto teste
    Set conn = New ADODB.Connection
    conn.ConnectionString = _
        "Provider=MSOLEDBSQL19;" & _
        "Server=DANIELFAZZA-PC\MSSQLDEV2022;" & _
        "Database=XYZADMINISTRADORA;" & _
        "User ID=supervisor;" & _
        "Password=Sdert32@#;" & _
        "TrustServerCertificate=yes;" & _
        "Use Encryption for Data=False"

    conn.CursorLocation = adUseClient
    conn.Open

    Exit Sub

ErroHandler:
    MsgBox "Erro ao conectar ao banco de dados: " & Err.Description, vbCritical, "Erro"
    MFGravarLogErro "modData", Err.Number, Err.Description
    Set conn = Nothing
End Sub

Public Sub MFDesconectarBanco()
    On Local Error Resume Next

    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If

    On Local Error GoTo 0
End Sub

Public Sub MFConfigurarConexaoRelatorios(ByRef pcrTable As CRAXDRT.DatabaseTable, ByRef pcrReport As CRAXDRT.Report)

For Each pcrTable In pcrReport.Database.Tables
    pcrTable.SetLogOnInfo "MSSQLDEV2022-SA-ODBC", "XYZADMINISTRADORA", "supervisor", "Sdert32@#"
Next

End Sub

Public Function TestarConexaoODBC(DSN As String, Banco As String, Usuario As String, Senha As String) As Boolean
    Dim conn As ADODB.Connection
    Dim strConn As String

    On Error GoTo TrataErro

    ' Monta string de conexão ODBC DSN
    strConn = "DSN=" & DSN & ";DATABASE=" & Banco & ";UID=" & Usuario & ";PWD=" & Senha & ";"

    Set conn = New ADODB.Connection
    conn.Open strConn

    If conn.State = adStateOpen Then
        TestarConexaoODBC = True
        conn.Close
    Else
        TestarConexaoODBC = False
    End If

    Set conn = Nothing
    Exit Function

TrataErro:
    MsgBox "Erro ao conectar: " & Err.Description, vbCritical
    MFGravarLogErro "modData", Err.Number, Err.Description
    TestarConexaoODBC = False
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
End Function
