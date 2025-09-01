VERSION 5.00
Begin VB.Form fRelTransacoes 
   Caption         =   "Relatório de Transações"
   ClientHeight    =   2310
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5445
   LinkTopic       =   "Form1"
   ScaleHeight     =   2310
   ScaleWidth      =   5445
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCaminhoExportacao 
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1200
      Width           =   5055
   End
   Begin VB.TextBox txtDataFinal 
      Height          =   375
      Left            =   1680
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   360
      Width           =   1455
   End
   Begin VB.TextBox txtDataInicial 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   360
      Width           =   1455
   End
   Begin VB.CommandButton cmdGerarRelatorio 
      Caption         =   "Gerar Relatório"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   1800
      Width           =   5175
   End
   Begin VB.Label Label3 
      Caption         =   "Caminho do arquivo Excel:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   960
      Width           =   2535
   End
   Begin VB.Label Label2 
      Caption         =   "Data Término"
      Height          =   255
      Left            =   1680
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Data Início"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   1095
   End
End
Attribute VB_Name = "fRelTransacoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public parentForm As Form

Dim caminhoModelo As String

Private Sub Form_Load()
    Dim primeiroDiaAnterior As Date
    Dim ultimoDiaAnterior As Date
    Dim hoje As Date
    
    MFAjustarFormulario Me

    hoje = Date
    primeiroDiaAnterior = DateSerial(Year(hoje), Month(hoje) - 1, 1)
    ultimoDiaAnterior = DateSerial(Year(hoje), Month(hoje), 0)
    
    txtDataInicial.Text = Format$(primeiroDiaAnterior, "dd/mm/yyyy")
    txtDataFinal.Text = Format$(ultimoDiaAnterior, "dd/mm/yyyy")
    
    caminhoModelo = App.Path & "\data"
    txtCaminhoExportacao.Text = App.Path & "\var"
End Sub

Private Sub cmdGerarRelatorio_Click()
    On Error GoTo TratarErro
    
    Dim crApp As CRAXDRT.Application
    Dim crReport As CRAXDRT.Report
    Dim dataInicial As Date
    Dim dataFinal As Date
    Dim crExportOpts As CRAXDRT.ExportOptions
    Dim crTable As CRAXDRT.DatabaseTable
    Dim caminhoRelatorio As String
    Dim caminhoExcel As String
    Dim timestamp As String
    
    If Not IsDate(txtDataInicial.Text) Then Exit Sub
    If Not IsDate(txtDataFinal.Text) Then Exit Sub

    caminhoRelatorio = Trim(txtCaminhoExportacao.Text)
    If Len(caminhoRelatorio) = 0 Then Exit Sub
    If Dir(caminhoRelatorio, vbDirectory) = "" Then MkDir caminhoRelatorio

    dataInicial = CDate(txtDataInicial.Text)
    dataFinal = CDate(txtDataFinal.Text)
    
    If dataInicial > dataFinal Then
        MsgBox "Data inicial não pode ser maior que a data final", vbExclamation
        Exit Sub
    End If

    Set crApp = New CRAXDRT.Application
    Set crReport = crApp.OpenReport(caminhoModelo & "\RelTransacao.rpt")

    For Each crTable In crReport.Database.Tables
        ''Feito com senha hardcoded porque é projeto teste
        crTable.SetLogOnInfo "MSSQLDEV2022-SA-ODBC", "XYZADMINISTRADORA", "supervisor", "Sdert32@#"
    Next

    '''''''''''''''''''''''
    ' ok = TestarConexaoODBC("MSSQLDEV2022-SA-ODBC", "XYZADMINISTRADORA", "supervisor", "Sdert32@#")
    ' If Not ok Then
    ' MsgBox "Conexão ODBC inválida. Verifique DSN, banco, usuário e senha.", vbExclamation
    '   Exit Sub
    ' End If '''''''''''''''''''''''

    timestamp = Format$(Now, "yyyyMMdd_HHmmss")
    caminhoExcel = caminhoRelatorio & "\" & timestamp & "_RelatorioTransacoes.xls"

    Set crExportOpts = crReport.ExportOptions
    With crExportOpts
        .DestinationType = crEDTDiskFile
        .DiskFileName = caminhoExcel
        .FormatType = crEFTExcel80
    End With

    crReport.ParameterFields.GetItemByName("DataInicial").AddCurrentValue CDate(dataInicial)
    crReport.ParameterFields.GetItemByName("DataFinal").AddCurrentValue CDate(dataFinal)

    crReport.Export False

    If MsgBox("Relatório exportado em:" & vbCrLf & vbCrLf & caminhoExcel & vbCrLf & vbCrLf & _
              "Deseja abrir o arquivo agora?", vbQuestion + vbYesNo, "Exportação concluída") = vbYes Then
        Shell "cmd.exe /c start """" """ & caminhoExcel & """", vbHide
    End If

TratarErro:
    MFGravarLogErro Me.Name, Err.Number, Err.Description
    Set crExportOpts = Nothing
    Set crTable = Nothing
    Set crReport = Nothing
    Set crApp = Nothing
End Sub

Private Sub txtDataInicial_LostFocus()
    If Not IsDate(txtDataInicial.Text) Then
        MsgBox "Data inválida. Use o formato dd/MM/yyyy", vbExclamation
        txtDataInicial.SetFocus
        Exit Sub
    Else
        txtDataInicial.Text = Format$(CDate(txtDataInicial.Text), "dd/MM/yyyy")
    End If
End Sub

Private Sub txtDataFinal_LostFocus()
    If Not IsDate(txtDataFinal.Text) Then
        MsgBox "Data inválida. Use o formato dd/MM/yyyy", vbExclamation
        txtDataFinal.SetFocus
        Exit Sub
    Else
        txtDataFinal.Text = Format$(CDate(txtDataFinal.Text), "dd/MM/yyyy")
    End If
End Sub
