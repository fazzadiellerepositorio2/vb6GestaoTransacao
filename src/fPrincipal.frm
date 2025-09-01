VERSION 5.00
Begin VB.Form fPrincipal 
   BorderStyle     =   0  'None
   Caption         =   "Gestão de Transações"
   ClientHeight    =   13635
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   14865
   Icon            =   "fPrincipal.frx":0000
   LinkTopic       =   "Form1"
   Moveable        =   0   'False
   ScaleHeight     =   13635
   ScaleWidth      =   14865
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Image imgFoto 
      Height          =   615
      Left            =   1680
      Top             =   1560
      Width           =   855
   End
   Begin VB.Menu mnuCadastro 
      Caption         =   "&Cadastro"
      Begin VB.Menu mnuTransacao 
         Caption         =   "&Transação"
         Shortcut        =   ^T
      End
   End
   Begin VB.Menu mnuRelatorios 
      Caption         =   "&Relatórios"
      Begin VB.Menu mnuRelTransacoes 
         Caption         =   "Relatório de Transações"
         Shortcut        =   ^R
      End
   End
   Begin VB.Menu mnuSair 
      Caption         =   "&Sair"
   End
End
Attribute VB_Name = "fPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'WRITTEN BY ROBDOG888
Private Declare Function RemoveMenu Lib "user32" ( _
                    ByVal hMenu As Long, _
                    ByVal nPosition As Long, _
                    ByVal wFlags As Long) As Long

Private Declare Function GetSystemMenu Lib "user32" ( _
                    ByVal hwnd As Long, _
                    ByVal bRevert As Long) As Long

Private Declare Function GetMenuItemCount Lib "user32.dll" ( _
                    ByVal hMenu As Long) As Long

Private Const MF_BYPOSITION = &H400&

Private Sub Form_Load()
    'REMOVE THE SYSTEM MENU ITEM - CLOSE
    RemoveMenu GetSystemMenu(Me.hwnd, 0), GetMenuItemCount(GetSystemMenu(Me.hwnd, 0)) - 1, MF_BYPOSITION
    MFConectarBanco
End Sub

Private Sub Command1_Click()
    Unload Me
End Sub

Private Sub Form_Initialize()

Me.Top = 0
Me.Left = 0
Me.Width = Screen.Width
Me.Height = Screen.Height

MFCentralizarImagem Me, imgFoto, "logocompany.bmp"

Me.BackColor = MFRGBLong(35, 40, 46)

End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo TratarErro

    If MsgBox("Deseja realmente sair do programa?", vbQuestion + vbYesNo, "Sair") = vbNo Then
        Cancel = True
        Exit Sub
    End If

    MFDesconectarBanco

    Dim f As Form
    For Each f In Forms
        If Not f Is Me Then
            Unload f
            Set f = Nothing
        End If
    Next

    Exit Sub

TratarErro:
    MFGravarLogErro Me.Name, Err.Number, Err.Description
    End
End Sub

Private Sub mnuSair_Click()
    Unload Me
End Sub

Private Sub mnuRelTransacoes_Click()

Dim frm As New fRelTransacoes

Set frm.parentForm = Me
frm.Show vbModal

Unload frm

End Sub

Private Sub mnuTransacao_Click()

Dim frm As New fCadTransacao

Set frm.parentForm = Me
frm.Show vbModal

Unload frm

End Sub
