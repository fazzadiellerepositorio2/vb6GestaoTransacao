Attribute VB_Name = "modFormHelper"
Option Explicit

Public Sub MFAjustarFormulario(ByRef f As Form)
    Set f.Icon = f.parentForm.Icon
    
    f.Top = f.parentForm.Top
    f.Left = f.parentForm.Left
End Sub

Public Function MFRGBLong(r As Byte, g As Byte, b As Byte) As Long
    MFRGBLong = b * 65536 + g * 256 + r
End Function

Public Sub MFCentralizarImagem(ByRef frm As Form, ByRef img As Image, nomeArquivo As String)
    Dim caminho As String
    caminho = App.Path & "\src\images\" & nomeArquivo
    img.Picture = LoadPicture(caminho)
    img.Stretch = True
    img.Top = (frm.ScaleHeight - img.Height) / 2
    img.Left = (frm.ScaleWidth - img.Width) / 2
End Sub

Public Sub MFGravarLogErro(FormNome As String, CodigoErro As Long, MensagemErro As String)
    On Local Error GoTo TrataErro
    
    Dim caminho As String
    Dim caminhoLog As String
    Dim fs As Object
    Dim ts As Object
    Dim linha As String
    Dim dataHoje As String
    
    dataHoje = Format$(Date, "yyyy-MM-dd")
    caminho = App.Path & "\var"
    
    If Dir(caminho, vbDirectory) = "" Then
        MkDir caminho
    End If
    
    caminhoLog = caminho & "\" & dataHoje & "_log_erros.txt"
    
    Set fs = CreateObject("Scripting.FileSystemObject")
    
    If Not fs.FileExists(caminhoLog) Then
        Set ts = fs.CreateTextFile(caminhoLog, True)
    Else
        Set ts = fs.OpenTextFile(caminhoLog, 8, True) ' 8 = ForAppending
    End If
    
    linha = Format$(Now, "yyyy-mm-dd HH:nn:ss") & " | Form: " & FormNome & _
            " | Erro: " & CodigoErro & " | Msg: " & MensagemErro
    ts.WriteLine linha
    ts.Close
    
    Exit Sub
    
TrataErro:
    MsgBox "Erro ao tentar gravar log: " & Err.Description, vbCritical
End Sub
