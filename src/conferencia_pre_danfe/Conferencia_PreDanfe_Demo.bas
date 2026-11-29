Attribute VB_Name = "Conferencia_PreDanfe_Demo"
Option Explicit

' Exemplo de integração Excel/VBA + Python para leitura de Pré-DANFE.
' Esta versão é demonstrativa: não contém regras fiscais ou cadastros de produção.

Public Sub SelecionarEExtrairPreDanfe()
    Dim fd As FileDialog
    Dim pdfPath As String, scriptPath As String, outputPath As String
    Dim shell As Object, fso As Object
    Dim cmd As String, rc As Long, texto As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Selecione uma Pré-DANFE em PDF"
        .Filters.Clear
        .Filters.Add "Arquivos PDF", "*.pdf"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
        pdfPath = .SelectedItems(1)
    End With

    scriptPath = LocalizarLeitorPython()
    If Len(scriptPath) = 0 Then
        MsgBox "Não encontrei LeitorNF.py. Selecione a pasta do projeto e tente novamente.", vbExclamation
        Exit Sub
    End If

    outputPath = fso.BuildPath(fso.GetSpecialFolder(2), "pre_danfe_" & Format(Now, "yyyymmdd_hhnnss") & ".txt")
    cmd = "cmd.exe /c py -3 " & Aspas(scriptPath) & " " & Aspas(pdfPath) & " " & Aspas(outputPath)

    Set shell = CreateObject("WScript.Shell")
    rc = shell.Run(cmd, 0, True)

    If rc <> 0 Or Not fso.FileExists(outputPath) Then
        MsgBox "Não foi possível extrair o texto da Pré-DANFE." & vbCrLf & _
               "Código de retorno: " & rc, vbExclamation
        Exit Sub
    End If

    texto = fso.OpenTextFile(outputPath, 1, False, -1).ReadAll
    If Len(Trim$(texto)) < 100 Then
        MsgBox "A extração retornou pouco texto. Encaminhe o documento para revisão manual.", vbExclamation
    Else
        GravarTextoDemo texto
        MsgBox "Texto extraído. Revise os campos antes de qualquer decisão fiscal.", vbInformation
    End If
End Sub

Private Function LocalizarLeitorPython() As String
    Dim fd As FileDialog, p As String
    If Len(ThisWorkbook.Path) > 0 And LCase$(Left$(ThisWorkbook.Path, 4)) <> "http" Then
        p = ThisWorkbook.Path & Application.PathSeparator & "LeitorNF.py"
        If Len(Dir$(p)) > 0 Then LocalizarLeitorPython = p: Exit Function
    End If

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    With fd
        .Title = "Selecione a pasta que contém LeitorNF.py"
        If .Show <> -1 Then Exit Function
        p = .SelectedItems(1) & Application.PathSeparator & "LeitorNF.py"
    End With
    If Len(Dir$(p)) > 0 Then LocalizarLeitorPython = p
End Function

Private Sub GravarTextoDemo(ByVal conteudo As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("PreDanfe_Texto")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "PreDanfe_Texto"
    End If
    ws.Cells.Clear
    ws.Range("A1").Value = "Texto extraído — demonstração"
    ws.Range("A2").Value = conteudo
    ws.Range("A2").WrapText = True
    ws.Columns("A").ColumnWidth = 120
    ws.Rows(2).RowHeight = 300
End Sub

Private Function Aspas(ByVal valor As String) As String
    Aspas = Chr$(34) & valor & Chr$(34)
End Function
