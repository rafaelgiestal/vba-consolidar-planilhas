Attribute VB_Name = "ConsolidarPlanilhas"
Option Explicit

' Junta numa aba só os dados de todos os arquivos Excel/CSV de uma pasta.
' O cabeçalho é copiado uma vez (do primeiro arquivo) e cada linha ganha
' uma coluna no fim dizendo de qual arquivo ela veio.
'
' Como usar: Alt+F11 > Arquivo > Importar arquivo > escolha este .bas
' Depois rode a macro ConsolidarPasta (Alt+F8).

Sub ConsolidarPasta()
    Dim pasta As String, arq As String, ext As String
    Dim wbOrigem As Workbook, wsOrigem As Worksheet, wsDestino As Worksheet
    Dim ultLin As Long, ultCol As Long, linDestino As Long
    Dim primeiro As Boolean, qtdArquivos As Long, linIni As Long
    Dim abaUsada As String

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Escolha a pasta com as planilhas"
        If .Show <> -1 Then Exit Sub
        pasta = .SelectedItems(1)
    End With
    If Right(pasta, 1) <> Application.PathSeparator Then pasta = pasta & Application.PathSeparator

    abaUsada = InputBox("Qual aba ler em cada arquivo?" & vbCrLf & _
        "Deixe em branco para usar a primeira aba.", "Consolidar planilhas")

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wsDestino = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    On Error Resume Next
    wsDestino.Name = "Consolidado " & Format(Now, "dd-mm hh\hnn")
    On Error GoTo 0

    primeiro = True
    linDestino = 1
    arq = Dir(pasta & "*.*")

    Do While arq <> ""
        ext = LCase(Mid(arq, InStrRev(arq, ".") + 1))
        If (ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Or ext = "csv") _
           And arq <> ThisWorkbook.Name And Left(arq, 2) <> "~$" Then

            Set wbOrigem = Workbooks.Open(pasta & arq, ReadOnly:=True, UpdateLinks:=0, Local:=True)
            Set wsOrigem = Nothing
            If abaUsada <> "" Then
                On Error Resume Next
                Set wsOrigem = wbOrigem.Worksheets(abaUsada)
                On Error GoTo 0
            Else
                Set wsOrigem = wbOrigem.Worksheets(1)
            End If

            If Not wsOrigem Is Nothing Then
                If Application.WorksheetFunction.CountA(wsOrigem.Cells) = 0 Then Set wsOrigem = Nothing
            End If
            If Not wsOrigem Is Nothing Then
                ultLin = wsOrigem.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
                ultCol = wsOrigem.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column

                If primeiro Then
                    wsOrigem.Range(wsOrigem.Cells(1, 1), wsOrigem.Cells(1, ultCol)).Copy
                    wsDestino.Cells(1, 1).PasteSpecial xlPasteValues
                    wsDestino.Cells(1, ultCol + 1).Value = "Arquivo de origem"
                    linDestino = 2
                    primeiro = False
                End If

                If ultLin >= 2 Then
                    linIni = linDestino
                    wsOrigem.Range(wsOrigem.Cells(2, 1), wsOrigem.Cells(ultLin, ultCol)).Copy
                    wsDestino.Cells(linDestino, 1).PasteSpecial xlPasteValuesAndNumberFormats
                    linDestino = linDestino + ultLin - 1
                    wsDestino.Range(wsDestino.Cells(linIni, ultCol + 1), _
                        wsDestino.Cells(linDestino - 1, ultCol + 1)).Value = arq
                End If
                qtdArquivos = qtdArquivos + 1
            End If

            Application.CutCopyMode = False
            wbOrigem.Close SaveChanges:=False
        End If
        arq = Dir()
    Loop

    wsDestino.Rows(1).Font.Bold = True
    wsDestino.Cells.EntireColumn.AutoFit
    wsDestino.Activate
    wsDestino.Range("A1").Select

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox qtdArquivos & " arquivo(s) consolidados em " & (linDestino - 2) & " linha(s).", vbInformation
End Sub
