Attribute VB_Name = "ModStep1_Import"
' ===================================================================
' ModStep1_Import - ステップ① Amazon注文データ取り込み
' ===================================================================
' 設定シートで指定されたフォルダから最新のAmazon注文テキストファイルを
' 自動検出し、「元」シートに取り込む。
' 配列による一括書き込みで高速化。
' ===================================================================
Option Explicit

' ===================================================================
' Amazon注文データ取り込み（メインエントリーポイント）
' ===================================================================
Public Sub Amazon注文データ取り込み()
    Dim filePath As String
    Dim folderPath As String
    Dim ws As Worksheet
    Dim dataCount As Long

    On Error GoTo ErrorHandler

    ' --- 設定シートから取り込みフォルダを取得 ---
    folderPath = GetConfigPath(CFG_IMPORT_FOLDER)
    If folderPath = "" Then
        MsgBox "設定シートに「" & CFG_IMPORT_FOLDER & "」が設定されていません。" & vbCrLf & _
               "「設定」シートのA列にキー名、B列にフォルダパスを入力してください。", vbExclamation
        Exit Sub
    End If

    ' --- フォルダ内の最新txtファイルを検出 ---
    filePath = GetLatestFile(folderPath, "*.txt")
    If filePath = "" Then
        MsgBox "指定フォルダにtxtファイルが見つかりません。" & vbCrLf & _
               "フォルダ: " & folderPath, vbExclamation
        Exit Sub
    End If

    ' --- 確認ダイアログ ---
    If MsgBox("以下のファイルを取り込みます。よろしいですか？" & vbCrLf & vbCrLf & _
              filePath, vbOKCancel + vbQuestion, "CSV取り込み確認") = vbCancel Then
        Exit Sub
    End If

    ' --- 元シートの準備 ---
    If Not SheetExists(ThisWorkbook, SH_MOTO) Then
        Set ws = ThisWorkbook.Worksheets.Add( _
                 After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SH_MOTO
    Else
        Set ws = ThisWorkbook.Worksheets(SH_MOTO)
        ws.Cells.Clear
    End If

    BeginFastMode

    ' --- ファイル読み込み＋一括書き込み ---
    dataCount = ImportTabDelimitedFile(filePath, ws)

    ' --- ヘッダー書式 ---
    FormatHeaderRow ws

    ' --- 列幅調整 ---
    ws.Columns.AutoFit
    AdjustWideColumns ws

    EndFastMode

    MsgBox "読込完了: " & dataCount & " 件の注文データを読み込みました。" & vbCrLf & _
           "次にステップ②「マスタ未登録チェック」を実行してください。", vbInformation
    ws.Activate
    ws.Range("A1").Select
    Exit Sub

ErrorHandler:
    EndFastMode
    MsgBox "エラーが発生しました: " & Err.Description, vbCritical
End Sub

' ===================================================================
' ImportTabDelimitedFile - タブ区切りファイルを配列で一括読み込み
' ===================================================================
' 戻り値: データ行数（ヘッダー除く）
' ===================================================================
Private Function ImportTabDelimitedFile(ByVal filePath As String, _
                                        ByVal ws As Worksheet) As Long
    Dim fileNo As Integer
    Dim lineText As String
    Dim allLines() As String
    Dim lineCount As Long
    Dim colCount As Long
    Dim fields() As String
    Dim arrData() As Variant
    Dim r As Long, c As Long
    Dim dictHeader As Object
    Dim textCols As Object

    ' --- 全行をまず読み込む ---
    lineCount = 0
    fileNo = FreeFile
    Open filePath For Input As #fileNo

    ' 行数カウント（配列サイズ確定のため）
    Do While Not EOF(fileNo)
        Line Input #fileNo, lineText
        If Len(Trim(lineText)) > 0 Then lineCount = lineCount + 1
    Loop
    Close #fileNo

    If lineCount = 0 Then
        ImportTabDelimitedFile = 0
        Exit Function
    End If

    ' --- ヘッダー行から列数を取得 ---
    fileNo = FreeFile
    Open filePath For Input As #fileNo
    Line Input #fileNo, lineText
    fields = Split(lineText, vbTab)
    colCount = UBound(fields) + 1

    ' --- 配列にデータを格納 ---
    ReDim arrData(1 To lineCount, 1 To colCount)

    ' ヘッダー行
    For c = 1 To colCount
        arrData(1, c) = fields(c - 1)
    Next c

    ' テキスト列の特定（ヘッダー名で判定）
    Set textCols = CreateObject("Scripting.Dictionary")
    For c = 0 To UBound(fields)
        Select Case LCase(Trim(fields(c)))
            Case LCase(HDR_BUYER_PHONE), LCase(HDR_SKU), _
                 LCase(HDR_SHIP_ADDRESS1), LCase(HDR_SHIP_ADDRESS2), _
                 LCase(HDR_SHIP_ADDRESS3), LCase(HDR_SHIP_STATE), _
                 LCase(HDR_SHIP_POSTAL)
                textCols.Add c + 1, True
        End Select
    Next c

    ' データ行
    r = 1
    Do While Not EOF(fileNo)
        Line Input #fileNo, lineText
        If Len(Trim(lineText)) > 0 Then
            r = r + 1
            fields = Split(lineText, vbTab)
            For c = 0 To UBound(fields)
                If c + 1 <= colCount Then
                    arrData(r, c + 1) = fields(c)
                End If
            Next c

            If r Mod 100 = 0 Then
                Application.StatusBar = "読込中: " & r - 1 & " 件"
            End If
        End If
    Loop
    Close #fileNo

    ' --- テキスト列の書式を先に設定 ---
    Dim colIdx As Variant
    For Each colIdx In textCols.Keys
        ws.Columns(CLng(colIdx)).NumberFormat = "@"
    Next colIdx

    ' --- 一括書き込み ---
    ws.Range("A1").Resize(lineCount, colCount).Value = arrData

    ImportTabDelimitedFile = lineCount - 1  ' ヘッダー除く
End Function

' ===================================================================
' FormatHeaderRow - ヘッダー行の書式設定
' ===================================================================
Private Sub FormatHeaderRow(ByVal ws As Worksheet)
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then Exit Sub

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(200, 200, 200)
    End With

    On Error Resume Next
    ws.Range("A1").AutoFilter
    On Error GoTo 0
End Sub

' ===================================================================
' AdjustWideColumns - 広すぎる列の幅を制限
' ===================================================================
Private Sub AdjustWideColumns(ByVal ws As Worksheet)
    Dim dictCol As Object
    Dim colNames As Variant
    Dim i As Long
    Dim colIndex As Long

    Set dictCol = BuildHeaderDict(ws)
    colNames = Array(HDR_PRODUCT_NAME, HDR_SHIP_ADDRESS1, HDR_SHIP_ADDRESS2, _
                     HDR_SHIP_ADDRESS3, "buyer-email", "buyer-name", HDR_RECIPIENT_NAME)

    For i = LBound(colNames) To UBound(colNames)
        colIndex = GetCol(dictCol, CStr(colNames(i)))
        If colIndex > 0 Then
            If ws.Columns(colIndex).ColumnWidth > 40 Then
                ws.Columns(colIndex).ColumnWidth = 40
            End If
        End If
    Next i
End Sub
