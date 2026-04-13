Attribute VB_Name = "ModCommon"
' ===================================================================
' ModCommon - 共通ユーティリティ関数
' ===================================================================
' 全モジュールで使用する汎用関数を集約。
' v6.6の重複関数(BuildHeaderMap/CreateColumnDictionary等)を統合。
' ===================================================================
Option Explicit

' ===== Application状態保存用（BeginFastMode/EndFastMode） =====
Private m_ScreenUpdating As Boolean
Private m_Calculation As XlCalculation
Private m_EnableEvents As Boolean

' ===================================================================
' BeginFastMode - 高速処理モード開始
' ===================================================================
Public Sub BeginFastMode()
    m_ScreenUpdating = Application.ScreenUpdating
    m_Calculation = Application.Calculation
    m_EnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
End Sub

' ===================================================================
' EndFastMode - 高速処理モード終了（状態復帰）
' ===================================================================
Public Sub EndFastMode()
    Application.ScreenUpdating = m_ScreenUpdating
    Application.Calculation = m_Calculation
    Application.EnableEvents = m_EnableEvents
    Application.StatusBar = False
End Sub

' ===================================================================
' SheetExists - シートの存在確認
' ===================================================================
Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

' ===================================================================
' EnsureSheet - シートを確保（なければ作成、あればクリア）
' ===================================================================
Public Function EnsureSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    Else
        ws.Cells.Clear
    End If

    Set EnsureSheet = ws
End Function

' ===================================================================
' GetLastRow - 指定列の最終行を取得
' ===================================================================
Public Function GetLastRow(ByVal ws As Worksheet, ByVal col As Variant) As Long
    GetLastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' ===================================================================
' ClearSheetData - 指定行以降のデータをクリア
' ===================================================================
Public Sub ClearSheetData(ByVal ws As Worksheet, ByVal startRow As Long)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow >= startRow Then
        ws.Rows(startRow & ":" & lastRow).ClearContents
    End If
End Sub

' ===================================================================
' BuildHeaderDict - ヘッダー行から列名→列番号の辞書を作成
' ===================================================================
' v6.6の BuildHeaderMap と CreateColumnDictionary を統合。
' 全モジュールでこの1関数を使用する。
' ===================================================================
Public Function BuildHeaderDict(ByVal ws As Worksheet) As Object
    Dim dict As Object
    Dim lastCol As Long
    Dim c As Long
    Dim key As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        key = Trim(CStr(ws.Cells(1, c).Value))
        If key <> "" Then
            If Not dict.Exists(key) Then dict.Add key, c
        End If
    Next c

    Set BuildHeaderDict = dict
End Function

' ===================================================================
' GetCol - 辞書から列番号を取得
' ===================================================================
' v6.6の GetCol と GetColFromDict を統合。
' required=True(既定)の場合、列が見つからなければエラーを発生させる。
' required=Falseの場合、見つからなければ0を返す。
' ===================================================================
Public Function GetCol(ByVal dictHeader As Object, ByVal headerName As String, _
                       Optional ByVal required As Boolean = False) As Long
    If dictHeader.Exists(headerName) Then
        GetCol = CLng(dictHeader(headerName))
    ElseIf required Then
        Err.Raise vbObjectError + 513, "GetCol", _
                  "必須列が見つかりません: " & headerName
    Else
        GetCol = 0
    End If
End Function

' ===================================================================
' GetLatestFile - フォルダ内の最新ファイルを取得
' ===================================================================
' 指定フォルダ内で拡張子が一致するファイルのうち、
' 最も更新日時が新しいファイルのフルパスを返す。
' 見つからなければ空文字を返す。
' ===================================================================
Public Function GetLatestFile(ByVal folderPath As String, ByVal extension As String) As String
    Dim fileName As String
    Dim latestFile As String
    Dim latestDate As Date
    Dim fileDate As Date
    Dim fullPath As String

    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    fileName = Dir(folderPath & extension)
    latestFile = ""
    latestDate = #1/1/1900#

    Do While fileName <> ""
        fullPath = folderPath & fileName
        fileDate = FileDateTime(fullPath)
        If fileDate > latestDate Then
            latestDate = fileDate
            latestFile = fullPath
        End If
        fileName = Dir()
    Loop

    GetLatestFile = latestFile
End Function

' ===================================================================
' CreatePostalCodeDictionary - 郵便番号DBを辞書化
' ===================================================================
Public Function CreatePostalCodeDictionary(ByVal wb As Workbook) As Object
    Dim dict As Object
    Dim wsDB As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim postalCode As String
    Dim prefecture As String

    Set dict = CreateObject("Scripting.Dictionary")

    On Error Resume Next
    Set wsDB = wb.Worksheets(SH_POSTAL_DB)
    On Error GoTo 0

    If wsDB Is Nothing Then
        Set CreatePostalCodeDictionary = dict
        Exit Function
    End If

    lastRow = GetLastRow(wsDB, "A")
    If lastRow < 1 Then
        Set CreatePostalCodeDictionary = dict
        Exit Function
    End If

    For i = 1 To lastRow
        postalCode = Trim(CStr(wsDB.Cells(i, 1).Value))
        prefecture = Trim(CStr(wsDB.Cells(i, 2).Value))
        If postalCode <> "" And prefecture <> "" And Not dict.Exists(postalCode) Then
            dict.Add postalCode, prefecture
        End If
    Next i

    Set CreatePostalCodeDictionary = dict
End Function

' ===================================================================
' NormalizePostalCode - 郵便番号を正規化（ハイフン除去、先頭ゼロ保持）
' ===================================================================
Public Function NormalizePostalCode(ByVal postalCode As String) As String
    Dim s As String
    s = Trim(CStr(postalCode))
    s = Replace(s, "-", "")
    s = Replace(s, "?", "")
    s = Replace(s, ChrW(&HFF70), "")  ' 半角長音
    NormalizePostalCode = s
End Function

' ===================================================================
' AddPrefectureToState - ローマ字都道府県名を日本語に補完
' ===================================================================
Public Function AddPrefectureToState(ByVal shipState As String, _
                                     ByVal postalCode As String, _
                                     ByVal dictPostal As Object) As String
    Dim normalizedPostal As String
    Dim prefecture As String
    Dim i As Long
    Dim hasRomaji As Boolean

    shipState = Trim(shipState)

    hasRomaji = False
    For i = 1 To Len(shipState)
        If Asc(Mid(shipState, i, 1)) >= 65 And Asc(Mid(shipState, i, 1)) <= 122 Then
            hasRomaji = True
            Exit For
        End If
    Next i

    If Not hasRomaji Then
        AddPrefectureToState = shipState
        Exit Function
    End If

    normalizedPostal = NormalizePostalCode(postalCode)

    If dictPostal.Exists(normalizedPostal) Then
        prefecture = dictPostal(normalizedPostal)
        AddPrefectureToState = prefecture & shipState
    Else
        AddPrefectureToState = shipState
    End If
End Function

' ===================================================================
' BuildFullAddress - 住所文字列を組み立て
' ===================================================================
Public Function BuildFullAddress(ByVal shipState As String, _
                                 ByVal addr1 As String, _
                                 ByVal addr2 As String, _
                                 ByVal addr3 As String, _
                                 ByVal postalCode As String, _
                                 ByVal dictPostal As Object) As String
    Dim fullAddress As String
    Dim stateValue As String

    stateValue = Trim(shipState)

    If Not dictPostal Is Nothing Then
        stateValue = AddPrefectureToState(stateValue, postalCode, dictPostal)
    End If

    fullAddress = ""
    If stateValue <> "" Then fullAddress = stateValue

    If Trim(addr1) <> "" Then
        If fullAddress <> "" Then fullAddress = fullAddress & " "
        fullAddress = fullAddress & Trim(addr1)
    End If

    If Trim(addr2) <> "" Then
        If fullAddress <> "" Then fullAddress = fullAddress & " "
        fullAddress = fullAddress & Trim(addr2)
    End If

    If Trim(addr3) <> "" Then
        If fullAddress <> "" Then fullAddress = fullAddress & " "
        fullAddress = fullAddress & Trim(addr3)
    End If

    BuildFullAddress = fullAddress
End Function

' ===================================================================
' CreateMasterDict - マスタデータを辞書化
' ===================================================================
' dict(sku) = Array(種別コード, セット数, JAN, 商品名, ネット棚番, 配送種別, 行番号)
'              idx:  0           1        2    3       4           5         6
' ===================================================================
Public Function CreateMasterDict(ByVal wsMaster As Worksheet) As Object
    Dim dict As Object
    Dim h As Object
    Dim lastRow As Long
    Dim r As Long
    Dim sku As String
    Dim arrData(0 To 6) As Variant
    Dim colSku As Long, colType As Long, colSet As Long, colJan As Long
    Dim colProd As Long, colNetTanaban As Long, colShip As Long

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    On Error GoTo ErrorHandler

    Set h = BuildHeaderDict(wsMaster)

    colSku = GetCol(h, HDR_MASTER_SKU, True)
    colType = GetCol(h, HDR_MASTER_TYPE_CODE, True)
    colSet = GetCol(h, HDR_MASTER_SET_QTY, True)
    colJan = GetCol(h, HDR_MASTER_JAN, True)
    colProd = GetCol(h, HDR_MASTER_PRODUCT, True)
    colNetTanaban = GetCol(h, HDR_MASTER_NET_TANABAN, True)
    colShip = GetCol(h, HDR_MASTER_SHIP_TYPE, True)

    lastRow = GetLastRow(wsMaster, colSku)
    If lastRow < 2 Then
        Set CreateMasterDict = dict
        Exit Function
    End If

    For r = 2 To lastRow
        sku = Trim(CStr(wsMaster.Cells(r, colSku).Value))
        If sku <> "" And Not dict.Exists(sku) Then
            arrData(0) = wsMaster.Cells(r, colType).Value      ' 種別コード
            arrData(1) = wsMaster.Cells(r, colSet).Value        ' セット数
            arrData(2) = CStr(wsMaster.Cells(r, colJan).Value)  ' JAN
            arrData(3) = wsMaster.Cells(r, colProd).Value       ' 商品名
            arrData(4) = wsMaster.Cells(r, colNetTanaban).Value ' ネット棚番
            arrData(5) = wsMaster.Cells(r, colShip).Value       ' 配送種別
            arrData(6) = r                                       ' 行番号
            dict.Add sku, arrData
        End If
    Next r

    Set CreateMasterDict = dict
    Exit Function

ErrorHandler:
    MsgBox "マスタデータ読込エラー: " & Err.Description & vbCrLf & _
           "マスタシートのヘッダー名を確認してください。", vbCritical
    Set CreateMasterDict = dict
End Function
