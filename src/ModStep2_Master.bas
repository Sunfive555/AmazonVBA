Attribute VB_Name = "ModStep2_Master"
' ===================================================================
' ModStep2_Master - ステップ② マスタ未登録チェック
' ===================================================================
' 元データのSKUをマスタと照合し、未登録商品があれば
' 「未登録」シートに記録して処理を中断する。
' ===================================================================
Option Explicit

' ===================================================================
' マスタ未登録チェック（メインエントリーポイント）
' ===================================================================
Public Sub マスタ未登録チェック()
    Dim wb As Workbook
    Dim wsAmazon As Worksheet
    Dim wsMaster As Worksheet
    Dim dictMaster As Object
    Dim dictUnregistered As Object
    Dim lastRow As Long
    Dim i As Long
    Dim sku As String
    Dim productName As String
    Dim dictCol As Object
    Dim colSku As Long
    Dim colProdName As Long
    Dim unregCount As Long

    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook

    ' --- シート存在確認 ---
    If Not SheetExists(wb, SH_MOTO) Then
        MsgBox "「" & SH_MOTO & "」シートが見つかりません。" & vbCrLf & _
               "先にステップ①「CSV取り込み」を実行してください。", vbExclamation
        Exit Sub
    End If
    If Not SheetExists(wb, SH_MASTER) Then
        MsgBox "「" & SH_MASTER & "」シートが見つかりません。", vbExclamation
        Exit Sub
    End If

    Set wsAmazon = wb.Worksheets(SH_MOTO)
    Set wsMaster = wb.Worksheets(SH_MASTER)

    BeginFastMode
    Application.StatusBar = "マスタ未登録チェック中..."

    ' --- 元データの列位置を取得 ---
    Set dictCol = BuildHeaderDict(wsAmazon)
    colSku = GetCol(dictCol, HDR_SKU, True)
    colProdName = GetCol(dictCol, HDR_PRODUCT_NAME)

    ' --- マスタのSKU辞書を作成 ---
    Set dictMaster = CreateMasterDict(wsMaster)

    ' --- 未登録SKUを収集 ---
    Set dictUnregistered = CreateObject("Scripting.Dictionary")
    dictUnregistered.CompareMode = vbTextCompare

    lastRow = GetLastRow(wsAmazon, colSku)

    For i = 2 To lastRow
        sku = Trim(CStr(wsAmazon.Cells(i, colSku).Value))
        If sku <> "" Then
            If Not dictMaster.Exists(sku) And Not dictUnregistered.Exists(sku) Then
                If colProdName > 0 Then
                    productName = Trim(CStr(wsAmazon.Cells(i, colProdName).Value))
                Else
                    productName = "(商品名不明)"
                End If
                dictUnregistered.Add sku, productName
            End If
        End If
    Next i

    ' --- 結果判定 ---
    unregCount = dictUnregistered.Count

    If unregCount > 0 Then
        ' 未登録シートに記録
        RecordUnregisteredProducts wb, dictUnregistered

        EndFastMode

        MsgBox "未登録商品が " & unregCount & " 件あります。" & vbCrLf & vbCrLf & _
               "「" & SH_UNREGISTERED & "」シートを確認し、" & vbCrLf & _
               "マスタに登録してからステップ②を再実行してください。", vbExclamation

        ' 未登録シートを表示
        On Error Resume Next
        wb.Worksheets(SH_UNREGISTERED).Activate
        On Error GoTo 0
    Else
        EndFastMode
        MsgBox "未登録商品はありません。" & vbCrLf & _
               "ステップ③「注文処理」に進んでください。", vbInformation
    End If
    Exit Sub

ErrorHandler:
    EndFastMode
    MsgBox "マスタ未登録チェック中にエラー: " & Err.Description, vbCritical
End Sub

' ===================================================================
' RecordUnregisteredProducts - 未登録商品を「未登録」シートに記録
' ===================================================================
' 既に記録済みのSKUは重複登録しない。
' ===================================================================
Private Sub RecordUnregisteredProducts(ByVal wb As Workbook, _
                                       ByVal dictUnregistered As Object)
    Dim wsUnreg As Worksheet
    Dim existingLastRow As Long
    Dim newRow As Long
    Dim currentDateTime As String
    Dim existingSKUs As Object
    Dim i As Long
    Dim sku As String
    Dim vKey As Variant

    On Error Resume Next
    Set wsUnreg = wb.Worksheets(SH_UNREGISTERED)
    On Error GoTo 0

    ' --- シートがなければ作成 ---
    If wsUnreg Is Nothing Then
        Set wsUnreg = wb.Worksheets.Add( _
                      After:=wb.Worksheets(wb.Worksheets.Count))
        wsUnreg.Name = SH_UNREGISTERED

        With wsUnreg
            .Range("A1").Value = "amazonSKU"
            .Range("B1").Value = "商品名"
            .Range("C1").Value = "検出日時"
            With .Range("A1:C1")
                .Font.Bold = True
                .Interior.Color = RGB(255, 255, 0)
            End With
        End With
        existingLastRow = 1
    Else
        existingLastRow = GetLastRow(wsUnreg, "A")
        If existingLastRow < 1 Then existingLastRow = 1
    End If

    ' --- 既存の未登録SKUを辞書化（重複防止） ---
    Set existingSKUs = CreateObject("Scripting.Dictionary")
    existingSKUs.CompareMode = vbTextCompare

    If existingLastRow > 1 Then
        For i = 2 To existingLastRow
            sku = Trim(CStr(wsUnreg.Cells(i, "A").Value))
            If sku <> "" And Not existingSKUs.Exists(sku) Then
                existingSKUs.Add sku, True
            End If
        Next i
    End If

    ' --- 新規未登録を追記 ---
    currentDateTime = Format(Now, "yyyy/mm/dd hh:mm:ss")
    newRow = existingLastRow + 1

    For Each vKey In dictUnregistered.Keys
        sku = CStr(vKey)
        If Not existingSKUs.Exists(sku) Then
            wsUnreg.Cells(newRow, "A").Value = sku
            wsUnreg.Cells(newRow, "B").Value = CStr(dictUnregistered(vKey))
            wsUnreg.Cells(newRow, "C").Value = currentDateTime
            newRow = newRow + 1
        End If
    Next vKey
End Sub
