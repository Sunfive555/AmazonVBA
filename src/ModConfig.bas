Attribute VB_Name = "ModConfig"
' ===================================================================
' ModConfig - 定数・設定シート管理
' ===================================================================
' 全モジュール共通の定数を集約。
' ファイルパスは「設定」シートで管理し、コード変更なしで変更可能にする。
' ===================================================================
Option Explicit

' ===== シート名定数 =====
Public Const SH_CONFIG As String = "設定"
Public Const SH_MOTO As String = "元"
Public Const SH_MASTER As String = "マスタ"
Public Const SH_LOCATION As String = "ロケ"
Public Const SH_UNREGISTERED As String = "未登録"
Public Const SH_TOTAL As String = "総量"
Public Const SH_POSTAL_DB As String = "郵便番号DB"
Public Const SH_SHIP_DATA As String = "amazon送り状データ"

' 確認用シート（ゆうプリR用 4種類）
Public Const SH_YUPURI_SINGLE_PACKET As String = "単パケ確認用"
Public Const SH_YUPURI_SINGLE_PACK As String = "単パック確認用"
Public Const SH_YUPURI_MULTI_PACKET As String = "複パケ確認用"
Public Const SH_YUPURI_MULTI_PACK As String = "複パック確認用"

' 印刷用シート（4種類）
Public Const SH_PRINT_SINGLE_PACKET As String = "単パケ"
Public Const SH_PRINT_SINGLE_PACK As String = "単パック"
Public Const SH_PRINT_MULTI_PACKET As String = "複パケ"
Public Const SH_PRINT_MULTI_PACK As String = "複パック"

' ===== 元データ ヘッダー名定数 =====
Public Const HDR_ORDER_ID As String = "order-id"
Public Const HDR_SKU As String = "sku"
Public Const HDR_PRODUCT_NAME As String = "product-name"
Public Const HDR_QTY As String = "quantity-purchased"
Public Const HDR_RECIPIENT_NAME As String = "recipient-name"
Public Const HDR_SHIP_ADDRESS1 As String = "ship-address-1"
Public Const HDR_SHIP_ADDRESS2 As String = "ship-address-2"
Public Const HDR_SHIP_ADDRESS3 As String = "ship-address-3"
Public Const HDR_SHIP_STATE As String = "ship-state"
Public Const HDR_SHIP_POSTAL As String = "ship-postal-code"
Public Const HDR_BUYER_PHONE As String = "buyer-phone-number"

' 元データに追加する列
Public Const HDR_LOC As String = "ロケ"
Public Const HDR_SHIP_JUDGE As String = "配送判定"

' ===== マスタ ヘッダー名定数 =====
Public Const HDR_MASTER_SKU As String = "SKU"
Public Const HDR_MASTER_TYPE_CODE As String = "種別コード"
Public Const HDR_MASTER_SET_QTY As String = "セット数"
Public Const HDR_MASTER_JAN As String = "JAN"
Public Const HDR_MASTER_PRODUCT As String = "商品名"
Public Const HDR_MASTER_TANABAN As String = "棚番"
Public Const HDR_MASTER_NET_TANABAN As String = "ネット棚番"
Public Const HDR_MASTER_SHIP_TYPE As String = "配送種別"

' ===== 配送種別定数 =====
Public Const SHIP_TYPE_PACKET As String = "ゆうパケット"
Public Const SHIP_TYPE_PACK As String = "ゆうパック"

' ===== 総量ピッキングリスト列定義 =====
Public Const PICK_COL_NO As Long = 1
Public Const PICK_COL_SKU As Long = 2
Public Const PICK_COL_TANABAN As Long = 3
Public Const PICK_COL_JAN As Long = 4
Public Const PICK_COL_TOTAL_QTY As Long = 5
Public Const PICK_COL_PRODUCT_NAME As Long = 6
Public Const PICK_COL_SHIP_TYPE As Long = 7
Public Const PICK_COL_BARCODE As Long = 8

' ===== 出荷通知 定数 =====
Public Const FLAT_START_ROW As Long = 4

' ===== 設定シート キー名定数 =====
Public Const CFG_IMPORT_FOLDER As String = "注文CSV取込フォルダ"
Public Const CFG_YUPURI_OUTPUT_FOLDER As String = "ゆうプリR出力フォルダ"
Public Const CFG_ORDER_CSV_FOLDER As String = "order.csvフォルダ"
Public Const CFG_FLATFILE_OUTPUT_FOLDER As String = "FlatFile出力フォルダ"

' ===================================================================
' GetConfigPath - 設定シートからパスを取得
' ===================================================================
' 「設定」シートの A列=キー名, B列=値 の構成から値を返す。
' 見つからなければ空文字を返す。
' ===================================================================
Public Function GetConfigPath(ByVal keyName As String) As String
    Dim wsConfig As Worksheet
    Dim lastRow As Long
    Dim i As Long

    On Error Resume Next
    Set wsConfig = ThisWorkbook.Worksheets(SH_CONFIG)
    On Error GoTo 0

    If wsConfig Is Nothing Then
        GetConfigPath = ""
        Exit Function
    End If

    lastRow = wsConfig.Cells(wsConfig.Rows.Count, "A").End(xlUp).Row

    For i = 1 To lastRow
        If Trim(CStr(wsConfig.Cells(i, "A").Value)) = keyName Then
            GetConfigPath = Trim(CStr(wsConfig.Cells(i, "B").Value))
            Exit Function
        End If
    Next i

    GetConfigPath = ""
End Function
