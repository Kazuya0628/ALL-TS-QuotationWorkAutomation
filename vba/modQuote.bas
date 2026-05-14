Attribute VB_Name = "modQuote"
'==========================================================================
' modQuote.bas
'   Office Scripts (ReadPendingRows / UpdateProcessingFlag / WriteResultRow)
'   のローカル Excel + VBA 版。
'
'   呼び出し元: Power Automate Desktop の「Excel マクロの実行」アクション
'   対象ブック: 本 .xlsm が ActiveWorkbook / ThisWorkbook として開かれる前提
'   対象シート/テーブル:
'       InputSheet  / tbl_QuoteRequests
'       OutputSheet / tbl_QuoteResults
'
'   返却値は ListObject 名と同じ列ヘッダー（日本語）で動的に列を解決する。
'==========================================================================
Option Explicit

' 1回のフロー実行あたりの最大処理件数（Office Scripts と同じ既定値）
Private Const MAX_ROWS As Long = 50

' ----------------------------------------------------------------
' Public: ReadPendingRowsJson
'   InputSheet / tbl_QuoteRequests から「処理フラグ = 未処理」の行を
'   JSON 配列文字列で返す。PAD では Function の戻り値として受け取る。
' ----------------------------------------------------------------
Public Function ReadPendingRowsJson() As String
    On Error GoTo eh
    Dim lo As ListObject
    Set lo = ThisWorkbook.Worksheets("InputSheet").ListObjects("tbl_QuoteRequests")
    If lo.DataBodyRange Is Nothing Then
        ReadPendingRowsJson = "[]"
        Exit Function
    End If

    Dim colIdx As Object
    Set colIdx = BuildHeaderIndex(lo)

    Dim sb As String
    sb = "["

    Dim picked As Long: picked = 0
    Dim i As Long
    For i = 1 To lo.DataBodyRange.Rows.Count
        If picked >= MAX_ROWS Then Exit For
        If CStr(GetCell(lo, i, colIdx, "処理フラグ")) = "未処理" Then
            If picked > 0 Then sb = sb & ","
            sb = sb & "{" & _
                JsonKV("rowIndex", i - 1, False) & "," & _
                JsonKV("requestId", GetCell(lo, i, colIdx, "依頼ID"), True) & "," & _
                JsonKV("customerName", GetCell(lo, i, colIdx, "顧客名"), True) & "," & _
                JsonKV("productName", GetCell(lo, i, colIdx, "製品名"), True) & "," & _
                JsonKV("quantity", ToNumberOrZero(GetCell(lo, i, colIdx, "数量")), False) & "," & _
                JsonKV("desiredDeliveryDate", FormatDateLike(GetCell(lo, i, colIdx, "希望納期")), True) & "," & _
                JsonKV("notes", GetCell(lo, i, colIdx, "特記事項"), True) & _
                "}"
            picked = picked + 1
        End If
    Next i

    ReadPendingRowsJson = sb & "]"
    Exit Function
eh:
    ' 失敗時も PAD 側で扱えるよう、エラー情報を JSON で返す
    ReadPendingRowsJson = "{""error"":""" & JsonEscape(Err.Description) & """}"
End Function

' ----------------------------------------------------------------
' Public: UpdateProcessingFlag
'   指定行（0始まり）の「処理フラグ」を newFlag に更新する。
'   newFlag は "処理中" / "完了" / "エラー" のいずれか。
' ----------------------------------------------------------------
Public Sub UpdateProcessingFlag(ByVal rowIndex As Long, ByVal newFlag As String)
    Dim lo As ListObject
    Set lo = ThisWorkbook.Worksheets("InputSheet").ListObjects("tbl_QuoteRequests")

    Dim colIdx As Object
    Set colIdx = BuildHeaderIndex(lo)
    If Not colIdx.Exists("処理フラグ") Then
        Err.Raise vbObjectError + 513, "UpdateProcessingFlag", "処理フラグ列が見つかりません"
    End If

    lo.DataBodyRange.Cells(rowIndex + 1, colIdx("処理フラグ")).Value = newFlag
    ThisWorkbook.Save
End Sub

' ----------------------------------------------------------------
' Public: WriteResultRow
'   OutputSheet / tbl_QuoteResults に 1 行追加する。
'   引数の並びは Office Scripts 版と互換。
' ----------------------------------------------------------------
Public Sub WriteResultRow( _
        ByVal requestId As String, _
        ByVal quoteResponse As String, _
        ByVal unitPrice As Double, _
        ByVal totalAmount As Double, _
        ByVal deliveryDateResponse As String, _
        ByVal remarks As String, _
        ByVal processedAt As String, _
        ByVal status As String)

    Dim lo As ListObject
    Set lo = ThisWorkbook.Worksheets("OutputSheet").ListObjects("tbl_QuoteResults")

    Dim newRow As ListRow
    Set newRow = lo.ListRows.Add
    newRow.Range.Cells(1, 1).Resize(1, 8).Value = Array( _
        requestId, quoteResponse, unitPrice, totalAmount, _
        deliveryDateResponse, remarks, processedAt, status)

    ThisWorkbook.Save
End Sub

'==========================================================================
' Private helpers
'==========================================================================

Private Function BuildHeaderIndex(ByVal lo As ListObject) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = 1 To lo.HeaderRowRange.Columns.Count
        d(CStr(lo.HeaderRowRange.Cells(1, i).Value)) = i
    Next i
    Set BuildHeaderIndex = d
End Function

Private Function GetCell(ByVal lo As ListObject, ByVal row As Long, _
                         ByVal colIdx As Object, ByVal header As String) As Variant
    If Not colIdx.Exists(header) Then
        GetCell = ""
        Exit Function
    End If
    GetCell = lo.DataBodyRange.Cells(row, colIdx(header)).Value
End Function

Private Function ToNumberOrZero(ByVal v As Variant) As Double
    If IsNumeric(v) Then
        ToNumberOrZero = CDbl(v)
    Else
        ToNumberOrZero = 0
    End If
End Function

' Excel の日付シリアル値を ISO 風文字列に変換（日付以外はそのまま文字列化）
Private Function FormatDateLike(ByVal v As Variant) As String
    If IsDate(v) Then
        FormatDateLike = Format$(v, "yyyy-mm-dd")
    Else
        FormatDateLike = CStr(v)
    End If
End Function

' "key":value or "key":"value"
Private Function JsonKV(ByVal key As String, ByVal value As Variant, _
                        ByVal asString As Boolean) As String
    If asString Then
        JsonKV = """" & JsonEscape(key) & """:""" & JsonEscape(CStr(value)) & """"
    Else
        JsonKV = """" & JsonEscape(key) & """:" & CStr(value)
    End If
End Function

Private Function JsonEscape(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "\r")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JsonEscape = s
End Function
