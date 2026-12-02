Attribute VB_Name = "GA4CsvImporter"
'==============================================================================
' GA4 CSV 取り込みツール
'   - GA4 からダウンロードした CSV（UTF-8 / BOMなし）を文字化けせずに取り込む
'   - 実行のたびにファイル選択ダイアログで CSV を指定（複数選択可）
'   - 文字コード自動判定：UTF-8(BOM有無) / UTF-16 / Shift_JIS
'   - 1ファイル = 1シートとして、このブックに新しいシートを追加
'   動作環境：Windows 版 Excel（ADODB.Stream / VBScript.RegExp を使用）
'==============================================================================
Option Explicit

' True : 数値・パーセント文字列を数値に変換して取り込む（集計・グラフ化しやすい）
' False: すべて文字列のまま取り込む（CSV の見た目を完全に保持）
Private Const CONVERT_NUMBERS As Boolean = True

' 取り込み履歴を書き込むシート名と、履歴表の見出し行
Private Const MENU_SHEET As String = "メニュー"
Private Const LOG_HEADER_ROW As Long = 15

Private mNumRegex As Object
Private mPctRows As Collection

'------------------------------------------------------------------------------
' メイン：CSV を選択して取り込む（ボタンにはこのマクロを登録）
'------------------------------------------------------------------------------
Public Sub ImportGA4Csv()
    Dim files As Variant
    files = Application.GetOpenFilename( _
        FileFilter:="CSVファイル (*.csv;*.tsv;*.txt),*.csv;*.tsv;*.txt,すべてのファイル (*.*),*.*", _
        Title:="取り込む GA4 の CSV ファイルを選択してください（複数選択可）", _
        MultiSelect:=True)
    If Not IsArray(files) Then Exit Sub   ' キャンセル

    Dim i As Long, okCount As Long, msg As String
    Application.ScreenUpdating = False
    On Error GoTo EH
    For i = LBound(files) To UBound(files)
        msg = msg & ImportOneFile(CStr(files(i))) & vbLf
        okCount = okCount + 1
    Next i
    Application.ScreenUpdating = True
    MsgBox okCount & " 件のファイルを取り込みました。" & vbLf & vbLf & msg, vbInformation, "GA4 CSV 取り込み"
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "取り込み中にエラーが発生しました。" & vbLf & _
           "ファイル：" & CStr(files(i)) & vbLf & _
           "内容：" & Err.Description, vbExclamation, "GA4 CSV 取り込み"
End Sub

'------------------------------------------------------------------------------
' 1ファイルを取り込み、結果メッセージを返す
'------------------------------------------------------------------------------
Private Function ImportOneFile(ByVal path As String) As String
    Dim charset As String, text As String
    text = ReadTextFile(path, charset)
    If Len(text) = 0 Then
        ImportOneFile = "・" & FileNameOf(path) & "：空のファイルのためスキップ"
        Exit Function
    End If

    Dim delim As String
    delim = DetectDelimiter(text)

    Dim rows As Collection
    Set rows = ParseCsv(text, delim)

    ' 2次元配列へ展開
    Dim maxCols As Long, r As Long, c As Long, fields As Variant
    For r = 1 To rows.Count
        fields = rows(r)
        If UBound(fields) + 1 > maxCols Then maxCols = UBound(fields) + 1
    Next r
    If rows.Count > 1048576 Or maxCols > 16384 Then
        Err.Raise vbObjectError + 1, , "行数または列数が Excel の上限を超えています。"
    End If

    Dim data() As Variant
    ReDim data(1 To rows.Count, 1 To maxCols)
    Set mPctRows = New Collection
    For r = 1 To rows.Count
        fields = rows(r)
        For c = 0 To UBound(fields)
            data(r, c + 1) = ConvertValue(CStr(fields(c)), r, c + 1)
        Next c
    Next r

    ' 新しいシートを作成して書き込み
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = UniqueSheetName(FileNameOf(path))
    With ws.Range("A1").Resize(rows.Count, maxCols)
        .NumberFormat = "General"
        .Value = data
    End With

    ' パーセント表記だったセルは % 書式に戻す
    Dim p As Variant
    For Each p In mPctRows
        ws.Cells(p(0), p(1)).NumberFormat = "0.00%"
    Next p

    FormatSheet ws, data, rows.Count, maxCols
    WriteLog path, charset, ws.Name, rows.Count, maxCols

    ImportOneFile = "・" & FileNameOf(path) & " → シート「" & ws.Name & "」（" & _
                    rows.Count & " 行 × " & maxCols & " 列 / 文字コード：" & charset & "）"
End Function

'------------------------------------------------------------------------------
' 文字コードを判定してテキストとして読み込む
'------------------------------------------------------------------------------
Private Function ReadTextFile(ByVal path As String, ByRef charset As String) As String
    Dim ff As Integer, size As Long, bytes() As Byte
    ff = FreeFile
    Open path For Binary Access Read As #ff
    size = LOF(ff)
    If size = 0 Then
        Close #ff
        charset = "-"
        Exit Function
    End If
    ReDim bytes(0 To size - 1)
    Get #ff, , bytes
    Close #ff

    charset = DetectCharset(bytes)

    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2            ' adTypeText
    st.charset = charset
    st.Open
    st.LoadFromFile path
    ReadTextFile = st.ReadText(-1)   ' adReadAll
    st.Close

    ' 先頭の BOM（U+FEFF）が残っていれば除去
    If Len(ReadTextFile) > 0 Then
        If AscW(Left$(ReadTextFile, 1)) = &HFEFF Then ReadTextFile = Mid$(ReadTextFile, 2)
    End If
End Function

Private Function DetectCharset(ByRef b() As Byte) As String
    Dim n As Long
    n = UBound(b) + 1
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then DetectCharset = "UTF-8": Exit Function
    End If
    If n >= 2 Then
        If b(0) = &HFF And b(1) = &HFE Then DetectCharset = "Unicode": Exit Function       ' UTF-16LE
        If b(0) = &HFE And b(1) = &HFF Then DetectCharset = "UnicodeFFFE": Exit Function   ' UTF-16BE
    End If
    If IsValidUtf8(b) Then
        DetectCharset = "UTF-8"
    Else
        DetectCharset = "Shift_JIS"
    End If
End Function

' バイト列が UTF-8 として正しいかを検査（GA4 の CSV は通常 UTF-8・BOMなし）
Private Function IsValidUtf8(ByRef b() As Byte) As Boolean
    Dim i As Long, n As Long, k As Long, need As Long, x As Long
    n = UBound(b) + 1
    i = 0
    Do While i < n
        x = b(i)
        If x < &H80 Then
            need = 0
        ElseIf x >= &HC2 And x <= &HDF Then
            need = 1
        ElseIf x >= &HE0 And x <= &HEF Then
            need = 2
        ElseIf x >= &HF0 And x <= &HF4 Then
            need = 3
        Else
            Exit Function
        End If
        If i + need >= n Then
            ' 末尾で途切れたマルチバイトは不正とみなす
            If need > 0 Then Exit Function
        End If
        For k = 1 To need
            If (b(i + k) And &HC0) <> &H80 Then Exit Function
        Next k
        i = i + need + 1
    Loop
    IsValidUtf8 = True
End Function

'------------------------------------------------------------------------------
' 区切り文字の判定（カンマ / タブ）
'------------------------------------------------------------------------------
Private Function DetectDelimiter(ByVal text As String) As String
    Dim sample As String
    sample = Left$(text, 20000)
    Dim commas As Long, tabs As Long
    commas = Len(sample) - Len(Replace(sample, ",", ""))
    tabs = Len(sample) - Len(Replace(sample, vbTab, ""))
    If tabs > commas Then DetectDelimiter = vbTab Else DetectDelimiter = ","
End Function

'------------------------------------------------------------------------------
' CSV パーサ（RFC4180 準拠：ダブルクォート / "" エスケープ / セル内改行に対応）
' 戻り値：各行を String 配列として格納した Collection
'------------------------------------------------------------------------------
Private Function ParseCsv(ByVal s As String, ByVal delim As String) As Collection
    Dim result As New Collection
    Dim fields() As String, fCount As Long
    Dim n As Long, i As Long, j As Long, c As String, buf As String

    n = Len(s)
    ReDim fields(0 To 31)
    fCount = 0
    i = 1

    Do While i <= n
        If Mid$(s, i, 1) = """" Then
            ' --- クォートされたフィールド ---
            i = i + 1
            buf = ""
            Do
                j = InStr(i, s, """")
                If j = 0 Then              ' 閉じクォートなし：末尾までを値とする
                    buf = buf & Mid$(s, i)
                    i = n + 1
                    Exit Do
                End If
                buf = buf & Mid$(s, i, j - i)
                If Mid$(s, j + 1, 1) = """" Then
                    buf = buf & """"
                    i = j + 2
                Else
                    i = j + 1
                    Exit Do
                End If
            Loop
            ' 閉じクォート後～区切りまでの余分な文字はそのまま連結
            Do While i <= n
                c = Mid$(s, i, 1)
                If c = delim Or c = vbCr Or c = vbLf Then Exit Do
                buf = buf & c
                i = i + 1
            Loop
        Else
            ' --- 通常のフィールド ---
            j = i
            Do While j <= n
                c = Mid$(s, j, 1)
                If c = delim Or c = vbCr Or c = vbLf Then Exit Do
                j = j + 1
            Loop
            buf = Mid$(s, i, j - i)
            i = j
        End If

        ' フィールドを追加
        If fCount > UBound(fields) Then ReDim Preserve fields(0 To UBound(fields) * 2 + 1)
        fields(fCount) = buf
        fCount = fCount + 1

        If i > n Then Exit Do
        c = Mid$(s, i, 1)
        If c = delim Then
            i = i + 1
            If i > n Then          ' 行末が区切り文字で終わるファイル末尾
                If fCount > UBound(fields) Then ReDim Preserve fields(0 To UBound(fields) + 1)
                fields(fCount) = ""
                fCount = fCount + 1
            End If
        Else                       ' 改行（CRLF / LF / CR）
            If c = vbCr And Mid$(s, i + 1, 1) = vbLf Then i = i + 2 Else i = i + 1
            AddRow result, fields, fCount
        End If
    Loop
    If fCount > 0 Then AddRow result, fields, fCount

    Set ParseCsv = result
End Function

Private Sub AddRow(ByRef result As Collection, ByRef fields() As String, ByRef fCount As Long)
    Dim rowArr() As String, k As Long
    ReDim rowArr(0 To fCount - 1)
    For k = 0 To fCount - 1
        rowArr(k) = fields(k)
    Next k
    result.Add rowArr
    fCount = 0
End Sub

'------------------------------------------------------------------------------
' 値の変換：数値 → Double、xx.xx% → 小数（% 書式）、それ以外 → 文字列
' 文字列は先頭に ' を付け、Excel による日付等への自動変換を防ぐ
'------------------------------------------------------------------------------
Private Function ConvertValue(ByVal v As String, ByVal r As Long, ByVal c As Long) As Variant
    If Len(v) = 0 Then
        ConvertValue = Empty
        Exit Function
    End If

    If CONVERT_NUMBERS Then
        Dim t As String
        t = Trim$(v)
        If Right$(t, 1) = "%" Then
            If IsPlainNumber(Left$(t, Len(t) - 1)) Then
                ConvertValue = Val(Left$(t, Len(t) - 1)) / 100
                mPctRows.Add Array(r, c)
                Exit Function
            End If
        ElseIf IsPlainNumber(t) Then
            ConvertValue = Val(t)
            Exit Function
        End If
    End If

    ConvertValue = "'" & v
End Function

' 「-123」「45.67」「1.2E+5」のような素の数値か（先頭ゼロ付きID・16桁以上はテキスト扱い）
Private Function IsPlainNumber(ByVal t As String) As Boolean
    If mNumRegex Is Nothing Then
        Set mNumRegex = CreateObject("VBScript.RegExp")
        mNumRegex.Pattern = "^-?(0|[1-9][0-9]{0,14})(\.[0-9]+)?([eE][-+]?[0-9]+)?$"
    End If
    IsPlainNumber = mNumRegex.Test(t)
End Function

'------------------------------------------------------------------------------
' 見た目の調整：見出し行を太字、列幅自動調整（上限あり）
'------------------------------------------------------------------------------
Private Sub FormatSheet(ByVal ws As Worksheet, ByRef data() As Variant, ByVal nRows As Long, ByVal nCols As Long)
    Dim r As Long, firstCell As String
    ' 先頭の "#" コメント行・空行を飛ばした最初の行を見出し行とみなす
    For r = 1 To nRows
        firstCell = ""
        If Not IsEmpty(data(r, 1)) Then firstCell = Mid$(CStr(data(r, 1)), 2)  ' 先頭の ' を除く
        If Left$(firstCell, 1) <> "#" And CountNonEmpty(data, r, nCols) > 1 Then
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, nCols))
                .Font.Bold = True
                .Interior.Color = RGB(221, 235, 247)
            End With
            Exit For
        End If
    Next r

    ws.Range(ws.Cells(1, 1), ws.Cells(nRows, nCols)).Columns.AutoFit
    Dim c As Long
    For c = 1 To nCols
        If ws.Columns(c).ColumnWidth > 50 Then ws.Columns(c).ColumnWidth = 50
    Next c
    ws.Activate
    ws.Range("A1").Select
End Sub

Private Function CountNonEmpty(ByRef data() As Variant, ByVal r As Long, ByVal nCols As Long) As Long
    Dim c As Long
    For c = 1 To nCols
        If Not IsEmpty(data(r, c)) Then CountNonEmpty = CountNonEmpty + 1
    Next c
End Function

'------------------------------------------------------------------------------
' シート名の生成（使用不可文字の除去・31文字以内・重複回避）
'------------------------------------------------------------------------------
Private Function UniqueSheetName(ByVal fileName As String) As String
    Dim base As String, ch As Variant
    base = fileName
    If InStrRev(base, ".") > 1 Then base = Left$(base, InStrRev(base, ".") - 1)
    For Each ch In Array("\", "/", "?", "*", "[", "]", ":", "'")
        base = Replace(base, ch, "_")
    Next ch
    If Len(base) = 0 Then base = "GA4"
    base = Left$(base, 31)

    Dim nameTry As String, k As Long
    nameTry = base
    k = 1
    Do While SheetExists(nameTry)
        k = k + 1
        nameTry = Left$(base, 31 - Len("(" & k & ")")) & "(" & k & ")"
    Loop
    UniqueSheetName = nameTry
End Function

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Object
    For Each ws In ThisWorkbook.Sheets
        If StrComp(ws.Name, nm, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next ws
End Function

Private Function FileNameOf(ByVal path As String) As String
    FileNameOf = Mid$(path, InStrRev(path, "\") + 1)
End Function

'------------------------------------------------------------------------------
' 取り込み履歴を「メニュー」シートに記録（シートが無ければ何もしない）
'------------------------------------------------------------------------------
Private Sub WriteLog(ByVal path As String, ByVal charset As String, ByVal sheetName As String, _
                     ByVal nRows As Long, ByVal nCols As Long)
    If Not SheetExists(MENU_SHEET) Then Exit Sub
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(MENU_SHEET)
    r = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row + 1
    If r <= LOG_HEADER_ROW Then r = LOG_HEADER_ROW + 1
    ws.Cells(r, 2).Value = Now
    ws.Cells(r, 2).NumberFormat = "yyyy/mm/dd hh:mm:ss"
    ws.Cells(r, 3).Value = "'" & FileNameOf(path)
    ws.Cells(r, 4).Value = "'" & charset
    ws.Cells(r, 5).Value = "'" & sheetName
    ws.Cells(r, 6).Value = nRows & " 行 × " & nCols & " 列"
    ws.Cells(r, 7).Value = "'" & path
End Sub

''------------------------------------------------------------------------------
' 初回のみ実行：選択中のシート・セル位置に［CSVを取り込む］ボタンを作成
'   - 1セル選択 ：そのセルの左上を起点に標準サイズ（220×40）で作成
'   - 複数セル選択：選択範囲いっぱいの大きさで作成
'   - 再実行すると、同じシート上の既存ボタンを削除して作り直す（位置の変更に使用）
'------------------------------------------------------------------------------
Public Sub SetupImportButton()
    If TypeName(Selection) <> "Range" Then
        MsgBox "ボタンを置きたいセルを選択してから実行してください。", vbExclamation
        Exit Sub
    End If

    Dim ws As Worksheet, target As Range
    Set ws = ActiveSheet
    Set target = Selection.Areas(1)

    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name = "btnImportGA4Csv" Then shp.Delete: Exit For
    Next shp

    Dim w As Double, h As Double
    If target.Cells.Count > 1 Then
        w = target.Width: h = target.Height
    Else
        w = 220: h = 40
    End If

    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, target.Left, target.Top, w, h)
    With shp
        .Name = "btnImportGA4Csv"
        .Placement = xlMove
        .OnAction = "ImportGA4Csv"
        .Fill.ForeColor.RGB = RGB(31, 78, 121)
        .Line.Visible = msoFalse
        With .TextFrame2
            .TextRange.Text = "CSVファイルを選択して取り込む"
            .TextRange.Font.Size = 12
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .VerticalAnchor = msoAnchorMiddle
        End With
    End With
    MsgBox "「" & ws.Name & "」シートの " & target.Address(False, False) & " に取り込みボタンを作成しました。" & vbLf & _
           "位置を変えたいときは、別のセルを選択して再度実行してください。" & vbLf & _
           "ブックは「Excel マクロ有効ブック (*.xlsm)」形式で保存してください。", vbInformation
End Sub
