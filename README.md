# -
指定したシートの名簿リストを合算し、名簿ごとのファイルのフルパスの取得、フルパスから指定されるファイルの指定セルから数字を確認し、対応する日付を出力するコード
Sub CollectFrom3Sheets()

    ' --- 設定項目（GitHub公開用にマスク済み） ---
    ' 実際の環境（サーバーパスやユーザー名）に合わせて書き換えてください
    Const SERVER_PATH As String = "\\YOUR_SERVER_NAME\Public\"
    Const USER_NAME As String = "YOUR_USER_NAME"
    Const PROJECT_ROOT As String = "Project_Root"
    ' ------------------------------------------

    Dim sheetsToCopy As Variant
    Dim ws As Worksheet
    Dim wsName As Variant
    Dim target As Worksheet
    Dim lastRow As Long
    Dim pasteRow As Long
    Dim startDate As Date
    Dim endDate As Date
    Dim i As Long

    ' マスク済み：シート名を汎用的な名称に変更
    Set target = Worksheets("Main_Summary")

    ' 対象月の開始日と翌月1日
    startDate = DateSerial(target.Range("A1").Value, target.Range("C1").Value, 1)
    endDate = DateSerial(target.Range("A1").Value, target.Range("C1").Value + 1, 1)

    target.Rows("3:" & target.Rows.Count).ClearContents
    With target.Rows("3:" & target.Rows.Count)
        .ClearContents
        .Interior.ColorIndex = xlNone
        .Font.ColorIndex = xlAutomatic
    End With

    ' マスク済み：データ元シート名も汎用的に
    sheetsToCopy = Array("Data_Area_A", "Data_Area_B", "Closed_Data")

    pasteRow = 3

    '===============================
    '   各シートからデータ収集
    '===============================
    For Each wsName In sheetsToCopy

        Set ws = Worksheets(wsName)
        lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).row

        If lastRow >= 2 Then

            For i = 2 To lastRow

                Dim dateStart As Date, dateEnd As Date
                dateStart = ws.Cells(i, "A").Value   ' 開始日（旧：入院日）
                dateEnd = ws.Cells(i, "M").Value     ' 終了日（旧：退院日）

                ' 空欄（継続中）の場合は未来扱い
                If dateEnd = 0 Then dateEnd = DateSerial(9999, 12, 31)

                ' 在籍・有効判定
                If dateStart < endDate And dateEnd >= startDate Then
                    ws.Range("A" & i & ":Z" & i).Copy target.Cells(pasteRow, "A")
                    pasteRow = pasteRow + 1
                End If

            Next i

        End If

    Next wsName

    '===============================
    '   列入れ替え（整形処理）
    '===============================
    Dim lastDataRow As Long
    lastDataRow = pasteRow - 1

    If lastDataRow >= 3 Then
        target.Range("A3:A" & lastDataRow).Value = target.Range("D3:D" & lastDataRow).Value
        target.Range("D3:D" & lastDataRow).Value = target.Range("B3:B" & lastDataRow).Value
        target.Range("B3:B" & lastDataRow).Value = target.Range("E3:E" & lastDataRow).Value
        target.Range("E3:Z" & lastDataRow).ClearContents
    End If

    '===============================
    '   外部ファイル検索（ディレクトリ走査）
    '===============================
    Dim baseA As String, baseB As String
    Dim searchYM As String
    Dim r As Long
    Dim keyName1 As String, keyName2 As String, keyID As String
    Dim folder As String
    Dim baseFolder As String
    Dim searchFolders As Variant
    Dim sf As Variant
    Dim fType1 As String, fType2 As String, fType3 As String

    ' マスク済み：パス構成
    baseA = SERVER_PATH & "Users\" & USER_NAME & "\Desktop\" & PROJECT_ROOT & "\Group_A\Staff_1\Area_A\"
    baseB = SERVER_PATH & "Users\" & USER_NAME & "\Desktop\" & PROJECT_ROOT & "\Project_Root\Group_A\Staff_1\Area_B\"

    searchYM = target.Range("A1").Value & "-" & Format(target.Range("C1").Value, "00")

    For r = 3 To lastDataRow

        keyName1 = target.Cells(r, "A").Value
        keyName2 = target.Cells(r, "B").Value
        keyID = target.Cells(r, "C").Value

        If keyName1 <> "" And keyName2 <> "" And keyID <> "" Then

            folder = Dir(baseA & "*" & keyName1 & "*" & keyName2 & "*" & keyID & "*", vbDirectory)

            If folder <> "" Then
                baseFolder = baseA & folder & "\Record_Folder\"
            Else
                folder = Dir(baseB & "*" & keyName1 & "*" & keyName2 & "*" & keyID & "*", vbDirectory)
                If folder <> "" Then
                    baseFolder = baseB & folder & "\Record_Folder\"
                Else
                    GoTo SkipRow
                End If
            End If

            searchFolders = Array( _
                baseFolder & "Admin\Processed\", _
                baseFolder & "Admin\", _
                baseFolder)

            target.Cells(r, "E").Value = ""
            target.Cells(r, "F").Value = ""
            target.Cells(r, "G").Value = ""

            For Each sf In searchFolders

                If Len(Dir(sf, vbDirectory)) = 0 Then GoTo NextFolder

                ' ファイル形式に応じた検索（旧：PT/OT/ST）
                If target.Cells(r, "E").Value = "" Then
                    fType1 = Dir(sf & searchYM & "_Log_" & keyName2 & "_Type1*.*")
                    If fType1 <> "" Then target.Cells(r, "E").Value = sf & fType1
                End If

                If target.Cells(r, "F").Value = "" Then
                    fType2 = Dir(sf & searchYM & "_Log_" & keyName2 & "_Type2*.*")
                    If fType2 <> "" Then target.Cells(r, "F").Value = sf & fType2
                End If

                If target.Cells(r, "G").Value = "" Then
                    fType3 = Dir(sf & searchYM & "_Log_" & keyName2 & "_Type3*.*")
                    If fType3 <> "" Then target.Cells(r, "G").Value = sf & fType3
                End If

                If target.Cells(r, "E").Value <> "" And target.Cells(r, "F").Value <> "" And target.Cells(r, "G").Value <> "" Then
                    Exit For
                End If

NextFolder:
            Next sf

        End If

SkipRow:
    Next r

    '===============================
    '   詳細チェック（ファイル内データの精査）
    '===============================
    Dim wb As Workbook
    Dim wsDetail As Worksheet
    Dim has1 As Boolean, has2 As Boolean, has3 As Boolean
    Dim day1 As String, day2 As String, day3 As String
    Dim rr As Long
    Dim c As Range

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    For rr = 3 To lastDataRow

        has1 = False: has2 = False: has3 = False
        day1 = "": day2 = "": day3 = ""

        ' Type1 Check
        If target.Cells(rr, "E").Value <> "" Then
            Set wb = Workbooks.Open(target.Cells(rr, "E").Value, ReadOnly:=True)
            Set wsDetail = wb.Sheets(1)
            For Each c In wsDetail.Range("E20:E50")
                If IsNumeric(c.Value) And c.Value <> "" Then
                    has1 = True
                    day1 = Day(wsDetail.Cells(c.row, "A").Value) & "日"
                    Exit For
                End If
            Next c
            wb.Close False
        End If

        ' Type2 Check
        If target.Cells(rr, "F").Value <> "" Then
            Set wb = Workbooks.Open(target.Cells(rr, "F").Value, ReadOnly:=True)
            Set wsDetail = wb.Sheets(1)
            For Each c In wsDetail.Range("E20:E50")
                If IsNumeric(c.Value) And c.Value <> "" Then
                    has2 = True
                    day2 = Day(wsDetail.Cells(c.row, "A").Value) & "日"
                    Exit For
                End If
            Next c
            wb.Close False
        End If

        ' Type3 Check
        If target.Cells(rr, "G").Value <> "" Then
            Set wb = Workbooks.Open(target.Cells(rr, "G").Value, ReadOnly:=True)
            Set wsDetail = wb.Sheets(1)
            For Each c In wsDetail.Range("E20:E50")
                If IsNumeric(c.Value) And c.Value <> "" Then
                    has3 = True
                    day3 = Day(wsDetail.Cells(c.row, "A").Value) & "日"
                    Exit For
                End If
            Next c
            wb.Close False
        End If

        ' ステータス判定と色分け
        With target.Cells(rr, "H")
            If has1 And has2 And has3 Then
                .Value = day1 & day2
                .Interior.Color = RGB(255, 255, 0)
            ElseIf (has1 And has2) Or (has1 And has3) Or (has2 And has3) Then
                .Value = day1 & day2 & day3
                .Interior.Color = RGB(255, 255, 0)
            ElseIf has1 Then
                .Value = day1
                .Interior.Color = RGB(173, 216, 230)
            ElseIf has2 Then
                .Value = day2
                .Interior.Color = RGB(144, 238, 144)
            ElseIf has3 Then
                .Value = day3
                .Interior.Color = RGB(255, 170, 150)
            Else
                .Value = "Unprocessed"
                .Interior.Color = RGB(255, 0, 0)
            End If
        End With

    Next rr

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True

    MsgBox "データの集計と判定が完了しました"

End Sub
