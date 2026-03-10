Option Explicit

Sub AP番_在庫チェック()
    '=========================================================================
    ' AP番の構成部品が在庫にあるかチェックするマクロ
    ' 「一括」シートからAP始まりの品番を取得し、構成部品の在庫有無を確認する
    '=========================================================================

    Dim myCon As New ADODB.Connection
    Dim myRst As New ADODB.Recordset
    Dim myRst2 As New ADODB.Recordset
    Dim SQL文 As String
    Dim r As Long          '「一括」シートの行カウンタ
    Dim wr As Long         '結果出力シートの行カウンタ
    Dim 図番 As String
    Dim wsResult As Worksheet
    Dim wsSource As Worksheet

    Application.ScreenUpdating = False

    '--- 結果出力用シートの準備 ---
    ' "AP在庫チェック"シートが既にあれば初期化、なければ新規作成
    On Error Resume Next
    Set wsResult = ThisWorkbook.Sheets("AP在庫チェック")
    On Error GoTo 0

    If wsResult Is Nothing Then
        Set wsResult = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsResult.Name = "AP在庫チェック"
    Else
        wsResult.Cells.Clear
    End If

    Set wsSource = ThisWorkbook.Sheets("一括")

    '--- ヘッダー行の作成 ---
    With wsResult
        .Range("A1").Value = "AP品番"
        .Range("B1").Value = "構成部品番号"
        .Range("C1").Value = "部品名"
        .Range("D1").Value = "員数"
        .Range("E1").Value = "在庫有無"
        .Range("F1").Value = "在庫拠点"
        .Range("G1").Value = "取引先"
        .Range("A1:G1").Font.Bold = True
        .Range("A1:G1").Interior.ColorIndex = 15
    End With

    '--- ECOサーバーに接続 ---
    myCon.Open ConnectionString:= _
        "Provider=OraOLEDB.Oracle;Data Source=172.25.3.119:1521/orcl.hrz.local;User ID=ECOREAD;PASSWORD=ECOread01#;"

    wr = 2 '結果出力行の初期値

    '--- 「一括」シートからAP始まりの品番を検索 ---
    wsSource.Select
    r = 2
    Do While wsSource.Cells(r, 1).Value <> ""
        図番 = wsSource.Cells(r, 1).Value

        ' AP始まりの品番のみ処理
        If Left(図番, 2) = "AP" Then
            Application.StatusBar = "AP在庫チェック中: " & 図番 & " (" & r & " / " & wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row & ")"

            '--- 構成部品の取得 ---
            SQL文 = ""
            SQL文 = SQL文 & "SELECT a.ko_hinban AS 部品番号"
            SQL文 = SQL文 & "       ,b.hm_nm_1 AS 部品名"
            SQL文 = SQL文 & "       ,a.inzuu AS 員数"
            SQL文 = SQL文 & " FROM ecouser.v_seizou_view a"
            SQL文 = SQL文 & " LEFT JOIN ecouser.t_hm_mst b"
            SQL文 = SQL文 & "   ON a.ko_hinban = b.hinban"
            SQL文 = SQL文 & "   AND b.seiban = ''"
            SQL文 = SQL文 & "   AND b.end_date = '9999/1/1'"
            SQL文 = SQL文 & " WHERE a.oya_hinban = '" & 図番 & "'"
            SQL文 = SQL文 & "   AND a.oya_seiban = ''"
            SQL文 = SQL文 & "   AND a.bkj_end_date = '9999/1/1'"
            SQL文 = SQL文 & "   AND a.ko_data_kbn = 'PC001'"
            SQL文 = SQL文 & " ORDER BY a.ko_hinban"

            myRst.Open Source:=SQL文, ActiveConnection:=myCon

            If myRst.EOF Then
                ' 構成部品が見つからない場合
                wsResult.Cells(wr, "A").Value = 図番
                wsResult.Cells(wr, "B").Value = "(構成部品なし)"
                wsResult.Cells(wr, "E").Value = "-"
                wsResult.Cells(wr, "A").Interior.ColorIndex = 6  '黄色
                wr = wr + 1
            Else
                Do Until myRst.EOF
                    Dim 部品番号 As String
                    部品番号 = myRst.Fields("部品番号").Value & ""

                    wsResult.Cells(wr, "A").Value = 図番
                    wsResult.Cells(wr, "B").Value = 部品番号
                    wsResult.Cells(wr, "C").Value = myRst.Fields("部品名").Value & ""
                    wsResult.Cells(wr, "D").Value = myRst.Fields("員数").Value

                    '--- 在庫チェック ---
                    If 部品番号 <> "" Then
                        SQL文 = ""
                        SQL文 = SQL文 & "SELECT shohin_buhin_cd"
                        SQL文 = SQL文 & "       ,zaiko_kyoten_cd"
                        SQL文 = SQL文 & "       ,torisaki_cd"
                        SQL文 = SQL文 & " FROM ecouser.hv_shohin_buhin"
                        SQL文 = SQL文 & " WHERE shohin_buhin_cd = '" & 部品番号 & "'"
                        SQL文 = SQL文 & "   AND zaiko_kyoten_cd = 'A'"

                        myRst2.Open Source:=SQL文, ActiveConnection:=myCon

                        If myRst2.EOF Then
                            ' 在庫なし
                            wsResult.Cells(wr, "E").Value = "×"
                            wsResult.Cells(wr, "E").Interior.ColorIndex = 3  '赤
                            wsResult.Cells(wr, "E").Font.Color = vbWhite
                        Else
                            ' 在庫あり
                            wsResult.Cells(wr, "E").Value = "○"
                            wsResult.Cells(wr, "F").Value = myRst2.Fields("zaiko_kyoten_cd").Value & ""
                            wsResult.Cells(wr, "G").Value = myRst2.Fields("torisaki_cd").Value & ""
                            wsResult.Cells(wr, "E").Interior.ColorIndex = 4  '緑
                        End If

                        myRst2.Close
                    End If

                    wr = wr + 1
                    myRst.MoveNext
                Loop
            End If

            myRst.Close
        End If

        r = r + 1
        DoEvents
    Loop

    '--- 終了処理 ---
    myCon.Close
    Set myRst = Nothing
    Set myRst2 = Nothing
    Set myCon = Nothing

    '--- 結果シートの書式設定 ---
    wsResult.Select
    wsResult.Columns("A:G").AutoFit
    wsResult.Range("A1").Select

    '--- サマリー表示 ---
    Dim 在庫あり件数 As Long
    Dim 在庫なし件数 As Long
    Dim i As Long

    在庫あり件数 = 0
    在庫なし件数 = 0
    For i = 2 To wr - 1
        If wsResult.Cells(i, "E").Value = "○" Then
            在庫あり件数 = 在庫あり件数 + 1
        ElseIf wsResult.Cells(i, "E").Value = "×" Then
            在庫なし件数 = 在庫なし件数 + 1
        End If
    Next i

    wsResult.Range("I1").Value = "チェック結果サマリー"
    wsResult.Range("I1").Font.Bold = True
    wsResult.Range("I2").Value = "在庫あり:"
    wsResult.Range("J2").Value = 在庫あり件数
    wsResult.Range("J2").Interior.ColorIndex = 4
    wsResult.Range("I3").Value = "在庫なし:"
    wsResult.Range("J3").Value = 在庫なし件数
    wsResult.Range("J3").Interior.ColorIndex = 3
    wsResult.Range("J3").Font.Color = vbWhite
    wsResult.Range("I4").Value = "合計:"
    wsResult.Range("J4").Value = 在庫あり件数 + 在庫なし件数

    Application.StatusBar = False
    Application.ScreenUpdating = True

    MsgBox "AP品番の在庫チェックが完了しました。" & vbCrLf & _
           "在庫あり: " & 在庫あり件数 & " 件" & vbCrLf & _
           "在庫なし: " & 在庫なし件数 & " 件", vbInformation, "AP在庫チェック"

End Sub

Sub AP番_在庫チェック_指定品番()
    '=========================================================================
    ' 指定したAP品番の構成部品が在庫にあるかチェックするマクロ
    ' InputBoxでAP品番を入力して個別にチェックする
    '=========================================================================

    Dim myCon As New ADODB.Connection
    Dim myRst As New ADODB.Recordset
    Dim myRst2 As New ADODB.Recordset
    Dim SQL文 As String
    Dim wr As Long
    Dim 図番 As String
    Dim wsResult As Worksheet

    '--- AP品番の入力 ---
    図番 = InputBox("チェックするAP品番を入力してください", "AP在庫チェック")
    If 図番 = "" Then Exit Sub

    If Left(図番, 2) <> "AP" Then
        MsgBox "AP始まりの品番を入力してください。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    '--- 結果出力用シートの準備 ---
    On Error Resume Next
    Set wsResult = ThisWorkbook.Sheets("AP在庫チェック")
    On Error GoTo 0

    If wsResult Is Nothing Then
        Set wsResult = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsResult.Name = "AP在庫チェック"
    Else
        wsResult.Cells.Clear
    End If

    '--- ヘッダー行の作成 ---
    With wsResult
        .Range("A1").Value = "AP品番"
        .Range("B1").Value = "構成部品番号"
        .Range("C1").Value = "部品名"
        .Range("D1").Value = "員数"
        .Range("E1").Value = "在庫有無"
        .Range("F1").Value = "在庫拠点"
        .Range("G1").Value = "取引先"
        .Range("A1:G1").Font.Bold = True
        .Range("A1:G1").Interior.ColorIndex = 15
    End With

    '--- ECOサーバーに接続 ---
    myCon.Open ConnectionString:= _
        "Provider=OraOLEDB.Oracle;Data Source=172.25.3.119:1521/orcl.hrz.local;User ID=ECOREAD;PASSWORD=ECOread01#;"

    wr = 2

    Application.StatusBar = "AP在庫チェック中: " & 図番

    '--- 構成部品の取得 ---
    SQL文 = ""
    SQL文 = SQL文 & "SELECT a.ko_hinban AS 部品番号"
    SQL文 = SQL文 & "       ,b.hm_nm_1 AS 部品名"
    SQL文 = SQL文 & "       ,a.inzuu AS 員数"
    SQL文 = SQL文 & " FROM ecouser.v_seizou_view a"
    SQL文 = SQL文 & " LEFT JOIN ecouser.t_hm_mst b"
    SQL文 = SQL文 & "   ON a.ko_hinban = b.hinban"
    SQL文 = SQL文 & "   AND b.seiban = ''"
    SQL文 = SQL文 & "   AND b.end_date = '9999/1/1'"
    SQL文 = SQL文 & " WHERE a.oya_hinban = '" & 図番 & "'"
    SQL文 = SQL文 & "   AND a.oya_seiban = ''"
    SQL文 = SQL文 & "   AND a.bkj_end_date = '9999/1/1'"
    SQL文 = SQL文 & "   AND a.ko_data_kbn = 'PC001'"
    SQL文 = SQL文 & " ORDER BY a.ko_hinban"

    myRst.Open Source:=SQL文, ActiveConnection:=myCon

    If myRst.EOF Then
        wsResult.Cells(wr, "A").Value = 図番
        wsResult.Cells(wr, "B").Value = "(構成部品なし)"
        wsResult.Cells(wr, "E").Value = "-"
        wsResult.Cells(wr, "A").Interior.ColorIndex = 6
        wr = wr + 1
    Else
        Do Until myRst.EOF
            Dim 部品番号 As String
            部品番号 = myRst.Fields("部品番号").Value & ""

            wsResult.Cells(wr, "A").Value = 図番
            wsResult.Cells(wr, "B").Value = 部品番号
            wsResult.Cells(wr, "C").Value = myRst.Fields("部品名").Value & ""
            wsResult.Cells(wr, "D").Value = myRst.Fields("員数").Value

            If 部品番号 <> "" Then
                SQL文 = ""
                SQL文 = SQL文 & "SELECT shohin_buhin_cd"
                SQL文 = SQL文 & "       ,zaiko_kyoten_cd"
                SQL文 = SQL文 & "       ,torisaki_cd"
                SQL文 = SQL文 & " FROM ecouser.hv_shohin_buhin"
                SQL文 = SQL文 & " WHERE shohin_buhin_cd = '" & 部品番号 & "'"
                SQL文 = SQL文 & "   AND zaiko_kyoten_cd = 'A'"

                myRst2.Open Source:=SQL文, ActiveConnection:=myCon

                If myRst2.EOF Then
                    wsResult.Cells(wr, "E").Value = "×"
                    wsResult.Cells(wr, "E").Interior.ColorIndex = 3
                    wsResult.Cells(wr, "E").Font.Color = vbWhite
                Else
                    wsResult.Cells(wr, "E").Value = "○"
                    wsResult.Cells(wr, "F").Value = myRst2.Fields("zaiko_kyoten_cd").Value & ""
                    wsResult.Cells(wr, "G").Value = myRst2.Fields("torisaki_cd").Value & ""
                    wsResult.Cells(wr, "E").Interior.ColorIndex = 4
                End If

                myRst2.Close
            End If

            wr = wr + 1
            myRst.MoveNext
        Loop
    End If

    myRst.Close

    '--- 終了処理 ---
    myCon.Close
    Set myRst = Nothing
    Set myRst2 = Nothing
    Set myCon = Nothing

    wsResult.Select
    wsResult.Columns("A:G").AutoFit
    wsResult.Range("A1").Select

    '--- サマリー ---
    Dim 在庫あり件数 As Long
    Dim 在庫なし件数 As Long
    Dim i As Long

    在庫あり件数 = 0
    在庫なし件数 = 0
    For i = 2 To wr - 1
        If wsResult.Cells(i, "E").Value = "○" Then
            在庫あり件数 = 在庫あり件数 + 1
        ElseIf wsResult.Cells(i, "E").Value = "×" Then
            在庫なし件数 = 在庫なし件数 + 1
        End If
    Next i

    wsResult.Range("I1").Value = "チェック結果サマリー"
    wsResult.Range("I1").Font.Bold = True
    wsResult.Range("I2").Value = "在庫あり:"
    wsResult.Range("J2").Value = 在庫あり件数
    wsResult.Range("J2").Interior.ColorIndex = 4
    wsResult.Range("I3").Value = "在庫なし:"
    wsResult.Range("J3").Value = 在庫なし件数
    wsResult.Range("J3").Interior.ColorIndex = 3
    wsResult.Range("J3").Font.Color = vbWhite
    wsResult.Range("I4").Value = "合計:"
    wsResult.Range("J4").Value = 在庫あり件数 + 在庫なし件数

    Application.StatusBar = False
    Application.ScreenUpdating = True

    MsgBox 図番 & " の在庫チェックが完了しました。" & vbCrLf & _
           "在庫あり: " & 在庫あり件数 & " 件" & vbCrLf & _
           "在庫なし: " & 在庫なし件数 & " 件", vbInformation, "AP在庫チェック"

End Sub
