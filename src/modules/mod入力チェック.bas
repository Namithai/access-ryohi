Option Compare Database
Option Explicit

' =====================================================================
'  入力内容のチェック
'
'  チェックの決まりは、このモジュールだけにまとめています。
'  画面（明細の行を保存するとき・「入力内容を確認して保存」ボタン）からも、
'  申請処理（mod状態 の 申請する）からも、ここを呼びます。
'
'   明細のチェック … 明細1行分。行を保存する直前に呼ぶ（保存できない問題）
'   申請のエラー   … 申請全体。これがあると申請できない
'   申請の注意     … 申請全体。申請はできるが、確かめてほしい点
'
'  どれも、問題がなければ "" を返します。
'  問題があれば、1行に1つずつ「・」で始めた文で返します。
' =====================================================================

' 明細1行分のチェック（目的は下書きの途中では空でもよいので、ここでは見ない）
Public Function 明細のチェック(ByVal 利用日 As Variant, ByVal 出発駅 As Variant, ByVal 到着駅 As Variant, _
                             ByVal 片道往復 As Variant, ByVal 運賃 As Variant) As String
    Dim s As String, 出発 As String, 到着 As String
    出発 = 駅名をそろえる(出発駅)
    到着 = 駅名をそろえる(到着駅)

    If IsNull(利用日) Then
        s = s & "・利用日を入力してください。" & vbCrLf
    ElseIf 利用日 > Date Then
        s = s & "・利用日が未来の日付です（" & Format(利用日, "yyyy/mm/dd") & "）。" & vbCrLf
    End If
    If 出発 = "" Then s = s & "・出発駅を入力してください。" & vbCrLf
    If 到着 = "" Then s = s & "・到着駅を入力してください。" & vbCrLf
    If 出発 <> "" And 出発 = 到着 Then s = s & "・出発駅と到着駅が同じです。" & vbCrLf
    If Nz(片道往復, "") <> 区分_片道 And Nz(片道往復, "") <> 区分_往復 Then
        s = s & "・「片道」か「往復」を選んでください。" & vbCrLf
    End If
    If IsNull(運賃) Then
        s = s & "・運賃を入力してください。" & vbCrLf
    ElseIf 運賃 < 0 Then
        s = s & "・運賃は0以上の金額にしてください。" & vbCrLf
    End If

    明細のチェック = s
End Function

' 申請全体のチェック：申請できない問題
Public Function 申請のエラー(ByVal 申請ID As Long) As String
    Dim rs As DAO.Recordset, s As String, 行 As String, n As Long

    Set rs = 明細を開く(申請ID)
    If rs.EOF Then
        申請のエラー = "・明細が1件もありません。明細を入力してください。" & vbCrLf
        rs.Close
        Exit Function
    End If

    Do Until rs.EOF
        n = n + 1
        行 = 明細のチェック(rs!利用日, rs!出発駅, rs!到着駅, rs!片道往復, rs!運賃)
        If Trim$(Nz(rs!目的, "")) = "" Then 行 = 行 & "・目的（訪問先など）を入力してください。" & vbCrLf
        ' 「・」の後ろに何行目かを入れる
        If 行 <> "" Then s = s & Replace(行, "・", "・" & n & "行目：")
        rs.MoveNext
    Loop
    rs.Close

    申請のエラー = s
End Function

' 申請全体のチェック：申請はできるが、確かめてほしい点
Public Function 申請の注意(ByVal 申請ID As Long) As String
    Dim rs As DAO.Recordset, s As String, n As Long
    Dim 手入力の行 As String, キー As String
    Dim 見た区間 As Object

    Set 見た区間 = CreateObject("Scripting.Dictionary")
    Set rs = 明細を開く(申請ID)
    Do Until rs.EOF
        n = n + 1

        If Nz(rs!運賃取得元, "") = 取得元_手入力 Then
            手入力の行 = 手入力の行 & IIf(手入力の行 = "", "", "・") & n & "行目"
        End If

        ' 同じ日・同じ区間・同じ片道往復の明細が重なっていないか
        キー = Format(Nz(rs!利用日, 0), "yyyymmdd") & "|" & 駅名をそろえる(rs!出発駅) & "|" & _
               駅名をそろえる(rs!到着駅) & "|" & Nz(rs!片道往復, "")
        If 見た区間.Exists(キー) Then
            s = s & "・" & 見た区間(キー) & "行目と" & n & "行目が、同じ日・同じ区間です。二重に入力していないか確かめてください。" & vbCrLf
        Else
            見た区間.Add キー, n
        End If

        rs.MoveNext
    Loop
    rs.Close

    If 手入力の行 <> "" Then
        s = "・運賃を手で入力した明細があります（" & 手入力の行 & "）。金額を確かめてください。" & vbCrLf & s
    End If
    申請の注意 = s
End Function

' 明細を画面と同じ順（利用日・明細ID の順）で開く。「何行目」を画面とそろえるため。
Private Function 明細を開く(ByVal 申請ID As Long) As DAO.Recordset
    Set 明細を開く = CurrentDb.OpenRecordset( _
        "SELECT * FROM 申請明細 WHERE 申請ID=" & 申請ID & " ORDER BY 利用日, 明細ID", dbOpenSnapshot)
End Function
