Option Compare Database
Option Explicit

' =====================================================================
'  承認待ち一覧（上長・経理が使う）
'   上長：自分の部下の「上長確認中」の申請
'   経理：「経理確認中」の申請
' =====================================================================

Private Sub Form_Open(Cancel As Integer)
    If 現在の役割() <> 役割_上長 And 現在の役割() <> 役割_経理 Then
        MsgBox "メニューで、上長か経理の社員を選んでから開いてください。", vbExclamation
        Cancel = True
    End If
End Sub

Private Sub Form_Activate()
    一覧更新
End Sub

' 承認の画面を閉じたときにも呼ばれる
Public Sub 一覧更新()
    Me.lbl見出し.Caption = 現在の社員名() & " さんの承認待ち（" & 承認待ち件数(現在の社員ID()) & "件）"
    Me.lst申請.RowSource = _
        "SELECT a.申請ID AS 申請番号, Format(a.申請日,'yyyy/mm/dd') AS 申請した日, " & _
        "s.社員名 AS 申請者, Format(a.合計金額,'#,##0') & '円' AS 合計, a.状態 AS 今の状態 " & _
        "FROM 申請 AS a INNER JOIN 社員マスタ AS s ON a.申請者社員ID=s.社員ID " & _
        "WHERE " & 承認待ちの条件(現在の社員ID()) & " ORDER BY a.申請日, a.申請ID"
End Sub

Private Sub btn開く_Click()
    If IsNull(Me.lst申請) Then
        MsgBox "一覧の申請をクリックして選んでから、「選んだ申請を開く」をクリックしてください。", vbInformation
        Exit Sub
    End If
    DoCmd.OpenForm "F_承認", , , "申請ID=" & Me.lst申請
End Sub

Private Sub lst申請_DblClick(Cancel As Integer)
    btn開く_Click
End Sub

Private Sub btn戻る_Click()
    DoCmd.Close acForm, Me.Name
End Sub
