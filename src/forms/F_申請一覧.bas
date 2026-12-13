Option Compare Database
Option Explicit

' =====================================================================
'  申請一覧：自分の申請の一覧（申請者が使う）
' =====================================================================

Private Sub Form_Open(Cancel As Integer)
    If 現在の役割() <> 役割_申請者 Then
        MsgBox "メニューで、申請者の社員を選んでから開いてください。", vbExclamation
        Cancel = True
    End If
End Sub

Private Sub Form_Activate()
    一覧更新
End Sub

' 申請入力の画面を閉じたときにも呼ばれる
Public Sub 一覧更新()
    Me.lbl見出し.Caption = 現在の社員名() & " さんの申請"
    Me.lst申請.RowSource = _
        "SELECT 申請ID AS 申請番号, Format(申請日,'yyyy/mm/dd') AS 申請した日, " & _
        "状態 AS 今の状態, Format(合計金額,'#,##0') & '円' AS 合計 " & _
        "FROM 申請 WHERE 申請者社員ID=" & 現在の社員ID() & " ORDER BY 申請ID DESC"
End Sub

Private Sub btn開く_Click()
    If IsNull(Me.lst申請) Then
        MsgBox "一覧の申請をクリックして選んでから、「選んだ申請を開く」をクリックしてください。", vbInformation
        Exit Sub
    End If
    DoCmd.OpenForm "F_申請入力", , , "申請ID=" & Me.lst申請
End Sub

Private Sub lst申請_DblClick(Cancel As Integer)
    btn開く_Click
End Sub

Private Sub btn新規_Click()
    Dim 新しいID As Long
    新しいID = 申請作成(現在の社員ID())
    一覧更新
    DoCmd.OpenForm "F_申請入力", , , "申請ID=" & 新しいID
End Sub

Private Sub btn戻る_Click()
    DoCmd.Close acForm, Me.Name
End Sub
