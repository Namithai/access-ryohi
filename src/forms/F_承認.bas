Option Compare Database
Option Explicit

' =====================================================================
'  承認：申請の中身を見て、承認するか差し戻す（上長・経理が使う）
' =====================================================================

Private Sub Form_Current()
    Dim 理由 As String, 可 As Boolean
    If IsNull(Me!申請ID) Then Exit Sub

    ' 明細はここでは直せない
    With Me.sub明細.Form
        .AllowEdits = False
        .AllowAdditions = False
        .AllowDeletions = False
    End With

    Me.txt申請者 = DLookup("社員名", "社員マスタ", "社員ID=" & Me!申請者社員ID)
    Me.txt合計金額 = Me!合計金額
    Me.lst履歴.RowSource = 履歴SQL(Me!申請ID)

    理由 = 承認できるか(Me!申請ID, 現在の社員ID())
    可 = (理由 = "")

    On Error Resume Next
    Me.btn閉じる.SetFocus
    On Error GoTo 0

    Me.btn承認.Visible = 可
    Me.btn差し戻し.Visible = 可
    Me.txtコメント.Locked = Not 可

    If Me!状態 = 状態_上長確認中 Then
        Me.btn承認.Caption = "承認して経理へ回す"
    Else
        Me.btn承認.Caption = "承認する（最終）"
    End If

    If 可 Then
        Me.lbl案内.Caption = "内容を確かめて、「" & Me.btn承認.Caption & "」か「差し戻す」をクリックしてください。" & _
                             "差し戻すときは、下のコメント欄に理由を書いてください。"
    Else
        Me.lbl案内.Caption = 理由
    End If
End Sub

Private Sub btn承認_Click()
    Dim 結果 As String
    If MsgBox("この申請を承認します。よろしいですか？", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    結果 = 承認する(Me!申請ID, 現在の社員ID(), Nz(Me.txtコメント, ""))
    If 結果 <> "" Then
        MsgBox 結果, vbExclamation
        Exit Sub
    End If
    MsgBox "承認しました。", vbInformation
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn差し戻し_Click()
    Dim 結果 As String
    If Trim$(Nz(Me.txtコメント, "")) = "" Then
        MsgBox "差し戻す理由を、コメント欄に書いてください。", vbExclamation
        Me.txtコメント.SetFocus
        Exit Sub
    End If
    If MsgBox("この申請を申請者に差し戻します。よろしいですか？", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    結果 = 差し戻す(Me!申請ID, 現在の社員ID(), Me.txtコメント)
    If 結果 <> "" Then
        MsgBox 結果, vbExclamation
        Exit Sub
    End If
    MsgBox "差し戻しました。", vbInformation
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn閉じる_Click()
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub Form_Close()
    On Error Resume Next
    If CurrentProject.AllForms("F_承認待ち一覧").IsLoaded Then Forms("F_承認待ち一覧").一覧更新
End Sub
