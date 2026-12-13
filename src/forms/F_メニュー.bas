Option Compare Database
Option Explicit

' =====================================================================
'  メニュー：使う人を選び、役割に合ったボタンを出す
' =====================================================================

Private Sub Form_Load()
    If 現在の社員ID() <> 0 Then Me.cbo利用者 = 現在の社員ID()
    ボタン表示
End Sub

Private Sub Form_Activate()
    ボタン表示
End Sub

Private Sub cbo利用者_AfterUpdate()
    If IsNull(Me.cbo利用者) Then Exit Sub
    利用者を設定 Me.cbo利用者
    ' 前の人の画面が残らないように、ほかの画面は閉じる
    他の画面を閉じる
    ボタン表示
End Sub

Private Sub btn申請一覧_Click()
    On Error Resume Next   ' 開けなかったときは、開く側の画面が理由を表示する
    DoCmd.OpenForm "F_申請一覧"
End Sub

Private Sub btn承認待ち_Click()
    On Error Resume Next
    DoCmd.OpenForm "F_承認待ち一覧"
End Sub

Private Sub btn閉じる_Click()
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub ボタン表示()
    Dim 役割 As String
    役割 = 現在の役割()

    Me.btn申請一覧.Visible = (役割 = 役割_申請者)
    Me.btn承認待ち.Visible = (役割 = 役割_上長 Or 役割 = 役割_経理)

    If 役割 = "" Then
        Me.lbl案内.Caption = "はじめに、上の一覧から使う人を選んでください。"
    Else
        Me.lbl案内.Caption = 現在の社員名() & " さん（" & 役割 & "）として使っています。"
    End If

    If Me.btn承認待ち.Visible Then
        Me.btn承認待ち.Caption = "承認待ちの申請を見る（" & 承認待ち件数(現在の社員ID()) & "件）"
    End If
End Sub

Private Sub 他の画面を閉じる()
    Dim i As Integer
    For i = Forms.Count - 1 To 0 Step -1
        If Forms(i).Name <> Me.Name Then DoCmd.Close acForm, Forms(i).Name
    Next
End Sub
