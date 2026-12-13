Option Compare Database
Option Explicit

' =====================================================================
'  申請入力：明細を入力して上長に申請する（申請者が使う）
'  直せるのは「下書き」と「差し戻し」のときだけ。
' =====================================================================

Private 削除した As Boolean

Private Sub Form_Current()
    画面を整える
End Sub

Private Function 編集できる() As Boolean
    編集できる = (Me!状態 = "下書き" Or Me!状態 = "差し戻し") _
                 And Me!申請者社員ID = 現在の社員ID()
End Function

Private Sub 画面を整える()
    Dim 可 As Boolean
    If IsNull(Me!申請ID) Then Exit Sub
    可 = 編集できる()

    With Me.sub明細.Form
        .AllowEdits = 可
        .AllowAdditions = 可
        .AllowDeletions = 可
    End With

    ' 見えなくするボタンにカーソルがあるとエラーになるので、先に「閉じる」へ移す
    On Error Resume Next
    Me.btn閉じる.SetFocus
    On Error GoTo 0

    Me.btn明細追加.Visible = 可
    Me.btn明細削除.Visible = 可
    Me.btn申請.Visible = 可
    Me.btn削除.Visible = 可 And (Me!状態 = "下書き")

    Me.txt申請者 = DLookup("社員名", "社員マスタ", "社員ID=" & Me!申請者社員ID)
    Me.txt合計金額 = 明細の合計(Me!申請ID)
    Me.lst履歴.RowSource = 履歴SQL(Me!申請ID)

    Select Case Me!状態
        Case "下書き"
            Me.lbl案内.Caption = "「明細を1行追加」をクリックして明細を入力し、最後に「上長に申請する」をクリックしてください。" & _
                                 "駅を選ぶと運賃が入ります。区間マスタにない区間は、運賃を手で入力してください（往復のときは往復分）。"
        Case "差し戻し"
            Me.lbl案内.Caption = "差し戻されました。下の「これまでの記録」で理由を確かめ、明細を直してから「上長に申請する」をクリックしてください。"
        Case "上長確認中"
            Me.lbl案内.Caption = "上長が確認しています。確認が終わるまで、この申請は直せません。"
        Case "経理確認中"
            Me.lbl案内.Caption = "経理が確認しています。確認が終わるまで、この申請は直せません。"
        Case "承認済み"
            Me.lbl案内.Caption = "承認されました。"
    End Select
End Sub

' 明細の表で行を保存・削除したときに呼ばれる
'  （画面全体を読み直すと、明細の表が先頭の行に戻ってしまうので、合計の欄だけ書き換える）
Public Sub 明細が変わった()
    Me.txt合計金額 = 合計再計算(Me!申請ID)
End Sub

Private Sub btn明細追加_Click()
    Me.sub明細.SetFocus
    Me.sub明細.Form.利用日.SetFocus
    DoCmd.GoToRecord , , acNewRec
End Sub

Private Sub btn明細削除_Click()
    Dim 明細ID As Long, 説明 As String
    With Me.sub明細.Form
        If .NewRecord Or .Recordset.RecordCount = 0 Then
            MsgBox "削除したい明細の行をクリックして選んでから、「選んだ明細を削除」をクリックしてください。", vbInformation
            Exit Sub
        End If
        明細ID = .Recordset!明細ID
        説明 = Format(.Recordset!利用日, "yyyy/mm/dd") & "  " & .Recordset!出発駅 & " → " & .Recordset!到着駅
    End With
    If MsgBox("次の明細を削除します。よろしいですか？" & vbCrLf & 説明, vbYesNo + vbQuestion) = vbNo Then Exit Sub

    CurrentDb.Execute "DELETE FROM 申請明細 WHERE 明細ID=" & 明細ID, dbFailOnError
    Me.sub明細.Form.Requery
    明細が変わった
End Sub

Private Sub btn申請_Click()
    Dim 結果 As String
    If MsgBox("上長に申請します。申請すると、確認が終わるまで直せなくなります。よろしいですか？", _
              vbYesNo + vbQuestion) = vbNo Then Exit Sub
    結果 = 申請する(Me!申請ID, 現在の社員ID())
    If 結果 <> "" Then
        MsgBox 結果, vbExclamation
        Exit Sub
    End If
    Me.Refresh
    画面を整える
    一覧に知らせる
    MsgBox "申請しました。", vbInformation
End Sub

Private Sub btn削除_Click()
    Dim 結果 As String
    If MsgBox("この下書きを削除します。元に戻せません。よろしいですか？", vbYesNo + vbExclamation) = vbNo Then Exit Sub
    結果 = 申請削除(Me!申請ID, 現在の社員ID())
    If 結果 <> "" Then
        MsgBox 結果, vbExclamation
        Exit Sub
    End If
    削除した = True
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub btn閉じる_Click()
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' 明細を1件も入れずに閉じた下書きは、残しておいても使わないので削除する
    If 削除した Then Exit Sub
    If IsNull(Me!申請ID) Then Exit Sub
    If Me!状態 = "下書き" And DCount("*", "申請明細", "申請ID=" & Me!申請ID) = 0 Then
        申請削除 Me!申請ID, 現在の社員ID()
    End If
End Sub

Private Sub Form_Close()
    一覧に知らせる
End Sub

Private Sub 一覧に知らせる()
    On Error Resume Next
    If CurrentProject.AllForms("F_申請一覧").IsLoaded Then Forms("F_申請一覧").一覧更新
End Sub
