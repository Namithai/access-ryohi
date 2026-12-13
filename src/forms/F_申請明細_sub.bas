Option Compare Database
Option Explicit

' =====================================================================
'  申請明細（申請入力・承認の画面の中に表示する表）
'  駅や片道・往復を選ぶと、mod運賃 の 運賃取得 で運賃を入れる。
'  行を保存する前のチェックは、mod入力チェック の 明細のチェック を呼ぶ。
' =====================================================================

' 運賃を設定し直すきっかけになった項目
Private Const 変更_区間 As String = "区間"
Private Const 変更_片道往復 As String = "片道往復"
Private Const 変更_利用日 As String = "利用日"

Private Sub Form_Load()
    Me.利用日.ColumnWidth = 1400
    Me.出発駅.ColumnWidth = 1700
    Me.到着駅.ColumnWidth = 1700
    Me.片道往復.ColumnWidth = 1200
    Me.運賃.ColumnWidth = 1100
    Me.目的.ColumnWidth = 3000
    Me.運賃取得元.ColumnWidth = 1400
End Sub

Private Sub 利用日_AfterUpdate()
    運賃を設定 変更_利用日
End Sub

Private Sub 出発駅_AfterUpdate()
    Me.出発駅 = 駅名をそろえる(Me.出発駅)
    運賃を設定 変更_区間
End Sub

Private Sub 到着駅_AfterUpdate()
    Me.到着駅 = 駅名をそろえる(Me.到着駅)
    運賃を設定 変更_区間
End Sub

Private Sub 片道往復_AfterUpdate()
    運賃を設定 変更_片道往復
End Sub

' 運賃を手で入れた・直したときは「手入力」として記録する
Private Sub 運賃_AfterUpdate()
    Me.運賃取得元 = 取得元_手入力
End Sub

Private Sub 運賃を設定(ByVal 変わった項目 As String)
    Dim 片道 As Variant
    If Nz(Me.出発駅, "") = "" Or Nz(Me.到着駅, "") = "" Then Exit Sub

    片道 = 運賃取得(Me.出発駅, Me.到着駅, Me.利用日)

    If Not IsNull(片道) Then
        Me.運賃 = 明細の運賃(片道, Nz(Me.片道往復, 区分_片道))
        Me.運賃取得元 = 現在の運賃取得元()
    ElseIf 変わった項目 = 変更_区間 Then
        Me.運賃 = Null
        Me.運賃取得元 = 取得元_手入力
        MsgBox "この区間は区間マスタにありません。" & vbCrLf & _
               "「運賃」の欄に金額を入力してください（往復のときは往復分の金額）。", vbInformation
    ElseIf 変わった項目 = 変更_片道往復 Then
        MsgBox "手入力の運賃は自動では変わりません。" & vbCrLf & _
               "「運賃」の欄の金額を確かめてください（往復のときは往復分の金額）。", vbInformation
    End If
End Sub

' 行を保存する直前のチェック（チェックの決まりは mod入力チェック にある）
Private Sub Form_BeforeUpdate(Cancel As Integer)
    Dim 問題 As String
    問題 = 明細のチェック(Me.利用日, Me.出発駅, Me.到着駅, Me.片道往復, Me.運賃)
    If 問題 <> "" Then
        MsgBox "この行は保存できません。次の点を直してください。" & vbCrLf & vbCrLf & 問題, vbExclamation
        Cancel = True
        Exit Sub
    End If
    If Nz(Me.運賃取得元, "") = "" Then Me.運賃取得元 = 取得元_手入力
End Sub

Private Sub Form_AfterUpdate()
    親に知らせる
End Sub

Private Sub Form_AfterDelConfirm(Status As Integer)
    親に知らせる
End Sub

' 明細が変わったら、申請入力の画面で合計金額を計算し直す
Private Sub 親に知らせる()
    Dim 親 As Object
    On Error Resume Next
    Set 親 = Me.Parent
    If 親 Is Nothing Then Exit Sub
    If 親.Name = "F_申請入力" Then 親.明細が変わった
End Sub
