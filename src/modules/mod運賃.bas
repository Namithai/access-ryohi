Option Compare Database
Option Explicit

' =====================================================================
'  運賃の取得
'
'  運賃を取り出す処理は、このモジュールだけにまとめています。
'  画面などは 運賃取得 関数だけを呼び、区間マスタを直接読みません。
'
'  「駅すぱあと API」に差し替えるときは：
'   1. 下の 運賃取得方式 を "駅すぱあと" にする
'   2. 駅すぱあとから取得 の中身を書く
'  画面や申請明細の作りは、変える必要がありません。
' =====================================================================

' 今の運賃の取り方（申請明細の「運賃取得元」にもこの値が入ります）
Public Const 運賃取得方式 As String = "区間マスタ"

' 片道運賃を返す。見つからないときは Null を返す。
'   利用日：今は使っていません（駅すぱあとでは日付で運賃が変わるため用意）
Public Function 運賃取得(ByVal 出発駅 As String, ByVal 到着駅 As String, _
                         Optional ByVal 利用日 As Variant = Null) As Variant
    出発駅 = 駅名をそろえる(出発駅)
    到着駅 = 駅名をそろえる(到着駅)
    If 出発駅 = "" Or 到着駅 = "" Then
        運賃取得 = Null
        Exit Function
    End If

    Select Case 運賃取得方式
        Case "区間マスタ"
            運賃取得 = 区間マスタから取得(出発駅, 到着駅)
        Case "駅すぱあと"
            運賃取得 = 駅すぱあとから取得(出発駅, 到着駅, 利用日)
        Case Else
            Err.Raise vbObjectError + 1, "運賃取得", _
                      "運賃取得方式の設定が正しくありません：" & 運賃取得方式
    End Select
End Function

' 運賃をどこから取ったか（申請明細の「運賃取得元」に入れる値）
Public Function 現在の運賃取得元() As String
    現在の運賃取得元 = 運賃取得方式
End Function

' 明細の運賃：片道ならそのまま、往復なら2倍
Public Function 明細の運賃(ByVal 片道運賃 As Currency, ByVal 片道往復 As String) As Currency
    If 片道往復 = "往復" Then
        明細の運賃 = 片道運賃 * 2
    Else
        明細の運賃 = 片道運賃
    End If
End Function

' 駅名の書き方をそろえる（前後の空白と、最後の「駅」を取る）
Public Function 駅名をそろえる(ByVal 駅名 As Variant) As String
    Dim s As String
    s = Trim$(Nz(駅名, ""))
    If Len(s) > 1 And Right$(s, 1) = "駅" Then s = Left$(s, Len(s) - 1)
    駅名をそろえる = s
End Function

' --- ここから下が「取り方」ごとの中身 ----------------------------------

' 区間マスタから取る。逆向き（到着駅→出発駅）も同じ運賃として扱う。
Private Function 区間マスタから取得(ByVal 出発駅 As String, ByVal 到着駅 As String) As Variant
    Dim 運賃 As Variant
    運賃 = DLookup("片道運賃", "区間マスタ", _
                   "出発駅=" & SQL文字列(出発駅) & " AND 到着駅=" & SQL文字列(到着駅))
    If IsNull(運賃) Then
        運賃 = DLookup("片道運賃", "区間マスタ", _
                       "出発駅=" & SQL文字列(到着駅) & " AND 到着駅=" & SQL文字列(出発駅))
    End If
    区間マスタから取得 = 運賃
End Function

' 駅すぱあと API から取る（次の段階で作ります）
Private Function 駅すぱあとから取得(ByVal 出発駅 As String, ByVal 到着駅 As String, _
                                   ByVal 利用日 As Variant) As Variant
    Err.Raise vbObjectError + 2, "運賃取得", "駅すぱあと API からの取得は、まだ作っていません。"
End Function
