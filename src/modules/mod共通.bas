Option Compare Database
Option Explicit

' =====================================================================
'  共通で使う処理
'   ・今使っている人（メニューで選んだ社員）の記録
'   ・SQL を組み立てるときの値の書き方
'   ・合計金額の計算
' =====================================================================

' --- 役割の名前（社員マスタの「役割」に入る値） -----------------------
Public Const 役割_申請者 As String = "申請者"
Public Const 役割_上長 As String = "上長"
Public Const 役割_経理 As String = "経理"

' --- 今使っている人 ---------------------------------------------------

' メニューで社員を選んだときに呼ぶ
Public Sub 利用者を設定(ByVal 社員ID As Long)
    Dim 役割 As Variant, 名前 As Variant
    役割 = DLookup("役割", "社員マスタ", "社員ID=" & 社員ID)
    名前 = DLookup("社員名", "社員マスタ", "社員ID=" & 社員ID)
    If IsNull(役割) Then
        TempVars.RemoveAll
        Exit Sub
    End If
    TempVars.Add "社員ID", 社員ID
    TempVars.Add "役割", CStr(役割)
    TempVars.Add "社員名", CStr(名前)
End Sub

Public Function 現在の社員ID() As Long
    現在の社員ID = Nz(TempVars("社員ID"), 0)
End Function

Public Function 現在の役割() As String
    現在の役割 = Nz(TempVars("役割"), "")
End Function

Public Function 現在の社員名() As String
    現在の社員名 = Nz(TempVars("社員名"), "")
End Function

' --- SQL の値の書き方 -------------------------------------------------

' 文字列を SQL に入れるときの形（' を重ねて囲む）
Public Function SQL文字列(ByVal 値 As Variant) As String
    If IsNull(値) Then
        SQL文字列 = "Null"
    Else
        SQL文字列 = "'" & Replace(CStr(値), "'", "''") & "'"
    End If
End Function

' 金額を SQL に入れるときの形
Public Function SQL金額(ByVal 値 As Currency) As String
    SQL金額 = Trim$(Str$(値))
End Function

' --- 合計金額 ---------------------------------------------------------

' 明細の運賃を合計した金額
Public Function 明細の合計(ByVal 申請ID As Long) As Currency
    明細の合計 = Nz(DSum("運賃", "申請明細", "申請ID=" & 申請ID), 0)
End Function

' 合計金額を明細から計算し直して、申請に書き込む
Public Function 合計再計算(ByVal 申請ID As Long) As Currency
    Dim 合計 As Currency
    合計 = 明細の合計(申請ID)
    CurrentDb.Execute "UPDATE 申請 SET 合計金額=" & SQL金額(合計) & _
                      " WHERE 申請ID=" & 申請ID, dbFailOnError
    合計再計算 = 合計
End Function
