Option Compare Database
Option Explicit

' =====================================================================
'  申請の状態を変える処理（申請する・承認する・差し戻す・削除）
'
'  状態の流れ：
'    下書き →（申請）→ 上長確認中 →（上長が承認）→ 経理確認中
'          →（経理が承認）→ 承認済み
'    上長確認中・経理確認中で差し戻すと「差し戻し」になり、
'    申請者が直して申請し直すと、上長確認中に戻る。
'
'  状態の変更と承認履歴の記録はまとめて行い、途中で失敗したら両方とも元に戻す。
'  戻り値が String の関数は、うまくいったら ""、できなかったらその理由を返す。
' =====================================================================

' --- 状態の名前（申請の「状態」に入る値） -------------------------------
Public Const 状態_下書き As String = "下書き"
Public Const 状態_上長確認中 As String = "上長確認中"
Public Const 状態_経理確認中 As String = "経理確認中"
Public Const 状態_承認済み As String = "承認済み"
Public Const 状態_差し戻し As String = "差し戻し"

' --- 操作の名前（承認履歴の「操作」に入る値） ---------------------------
Public Const 操作_申請 As String = "申請"
Public Const 操作_承認 As String = "承認"
Public Const 操作_差し戻し As String = "差し戻し"

' 新しい申請（下書き）を作り、申請IDを返す
Public Function 申請作成(ByVal 社員ID As Long) As Long
    Dim db As DAO.Database
    Set db = CurrentDb
    db.Execute "INSERT INTO 申請 (申請者社員ID, 申請日, 状態, 合計金額) " & _
               "VALUES (" & 社員ID & ", Date(), " & SQL文字列(状態_下書き) & ", 0)", dbFailOnError
    申請作成 = db.OpenRecordset("SELECT @@IDENTITY")(0)
End Function

' 申請者が直せる状態か（下書き・差し戻し）
Public Function 直せる状態か(ByVal 状態 As Variant) As Boolean
    直せる状態か = (Nz(状態, "") = 状態_下書き Or Nz(状態, "") = 状態_差し戻し)
End Function

' 申請者が上長に申請する（下書き・差し戻しのとき）
Public Function 申請する(ByVal 申請ID As Long, ByVal 社員ID As Long) As String
    Dim 状態 As Variant, エラー As String
    状態 = DLookup("状態", "申請", "申請ID=" & 申請ID)
    If IsNull(状態) Then
        申請する = "申請が見つかりません。"
        Exit Function
    End If
    If Nz(DLookup("申請者社員ID", "申請", "申請ID=" & 申請ID), 0) <> 社員ID Then
        申請する = "自分の申請だけ申請できます。"
        Exit Function
    End If
    If Not 直せる状態か(状態) Then
        申請する = "この申請は、すでに申請しています（今の状態：" & 状態 & "）。"
        Exit Function
    End If
    If IsNull(DLookup("上長社員ID", "社員マスタ", "社員ID=" & 社員ID)) Then
        申請する = "社員マスタに上長が登録されていないため、申請できません。"
        Exit Function
    End If

    ' 明細の中身のチェックは mod入力チェック にまとめてある
    エラー = 申請のエラー(申請ID)
    If エラー <> "" Then
        申請する = "申請できません。次の点を直してください。" & vbCrLf & vbCrLf & エラー
        Exit Function
    End If

    申請する = 状態を変える(申請ID, 社員ID, CStr(状態), 状態_上長確認中, 操作_申請, "", True)
End Function

' この社員が、この申請を承認・差し戻しできるか。できるなら ""、できないなら理由。
Public Function 承認できるか(ByVal 申請ID As Long, ByVal 社員ID As Long) As String
    Dim 状態 As Variant, 役割 As Variant, 申請者 As Variant, 上長 As Variant
    状態 = DLookup("状態", "申請", "申請ID=" & 申請ID)
    役割 = DLookup("役割", "社員マスタ", "社員ID=" & 社員ID)
    If IsNull(状態) Then
        承認できるか = "申請が見つかりません。"
        Exit Function
    End If

    Select Case 状態
        Case 状態_上長確認中
            申請者 = DLookup("申請者社員ID", "申請", "申請ID=" & 申請ID)
            上長 = DLookup("上長社員ID", "社員マスタ", "社員ID=" & Nz(申請者, 0))
            If Nz(役割, "") <> 役割_上長 Or Nz(上長, 0) <> 社員ID Then
                承認できるか = "この申請は、申請者の上長が確認します。"
                Exit Function
            End If
        Case 状態_経理確認中
            If Nz(役割, "") <> 役割_経理 Then
                承認できるか = "この申請は、経理が確認します。"
                Exit Function
            End If
        Case Else
            承認できるか = "この申請は、承認・差し戻しできる状態ではありません（今の状態：" & 状態 & "）。"
            Exit Function
    End Select
    承認できるか = ""
End Function

' 上長・経理が承認する
Public Function 承認する(ByVal 申請ID As Long, ByVal 社員ID As Long, _
                        Optional ByVal コメント As String = "") As String
    Dim 確認 As String, 状態 As String, 次の状態 As String
    確認 = 承認できるか(申請ID, 社員ID)
    If 確認 <> "" Then
        承認する = 確認
        Exit Function
    End If
    状態 = DLookup("状態", "申請", "申請ID=" & 申請ID)
    If 状態 = 状態_上長確認中 Then
        次の状態 = 状態_経理確認中
    Else
        次の状態 = 状態_承認済み
    End If
    承認する = 状態を変える(申請ID, 社員ID, 状態, 次の状態, 操作_承認, コメント, False)
End Function

' 上長・経理が差し戻す（理由のコメントが必要）
Public Function 差し戻す(ByVal 申請ID As Long, ByVal 社員ID As Long, _
                        ByVal コメント As String) As String
    Dim 確認 As String, 状態 As String
    確認 = 承認できるか(申請ID, 社員ID)
    If 確認 <> "" Then
        差し戻す = 確認
        Exit Function
    End If
    If Trim$(コメント) = "" Then
        差し戻す = "差し戻すときは、理由をコメントに書いてください。"
        Exit Function
    End If
    状態 = DLookup("状態", "申請", "申請ID=" & 申請ID)
    差し戻す = 状態を変える(申請ID, 社員ID, 状態, 状態_差し戻し, 操作_差し戻し, コメント, False)
End Function

' 下書きを削除する（一度も申請していない、自分の下書きだけ）
Public Function 申請削除(ByVal 申請ID As Long, ByVal 社員ID As Long) As String
    If Nz(DLookup("状態", "申請", "申請ID=" & 申請ID), "") <> 状態_下書き Then
        申請削除 = "削除できるのは下書きだけです。"
        Exit Function
    End If
    If Nz(DLookup("申請者社員ID", "申請", "申請ID=" & 申請ID), 0) <> 社員ID Then
        申請削除 = "自分の申請だけ削除できます。"
        Exit Function
    End If
    ' 明細は、リレーションの設定で一緒に削除される
    CurrentDb.Execute "DELETE FROM 申請 WHERE 申請ID=" & 申請ID & _
                      " AND 状態=" & SQL文字列(状態_下書き), dbFailOnError
    申請削除 = ""
End Function

' --- 一覧や履歴の表示に使う SQL ---------------------------------------

' 承認待ち一覧の条件（申請 AS a と 社員マスタ AS s をつないだときの WHERE）
Public Function 承認待ちの条件(ByVal 社員ID As Long) As String
    Select Case Nz(DLookup("役割", "社員マスタ", "社員ID=" & 社員ID), "")
        Case 役割_上長
            承認待ちの条件 = "a.状態=" & SQL文字列(状態_上長確認中) & " AND s.上長社員ID=" & 社員ID
        Case 役割_経理
            承認待ちの条件 = "a.状態=" & SQL文字列(状態_経理確認中)
        Case Else
            承認待ちの条件 = "False"
    End Select
End Function

Public Function 承認待ち件数(ByVal 社員ID As Long) As Long
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT Count(*) FROM 申請 AS a INNER JOIN 社員マスタ AS s " & _
        "ON a.申請者社員ID=s.社員ID WHERE " & 承認待ちの条件(社員ID))
    承認待ち件数 = rs(0)
    rs.Close
End Function

' 承認履歴の一覧（画面のリストに使う）
Public Function 履歴SQL(ByVal 申請ID As Long) As String
    履歴SQL = "SELECT Format(h.日時,'yyyy/mm/dd hh:nn') AS 日時表示, s.社員名 AS 操作した人, " & _
              "h.操作 AS 操作内容, h.コメント AS コメント内容 " & _
              "FROM 承認履歴 AS h INNER JOIN 社員マスタ AS s ON h.操作社員ID=s.社員ID " & _
              "WHERE h.申請ID=" & 申請ID & " ORDER BY h.日時, h.履歴ID"
End Function

' --- 中で使う処理 -----------------------------------------------------

' 状態を変えて、承認履歴に1行記録する（まとめて行う）
'   今の状態：確認したときの状態。そのあいだに他の人が状態を変えていたら、何もしない。
Private Function 状態を変える(ByVal 申請ID As Long, ByVal 社員ID As Long, _
                             ByVal 今の状態 As String, ByVal 新しい状態 As String, _
                             ByVal 操作 As String, ByVal コメント As String, _
                             ByVal 申請日を今日にする As Boolean) As String
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim 合計 As Currency, sql As String, 開始した As Boolean

    On Error GoTo Fail
    合計 = 明細の合計(申請ID)
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb

    ws.BeginTrans
    開始した = True

    sql = "UPDATE 申請 SET 状態=" & SQL文字列(新しい状態) & _
          ", 合計金額=" & SQL金額(合計)
    If 申請日を今日にする Then sql = sql & ", 申請日=Date()"
    sql = sql & " WHERE 申請ID=" & 申請ID & " AND 状態=" & SQL文字列(今の状態)
    db.Execute sql, dbFailOnError
    If db.RecordsAffected <> 1 Then
        ws.Rollback
        状態を変える = "ほかの人がこの申請の状態を変えたため、記録できませんでした。画面を開き直してください。"
        Exit Function
    End If

    db.Execute "INSERT INTO 承認履歴 (申請ID, 操作社員ID, 日時, 操作, コメント) VALUES (" & _
               申請ID & ", " & 社員ID & ", Now(), " & SQL文字列(操作) & ", " & _
               IIf(Trim$(コメント) = "", "Null", SQL文字列(コメント)) & ")", dbFailOnError

    ws.CommitTrans
    状態を変える = ""
    Exit Function

Fail:
    If 開始した Then ws.Rollback
    状態を変える = "記録できませんでした：" & Err.Description
End Function
