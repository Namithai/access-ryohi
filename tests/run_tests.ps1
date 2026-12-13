# =====================================================================
#  旅費精算ワークフロー Access版サンプル  自動テスト
#
#  使い方 : PowerShell で  .\tests\run_tests.ps1  を実行
#  しくみ : 旅費精算サンプル.accdb を一時フォルダにコピーし、コピーに対して
#           VBA の関数を Access から直接呼んで、結果を確かめる。
#           本物の accdb は書き換えない。
#  結果   : 1項目ずつ OK / NG を表示し、最後に NG の数を出す。
#           NG が1つでもあれば、終了コード 1 で終わる。
#  注意   : 実行中は accdb を Access で開かないこと（コピーが作れないため）。
# =====================================================================

$ErrorActionPreference = 'Stop'

$src = Join-Path (Split-Path $PSScriptRoot -Parent) '旅費精算サンプル.accdb'
$db  = Join-Path ([IO.Path]::GetTempPath()) ('ryohi_test_' + [Guid]::NewGuid().ToString('N') + '.accdb')
Copy-Item $src $db

$script:ok = 0
$script:ng = 0
function Check($label, $actual, $expected) {
    if ("$actual" -eq "$expected") { Write-Host "OK  $label"; $script:ok++ }
    else { Write-Host "NG  $label  実際=[$actual]  期待=[$expected]" -ForegroundColor Red; $script:ng++ }
}
function Has($label, $actual, $part) {
    if ("$actual".Contains($part)) { Write-Host "OK  $label"; $script:ok++ }
    else { Write-Host "NG  $label  実際=[$actual]  含むはず=[$part]" -ForegroundColor Red; $script:ng++ }
}
function Empty($label, $actual) { Check $label $actual '' }

# 日付を SQL に書く形
function D([datetime]$d) { '#' + $d.ToString('yyyy/MM/dd') + '#' }
$today  = (Get-Date).Date
$past1  = $today.AddDays(-10)
$past2  = $today.AddDays(-9)
$future = $today.AddDays(3)

$acc = New-Object -ComObject Access.Application
try {
    $acc.AutomationSecurity = 1     # テスト用のコピーなので VBA を動かす
    $acc.OpenCurrentDatabase($db)

    # VBA の関数を呼ぶ（Application.Run）
    function AR { param([Parameter(ValueFromRemainingArguments)]$a)
        [System.__ComObject].InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $acc, [object[]]$a) }
    function L($expr, $dom, $crit) { $acc.DLookup($expr, $dom, $crit) }
    $cdb = $acc.CurrentDb()
    function X($sql) { $cdb.Execute($sql, 128) }
    function 明細を追加($id, [datetime]$day, $from, $to, $kind, $fare, $purpose, $source) {
        $f = if ($null -eq $fare) { 'Null' } else { $fare }
        $p = if ($null -eq $purpose) { 'Null' } else { "'$purpose'" }
        X "INSERT INTO 申請明細 (申請ID,利用日,出発駅,到着駅,片道往復,運賃,目的,運賃取得元) VALUES ($id,$(D $day),'$from','$to','$kind',$f,$p,'$source')"
    }
    $null_ = [DBNull]::Value

    # 社員：1=桜島 一郎（上長） 2=錦江 花子（経理） 3=天文 太郎 4=城山 次郎 5=甲突 さくら（申請者。上長は1）

    Write-Host '--- 運賃の取得（mod運賃）'
    Check '鹿児島中央→川内'             (AR '運賃取得' '鹿児島中央' '川内') 1000
    Check '逆向き（川内→鹿児島中央）'    (AR '運賃取得' '川内' '鹿児島中央') 1000
    Check '「駅」付きの駅名'             (AR '運賃取得' '鹿児島中央駅' '指宿駅') 1100
    Check '区間マスタにない区間は Null'  ($null_ -eq (AR '運賃取得' '鹿児島中央' '博多')) True
    Check '往復は2倍'                    (AR '明細の運賃' 600 '往復') 1200
    Check '片道はそのまま'               (AR '明細の運賃' 600 '片道') 600
    Check '取得元'                       (AR '現在の運賃取得元') '区間マスタ'

    Write-Host '--- 明細1行のチェック（mod入力チェック）'
    Empty '問題のない行'                 (AR '明細のチェック' $past1 '鹿児島中央' '川内' '片道' 1000)
    Has   '利用日が未来'                 (AR '明細のチェック' $future '鹿児島中央' '川内' '片道' 1000) '未来'
    Has   '利用日が空'                   (AR '明細のチェック' $null_ '鹿児島中央' '川内' '片道' 1000) '利用日を入力'
    Has   '出発駅と到着駅が同じ'         (AR '明細のチェック' $past1 '川内' '川内駅' '片道' 1000) '同じです'
    Has   '片道往復が不正'               (AR '明細のチェック' $past1 '鹿児島中央' '川内' '' 1000) '片道'
    Has   '運賃が空'                     (AR '明細のチェック' $past1 '鹿児島中央' '川内' '片道' $null_) '運賃を入力'
    Has   '運賃がマイナス'               (AR '明細のチェック' $past1 '鹿児島中央' '川内' '片道' -1) '0以上'

    Write-Host '--- 申請（天文 太郎）'
    $id = AR '申請作成' 3
    Check '新規は下書き'                 (L '状態' '申請' "申請ID=$id") '下書き'
    Has   '明細なしは申請できない'       (AR '申請する' $id 3) '明細が1件もありません'
    明細を追加 $id $past1 '鹿児島中央' '川内' '往復' 2000 '川内の取引先' '区間マスタ'
    明細を追加 $id $past2 '鹿児島中央' '博多' '片道' 5000 $null '手入力'
    Has   '目的が空だと申請できない（何行目か出る）' (AR '申請する' $id 3) '2行目：目的'
    X "UPDATE 申請明細 SET 目的='博多の展示会' WHERE 申請ID=$id AND 目的 Is Null"
    明細を追加 $id $past2 '鹿児島中央' '熊本' '片道' $null 'テスト' '手入力'
    Has   '運賃が空だと申請できない'     (AR '申請する' $id 3) '3行目：運賃を入力'
    X "DELETE FROM 申請明細 WHERE 申請ID=$id AND 運賃 Is Null"
    Empty '申請のエラーなし'             (AR '申請のエラー' $id)
    Has   '注意：手入力の明細'           (AR '申請の注意' $id) '2行目'
    明細を追加 $id $past1 '鹿児島中央' '川内' '往復' 2000 '川内の取引先（2回目？）' '区間マスタ'
    Has   '注意：同じ日・同じ区間'       (AR '申請の注意' $id) '1行目と2行目が、同じ日・同じ区間'
    X "DELETE FROM 申請明細 WHERE 申請ID=$id AND 目的 LIKE '*2回目*'"
    Has   'ほかの人は申請できない'       (AR '申請する' $id 4) '自分の申請だけ'
    Empty '申請する'                     (AR '申請する' $id 3)
    Check '→ 上長確認中'                 (L '状態' '申請' "申請ID=$id") '上長確認中'
    Check '合計金額'                     (L '合計金額' '申請' "申請ID=$id") 7000
    Has   '申請済みは再申請できない'     (AR '申請する' $id 3) 'すでに申請'

    Write-Host '--- 上長の確認'
    Check '上長の承認待ち件数'           (AR '承認待ち件数' 1) 1
    Check '経理の承認待ち件数'           (AR '承認待ち件数' 2) 0
    Has   '経理は上長確認中を承認できない' (AR '承認する' $id 2 '') '上長が確認'
    Has   '申請者は承認できない'         (AR '承認する' $id 3 '') '上長が確認'
    Has   '差し戻しはコメント必須'       (AR '差し戻す' $id 1 '') '理由'
    Empty '上長が承認'                   (AR '承認する' $id 1 '確認しました')
    Check '→ 経理確認中'                 (L '状態' '申請' "申請ID=$id") '経理確認中'

    Write-Host '--- 経理の差し戻し → 再申請 → 承認済み'
    Has   '上長は経理確認中を承認できない' (AR '承認する' $id 1 '') '経理が確認'
    Empty '経理が差し戻す'               (AR '差し戻す' $id 2 '博多の運賃の根拠を書いてください')
    Check '→ 差し戻し'                   (L '状態' '申請' "申請ID=$id") '差し戻し'
    Has   '差し戻しは削除できない'       (AR '申請削除' $id 3) '下書きだけ'
    Empty '再申請'                       (AR '申請する' $id 3)
    Empty '上長が承認'                   (AR '承認する' $id 1 '')
    Empty '経理が承認'                   (AR '承認する' $id 2 '')
    Check '→ 承認済み'                   (L '状態' '申請' "申請ID=$id") '承認済み'
    Has   '承認済みは承認できない'       (AR '承認する' $id 2 '') '承認・差し戻しできる状態ではありません'
    Check '承認履歴は6件'                ($acc.DCount('*', '承認履歴', "申請ID=$id")) 6
    Check '差し戻しのコメントが残る'     (L 'コメント' '承認履歴' "申請ID=$id AND 操作='差し戻し'") '博多の運賃の根拠を書いてください'

    Write-Host '--- 上長が登録されていない社員・下書きの削除'
    $id2 = AR '申請作成' 2
    明細を追加 $id2 $past1 '鹿児島中央' '隼人' '片道' 600 'テスト' '区間マスタ'
    Has   '上長がいないと申請できない'   (AR '申請する' $id2 2) '上長が登録されていない'
    Empty '下書きを削除'                 (AR '申請削除' $id2 2)
    Check '明細も一緒に消える'           ($acc.DCount('*', '申請明細', "申請ID=$id2")) 0

    Write-Host '--- 画面'
    $id3 = AR '申請作成' 4
    明細を追加 $id3 $past1 '鹿児島中央' '国分' '片道' 700 '国分の現場' '区間マスタ'
    [void](AR '申請する' $id3 4)

    [void](AR '利用者を設定' 3)
    $acc.DoCmd.OpenForm('F_申請一覧')
    Has   '申請一覧の見出し'             ($acc.Eval('Forms!F_申請一覧!lbl見出し.Caption')) '天文 太郎 さんの申請'
    $acc.DoCmd.OpenForm('F_申請入力', 0, '', "申請ID=$id")
    Check '申請入力：状態'               ($acc.Eval('Forms!F_申請入力!txt状態')) '承認済み'
    Check '申請入力：申請者'             ($acc.Eval('Forms!F_申請入力!txt申請者')) '天文 太郎'
    Check '申請入力：合計金額'           ($acc.Eval('Forms!F_申請入力!txt合計金額')) 7000
    Check '承認済みは申請ボタンなし'     ($acc.Eval('Forms!F_申請入力!btn申請.Visible')) 0
    Check '承認済みは確認ボタンなし'     ($acc.Eval('Forms!F_申請入力!btn確認.Visible')) 0
    Check '履歴の行数（見出し行を含む）' ($acc.Eval('Forms!F_申請入力!lst履歴.ListCount')) 7
    $acc.DoCmd.Close(2, 'F_申請入力')
    $acc.DoCmd.Close(2, 'F_申請一覧')

    [void](AR '利用者を設定' 1)
    $acc.DoCmd.OpenForm('F_承認待ち一覧')
    Has   '承認待ちの見出し'             ($acc.Eval('Forms!F_承認待ち一覧!lbl見出し.Caption')) '（1件）'
    $acc.DoCmd.OpenForm('F_承認', 0, '', "申請ID=$id3")
    Check '承認：申請者'                 ($acc.Eval('Forms!F_承認!txt申請者')) '城山 次郎'
    Check '上長には承認ボタンが出る'     ($acc.Eval('Forms!F_承認!btn承認.Visible')) -1
    Check '承認ボタンの文字'             ($acc.Eval('Forms!F_承認!btn承認.Caption')) '承認して経理へ回す'
    Check '承認画面では明細を直せない'   ($acc.Eval('Forms!F_承認!sub明細.Form.AllowEdits')) 0
    $acc.DoCmd.Close(2, 'F_承認')
    $acc.DoCmd.Close(2, 'F_承認待ち一覧')

    [void](AR '利用者を設定' 2)
    $acc.DoCmd.OpenForm('F_承認', 0, '', "申請ID=$id3")
    Check '経理には上長確認中の承認ボタンなし' ($acc.Eval('Forms!F_承認!btn承認.Visible')) 0
    $acc.DoCmd.Close(2, 'F_承認')

    [void](AR '利用者を設定' 3)
    $id4 = AR '申請作成' 3
    $acc.DoCmd.OpenForm('F_申請入力', 0, '', "申請ID=$id4")
    Check '下書きは申請ボタンあり'       ($acc.Eval('Forms!F_申請入力!btn申請.Visible')) -1
    Check '下書きは確認ボタンあり'       ($acc.Eval('Forms!F_申請入力!btn確認.Visible')) -1
    $acc.DoCmd.Close(2, 'F_申請入力')
    Check '明細なしで閉じた下書きは消える' ($acc.DCount('*', '申請', "申請ID=$id4")) 0
}
finally {
    try { $acc.CloseCurrentDatabase() } catch { }
    $acc.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item $db -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host "OK: $script:ok   NG: $script:ng"
if ($script:ng -gt 0) { exit 1 }
