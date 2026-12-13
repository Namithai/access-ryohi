# =====================================================================
#  旅費精算ワークフロー Access版サンプル  第1段階
#  テーブル・リレーション・サンプルデータを作るスクリプト
#
#  使い方 : PowerShell で  .\create_tables.ps1  を実行
#  作るもの: このスクリプトと同じフォルダに「旅費精算サンプル.accdb」
#  注意   : 同じ名前のファイルがあれば、作り直すために一度削除します。
#
#  運賃について:
#   今は「区間マスタ」の仮の運賃を使います。あとで「駅すぱあと API」に
#   差し替える予定のため、申請明細には区間IDではなく
#   出発駅・到着駅・運賃の「値」をそのまま記録し、
#   どこから取った運賃かを「運賃取得元」に残します。
#   運賃を取り出す処理は、次の段階のVBAで1か所（運賃取得 関数）に
#   まとめる前提です。
# =====================================================================

$ErrorActionPreference = 'Stop'

$dbPath = Join-Path $PSScriptRoot '旅費精算サンプル.accdb'

# --- DAO の定数 ---
$dbLangJapanese         = ';LANGID=0x0411;CP=932;COUNTRY=0'
$dbVersion120           = 128      # accdb 形式
$dbText                 = 10
$dbMemo                 = 12
$dbRelationDeleteCascade = 4096

if (Test-Path $dbPath) {
    Write-Host "既存のファイルを削除して作り直します: $dbPath"
    Remove-Item $dbPath
}

$engine = New-Object -ComObject DAO.DBEngine.120
$db = $engine.CreateDatabase($dbPath, $dbLangJapanese, $dbVersion120)

function Invoke-Sql([string]$sql) {
    $db.Execute($sql, 128)   # 128 = dbFailOnError
}

# 説明（Description）をテーブルや項目に付ける
function Set-Description($obj, [string]$text) {
    try {
        $obj.Properties.Item('Description').Value = $text
    } catch {
        $p = $obj.CreateProperty('Description', $dbText, $text)
        $obj.Properties.Append($p)
    }
}

# =====================================================================
# 1. テーブルを作る
# =====================================================================

# --- 社員マスタ ---
Invoke-Sql @"
CREATE TABLE 社員マスタ (
    社員ID      LONG      NOT NULL CONSTRAINT PK_社員マスタ PRIMARY KEY,
    社員名      TEXT(50)  NOT NULL,
    役割        TEXT(10)  NOT NULL,
    上長社員ID  LONG
)
"@

# --- 区間マスタ ---
Invoke-Sql @"
CREATE TABLE 区間マスタ (
    区間ID    COUNTER   CONSTRAINT PK_区間マスタ PRIMARY KEY,
    出発駅    TEXT(50)  NOT NULL,
    到着駅    TEXT(50)  NOT NULL,
    片道運賃  CURRENCY  NOT NULL,
    備考      TEXT(255)
)
"@
Invoke-Sql 'CREATE UNIQUE INDEX UQ_区間 ON 区間マスタ (出発駅, 到着駅)'

# --- 申請 ---
Invoke-Sql @"
CREATE TABLE 申請 (
    申請ID          COUNTER   CONSTRAINT PK_申請 PRIMARY KEY,
    申請者社員ID    LONG      NOT NULL,
    申請日          DATETIME,
    状態            TEXT(10)  NOT NULL,
    合計金額        CURRENCY
)
"@

# --- 申請明細 ---
Invoke-Sql @"
CREATE TABLE 申請明細 (
    明細ID      COUNTER   CONSTRAINT PK_申請明細 PRIMARY KEY,
    申請ID      LONG      NOT NULL,
    利用日      DATETIME  NOT NULL,
    出発駅      TEXT(50)  NOT NULL,
    到着駅      TEXT(50)  NOT NULL,
    片道往復    TEXT(5)   NOT NULL,
    運賃        CURRENCY,
    目的        TEXT(255),
    運賃取得元  TEXT(20)
)
"@

# --- 承認履歴 ---
Invoke-Sql @"
CREATE TABLE 承認履歴 (
    履歴ID        COUNTER   CONSTRAINT PK_承認履歴 PRIMARY KEY,
    申請ID        LONG      NOT NULL,
    操作社員ID    LONG      NOT NULL,
    日時          DATETIME  NOT NULL,
    操作          TEXT(10)  NOT NULL,
    コメント      MEMO
)
"@

# よく使う項目に索引を付ける
Invoke-Sql 'CREATE INDEX IX_申請_申請者 ON 申請 (申請者社員ID)'
Invoke-Sql 'CREATE INDEX IX_申請_状態 ON 申請 (状態)'
Invoke-Sql 'CREATE INDEX IX_明細_申請 ON 申請明細 (申請ID)'
Invoke-Sql 'CREATE INDEX IX_履歴_申請 ON 承認履歴 (申請ID)'

# =====================================================================
# 2. 入力規則・既定値・説明を付ける
# =====================================================================
$db.TableDefs.Refresh()

function Set-Rule([string]$table, [string]$field, [string]$rule, [string]$message) {
    $f = $db.TableDefs.Item($table).Fields.Item($field)
    $f.ValidationRule = $rule
    $f.ValidationText = $message
}
function Set-Default([string]$table, [string]$field, [string]$value) {
    $db.TableDefs.Item($table).Fields.Item($field).DefaultValue = $value
}

Set-Rule '社員マスタ' '役割'     '"申請者" Or "上長" Or "経理"' '役割は「申請者」「上長」「経理」のどれかを入れてください。'
Set-Rule '申請'       '状態'     '"下書き" Or "上長確認中" Or "経理確認中" Or "承認済み" Or "差し戻し"' '状態は「下書き」「上長確認中」「経理確認中」「承認済み」「差し戻し」のどれかを入れてください。'
Set-Rule '申請明細'   '片道往復' '"片道" Or "往復"' '「片道」か「往復」を入れてください。'
Set-Rule '申請明細'   '運賃取得元' '"区間マスタ" Or "駅すぱあと" Or "手入力" Or Is Null' '運賃取得元は「区間マスタ」「駅すぱあと」「手入力」のどれかを入れてください。'
Set-Rule '承認履歴'   '操作'     '"申請" Or "承認" Or "差し戻し"' '操作は「申請」「承認」「差し戻し」のどれかを入れてください。'
Set-Rule '区間マスタ' '片道運賃' '>=0' '運賃は0以上の金額を入れてください。'
Set-Rule '申請明細'   '運賃'     '>=0' '運賃は0以上の金額を入れてください。'

Set-Default '申請'     '状態'     '"下書き"'
Set-Default '申請'     '申請日'   'Date()'
Set-Default '申請'     '合計金額' '0'
Set-Default '申請明細' '片道往復' '"片道"'
Set-Default '承認履歴' '日時'     'Now()'

$descriptions = @{
    '社員マスタ' = @{
        '_'          = '社員の一覧。役割で申請者・上長・経理を区別する。'
        '社員ID'     = '社員の番号'
        '社員名'     = '氏名'
        '役割'       = '申請者／上長／経理'
        '上長社員ID' = 'この社員の上長の社員ID（上長・経理は空欄）'
    }
    '区間マスタ' = @{
        '_'        = '運賃の取得元（今の段階）。のちに駅すぱあと API に差し替える予定。'
        '区間ID'   = '自動採番'
        '出発駅'   = '出発する駅'
        '到着駅'   = '到着する駅'
        '片道運賃' = '片道の運賃（円）'
        '備考'     = '運賃の注意書きなど'
    }
    '申請' = @{
        '_'            = '旅費精算の申請（1件の申請に明細が複数付く）'
        '申請ID'       = '自動採番'
        '申請者社員ID' = '申請した社員の社員ID'
        '申請日'       = '申請した日'
        '状態'         = '下書き／上長確認中／経理確認中／承認済み／差し戻し'
        '合計金額'     = '明細の運賃の合計（円）'
    }
    '申請明細' = @{
        '_'          = '申請ごとの移動の明細'
        '明細ID'     = '自動採番'
        '申請ID'     = 'どの申請の明細か'
        '利用日'     = '移動した日'
        '出発駅'     = '出発した駅'
        '到着駅'     = '到着した駅'
        '片道往復'   = '片道／往復'
        '運賃'       = 'この明細の運賃（往復なら往復分）。取得時点の値を記録する。入力中は空のこともある（区間マスタにない区間で手入力を待つとき）。空のままでは保存・申請できないよう画面と申請処理で確かめる。'
        '目的'       = '訪問先など'
        '運賃取得元' = '区間マスタ／駅すぱあと／手入力'
    }
    '承認履歴' = @{
        '_'          = '申請・承認・差し戻しの記録'
        '履歴ID'     = '自動採番'
        '申請ID'     = 'どの申請への操作か'
        '操作社員ID' = '操作した社員の社員ID'
        '日時'       = '操作した日時'
        '操作'       = '申請／承認／差し戻し'
        'コメント'   = '差し戻し理由など'
    }
}
foreach ($t in $descriptions.Keys) {
    $td = $db.TableDefs.Item($t)
    foreach ($k in $descriptions[$t].Keys) {
        if ($k -eq '_') { Set-Description $td $descriptions[$t][$k] }
        else            { Set-Description $td.Fields.Item($k) $descriptions[$t][$k] }
    }
}

# =====================================================================
# 3. リレーションを作る（参照整合性あり）
# =====================================================================
function Add-Relation([string]$name, [string]$parent, [string]$parentField,
                      [string]$child, [string]$childField, [int]$attr) {
    $rel = $db.CreateRelation($name, $parent, $child, $attr)
    $f = $rel.CreateField($parentField)
    $f.ForeignName = $childField
    $rel.Fields.Append($f)
    $db.Relations.Append($rel)
}

# 社員 → 申請（申請者）
Add-Relation 'R_社員_申請'      '社員マスタ' '社員ID' '申請'     '申請者社員ID' 0
# 申請 → 申請明細（申請を消すと明細も消える）
Add-Relation 'R_申請_明細'      '申請'       '申請ID' '申請明細' '申請ID'       $dbRelationDeleteCascade
# 申請 → 承認履歴（申請を消すと履歴も消える）
Add-Relation 'R_申請_履歴'      '申請'       '申請ID' '承認履歴' '申請ID'       $dbRelationDeleteCascade
# 社員 → 承認履歴（操作した人）
Add-Relation 'R_社員_履歴'      '社員マスタ' '社員ID' '承認履歴' '操作社員ID'   0
# 社員 → 社員（上長）
Add-Relation 'R_社員_上長'      '社員マスタ' '社員ID' '社員マスタ' '上長社員ID' 0

# =====================================================================
# 4. サンプルデータ（名前・運賃はすべて架空・仮）
# =====================================================================

# 社員：上長と経理を先に入れる（申請者が上長を参照するため）
Invoke-Sql "INSERT INTO 社員マスタ (社員ID, 社員名, 役割, 上長社員ID) VALUES (1, '桜島 一郎', '上長', Null)"
Invoke-Sql "INSERT INTO 社員マスタ (社員ID, 社員名, 役割, 上長社員ID) VALUES (2, '錦江 花子', '経理', Null)"
Invoke-Sql "INSERT INTO 社員マスタ (社員ID, 社員名, 役割, 上長社員ID) VALUES (3, '天文 太郎', '申請者', 1)"
Invoke-Sql "INSERT INTO 社員マスタ (社員ID, 社員名, 役割, 上長社員ID) VALUES (4, '城山 次郎', '申請者', 1)"
Invoke-Sql "INSERT INTO 社員マスタ (社員ID, 社員名, 役割, 上長社員ID) VALUES (5, '甲突 さくら', '申請者', 1)"

# 区間：鹿児島中央駅発（運賃は仮の金額）
$note = '仮の金額（実際の運賃ではありません）'
$routes = @(
    @('鹿児島中央', '伊集院', 400),
    @('鹿児島中央', '隼人',   600),
    @('鹿児島中央', '国分',   700),
    @('鹿児島中央', '川内',   1000),
    @('鹿児島中央', '指宿',   1100)
)
foreach ($r in $routes) {
    Invoke-Sql ("INSERT INTO 区間マスタ (出発駅, 到着駅, 片道運賃, 備考) VALUES ('{0}', '{1}', {2}, '{3}')" -f $r[0], $r[1], $r[2], $note)
}

# 申請・申請明細・承認履歴のデータは入れない

$db.Close()
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($db)
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine)

Write-Host "作成しました: $dbPath"
