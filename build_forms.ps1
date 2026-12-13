# =====================================================================
#  旅費精算ワークフロー Access版サンプル  第2段階
#  画面（フォーム）と VBA を「旅費精算サンプル.accdb」に組み込むスクリプト
#
#  使い方 : 先に create_tables.ps1 を実行してから、
#           PowerShell で  .\build_forms.ps1  を実行
#  元にするファイル:
#    src\modules\*.bas  … 標準モジュール（運賃取得・入力チェック・状態の変更・共通処理）
#    src\forms\*.bas    … 各画面のVBA
#    画面の配置（ボタンの位置など）は、このスクリプトの中に書いてあります。
#  書き出すファイル:
#    export\*.txt       … できた画面をテキストにしたもの（確認・比較用。自動で作られる）
#  注意   : すでに同じ名前の画面・モジュールがあれば、作り直します。
#           実行中は accdb を Access で開かないでください。
# =====================================================================

$ErrorActionPreference = 'Stop'

$root       = $PSScriptRoot
$dbPath     = Join-Path $root '旅費精算サンプル.accdb'
$lockPath   = Join-Path $root '旅費精算サンプル.laccdb'
$srcModules = Join-Path $root 'src\modules'
$srcForms   = Join-Path $root 'src\forms'
$exportDir  = Join-Path $root 'export'

# --- Access の定数 ---
$acForm = 2; $acModule = 5; $acSaveYes = 1
$acLabel = 100; $acCommandButton = 104; $acTextBox = 109
$acListBox = 110; $acComboBox = 111; $acSubform = 112
$acDetail = 0
$acCmdCompileAndSaveAllModules = 126

$formNames   = @('F_メニュー', 'F_申請一覧', 'F_申請入力', 'F_承認待ち一覧', 'F_承認', 'F_申請明細_sub')
$moduleNames = @('mod共通', 'mod運賃', 'mod入力チェック', 'mod状態')

if (-not (Test-Path $dbPath))  { throw '旅費精算サンプル.accdb がありません。先に create_tables.ps1 を実行してください。' }
if (Test-Path $lockPath)       { throw '旅費精算サンプル.accdb が開かれています。Access を閉じてから実行してください。' }

function cm([double]$x) { [int][math]::Round($x * 567) }   # 1cm = 567 twip

# VBA のテキストは Shift_JIS（日本語版 Windows の Access が読む形）にして渡す
$sjis = [Text.Encoding]::GetEncoding(932, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
function Read-Source([string]$path) {
    $text = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
    $text -replace "`r?`n", "`r`n"
}

$tmpDir = Join-Path ([IO.Path]::GetTempPath()) ('ryohi_build_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmpDir | Out-Null

$acc = New-Object -ComObject Access.Application
try {
    $acc.Visible = $false
    $acc.AutomationSecurity = 1     # このスクリプトから開くときはVBAを動かせるようにする
    $acc.OpenCurrentDatabase($dbPath)

    # 開いている画面を閉じる（起動時の画面が開いている場合）
    foreach ($n in $formNames) { try { $acc.DoCmd.Close($acForm, $n) } catch { } }

    # ------------------------------------------------------------------
    # 0. 作り直しのため、同じ名前の画面とモジュールを削除
    # ------------------------------------------------------------------
    foreach ($n in $formNames)   { try { $acc.DoCmd.DeleteObject($acForm, $n) }   catch { } }
    foreach ($n in $moduleNames) { try { $acc.DoCmd.DeleteObject($acModule, $n) } catch { } }

    # ------------------------------------------------------------------
    # 1. 標準モジュールを取り込む
    # ------------------------------------------------------------------
    foreach ($n in $moduleNames) {
        $src = Join-Path $srcModules "$n.bas"
        $tmp = Join-Path $tmpDir "$n.bas"
        [IO.File]::WriteAllBytes($tmp, $sjis.GetBytes((Read-Source $src)))
        $acc.LoadFromText($acModule, $n, $tmp)
        Write-Host "モジュールを取り込みました: $n"
    }

    # DAO の参照設定（なければ追加）
    $hasDao = $false
    foreach ($r in $acc.References) { if ($r.Name -eq 'DAO') { $hasDao = $true } }
    if (-not $hasDao) {
        [void]$acc.References.AddFromGuid('{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}', 12, 0)
        Write-Host 'DAO の参照設定を追加しました'
    }

    # ------------------------------------------------------------------
    # 画面を作るための小さな関数
    # ------------------------------------------------------------------
    # プロパティを設定する（型が合わないときは、今の値の型に合わせて入れ直す）
    function Set-Prop($obj, [string]$name, $value) {
        try {
            [void][System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::SetProperty, $null, $obj, @($value))
            return
        } catch { }
        $p = $obj.Properties.Item($name)
        try { $p.Value = $value; return } catch { }
        try {
            $cur = $p.Value
            if ($value -is [bool]) {
                if ($value) { $p.Value = [int16]-1 } else { $p.Value = [int16]0 }
            } elseif ($null -ne $cur) {
                $p.Value = [Convert]::ChangeType($value, $cur.GetType())
            } else { throw '今の値が空のため、型が分かりません' }
        } catch {
            throw "プロパティ「$name」に「$value」を設定できません：$($_.Exception.Message)"
        }
    }

    # 名前の付いた空の画面を作り、デザインビューで開く
    # （CreateForm で作ると、保存のときに「名前を付けて保存」が出て止まるため）
    $acDesign = 1
    function New-Form([string]$formName, [hashtable]$props) {
        $blank = "Version =20`r`nVersionRequired =20`r`nBegin Form`r`n    Width =1000`r`n    Begin`r`n" +
                 "        Begin Section`r`n            Height =1000`r`n            Name =""Detail""`r`n" +
                 "        End`r`n    End`r`nEnd`r`n"
        $tmp = Join-Path $tmpDir "$formName.txt"
        [IO.File]::WriteAllText($tmp, $blank, [Text.Encoding]::Unicode)
        $acc.LoadFromText($acForm, $formName, $tmp)
        $acc.DoCmd.OpenForm($formName, $acDesign)
        $f = $acc.Forms.Item($formName)
        $base = @{
            DefaultView = 0; RecordSelectors = $false; NavigationButtons = $false; DividingLines = $false
            AutoCenter = $true; AllowAdditions = $false; AllowDeletions = $false
        }
        foreach ($k in $base.Keys)  { Set-Prop $f $k $base[$k] }
        foreach ($k in $props.Keys) { Set-Prop $f $k $props[$k] }
        Write-Output -NoEnumerate $f   # 画面の中の部品の一覧に分解されないように、そのまま返す
    }

    function Add-Ctl($f, [int]$type, [string]$name, [double]$l, [double]$t, [double]$w, [double]$h, [hashtable]$props = @{}) {
        $c = $acc.CreateControl($f.Name, $type, $acDetail, '', '', (cm $l), (cm $t), (cm $w), (cm $h))
        Set-Prop $c 'Name' $name
        if ($type -ne $acSubform) { Set-Prop $c 'FontSize' 11 }
        foreach ($k in $props.Keys) { Set-Prop $c $k $props[$k] }
        Write-Output -NoEnumerate $c
    }

    function Add-Label($f, [string]$name, [string]$caption, [double]$l, [double]$t, [double]$w, [double]$h = 0.7, [hashtable]$props = @{}) {
        $props['Caption'] = $caption
        Add-Ctl $f $acLabel $name $l $t $w $h $props | Out-Null
    }

    function Add-Button($f, [string]$name, [string]$caption, [double]$l, [double]$t, [double]$w, [double]$h = 1.1) {
        Add-Ctl $f $acCommandButton $name $l $t $w $h @{ Caption = $caption; FontSize = 12; FontWeight = 700 } | Out-Null
    }

    # 読むだけの欄（灰色の背景）
    function Add-ReadOnlyBox($f, [string]$name, [string]$source, [double]$l, [double]$t, [double]$w, [hashtable]$props = @{}) {
        $props['Locked'] = $true; $props['TabStop'] = $false; $props['BackColor'] = 15921906
        if ($source) { $props['ControlSource'] = $source }
        Add-Ctl $f $acTextBox $name $l $t $w 0.75 $props | Out-Null
    }

    function ColWidths([double[]]$cms) { ($cms | ForEach-Object { cm $_ }) -join ';' }

    # VBA を入れ、イベントを結び付けて、名前を付けて保存する
    $eventProps = @{
        Click = 'OnClick'; DblClick = 'OnDblClick'; AfterUpdate = 'AfterUpdate'; BeforeUpdate = 'BeforeUpdate'
        Load = 'OnLoad'; Open = 'OnOpen'; Current = 'OnCurrent'; Activate = 'OnActivate'
        Unload = 'OnUnload'; Close = 'OnClose'; AfterDelConfirm = 'AfterDelConfirm'
    }
    function Save-Form($f, [string]$formName) {
        $code = Read-Source (Join-Path $srcForms "$formName.bas")
        [void]$sjis.GetBytes($code)   # Shift_JIS で書けない文字があれば、ここで止める

        Set-Prop $f 'HasModule' $true
        $m = $f.Module
        if ($m.CountOfLines -gt 0) { $m.DeleteLines(1, $m.CountOfLines) }
        $m.AddFromString($code)

        $pattern = '(?m)^\s*(?:Private\s+|Public\s+)?Sub\s+(\S+?)_(' + (($eventProps.Keys) -join '|') + ')\s*\('
        foreach ($mt in [regex]::Matches($code, $pattern)) {
            $target = $mt.Groups[1].Value
            $prop   = $eventProps[$mt.Groups[2].Value]
            if ($target -eq 'Form') { Set-Prop $f $prop '[Event Procedure]' }
            else                    { Set-Prop $f.Controls.Item($target) $prop '[Event Procedure]' }
        }

        $acc.DoCmd.Close($acForm, $formName, $acSaveYes)
        Write-Host "画面を作りました: $formName"
    }

    $stationSql = 'SELECT 出発駅 FROM 区間マスタ UNION SELECT 到着駅 FROM 区間マスタ'

    # ------------------------------------------------------------------
    # 2. F_申請明細_sub（明細の表。ほかの画面の中に表示する）
    # ------------------------------------------------------------------
    $f = New-Form 'F_申請明細_sub' @{
        RecordSource = 'SELECT * FROM 申請明細 ORDER BY 利用日, 明細ID'
        DefaultView = 2; AllowAdditions = $true; AllowDeletions = $true
        Caption = '明細'; DatasheetFontHeight = 11
    }
    $f.Width = cm 15
    Add-Ctl $f $acTextBox  '利用日'   0.3 0.3 3 0.7 @{ ControlSource = '利用日'; Format = 'yyyy/mm/dd'; DefaultValue = 'Date()' } | Out-Null
    Add-Ctl $f $acComboBox '出発駅'   0.3 1.2 4 0.7 @{ ControlSource = '出発駅'; RowSource = $stationSql; LimitToList = $false; ListRows = 12 } | Out-Null
    Add-Ctl $f $acComboBox '到着駅'   0.3 2.1 4 0.7 @{ ControlSource = '到着駅'; RowSource = $stationSql; LimitToList = $false; ListRows = 12 } | Out-Null
    Add-Ctl $f $acComboBox '片道往復' 0.3 3.0 3 0.7 @{ ControlSource = '片道往復'; RowSourceType = 'Value List'; RowSource = '"片道";"往復"'; LimitToList = $true; AllowValueListEdits = $false } | Out-Null
    Add-Ctl $f $acTextBox  '運賃'     0.3 3.9 3 0.7 @{ ControlSource = '運賃'; Format = '#,##0'; TextAlign = 3 } | Out-Null
    Add-Ctl $f $acTextBox  '目的'     0.3 4.8 8 0.7 @{ ControlSource = '目的' } | Out-Null
    Add-Ctl $f $acTextBox  '運賃取得元' 0.3 5.7 3 0.7 @{ ControlSource = '運賃取得元'; Locked = $true; TabStop = $false } | Out-Null
    Save-Form $f 'F_申請明細_sub'

    # ------------------------------------------------------------------
    # 3. F_メニュー
    # ------------------------------------------------------------------
    $f = New-Form 'F_メニュー' @{ Caption = 'メニュー'; ScrollBars = 0 }
    $f.Width = cm 14
    $f.Section($acDetail).Height = cm 9
    Add-Label $f 'lblタイトル' '旅費精算サンプル' 1 0.5 12 1.2 @{ FontSize = 20; FontWeight = 700 }
    Add-Label $f 'lbl利用者' '使う人を選んでください（▼をクリック）' 1 2.1 12
    Add-Ctl $f $acComboBox 'cbo利用者' 1 2.9 9 0.9 @{
        RowSource = "SELECT 社員ID, 社員名 & '（' & 役割 & '）' AS 表示名 FROM 社員マスタ ORDER BY 社員ID"
        ColumnCount = 2; ColumnWidths = (ColWidths 0, 8.5); BoundColumn = 1; LimitToList = $true
        ListWidth = (cm 9); ListRows = 10; FontSize = 13
    } | Out-Null
    Add-Label $f 'lbl案内' '（案内）' 1 4.1 12 0.8 @{ FontWeight = 700 }
    Add-Button $f 'btn申請一覧' '自分の申請を見る・新しく申請する' 1 5.2 12 1.3
    Add-Button $f 'btn承認待ち' '承認待ちの申請を見る' 1 5.2 12 1.3
    Add-Button $f 'btn閉じる' 'メニューを閉じる' 1 7.2 12 1.0
    Save-Form $f 'F_メニュー'

    # ------------------------------------------------------------------
    # 4. F_申請一覧
    # ------------------------------------------------------------------
    $f = New-Form 'F_申請一覧' @{ Caption = '自分の申請'; ScrollBars = 0 }
    $f.Width = cm 18
    $f.Section($acDetail).Height = cm 11.5
    Add-Label $f 'lbl見出し' '自分の申請' 1 0.5 16 1 @{ FontSize = 16; FontWeight = 700 }
    Add-Label $f 'lbl説明' '申請をクリックして選び、「選んだ申請を開く」をクリックしてください。' 1 1.6 16
    Add-Ctl $f $acListBox 'lst申請' 1 2.4 16 7 @{
        ColumnCount = 4; ColumnHeads = $true; ColumnWidths = (ColWidths 2.5, 3.5, 3.5, 4); BoundColumn = 1
    } | Out-Null
    Add-Button $f 'btn開く' '選んだ申請を開く' 1 9.8 5
    Add-Button $f 'btn新規' '新しく申請する' 6.5 9.8 5
    Add-Button $f 'btn戻る' 'メニューへ戻る' 12 9.8 5
    Save-Form $f 'F_申請一覧'

    # ------------------------------------------------------------------
    # 5. F_申請入力 と F_承認 で共通の上の部分
    # ------------------------------------------------------------------
    function Add-ApplicationHeader($f, [string]$title) {
        Add-Label $f 'lbl見出し' $title 0.5 0.3 20 0.9 @{ FontSize = 16; FontWeight = 700 }
        Add-Label $f 'lbl申請ID' '申請番号' 0.5 1.4 2.2
        Add-ReadOnlyBox $f 'txt申請ID' '申請ID' 2.8 1.4 2.8
        Add-Label $f 'lbl申請者' '申請者' 6.0 1.4 2.2
        Add-ReadOnlyBox $f 'txt申請者' '' 8.3 1.4 3.5
        Add-Label $f 'lbl申請日' '申請日' 12.2 1.4 2.2
        Add-ReadOnlyBox $f 'txt申請日' '申請日' 14.5 1.4 3 @{ Format = 'yyyy/mm/dd' }
        Add-Label $f 'lbl状態' '状態' 0.5 2.3 2.2
        Add-ReadOnlyBox $f 'txt状態' '状態' 2.8 2.3 2.8
        Add-Label $f 'lbl合計金額' '合計金額' 6.0 2.3 2.2
        Add-ReadOnlyBox $f 'txt合計金額' '' 8.3 2.3 3.5 @{ Format = '#,##0"円"'; TextAlign = 3 }
        Add-Label $f 'lbl案内' '（案内）' 0.5 3.2 21 1.2 @{ FontWeight = 700; ForeColor = 8388608 }
        Add-Label $f 'lbl明細' '明細' 0.5 4.5 4 0.7 @{ FontWeight = 700 }
        Add-Ctl $f $acSubform 'sub明細' 0.5 5.2 21 4.5 @{
            SourceObject = 'Form.F_申請明細_sub'; LinkMasterFields = '申請ID'; LinkChildFields = '申請ID'
        } | Out-Null
    }
    function Add-History($f, [double]$top) {
        Add-Label $f 'lbl履歴' 'これまでの記録（差し戻しの理由など）' 0.5 $top 12 0.7 @{ FontWeight = 700 }
        Add-Ctl $f $acListBox 'lst履歴' 0.5 ($top + 0.7) 21 2.4 @{
            ColumnCount = 4; ColumnHeads = $true; ColumnWidths = (ColWidths 4, 3.5, 2.5, 10.5); TabStop = $false
        } | Out-Null
    }

    # ------------------------------------------------------------------
    # 6. F_申請入力
    # ------------------------------------------------------------------
    $f = New-Form 'F_申請入力' @{ RecordSource = '申請'; Caption = '申請の入力'; Cycle = 1 }
    $f.Width = cm 22
    $f.Section($acDetail).Height = cm 16.2
    Add-ApplicationHeader $f '旅費精算の申請'
    Add-Button $f 'btn明細追加' '明細を1行追加' 0.5 9.9 5 1.0
    Add-Button $f 'btn明細削除' '選んだ明細を削除' 6 9.9 5 1.0
    Add-Button $f 'btn確認' '入力内容を確認して保存' 14.5 9.9 7 1.0
    Add-History $f 11.2
    Add-Button $f 'btn申請' '上長に申請する' 0.5 14.8 6 1.1
    Add-Button $f 'btn削除' 'この下書きを削除' 7 14.8 5 1.1
    Add-Button $f 'btn閉じる' '閉じる' 16.5 14.8 5 1.1
    Save-Form $f 'F_申請入力'

    # ------------------------------------------------------------------
    # 7. F_承認待ち一覧
    # ------------------------------------------------------------------
    $f = New-Form 'F_承認待ち一覧' @{ Caption = '承認待ち'; ScrollBars = 0 }
    $f.Width = cm 19
    $f.Section($acDetail).Height = cm 11.5
    Add-Label $f 'lbl見出し' '承認待ち' 1 0.5 17 1 @{ FontSize = 16; FontWeight = 700 }
    Add-Label $f 'lbl説明' '申請をクリックして選び、「選んだ申請を開く」をクリックしてください。' 1 1.6 17
    Add-Ctl $f $acListBox 'lst申請' 1 2.4 17 7 @{
        ColumnCount = 5; ColumnHeads = $true; ColumnWidths = (ColWidths 2.5, 3.2, 3.5, 3.5, 3.5); BoundColumn = 1
    } | Out-Null
    Add-Button $f 'btn開く' '選んだ申請を開く' 1 9.8 6
    Add-Button $f 'btn戻る' 'メニューへ戻る' 12 9.8 6
    Save-Form $f 'F_承認待ち一覧'

    # ------------------------------------------------------------------
    # 8. F_承認
    # ------------------------------------------------------------------
    $f = New-Form 'F_承認' @{ RecordSource = '申請'; Caption = '申請の確認'; Cycle = 1 }
    $f.Width = cm 22
    $f.Section($acDetail).Height = cm 17
    Add-ApplicationHeader $f '申請の確認（承認・差し戻し）'
    Add-History $f 9.9
    Add-Label $f 'lblコメント' 'コメント（差し戻すときは、理由を必ず書いてください）' 0.5 13.2 21 0.7 @{ FontWeight = 700 }
    Add-Ctl $f $acTextBox 'txtコメント' 0.5 13.9 21 1.2 @{ EnterKeyBehavior = $true; ScrollBars = 2 } | Out-Null
    Add-Button $f 'btn承認' '承認する' 0.5 15.6 7.5 1.1
    Add-Button $f 'btn差し戻し' '差し戻す' 8.5 15.6 5 1.1
    Add-Button $f 'btn閉じる' '閉じる' 16.5 15.6 5 1.1
    Save-Form $f 'F_承認'

    # ------------------------------------------------------------------
    # 9. 起動時の設定と、VBA のコンパイル
    # ------------------------------------------------------------------
    $db = $acc.CurrentDb()
    foreach ($p in @(@('StartUpForm', 'F_メニュー'), @('AppTitle', '旅費精算サンプル'))) {
        try   { $db.Properties.Item($p[0]).Value = $p[1] }
        catch { $db.Properties.Append($db.CreateProperty($p[0], 10, $p[1])) }
    }

    $acc.RunCommand($acCmdCompileAndSaveAllModules)
    if (-not $acc.IsCompiled) { throw 'VBA のコンパイルに失敗しました。' }
    Write-Host 'VBA をコンパイルしました'

    # ------------------------------------------------------------------
    # 10. できた画面をテキストに書き出す（確認・比較用）
    # ------------------------------------------------------------------
    if (-not (Test-Path $exportDir)) { New-Item -ItemType Directory $exportDir | Out-Null }
    foreach ($n in $formNames) {
        $out = Join-Path $exportDir "$n.txt"
        # Access が UTF-16 で書き出す。git では .gitattributes の設定で UTF-8 として記録する
        $acc.SaveAsText($acForm, $n, $out)
    }
    Write-Host "画面をテキストに書き出しました: $exportDir"
}
finally {
    try { $acc.CloseCurrentDatabase() } catch { }
    $acc.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($acc)
    Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

Write-Host "できました: $dbPath"
