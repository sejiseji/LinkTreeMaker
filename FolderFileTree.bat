@echo off
if /i "%~1"=="--hta-reopen" goto :HtaReopen
cls
powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"name='mshta.exe'\" | Where-Object { $_.CommandLine -like '*FolderFileTree.hta*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }" >nul 2>&1

set "TARGET=%~dp0"
if "%TARGET:~-1%"=="\" set "TARGET=%TARGET:~0,-1%"
set "SELF=%~nx0"

for /f %%a in ('echo prompt $E^| cmd') do set "ESC=%%a"

echo %ESC%[96m---------------------------------------------%ESC%[0m
echo %ESC%[1;96m　　　★　ファイルツリー出力ツール　★%ESC%[0m
echo %ESC%[96m---------------------------------------------%ESC%[0m

echo 対象フォルダ: %ESC%[1m"%TARGET%"%ESC%[0m
echo 出力先      : %ESC%[1m"%TARGET%\FolderFileTree.hta"%ESC%[0m
echo.
echo %ESC%[90m出力中... しばらくお待ちください。%ESC%[0m

rem Keep the tool as one BAT: the PowerShell source follows the exit below.
setlocal
set "FFT_REOPEN="
set "FFT_SOURCE=%~f0"
powershell -NoProfile -Command "$source=[IO.File]::ReadAllText($env:FFT_SOURCE,[Text.Encoding]::GetEncoding(932)); $nl=[Environment]::NewLine; $marker=$nl+'# === POWERSHELL SOURCE ==='+$nl; $at=$source.IndexOf($marker,[StringComparison]::Ordinal); if($at -lt 0){throw 'PowerShell source marker not found.'}; . ([scriptblock]::Create($source.Substring($at+$marker.Length)))"
if errorlevel 1 (endlocal & goto :ReportFailed)
endlocal

echo.
echo %ESC%[1;92m更新完了しました！%ESC%[0m
echo キーを押すとこの画面を閉じて %ESC%[1mFolderFileTree.hta%ESC%[0m を開きます。
echo.
pause
start "" "%TARGET%\FolderFileTree.hta"
exit /b

:HtaReopen
setlocal
set "TARGET=%~dp0"
if "%TARGET:~-1%"=="\" set "TARGET=%TARGET:~0,-1%"
set "SELF=%~nx0"
set "FFT_SOURCE=%~f0"
set "FFT_REOPEN=1"
echo 一覧を更新しています...
powershell -NoProfile -Command "$source=[IO.File]::ReadAllText($env:FFT_SOURCE,[Text.Encoding]::GetEncoding(932)); $nl=[Environment]::NewLine; $marker=$nl+'# === POWERSHELL SOURCE ==='+$nl; $at=$source.IndexOf($marker,[StringComparison]::Ordinal); if($at -lt 0){throw 'PowerShell source marker not found.'}; . ([scriptblock]::Create($source.Substring($at+$marker.Length)))"
if errorlevel 1 goto :ReportFailed
start "" "%TARGET%\FolderFileTree.hta"
exit /b

:ReportFailed
echo.
echo 一覧を更新できませんでした。フォルダへの書き込み権限や、一覧を開いたままにしていないか確認してください。
pause
exit /b 1

# === POWERSHELL SOURCE ===
# 出力先と比較基準（前回のHTAの更新日時）
$target = $env:TARGET
$reopen = $env:FFT_REOPEN -eq "1"
$out = $target + '\FolderFileTree.hta'
$last = if (Test-Path -LiteralPath $out) {
    (Get-Item -LiteralPath $out).LastWriteTime
} else {
    $null
}

Add-Type -AssemblyName System.Web

function ConvertTo-HtmlText($text) {
    [System.Web.HttpUtility]::HtmlEncode($text)
}

function ConvertTo-DataString([string]$value) {
    # script 要素の終了タグとして解釈されない JSON 文字列を作る。
    $encoded = [System.Web.HttpUtility]::JavaScriptStringEncode($value, $true)
    $encoded.Replace('<', '\u003c').Replace([string][char]0x2028, '\u2028').Replace([string][char]0x2029, '\u2029')
}

$rows = New-Object 'System.Collections.Generic.List[string]'
$added = New-Object 'System.Collections.Generic.List[object]'
$updated = New-Object 'System.Collections.Generic.List[object]'
$addedConsole = New-Object 'System.Collections.Generic.List[string]'
$updatedConsole = New-Object 'System.Collections.Generic.List[string]'
$escape = [char]27

function Get-RelativeDirectory($directory) {
    $relative = $directory.Substring($target.Length)
    if ($relative -eq '') { return '\(直下)' }
    $relative
}

function Add-TreeRows($directory, [int]$parent = -1, [int]$depth = 0) {
    # [親番号, 名前, 種別フラグ, 更新日時(ファイルのみ)]。親は必ず先に出力する。
    # フラグ: 1=フォルダ、2=最後の兄弟、4=新規、8=更新。
    $scanErrors = @()
    $items = @(
        Get-ChildItem -LiteralPath $directory -ErrorAction SilentlyContinue -ErrorVariable scanErrors |
            Where-Object {
                $_.Name -notlike 'FolderFileTree*' -and
                -not ($_.Attributes -band [System.IO.FileAttributes]::Hidden)
            } |
            Sort-Object @{ Expression = { $_.PSIsContainer }; Descending = $false }, Name
    )
    if ($reopen -and $depth -eq 0 -and $scanErrors.Count -ne 0) {
        throw 'Cannot read the report folder.'
    }
    for ($index = 0; $index -lt $items.Count; $index++) {
        $item = $items[$index]
        $rowId = $rows.Count
        $flags = if ($index -eq ($items.Count - 1)) { 2 } else { 0 }
        $name = ConvertTo-DataString $item.Name

        if ($item.PSIsContainer) {
            $rows.Add(('[' + $parent + ',' + $name + ',' + ($flags -bor 1) + ']'))
            Add-TreeRows $item.FullName $rowId ($depth + 1)
            continue
        }

        $date = $item.LastWriteTime.ToString('yyyy/MM/dd HH:mm')
        if ($null -ne $last -and ($item.CreationTime -gt $last -or $item.LastWriteTime -gt $last)) {
            $relative = Get-RelativeDirectory $item.DirectoryName
            $consoleLine = '  ・' + $escape + '[1;97m' + $item.Name + $escape + '[0m ' +
                $escape + '[90m(' + $date + ')  [格納先: ' + $relative + ']' + $escape + '[0m'
            if ($item.CreationTime -gt $last) {
                $flags = $flags -bor 4
                $addedConsole.Add($consoleLine)
                $added.Add([pscustomobject]@{
                    Timestamp = $item.CreationTime
                    Id = $rowId
                })
            } else {
                $flags = $flags -bor 8
                $updatedConsole.Add($consoleLine)
                $updated.Add([pscustomobject]@{
                    Timestamp = $item.LastWriteTime
                    Id = $rowId
                })
            }
        }
        $rows.Add(('[' + $parent + ',' + $name + ',' + $flags + ',' + (ConvertTo-DataString $date) + ']'))
    }
}

Add-TreeRows $target
$addedData = @($added | Sort-Object @{ Expression = { $_.Timestamp }; Descending = $true }, Id | ForEach-Object {
    '[' + $_.Id + ',' + (ConvertTo-DataString ('作成: ' + $_.Timestamp.ToString('yyyy/MM/dd HH:mm'))) + ']'
})
$updatedData = @($updated | Sort-Object @{ Expression = { $_.Timestamp }; Descending = $true }, Id | ForEach-Object { $_.Id })
$reportData = '[[' + ($rows -join ',') + '],[' + ($addedData -join ',') + '],[' +
    ($updatedData -join ',') + ']]'
$changeConsole = @()

if ($last -eq $null) {
    $changeConsole += ($escape + '[1;93m【前回出力からの変更履歴】' + $escape + '[0m')
    $changeConsole += ($escape + '[90m  ※初回出力のため比較対象なし' + $escape + '[0m')
    $changeHtml = '<div class="box"><h3>【前回出力からの変更履歴】</h3>' +
        '<p class="meta">※初回出力のため比較対象なし</p></div>'
} else {
    $timestamp = $last.ToString('yyyy/MM/dd HH:mm')
    $changeConsole += ($escape + '[1;92m【前回出力 (' + $timestamp + ') からの追加ファイル】' + $escape + '[0m')
    if ($addedConsole.Count -eq 0) {
        $changeConsole += ($escape + '[90m  なし' + $escape + '[0m')
    } else {
        $changeConsole += $addedConsole.ToArray()
    }

    $changeConsole += ''
    $changeConsole += ($escape + '[1;93m【前回出力 (' + $timestamp + ') からの更新ファイル】' + $escape + '[0m')
    if ($updatedConsole.Count -eq 0) {
        $changeConsole += ($escape + '[90m  なし' + $escape + '[0m')
    } else {
        $changeConsole += $updatedConsole.ToArray()
    }

    $changeHtml = '<div class="box add"><h3>【前回出力 (' + $timestamp +
        ') からの追加ファイル】</h3>' + $(if ($added.Count -gt 0) { '<div id="added-list"></div>' } else { '<p class="meta">なし</p>' }) + '</div>' +
        '<div class="box upd"><h3>【前回出力 (' + $timestamp +
        ') からの更新ファイル】</h3>' + $(if ($updated.Count -gt 0) { '<div id="updated-list"></div>' } else { '<p class="meta">なし</p>' }) + '</div>'
}

# HTML出力。ツリーの空白は表示に使うため、余分な字下げを加えない。
$rootText = ConvertTo-HtmlText $target
$css = @'
body{font-family:Meiryo,sans-serif;background:#f8fafc;color:#1e293b;padding:24px;line-height:1.6}
h1{font-size:18px;margin:22px 0 10px 0}
h1 a{color:#0284c7;text-decoration:none}
h1 a:hover{text-decoration:underline}
.box{background:#fff;border-left:5px solid #94a3b8;padding:12px 18px;margin-bottom:14px;border-radius:6px;box-shadow:0 1px 3px rgba(0,0,0,.08)}
.box.add{border-left-color:#10b981}
.box.upd{border-left-color:#f59e0b}
.box h3{margin:0 0 8px 0;font-size:15px}
.box.add h3{color:#059669}
.box.upd h3{color:#d97706}
ul{margin:0;padding-left:20px}
li{margin-bottom:4px}
.loc{color:#0284c7;text-decoration:none;font-size:13px;margin-left:6px}
.loc:hover{text-decoration:underline}
.tree{background:#fff;padding:18px;border-radius:6px;box-shadow:0 1px 3px rgba(0,0,0,.08);font-family:Consolas,MS Gothic,monospace;white-space:pre;overflow-x:auto;font-size:14px;line-height:1.5}
a.dir{color:#0369a1;font-weight:bold;text-decoration:none}
a.dir:hover{text-decoration:underline;background:#e0f2fe}
a.file{color:#1e293b;text-decoration:none}
a.file:hover{color:#0284c7;text-decoration:underline;background:#f1f5f9}
a.file-b{color:#1e293b;font-weight:bold;text-decoration:none}
a.file-b:hover{color:#0284c7;text-decoration:underline}
.meta{color:#64748b;font-size:12px}
.badge{font-size:11px;padding:1px 6px;border-radius:4px;font-weight:bold;margin-left:6px}
.badge.new{background:#d1fae5;color:#065f46}
.badge.upd{background:#fef3c7;color:#92400e}
.box.edit{border-left-color:#6366f1}
.box.edit h3{color:#4338ca}
.tree-lines{display:inline-block;min-width:100%;vertical-align:top}
.tree-row{display:table;width:100%;table-layout:auto}
.tree-lead,.tree-link-region{display:table-cell;vertical-align:middle;white-space:pre}
.tree-lead{width:1px}
.click-row{cursor:pointer}
.click-row:hover{background:#e0f2fe;box-shadow:inset 3px 0 #38bdf8}
.click-row a:focus{outline:2px solid #0284c7}
.click-row.focused-row{background:#e0f2fe;box-shadow:inset 3px 0 #0284c7}
.click-row:active{background:#bae6fd;box-shadow:inset 3px 0 #0284c7}
a.loc{display:inline-block;padding:1px 7px;border:1px solid #bae6fd;border-radius:4px;background:#f0f9ff;text-decoration:none}
a.loc:hover,a.loc:focus{border-color:#0284c7;background:#e0f2fe;text-decoration:none}
a.loc:active{background:#bae6fd}
.file-search-bar{display:none;margin:0 0 10px;color:#334155}
.file-search-label{font-weight:bold;font-size:13px;margin-right:7px}
.file-search-input,.file-search-clear{font-family:Meiryo,sans-serif;font-size:13px;padding:4px 8px;border:1px solid #94a3b8;border-radius:4px}
.file-search-input{width:240px;max-width:60%;background:#fff}
.file-search-clear{margin-left:6px;background:#f0f9ff;color:#0369a1;cursor:pointer}
.file-search-clear:hover{background:#e0f2fe;border-color:#0284c7}
.file-search-clear:active{background:#bae6fd}
.file-search-input:focus,.file-search-clear:focus{outline:2px solid #0284c7}
.file-search-status{margin-left:8px;font-size:13px}
.file-search-scope{display:inline;margin-left:8px;font-size:13px;word-wrap:break-word}
.scope-find,.scope-spacer{display:inline-block;box-sizing:border-box;width:24px;margin-right:4px;vertical-align:middle}
.scope-find{position:relative;height:19px;background:#f0f9ff;border:1px solid #bae6fd;border-radius:4px;color:#0369a1;cursor:pointer}
.scope-find:hover{background:#bae6fd;border-color:#0284c7}
.scope-find[aria-pressed="true"]{background:#facc15;border-color:#854d0e}
.scope-find[aria-pressed="true"] .scope-lens{border-color:#854d0e}
.scope-find[aria-pressed="true"] .scope-handle{background:#854d0e}
.scope-find:focus{outline:2px solid #0284c7}
.scope-lens,.scope-handle{position:absolute;display:block;pointer-events:none}
.scope-lens{left:5px;top:3px;width:6px;height:6px;border:2px solid #0369a1;border-radius:50%}
.scope-handle{left:13px;top:11px;width:6px;height:2px;background:#0369a1;transform:rotate(45deg);transform-origin:left center}
.file-refresh{margin:0 0 12px}
.file-refresh-button{font-family:Meiryo,sans-serif;font-size:13px;font-weight:bold;padding:5px 11px;border:1px solid #0284c7;border-radius:4px;background:#f0f9ff;color:#0369a1;cursor:pointer}
.file-refresh-button:hover{background:#e0f2fe}
.file-refresh-button:active{background:#bae6fd}
.file-refresh-button:focus{outline:2px solid #0284c7}
.file-refresh-button:disabled{cursor:default;color:#64748b;border-color:#cbd5e1;background:#f1f5f9}
.folder-toggle,.copy-path{border:1px solid #bae6fd;border-radius:4px;background:#f0f9ff;color:#0369a1;cursor:pointer;font-family:Meiryo,sans-serif;font-size:12px}
.folder-toggle{padding:0;width:24px;line-height:17px}
.copy-path{margin-left:6px;padding:1px 7px;line-height:19px}
.folder-toggle:hover,.copy-path:hover{background:#e0f2fe;border-color:#0284c7}
.folder-toggle:active,.copy-path:active{background:#bae6fd}
.folder-toggle:focus,.copy-path:focus{outline:2px solid #0284c7}
.folder-toggle:disabled{border-color:transparent;background:transparent;color:#94a3b8;cursor:default}
.file-search-match{background:#fef08a;color:#713f12}
.file-copy-panel{font-size:13px;color:#334155}
#file-copy-value{width:95%;padding:4px;margin-bottom:6px}
#report-toolbar h1{margin:4px 0 6px;word-wrap:break-word}
#report-toolbar .file-refresh{margin:0 0 6px}
#report-toolbar .file-search-bar{margin:0}
.toolbar-pinned,.toolbar-pinned body{overflow:hidden}
.toolbar-pinned #report-toolbar{position:fixed;top:0;left:0;right:0;z-index:2;box-sizing:border-box;overflow:auto;padding:10px 32px;background:#f8fafc;border-bottom:1px solid #cbd5e1;box-shadow:0 2px 6px rgba(15,23,42,.10)}
.toolbar-pinned #report-scroll{position:fixed;left:0;right:0;bottom:0;overflow:auto;padding:12px 32px 24px}
.file-print-button{margin-left:8px}
#print-tree-heading,#print-tree-query{display:none}
@media print{
    html.toolbar-pinned,html.toolbar-pinned body{overflow:visible !important;height:auto !important}
    body{margin:0;padding:0;background:#fff;color:#000}
    #report-toolbar,#screen-only-report,.folder-toggle,.scope-find,.scope-spacer{display:none !important}
    #report-scroll,.toolbar-pinned #report-scroll{position:static !important;overflow:visible !important;width:auto;height:auto;padding:0}
    #print-tree-heading{display:block;margin:0 0 8pt;color:#000;font-size:12pt;font-weight:bold;word-wrap:break-word}
    #print-tree-query.has-query{display:block;white-space:pre-wrap;word-wrap:break-word;margin:0 0 8pt;font-size:10pt;color:#000}
    .tree{overflow:visible;padding:0;background:transparent;box-shadow:none;border:0;font-size:9pt;line-height:1.4;white-space:pre-wrap;word-wrap:break-word}
    .tree-lines{display:block;min-width:0;width:auto}
    .tree-row{display:block;width:auto;page-break-inside:avoid;break-inside:avoid}
    .tree-lead,.tree-link-region{display:inline;white-space:inherit}
    .tree-lines .click-row{page-break-inside:avoid;break-inside:avoid;cursor:default}
    .tree-lines .click-row:hover,.tree-lines .click-row.focused-row,.tree-lines .click-row:active{background:transparent;box-shadow:none}
    .tree a,.tree a:focus,.tree .meta,.tree .badge,.tree .file-search-match{color:#000;background:transparent;outline:none;text-decoration:none}
    .tree .meta,.tree .badge{font-size:8pt}
}
'@
$js = @'
function setFocusedRow(row, focused) {
    var base = row.className.replace(/(^|\s)focused-row(?=\s|$)/g, "");
    row.className = base + (focused ? " focused-row" : "");
}

var searchUI;
var foldedFolders = {};

function folderRow(item) {
    return (item[2] & 1) !== 0;
}

function fullPath(id) {
    var parts = [], rows = searchUI.rows;
    for (; id >= 0; id = rows[id][0]) { parts.push(rows[id][1]); }
    parts.reverse();
    return searchUI.root + (parts.length ? "\\" + parts.join("\\") : "");
}

function configureRow(row) {
    row.className = "click-row";
    row.onclick = function (ev) { openRow(ev, row); };
    row.onfocusin = function () { setFocusedRow(row, true); };
    row.onfocusout = function () { setFocusedRow(row, false); };
}

function textElement(tag, className, value) {
    var element = document.createElement(tag);
    element.className = className;
    if (value !== "") { element.appendChild(document.createTextNode(value)); }
    return element;
}

function pathLink(className, value, id, directory) {
    var link = textElement("a", className, value);
    link.href = "#";
    link.onclick = function () {
        if (directory) { openDir(fullPath(id)); }
        else { openFile(fullPath(id)); }
        return false;
    };
    return link;
}

function makeScopeButton(ui, id) {
    var label = "このフォルダの配下を検索";
    var button = textElement("button", "scope-find", "");
    button.type = "button";
    button.title = label;
    button.setAttribute("aria-label", label + ": " + ui.rows[id][1]);
    button.setAttribute("aria-pressed", ui.scope === id ? "true" : "false");
    button.appendChild(textElement("span", "scope-lens", ""));
    button.appendChild(textElement("span", "scope-handle", ""));
    button.onclick = function () { setSearchScope(id); };
    return button;
}

function makeTreeRow(ui, id, query, match) {
    var item = ui.rows[id], name = item[1], segments = [];
    var row = textElement("div", "tree-row", "");
    var lead = textElement("span", "tree-lead", "");
    var linkRegion = document.createElement("span");
    configureRow(linkRegion);
    linkRegion.className += " tree-link-region";
    for (var p = item[0]; p >= 0; p = ui.rows[p][0]) {
        segments.push((ui.rows[p][2] & 2) ? "       " : "   \u2502   ");
    }
    segments.reverse();
    lead.appendChild(folderRow(item) ? makeScopeButton(ui, id) : textElement("span", "scope-spacer", ""));
    lead.appendChild(document.createTextNode(segments.join("") +
        ((item[2] & 2) ? "   \u2514\u2500\u2500 " : "   \u251c\u2500\u2500 ")));
    if (folderRow(item)) {
        var expanded = !!query || isExpanded(ui, id);
        var button = textElement("button", "folder-toggle", expanded ? "\u25bc" : "\u25b6");
        button.type = "button";
        button.disabled = !!query || !ui.hasChildren[id];
        button.setAttribute("aria-expanded", expanded ? "true" : "false");
        button.setAttribute("aria-label", expanded ? "配下を折りたたむ" : "配下を展開する");
        button.id = "folder-toggle-" + id;
        button.onclick = function () {
            foldedFolders[id] = isExpanded(ui, id);
            ui.keepFocus = id;
            updateSearch(true);
        };
        lead.appendChild(button);
        lead.appendChild(document.createTextNode(" "));
        linkRegion.appendChild(pathLink("dir", "[" + name + "]", id, true));
    } else {
        var link = pathLink("file", name, id, false);
        if (match >= 0) { setLinkHighlight(link, name, query, match); }
        linkRegion.appendChild(link);
        linkRegion.appendChild(document.createTextNode(" "));
        linkRegion.appendChild(textElement("span", "meta", "(" + item[3] + ")"));
        if (item[2] & 4) { linkRegion.appendChild(textElement("span", "badge new", "NEW")); }
        if (item[2] & 8) { linkRegion.appendChild(textElement("span", "badge upd", "更新")); }
    }
    row.appendChild(lead);
    row.appendChild(linkRegion);
    return row;
}

function isExpanded(ui, id) {
    return foldedFolders[id] === undefined ? ui.defaultExpanded : !foldedFolders[id];
}

// 検索・表示対象の判定は全件のデータで行い、DOM は可視行だけを作る。
function renderTree(ui, query) {
    var rows = ui.rows, matchAt = [], hits = [], shown = [], visible = [], count = 0, i, p;
    var scope = query ? ui.scope : -1;
    var first = scope + 1, endRow = scope < 0 ? rows.length : ui.subtreeEnd[scope];
    if (query) {
        // Each subtree is a contiguous range, so a scoped query never inspects sibling branches.
        for (i = endRow - 1; i >= first; i--) {
            p = rows[i][0];
            var start = folderRow(rows[i]) ? -1 : rows[i][1].toLowerCase().indexOf(query);
            if (start >= 0) { matchAt[i] = start; hits[i] = true; count++; }
            if (hits[i] && p >= 0) { hits[p] = true; }
        }
    }
    if (count && scope >= 0) {
        // Keep the selected folder and its ancestors so matches still have context.
        for (p = scope; p >= 0; p = rows[p][0]) { visible.push(p); }
        visible.reverse();
    }
    for (i = first; i < endRow; i++) {
        p = rows[i][0];
        shown[i] = query ? !!hits[i] : p < 0 || (shown[p] && isExpanded(ui, p));
        if (shown[i]) { visible.push(i); }
    }
    var version = ++ui.version, cursor = 0, keep = ui.keepFocus;
    ui.keepFocus = undefined;
    ui.pane.innerHTML = "";
    ui.rendering = true;
    var label = query ? (count ? "一致: " + count + "件" : "一致するファイルはありません") :
        (rows.length > 2000 ? "全 " + rows.length + " 項目。" : "");
    function appendBatch() {
        if (ui.version !== version) { return; }
        var fragment = document.createDocumentFragment();
        var end = Math.min(cursor + 250, visible.length), restoreFocus = false;
        for (; cursor < end; cursor++) {
            var id = visible[cursor];
            fragment.appendChild(makeTreeRow(ui, id, query, matchAt[id]));
            if (id === keep) { restoreFocus = true; }
        }
        ui.pane.appendChild(fragment);
        if (restoreFocus &&
                (!document.activeElement || document.activeElement === document.body)) {
            var control = document.getElementById("folder-toggle-" + keep);
            if (control) { control.focus(); }
        }
        ui.rendering = cursor < visible.length;
        ui.status.innerText = label + (ui.rendering ? " 表示中…" : "");
        syncPinnedToolbar();
        if (ui.rendering) { window.setTimeout(appendBatch, 0); }
        else {
            var printStatus = document.getElementById("file-print-status");
            if (printStatus && printStatus.innerText === "一覧の表示後に印刷してください。") {
                printStatus.innerText = "";
            }
        }
    }
    appendBatch();
    return count;
}

function fillHistoryList(containerId, items, kind) {
    var pane = document.getElementById(containerId);
    if (!pane || !items.length) { return; }
    var ul = document.createElement("ul"), cursor = 0;
    pane.appendChild(ul);
    function appendBatch() {
        var end = Math.min(cursor + 250, items.length), frag = document.createDocumentFragment();
        for (; cursor < end; cursor++) {
            var id = kind === 1 ? items[cursor][0] : items[cursor];
            var item = searchUI.rows[id], li = document.createElement("li");
            configureRow(li);
            li.appendChild(pathLink("file-b", item[1], id, false));
            li.appendChild(document.createTextNode(" "));
            li.appendChild(textElement("span", "meta", "(" + (kind === 1 ? items[cursor][1] : item[3]) + ")"));
            var parent = item[0], rel = parent < 0 ? "\\(直下)" : fullPath(parent).substring(searchUI.root.length);
            li.appendChild(pathLink("loc", "[\ud83d\udcc1 格納先: " + rel + "]", parent, true));
            var button = textElement("button", "copy-path", "パスをコピー");
            button.type = "button";
            button.title = "ファイルのフルパスをコピー";
            button.setAttribute("data-index", String(id));
            button.onclick = function () { copyFilePath(fullPath(parseInt(this.getAttribute("data-index"), 10))); };
            li.appendChild(button);
            frag.appendChild(li);
        }
        ul.appendChild(frag);
        if (cursor < items.length) { window.setTimeout(appendBatch, 0); }
    }
    appendBatch();
}

function setAllFolders(expand) {
    if (!searchUI || searchUI.query || !searchUI.hasFolders) { return; }
    if (expand && searchUI.rows.length > 10000 &&
            !window.confirm("全 " + searchUI.rows.length +
                " 項目を表示します。時間がかかることがあります。すべて開きますか？")) {
        return;
    }
    searchUI.defaultExpanded = expand;
    foldedFolders = {};
    updateSearch(true);
}

function syncBulkFolderButtons() {
    var open = document.getElementById("folders-open-all");
    var close = document.getElementById("folders-close-all");
    if (!open || !close) { return; }
    var filtering = searchUI && !!searchUI.query;
    open.disabled = close.disabled = !searchUI || !searchUI.hasFolders || filtering;
    open.title = close.title = filtering ? "検索を解除すると一括開閉できます。" : "";
}

function initFileSearch() {
    var tree = document.getElementById("file-tree-rows");
    var input = document.getElementById("file-search");
    var status = document.getElementById("file-search-status");
    var clear = document.getElementById("file-search-clear");
    var toolbar = document.getElementById("file-search-bar");
    var data = document.getElementById("file-tree-data");
    var root = document.getElementById("root-folder");
    var scopeLabel = document.getElementById("file-search-scope");
    var scopeReset = document.getElementById("file-search-scope-reset");
    if (!tree || !input || !status || !clear || !toolbar || !data || !root || !scopeLabel || !scopeReset) { return; }
    toolbar.style.display = "block";
    try {
        var report = JSON.parse(data.text || data.textContent || data.innerHTML);
        data.parentNode.removeChild(data);
        var rows = report[0], hasChildren = [], subtreeEnd = [], hasFolders = false;
        for (var i = rows.length - 1; i >= 0; i--) {
            var parent = rows[i][0];
            if (subtreeEnd[i] === undefined) { subtreeEnd[i] = i + 1; }
            if (parent >= 0) {
                hasChildren[parent] = true;
                if (subtreeEnd[parent] === undefined) { subtreeEnd[parent] = subtreeEnd[i]; }
            }
            if (folderRow(rows[i])) { hasFolders = true; }
        }
        searchUI = {rows:rows,hasChildren:hasChildren,subtreeEnd:subtreeEnd,root:root.getAttribute("data-root"),
            input:input,status:status,pane:tree,query:null,version:0,scope:-1,scopePath:"",
            scopeLabel:scopeLabel,scopeReset:scopeReset,hasFolders:hasFolders,defaultExpanded:rows.length <= 2000};
        root.onclick = function () { openDir(fullPath(-1)); return false; };
        input.oninput = input.onkeyup = input.oncompositionend = function () { updateSearch(false); };
        clear.onclick = clearFileSearch;
        scopeReset.onclick = function () { setSearchScope(-1); };
        updateSearch(true);
        fillHistoryList("added-list", report[1], 1);
        fillHistoryList("updated-list", report[2], 2);
    } catch (error) {
        status.innerText = "一覧データを読み込めませんでした。";
    }
}

function setLinkHighlight(link, name, query, start) {
    while (link.firstChild) { link.removeChild(link.firstChild); }
    if (start < 0) {
        link.appendChild(document.createTextNode(name));
        return;
    }
    var lower = name.toLowerCase(), cursor = 0;
    while (start >= 0) {
        link.appendChild(document.createTextNode(name.substring(cursor, start)));
        var mark = document.createElement("span");
        mark.className = "file-search-match";
        mark.appendChild(document.createTextNode(name.substr(start, query.length)));
        link.appendChild(mark);
        cursor = start + query.length;
        start = lower.indexOf(query, cursor);
    }
    link.appendChild(document.createTextNode(name.substring(cursor)));
}

function setSearchScope(id) {
    var ui = searchUI;
    if (!ui || (id >= 0 && (!ui.rows[id] || !folderRow(ui.rows[id])))) { return; }
    ui.scope = id;
    ui.scopePath = id < 0 ? "" : fullPath(id).substring(ui.root.length + 1);
    ui.scopeLabel.innerText = "検索範囲: " + (id < 0 ? "全体" : ui.scopePath);
    ui.scopeReset.style.display = id < 0 ? "none" : "";
    ui.input.focus();
    updateSearch(true);
}

function updateSearch(force) {
    if (!searchUI) { return; }
    var typed = searchUI.input.value.replace(/^\s+|\s+$/g, "");
    var query = typed.toLowerCase();
    var printQuery = document.getElementById("print-tree-query");
    if (printQuery) {
        printQuery.className = typed ? "has-query" : "";
        printQuery.innerText = typed ? "検索キーワード: " + typed +
            (searchUI.scopePath ? "\n検索範囲: " + searchUI.scopePath : "") : "";
    }
    if (!force && query === searchUI.query) { return; }
    searchUI.query = query;
    syncBulkFolderButtons();
    renderTree(searchUI, query);
}

function clearFileSearch() {
    if (!searchUI) { return; }
    searchUI.input.value = "";
    updateSearch(false);
    searchUI.input.focus();
}

function handleFileKeys(ev) {
    ev = ev || window.event;
    if (!ev || !searchUI) { return; }
    if (ev.ctrlKey && !ev.altKey && !ev.shiftKey && ev.keyCode === 70) {
        searchUI.input.focus();
        searchUI.input.select();
    } else if (ev.keyCode === 27 && (searchUI.input.value || document.activeElement === searchUI.input)) {
        clearFileSearch();
    } else {
        return;
    }
    if (ev.preventDefault) { ev.preventDefault(); }
    ev.returnValue = false;
    return false;
}

function copyFilePath(path) {
    var status = document.getElementById("file-copy-status");
    var fallback = document.getElementById("file-copy-fallback");
    var input = document.getElementById("file-copy-value");
    if (!path || !status || !fallback || !input) { return; }
    try {
        if (window.clipboardData && window.clipboardData.setData("Text", path)) {
            fallback.style.display = "none";
            input.value = "";
            status.innerText = "ファイルのパスをコピーしました。";
            return;
        }
    } catch (error) { /* Use manually copyable text when blocked. */ }
    status.innerText = "自動コピーできませんでした。選択したパスを Ctrl+C でコピーしてください。";
    fallback.style.display = "block";
    input.value = path;
    input.focus();
    input.select();
}

function openRow(ev, row) {
    ev = ev || window.event;
    if (!ev) { return; }

    var target = ev.target || ev.srcElement;
    while (target && target !== row) {
        // Let original links act on their own, including the separate folder link.
        // This also prevents the forwarded link click from opening twice.
        if (target.tagName === "A" || target.tagName === "BUTTON") { return; }
        target = target.parentNode;
    }

    var link = row.getElementsByTagName("a")[0];
    if (link) { link.click(); }
}

function openDir(p) {
    var sh=new ActiveXObject("WScript.Shell");
    sh.Run("explorer.exe \""+p+"\"");
}

function openFile(p) {
    var sh=new ActiveXObject("WScript.Shell");
    sh.Run("\""+p+"\"");
}

function getReportFolder(location) {
    if (location.protocol !== "file:") { return null; }
    var path = decodeURIComponent(location.pathname).replace(/\//g, "\\");
    var host = location.hostname;
    if (host && host.toLowerCase() !== "localhost") {
        path = "\\\\" + host + "\\" + path.replace(/^\\+/, "");
    } else if (/^\\[a-z]:\\/i.test(path)) {
        path = path.substring(1);
    }
    if (!/^(?:[a-z]:\\|\\\\[^\\]+\\[^\\]+\\)/i.test(path)) { return null; }
    return path.substring(0, path.lastIndexOf("\\") + 1);
}

function refreshReport(button) {
    var status = document.getElementById("file-refresh-status");
    if (!status || button.disabled) { return; }
    try {
        var folder = getReportFolder(window.location);
        var bat = button.getAttribute("data-bat");
        if (!folder || !bat || !/^[^\\\/:*?"<>|]+\.bat$/i.test(bat)) {
            status.innerText = "このHTAのフォルダを確認できませんでした。";
            return;
        }
        var files = new ActiveXObject("Scripting.FileSystemObject");
        if (!files.FileExists(folder + bat)) {
            status.innerText = "同じフォルダに " + bat + " が見つかりません。";
            return;
        }
        button.disabled = true;
        status.innerText = "一覧を作り直しています…";
        var shell = new ActiveXObject("Shell.Application");
        shell.ShellExecute(folder + bat, "--hta-reopen", folder, "open", 1);
        // Close this window only. The BAT automatically opens the new report.
        window.close();
    } catch (error) {
        button.disabled = false;
        status.innerText = "BATを起動できませんでした。同じフォルダから直接実行してください。";
    } finally {
        syncPinnedToolbar();
    }
}

function printVisibleTree() {
    var pane = document.getElementById("file-tree-rows");
    var status = document.getElementById("file-print-status");
    if (!pane || !status) { return; }
    updateSearch(false);
    if (searchUI && searchUI.rendering) {
        status.innerText = "一覧の表示後に印刷してください。";
        syncPinnedToolbar();
        return;
    }
    var rows = pane.children;
    for (var i = 0; i < rows.length; i++) {
        // Only currently visible rows are mounted; print includes rows below the scroll area.
        if (rows[i].style.display !== "none") {
            status.innerText = "";
            syncPinnedToolbar();
            try { window.print(); }
            catch (error) { status.innerText = "印刷ダイアログを開けませんでした。"; syncPinnedToolbar(); }
            return;
        }
    }
    status.innerText = "印刷する行がありません。検索条件を見直してください。";
    syncPinnedToolbar();
}

function syncPinnedToolbar() {
    var root = document.documentElement;
    var toolbar = document.getElementById("report-toolbar");
    var pane = document.getElementById("report-scroll");
    if (!root || !toolbar || !pane) { return; }
    if (root.clientHeight > 0) {
        toolbar.style.maxHeight = Math.floor(root.clientHeight * 0.55) + "px";
    }
    pane.style.top = toolbar.offsetHeight + "px";
}

function initPinnedToolbar() {
    var root = document.documentElement;
    if (!root || !document.getElementById("report-toolbar") || !document.getElementById("report-scroll")) { return; }
    root.className += " toolbar-pinned";
    syncPinnedToolbar();
    if (window.addEventListener) {
        window.addEventListener("resize", syncPinnedToolbar, false);
    } else if (window.attachEvent) {
        window.attachEvent("onresize", syncPinnedToolbar);
    }
}

initFileSearch();
initPinnedToolbar();
document.onkeydown = handleFileKeys;
'@

$refreshHtml = '<div class="file-refresh"><button id="file-refresh" class="file-refresh-button" type="button" data-bat="' +
    (ConvertTo-HtmlText $env:SELF) + '" onclick="refreshReport(this)">最新化</button>' +
    '<button id="file-print" class="file-refresh-button file-print-button" type="button" onclick="printVisibleTree()">ツリーを印刷</button>' +
    ' <button id="folders-close-all" class="file-refresh-button" type="button" disabled onclick="setAllFolders(false)">すべて閉じる</button>' +
    ' <button id="folders-open-all" class="file-refresh-button" type="button" disabled onclick="setAllFolders(true)">すべて開く</button>' +
    '<span id="file-refresh-status" class="file-search-status" role="status" aria-live="polite"></span>' +
    '<span id="file-print-status" class="file-search-status" role="status" aria-live="polite"></span></div>'

$copyHtml = '<div class="file-copy-panel"><span id="file-copy-status" role="status" aria-live="polite"></span>' +
    '<div id="file-copy-fallback" style="display:none"><input id="file-copy-value" type="text" readonly aria-label="ファイルのフルパス"></div></div>'

$searchHtml = '<div id="file-search-bar" class="file-search-bar">' +
    '<label class="file-search-label" for="file-search">ファイル名検索</label>' +
    '<input id="file-search" class="file-search-input" type="text" autocomplete="off" placeholder="ツリーを絞り込む">' +
    '<button id="file-search-clear" class="file-search-clear" type="button">クリア</button>' +
    '<span id="file-search-status" class="file-search-status" role="status" aria-live="polite"></span>' +
    '<span id="file-search-scope" class="file-search-scope" role="status" aria-live="polite">検索範囲: 全体</span>' +
    ' <button id="file-search-scope-reset" class="file-search-clear" type="button" style="display:none">全体に戻す</button></div>'

$html = '<!DOCTYPE html><html><head><meta http-equiv="X-UA-Compatible" content="IE=edge">' +
    '<meta charset="UTF-8"><title>FolderFileTree</title>' +
    '<HTA:APPLICATION APPLICATIONNAME="FolderFileTree" SCROLL="yes" SINGLEINSTANCE="yes" WINDOWSTATE="maximize" />' +
    '<style>' + $css + '</style></head><body><div id="report-toolbar" role="region" aria-label="一覧の操作">' + $refreshHtml +
    '<h1>&#128193; <a id="root-folder" href="#" data-root="' + $rootText + '">' + $rootText + '</a></h1>' +
    $searchHtml + '</div><div id="report-scroll" role="region" aria-label="変更履歴とファイル一覧" tabindex="0">' +
    '<div id="screen-only-report">' + $copyHtml + $changeHtml + '</div>' +
    '<div id="print-tree-heading">' + $rootText + '</div>' +
    '<div id="print-tree-query"></div>' +
    '<div id="file-tree" class="tree"><div id="file-tree-rows" class="tree-lines">' +
    '</div></div></div><script id="file-tree-data" type="application/json">' + $reportData +
    '</script><script>' + $js + '</script></body></html>'

# 最新化のときだけ、閉じたHTAのファイルが解放されるまで短時間再試行する。
if ($reopen) {
    Start-Sleep -Milliseconds 400
    for ($attempt = 0; $attempt -lt 10; $attempt++) {
        try {
            $html | Out-File -LiteralPath $out -Encoding UTF8 -ErrorAction Stop
            break
        } catch {
            if ($attempt -eq 9) { throw }
            Start-Sleep -Milliseconds 300
        }
    }
} else {
    $html | Out-File -LiteralPath $out -Encoding UTF8 -ErrorAction Stop
}

Write-Host ''
$changeConsole | ForEach-Object { Write-Host $_ }
