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

function ConvertTo-ClickPath($path) {
    # JavaScriptの文字列にしてから、HTMLの属性値としてエスケープする。
    ConvertTo-HtmlText ([System.Web.HttpUtility]::JavaScriptStringEncode($path))
}

$addedConsole = @()
$addedHtml = @()
$updatedConsole = @()
$updatedHtml = @()
$editingHtml = @()
# 行の余白は先頭リンクに委ねる。格納先は個別のリンクのまま。
$clickableRow = 'class="click-row" onclick="openRow(event, this)" onfocusin="setFocusedRow(this, true)" onfocusout="setFocusedRow(this, false)"'

$escape = [char]27
$lastBranch = [char]0x2514 + [char]0x2500 + [char]0x2500 + ' '
$midBranch = [char]0x251C + [char]0x2500 + [char]0x2500 + ' '
$guide = '   ' + [char]0x2502 + '   '

function Get-RelativeDirectory($directory) {
    $relative = $directory.Substring($target.Length)
    if ($relative -eq '') { return '\(直下)' }
    $relative
}

function New-FileListItem($file, $date, $relative, $filePath, [bool]$showCopy = $false) {
    $directoryPath = ConvertTo-ClickPath $file.DirectoryName
    $copyButton = ''
    if ($showCopy) {
        $encodedPath = ConvertTo-HtmlText $file.FullName
        $copyButton = ' <button type="button" class="copy-path" title="ファイルのフルパスをコピー" data-path="' +
            $encodedPath + '" onclick="copyFilePath(this)">パスをコピー</button>'
    }
    '<li ' + $clickableRow + '><a class="file-b" href="#" onclick="openFile(''' + $filePath +
        ''');return false;">' + (ConvertTo-HtmlText $file.Name) +
        '</a> <span class="meta">(' + $date +
        ')</span> <a class="loc" href="#" onclick="openDir(''' + $directoryPath +
        ''');return false;">[&#128193; 格納先: ' + (ConvertTo-HtmlText $relative) + ']</a>' + $copyButton + '</li>'
}

function Get-EditingFileNames($directory, $items) {
    # Excelの所有者ファイルを手掛かりにする。元ファイルは開かない。
    $workbooks = @(
        $items | Where-Object {
            -not $_.PSIsContainer -and
            $_.Name -notlike '~$*' -and
            $_.Extension -in '.xls', '.xlsx', '.xlsm', '.xlsb'
        }
    )
    if ($workbooks.Count -eq 0) { return }

    # 同じフォルダに実在するブックだけを候補にし、両方の名前形式を照合する。
    $byLockName = @{}
    foreach ($book in $workbooks) {
        $names = @('~$' + $book.Name)
        if ($book.BaseName.Length -gt 2) {
            $names += '~$' + $book.Name.Substring(2)
        }
        foreach ($name in $names) {
            if (-not $byLockName.ContainsKey($name)) { $byLockName[$name] = @() }
            $byLockName[$name] += $book.Name
        }
    }

    $shown = @{}
    $locks = Get-ChildItem -LiteralPath $directory -Filter '~$*' -File -Force -ErrorAction SilentlyContinue
    foreach ($lock in $locks) {
        $matchesForLock = $byLockName[$lock.Name]
        if ($null -ne $matchesForLock -and $matchesForLock.Count -eq 1) {
            $name = $matchesForLock[0]
            if (-not $shown.ContainsKey($name)) {
                $shown[$name] = $true
                $name
            }
        }
    }
}

function Get-TreeLines($directory, $prefix, [int]$depth = 0) {
    # 通常ツリーの対象・並び順は従来のまま。
    $scanErrors = @()
    $items = @(
        Get-ChildItem -LiteralPath $directory -ErrorAction SilentlyContinue -ErrorVariable scanErrors |
            Where-Object { $_.Name -notlike 'FolderFileTree*' } |
            Sort-Object @{ Expression = { $_.PSIsContainer }; Descending = $false }, Name
    )
    if ($reopen -and $depth -eq 0 -and $scanErrors.Count -ne 0) {
        throw 'Cannot read the report folder.'
    }
    $editingNames = @(Get-EditingFileNames $directory $items)

    for ($index = 0; $index -lt $items.Count; $index++) {
        $item = $items[$index]
        if ($index -eq $items.Count - 1) {
            $branch = '   ' + $lastBranch
            $nextPrefix = $prefix + '       '
        } else {
            $branch = '   ' + $midBranch
            $nextPrefix = $prefix + $guide
        }

        $path = ConvertTo-ClickPath $item.FullName
        if ($item.PSIsContainer) {
            $folderKey = ConvertTo-HtmlText $item.FullName
            '<div ' + $clickableRow + ' data-depth="' + $depth + '" data-folder="' + $folderKey + '">' +
                $prefix + $branch + '<button type="button" class="folder-toggle" aria-label="配下を折りたたむ">▼</button> ' +
                '<a class="dir" href="#" onclick="openDir(''' +
                $path + ''');return false;">[' + (ConvertTo-HtmlText $item.Name) + ']</a></div>'
            Get-TreeLines $item.FullName $nextPrefix ($depth + 1)
            continue
        }

        $date = $item.LastWriteTime.ToString('yyyy/MM/dd HH:mm')
        $badge = ''
        if ($last -ne $null) {
            $relative = Get-RelativeDirectory $item.DirectoryName
            $consoleLine = '  ・' + $escape + '[1;97m' + $item.Name + $escape + '[0m ' +
                $escape + '[90m(' + $date + ')  [格納先: ' + $relative + ']' + $escape + '[0m'
            if ($item.CreationTime -gt $last) {
                $script:addedConsole += $consoleLine
                $created = '作成: ' + $item.CreationTime.ToString('yyyy/MM/dd HH:mm')
                $script:addedHtml += [pscustomobject]@{
                    Timestamp = $item.CreationTime
                    Sequence = $script:addedHtml.Count
                    Html = (New-FileListItem $item $created $relative $path $true)
                }
                $badge = ' <span class="badge new">NEW</span>'
            } elseif ($item.LastWriteTime -gt $last) {
                $script:updatedConsole += $consoleLine
                $script:updatedHtml += [pscustomobject]@{
                    Timestamp = $item.LastWriteTime
                    Sequence = $script:updatedHtml.Count
                    Html = (New-FileListItem $item $date $relative $path $true)
                }
                $badge = ' <span class="badge upd">更新</span>'
            }
        }

        if ($editingNames -contains $item.Name) {
            $editingRelative = Get-RelativeDirectory $item.DirectoryName
            $script:editingHtml += (New-FileListItem $item $date $editingRelative $path)
        }

        $fileName = ConvertTo-HtmlText $item.Name
        '<div ' + $clickableRow + ' data-depth="' + $depth + '" data-name="' + $fileName + '">' + $prefix + $branch +
            '<a class="file" href="#" onclick="openFile(''' +
            $path + ''');return false;">' + $fileName +
            '</a> <span class="meta">(' + $date + ')</span>' + $badge + '</div>'
    }
}

function ConvertTo-ListHtml($rows) {
    if ($rows.Count -eq 0) { return '<p class="meta">なし</p>' }
    '<ul>' + ($rows -join '') + '</ul>'
}

function ConvertTo-NewestListHtml($rows) {
    # 日時の値で比較。同時刻の場合は元のツリー走査順を維持する。
    $ordered = @(
        $rows | Sort-Object @{ Expression = { $_.Timestamp }; Descending = $true }, Sequence |
            ForEach-Object { $_.Html }
    )
    ConvertTo-ListHtml $ordered
}

$treeHtml = (Get-TreeLines $target '') -join ''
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
        $changeConsole += $addedConsole
    }

    $changeConsole += ''
    $changeConsole += ($escape + '[1;93m【前回出力 (' + $timestamp + ') からの更新ファイル】' + $escape + '[0m')
    if ($updatedConsole.Count -eq 0) {
        $changeConsole += ($escape + '[90m  なし' + $escape + '[0m')
    } else {
        $changeConsole += $updatedConsole
    }

    $changeHtml = '<div class="box add"><h3>【前回出力 (' + $timestamp +
        ') からの追加ファイル】</h3>' + (ConvertTo-NewestListHtml $addedHtml) + '</div>' +
        '<div class="box upd"><h3>【前回出力 (' + $timestamp +
        ') からの更新ファイル】</h3>' + (ConvertTo-NewestListHtml $updatedHtml) + '</div>'
}

# 初回かどうかに関係なく、該当するときだけHTAの先頭に出す。
$editingSection = ''
if ($editingHtml.Count -gt 0) {
    $editingSection = '<div class="box edit"><h3>【編集中の可能性あり】</h3>' +
        '<p class="meta">Excelの一時ファイルを検知しました。閉じた後に残ったものも含まれる場合があります。</p>' +
        (ConvertTo-ListHtml $editingHtml) + '</div>'
}

# HTML出力。ツリーの空白は表示に使うため、余分な字下げを加えない。
$rootPath = ConvertTo-ClickPath $target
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
    #report-toolbar,#screen-only-report,.folder-toggle{display:none !important}
    #report-scroll,.toolbar-pinned #report-scroll{position:static !important;overflow:visible !important;width:auto;height:auto;padding:0}
    #print-tree-heading{display:block;margin:0 0 8pt;color:#000;font-size:12pt;font-weight:bold;word-wrap:break-word}
    #print-tree-query.has-query{display:block;white-space:pre-wrap;word-wrap:break-word;margin:0 0 8pt;font-size:10pt;color:#000}
    .tree{overflow:visible;padding:0;background:transparent;box-shadow:none;border:0;font-size:9pt;line-height:1.4;white-space:pre-wrap;word-wrap:break-word}
    .tree-lines{display:block;min-width:0;width:auto}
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

function buildTreeIndex(rows) {
    var index = [], parents = [];
    for (var i = 0; i < rows.length; i++) {
        var row = rows[i], depth = parseInt(row.getAttribute("data-depth"), 10);
        var name = row.getAttribute("data-name");
        var links = row.getElementsByTagName("a");
        var buttons = row.getElementsByTagName("button");
        index.push({
            row: row, parent: depth === 0 ? -1 : parents[depth - 1],
            name: name, lower: name === null ? null : name.toLowerCase(),
            key: name === null ? "$" + row.getAttribute("data-folder").toLowerCase() : null,
            link: links[0], toggle: name === null ? buttons[0] : null
        });
        if (name === null) { parents[depth] = i; }
    }
    for (var j = 0; j < index.length; j++) {
        var parent = index[j].parent;
        if (parent >= 0) { index[parent].hasChildren = true; }
    }
    return index;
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

function renderTree(ui, query) {
    var rows = ui.index, hits = [], matchAt = [], shown = [], count = 0;
    for (var i = rows.length - 1; i >= 0; i--) {
        var item = rows[i];
        var start = query && item.lower !== null ? item.lower.indexOf(query) : -1;
        matchAt[i] = start;
        if (start >= 0) { hits[i] = true; count++; }
        if (hits[i] && item.parent >= 0) { hits[item.parent] = true; }
    }
    for (var j = 0; j < rows.length; j++) {
        var entry = rows[j], p = entry.parent;
        shown[j] = query ? !!hits[j] : p < 0 || (shown[p] && !foldedFolders[rows[p].key]);
        entry.row.style.display = shown[j] ? "" : "none";
        if (entry.toggle) {
            var expanded = !!query || !foldedFolders[entry.key];
            entry.toggle.disabled = !!query || !entry.hasChildren;
            entry.toggle.setAttribute("aria-expanded", expanded ? "true" : "false");
            entry.toggle.setAttribute("aria-label", expanded ? "配下を折りたたむ" : "配下を展開する");
            entry.toggle.innerText = expanded ? "▼" : "\u25B6";
        }
        if (entry.name !== null && entry.highlight !== matchAt[j] + ":" + query) {
            if (matchAt[j] >= 0 || entry.marked) {
                setLinkHighlight(entry.link, entry.name, query, matchAt[j]);
            }
            entry.marked = matchAt[j] >= 0;
            entry.highlight = matchAt[j] + ":" + query;
        }
    }
    ui.status.innerText = query ? (count ? "一致: " + count + "件" : "一致するファイルはありません") : "";
    syncPinnedToolbar();
    return count;
}

function updateSearch(force) {
    if (!searchUI) { return; }
    var typed = searchUI.input.value.replace(/^\s+|\s+$/g, "");
    var query = typed.toLowerCase();
    var printQuery = document.getElementById("print-tree-query");
    if (printQuery) {
        printQuery.className = typed ? "has-query" : "";
        printQuery.innerText = typed ? "検索キーワード: " + typed : "";
    }
    if (!force && query === searchUI.query) { return; }
    searchUI.query = query;
    renderTree(searchUI, query);
}

function clearFileSearch() {
    if (!searchUI) { return; }
    searchUI.input.value = "";
    updateSearch(false);
    searchUI.input.focus();
}

function initFileSearch(value) {
    var tree = document.getElementById("file-tree-rows");
    var input = document.getElementById("file-search");
    var status = document.getElementById("file-search-status");
    var clear = document.getElementById("file-search-clear");
    var toolbar = document.getElementById("file-search-bar");
    if (!tree || !input || !status || !clear || !toolbar) { return; }
    searchUI = {index:buildTreeIndex(tree.children),input:input,status:status,query:null};
    input.value = value || "";
    input.oninput = input.onkeyup = input.oncompositionend = function () { updateSearch(false); };
    clear.onclick = clearFileSearch;
    for (var i = 0; i < searchUI.index.length; i++) {
        var entry = searchUI.index[i];
        if (entry.toggle) {
            entry.toggle.setAttribute("data-index", String(i));
            entry.toggle.onclick = function () {
                var current = searchUI.index[parseInt(this.getAttribute("data-index"), 10)];
                if (current && current.hasChildren && !searchUI.query) {
                    foldedFolders[current.key] = !foldedFolders[current.key];
                    updateSearch(true);
                }
            };
        }
    }
    updateSearch(true);
    toolbar.style.display = "block";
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

function copyFilePath(button) {
    var path = button.getAttribute("data-path");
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
    var rows = pane.children;
    for (var i = 0; i < rows.length; i++) {
        // Search and branch toggles hide rows inline. Print styles preserve that state.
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
    '<span id="file-refresh-status" class="file-search-status" role="status" aria-live="polite"></span>' +
    '<span id="file-print-status" class="file-search-status" role="status" aria-live="polite"></span></div>'

$copyHtml = '<div class="file-copy-panel"><span id="file-copy-status" role="status" aria-live="polite"></span>' +
    '<div id="file-copy-fallback" style="display:none"><input id="file-copy-value" type="text" readonly aria-label="ファイルのフルパス"></div></div>'

$searchHtml = '<div id="file-search-bar" class="file-search-bar">' +
    '<label class="file-search-label" for="file-search">ファイル名検索</label>' +
    '<input id="file-search" class="file-search-input" type="text" autocomplete="off" placeholder="ツリーを絞り込む">' +
    '<button id="file-search-clear" class="file-search-clear" type="button">クリア</button>' +
    '<span id="file-search-status" class="file-search-status" role="status" aria-live="polite"></span></div>'

$html = '<!DOCTYPE html><html><head><meta http-equiv="X-UA-Compatible" content="IE=edge">' +
    '<meta charset="UTF-8"><title>FolderFileTree</title>' +
    '<HTA:APPLICATION APPLICATIONNAME="FolderFileTree" SCROLL="yes" SINGLEINSTANCE="yes" WINDOWSTATE="maximize" />' +
    '<style>' + $css + '</style></head><body><div id="report-toolbar" role="region" aria-label="一覧の操作">' + $refreshHtml +
    '<h1>&#128193; <a href="#" onclick="openDir(''' + $rootPath +
    ''');return false;">' + (ConvertTo-HtmlText $target) + '</a></h1>' +
    $searchHtml + '</div><div id="report-scroll" role="region" aria-label="変更履歴とファイル一覧" tabindex="0">' +
    '<div id="screen-only-report">' + $copyHtml + $editingSection + $changeHtml + '</div>' +
    '<div id="print-tree-heading">' + (ConvertTo-HtmlText $target) + '</div>' +
    '<div id="print-tree-query"></div>' +
    '<div id="file-tree" class="tree"><div id="file-tree-rows" class="tree-lines">' +
    $treeHtml + '</div></div></div><script>' + $js + '</script></body></html>'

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
