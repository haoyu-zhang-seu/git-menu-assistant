<#
================================================================================
  Git 菜单助手
  ----------------------------------------------------------------------------
  一个面向 Git 初学者的 Windows 图形化仓库管理工具。

  技术要点：
    * 只用 Windows 自带的 WinForms（System.Windows.Forms / System.Drawing），
      不需要额外安装任何第三方库，也不需要联网。
    * 本脚本同时兼容 Windows PowerShell 5.1（双击 .bat 时默认调用的
      powershell.exe）和 PowerShell 7（仅用于本地语法自检）。
    * 所有界面文字均为中文，并给每一段关键代码都写了详细注释，方便学习。

  使用方法：
    双击同目录下的 Git菜单助手.bat 即可启动。
    也可以手动执行：
      powershell.exe -STA -ExecutionPolicy Bypass -File "Git菜单助手.ps1"

  数据文件（都保存在脚本所在目录）：
    repos.txt   仓库清单，一行一个路径，最近使用排在前面。
    state.txt   记忆文件，记录“上次停留的仓库”路径，正常返回时清空。
    theme.txt   主题配置（浅色/深色/自定义颜色）。
    custom.txt  用户自定义指令。
================================================================================
#>

# 脚本一旦发生未捕获的运行时错误，优先停止执行，便于我们把错误集中
# 接到中文 MessageBox 中，而不是“双击没反应”。
$ErrorActionPreference = 'Stop'

# ---------- 1. 加载 Windows 窗体与绘图程序集 ----------
# System.Windows.Forms 提供窗口、按钮、文本框、列表等控件；
# System.Drawing 提供颜色、字体、尺寸等绘图基础类型。
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 启用 WinForms 视觉样式，让按钮等控件呈现现代扁平风格。
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------- 2. 让控制台与 Git 子进程统一使用 UTF-8 ----------
# Git 输出通常为 UTF-8；如果不设置，中文提交说明可能在结果区变成乱码。
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    [Console]::InputEncoding  = [System.Text.Encoding]::UTF8
} catch {
    # 某些隐藏窗口环境下没有可用的控制台，忽略即可，不影响界面运行。
}

# ---------- 3. 脚本级全局变量 ----------
# $PSScriptRoot 在 PowerShell 脚本中永远指向“当前 .ps1 文件所在目录”，
# 因此我们不写死盘符，方便整个文件夹搬到任何位置都能正常运行。
$script:ScriptDir = $PSScriptRoot

# 数据文件的完整路径。
$script:ReposFile  = Join-Path $script:ScriptDir 'repos.txt'
$script:StateFile  = Join-Path $script:ScriptDir 'state.txt'
$script:ThemeFile  = Join-Path $script:ScriptDir 'theme.txt'
$script:CustomFile = Join-Path $script:ScriptDir 'custom.txt'

# 主窗口、当前指令窗口、设置窗口的引用，用于主题切换时统一刷新。
$script:MainForm    = $null
$script:CommandForm = $null
$script:SettingsForm = $null

# 主窗口仓库列表中当前选中的仓库路径；为空表示还没选中。
$script:SelectedRepo = $null

# 指令窗口当前仓库路径。
$script:CurrentRepo = $null

# 关闭指令窗口时是否来自“返回仓库列表”按钮。
# 如果来自返回按钮，则回到主窗口；如果来自窗口右上角 X，则退出整个程序并保留 state.txt。
$script:CommandBackPressed = $false

# 是否因为指令窗口 X 关闭而导致整个程序退出。
# 用于避免主窗口关闭时误清空 state.txt。
$script:ClosingFromCommand = $false

# 当前主题颜色表。保存为 System.Drawing.Color 对象，方便直接使用。
$script:ThemeColors = @{}

# 所有内置 Git 指令。Id 只用于内部分发，界面按钮不再显示编号。
$script:BuiltinCommands = @(
    @{ Id = 1;  Name = '查看进度';   Help = '查看当前改动但还未存档的文件' },
    @{ Id = 2;  Name = '查看改动';   Help = '查看每个文件改动的位置和行号' },
    @{ Id = 3;  Name = '勾选文件';   Help = '勾选要存档的文件' },
    @{ Id = 4;  Name = '存档';       Help = '确认存档（填写说明）' },
    @{ Id = 5;  Name = '历史存档';   Help = '查看历史存档列表，可选择回档' },
    @{ Id = 6;  Name = '看旧文件';   Help = '查看某个旧存档里的文件' },
    @{ Id = 7;  Name = '撤销改动';   Help = '撤销未存档的改动' },
    @{ Id = 8;  Name = '旧档覆盖';   Help = '用旧存档覆盖当前' },
    @{ Id = 9;  Name = '编辑忽略名单'; Help = '用记事本编辑 .gitignore' },
    @{ Id = 10; Name = '设置身份';   Help = '设置 Git 作者姓名和邮箱' },
    @{ Id = 12; Name = '初始化';     Help = '把当前文件夹变成 Git 仓库' }
)

# “更多”面板中展示的指令，默认收起。
$script:MoreCommands = @(
    @{ Id = 7;  Name = '撤销改动';   Help = '撤销选中文件的未存档改动' },
    @{ Id = 8;  Name = '旧档覆盖';   Help = '先选旧存档，再选文件，用旧版本覆盖当前内容' },
    @{ Id = 9;  Name = '编辑忽略名单'; Help = '用记事本编辑 .gitignore' },
    @{ Id = 10; Name = '设置身份';   Help = '设置 Git 作者姓名和邮箱' },
    @{ Id = 12; Name = '初始化';     Help = '把当前文件夹变成 Git 仓库' },
    @{ Id = 13; Name = '加入忽略名单并取消跟踪'; Help = '把选中文件写入 .gitignore，并取消 Git 跟踪' },
    @{ Id = 20; Name = '分支管理';   Help = '查看、新建、切换、删除本地分支' }
)

# 自定义指令运行期间保存在内存中，编号从 13 开始顺延。
$script:CustomCommands = @()

# 记录最近一次“勾选文件”是否成功，供“存档”判断是否还需要再提示。
$script:LastAddSucceeded = $false

# ---------- 4. 通用小工具函数 ----------

# 创建统一字体：全程序使用“微软雅黑”。
function New-UiFont {
    param(
        [float]$Size = 10,
        [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular
    )
    return New-Object System.Drawing.Font('微软雅黑', $Size, $Style)
}

# 把 "#RRGGBB" 形式的颜色字符串转换成 Color 对象。
# 如果格式不合法，就返回一个安全的默认颜色，避免启动崩溃。
function Convert-HexToColor {
    param(
        [string]$Hex,
        [System.Drawing.Color]$Fallback = [System.Drawing.Color]::White
    )
    try {
        return [System.Drawing.ColorTranslator]::FromHtml($Hex)
    } catch {
        return $Fallback
    }
}

# 把 Color 对象转换成 "#RRGGBB" 字符串，方便保存到 theme.txt。
function Convert-ColorToHex {
    param([System.Drawing.Color]$Color)
    return ('#{0:X2}{1:X2}{2:X2}' -f $Color.R, $Color.G, $Color.B)
}

# 把两个颜色按比例混合。
# amount=0 表示完全取 $Base，amount=1 表示完全取 $Mix，
# 0 到 1 之间的值表示两色过渡。用于生成悬停色、按压色。
function Blend-Color {
    param(
        [System.Drawing.Color]$Base,
        [System.Drawing.Color]$Mix,
        [double]$Amount
    )
    $r = [int]([Math]::Round($Base.R + ($Mix.R - $Base.R) * $Amount))
    $g = [int]([Math]::Round($Base.G + ($Mix.G - $Base.G) * $Amount))
    $b = [int]([Math]::Round($Base.B + ($Mix.B - $Base.B) * $Amount))
    return [System.Drawing.Color]::FromArgb([Math]::Max(0, [Math]::Min(255, $r)),
                                            [Math]::Max(0, [Math]::Min(255, $g)),
                                            [Math]::Max(0, [Math]::Min(255, $b)))
}

# 读取文本文件（UTF-8）。数据文件统一使用这个函数，保证中文不乱码。
function Read-TextFile {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    }
    return ''
}

# 写入文本文件，并使用 UTF-8 带 BOM。
# 带 BOM 能让记事本等老式程序更准确地识别 UTF-8，避免中文乱码。
function Write-TextFile {
    param(
        [string]$Path,
        [string]$Text
    )
    $encoding = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($Path, $Text, $encoding)
}

# 读取一个纯文本文件的非空行，返回字符串数组。
function Read-NonEmptyLines {
    param([string]$Path)
    $content = Read-TextFile $Path
    if (-not $content) { return @() }
    $result = @(($content -split "`r?`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    return $result
}

# 弹出一个错误提示框，统一使用中文，保证任何异常都“有画面、有提示”。
function Show-ErrorMessage {
    param(
        [string]$Message,
        [string]$StackTrace = ''
    )
    $text = $Message
    if ($StackTrace) {
        $text += "`r`n`r`n错误位置：`r`n" + $StackTrace
    }
    [System.Windows.Forms.MessageBox]::Show(
        $text,
        'Git 菜单助手',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
}

# 弹出一个普通提示框。
function Show-InfoMessage {
    param([string]$Message)
    [System.Windows.Forms.MessageBox]::Show(
        $Message,
        'Git 菜单助手',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
}

# 弹出一个“是 / 否”选择框，返回 $true（是）或 $false（否）。
function Show-YesNo {
    param([string]$Message, [string]$Title = 'Git 菜单助手')
    $result = [System.Windows.Forms.MessageBox]::Show(
        $Message,
        $Title,
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question)
    return ($result -eq [System.Windows.Forms.DialogResult]::Yes)
}

# 给事件处理函数统一加 try/catch。
# 这样点击任何一个按钮时如果出错，都能弹中文错误框，而不是程序静默。
function Invoke-Safely {
    param([scriptblock]$Action)
    try {
        & $Action
    } catch {
        Show-ErrorMessage ('操作失败：' + $_.Exception.Message) $_.ScriptStackTrace
    }
}

# 创建一个扁平风格按钮，并设置 VS Code 风格的悬停/按压颜色。
# Tag 用来标记按钮角色：
#   "normal"   普通卡片按钮
#   "accent"   强调按钮（蓝底白字）
#   "danger"   危险操作按钮（红底白字）
function New-FlatButton {
    param(
        [string]$Text,
        [string]$Role = 'normal',
        [int]$Width = 0,
        [int]$Height = 36,
        [float]$FontSize = 10,
        [System.Drawing.FontStyle]$FontStyle = [System.Drawing.FontStyle]::Regular
    )
    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $button.FlatAppearance.BorderSize = 1
    $button.Cursor = [System.Windows.Forms.Cursors]::Hand
    $button.Font = New-UiFont $FontSize $FontStyle
    $button.Tag = $Role

    # 根据角色取当前主题里的基准颜色。
    $base = $script:ThemeColors['Card']
    $fore = $script:ThemeColors['Text']
    if ($Role -eq 'accent') {
        $base = $script:ThemeColors['Accent']
        $fore = [System.Drawing.Color]::White
    } elseif ($Role -eq 'danger') {
        $base = $script:ThemeColors['Danger']
        $fore = [System.Drawing.Color]::White
    }

    $button.BackColor = $base
    $button.ForeColor = $fore
    $button.FlatAppearance.BorderColor = $script:ThemeColors['Border']

    # 悬停时颜色略微向强调色靠拢；按下时再深一点。这是主流软件的常见反馈。
    $hover = Blend-Color $base $script:ThemeColors['Accent'] 0.16
    $down  = Blend-Color $base $script:ThemeColors['Accent'] 0.30
    $button.FlatAppearance.MouseOverBackColor = $hover
    $button.FlatAppearance.MouseDownBackColor = $down

    if ($Width -gt 0) { $button.Width = $Width }
    $button.Height = $Height
    return $button
}

# 创建一个普通标签，统一微软雅黑字体。
function New-UiLabel {
    param(
        [string]$Text,
        [float]$FontSize = 10,
        [System.Drawing.FontStyle]$Style = [System.Drawing.FontStyle]::Regular,
        [System.Drawing.ContentAlignment]$Align = [System.Drawing.ContentAlignment]::MiddleLeft
    )
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Font = New-UiFont $FontSize $Style
    $label.ForeColor = $script:ThemeColors['Text']
    $label.BackColor = [System.Drawing.Color]::Transparent
    $label.TextAlign = $Align
    $label.AutoSize = $false
    return $label
}

# 把某个 Form 的默认主题刷到所有控件上。
# 采用“角色标记 + 递归遍历”的方式，主题切换时只需要调一次这个函数。
function Apply-ThemeToForm {
    param([System.Windows.Forms.Form]$Form)

    # 递归处理函数：用 C# 无法直接访问 PowerShell 变量，所以这里用闭包。
    $script:ApplyThemeRecurse = {
        param([System.Windows.Forms.Control]$Control)

        foreach ($child in $Control.Controls) {
            # 根据控件类型和 Tag 决定前景/背景色。
            if ($child -is [System.Windows.Forms.Button]) {
                # 扁平按钮通过 New-FlatButton 创建，角色记录在 Tag 中。
                $role = [string]$child.Tag
                if ($role -in @('accent', 'danger')) {
                    # 强调/危险按钮重绘前需要重新计算悬停与按压色。
                    $base = $script:ThemeColors['Accent']
                    if ($role -eq 'danger') { $base = $script:ThemeColors['Danger'] }
                    $child.BackColor = $base
                    $child.ForeColor = [System.Drawing.Color]::White
                    $child.FlatAppearance.MouseOverBackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.16
                    $child.FlatAppearance.MouseDownBackColor  = Blend-Color $base $script:ThemeColors['Accent'] 0.30
                } else {
                    $child.BackColor = $script:ThemeColors['Card']
                    $child.ForeColor = $script:ThemeColors['Text']
                    $child.FlatAppearance.MouseOverBackColor = Blend-Color $script:ThemeColors['Card'] $script:ThemeColors['Accent'] 0.16
                    $child.FlatAppearance.MouseDownBackColor  = Blend-Color $script:ThemeColors['Card'] $script:ThemeColors['Accent'] 0.30
                }
                $child.FlatAppearance.BorderColor = $script:ThemeColors['Border']
            }
            elseif ($child -is [System.Windows.Forms.TextBox] -or
                    $child -is [System.Windows.Forms.ListBox] -or
                    $child -is [System.Windows.Forms.ComboBox]) {
                $child.BackColor = $script:ThemeColors['Card']
                $child.ForeColor = $script:ThemeColors['Text']
            }
            elseif ($child -is [System.Windows.Forms.Label]) {
                $child.ForeColor = $script:ThemeColors['Text']
                $child.BackColor = [System.Drawing.Color]::Transparent
            }
            elseif ($child -is [System.Windows.Forms.Panel] -or
                    $child -is [System.Windows.Forms.GroupBox]) {
                # 容器默认使用背景色；只有标记为 card 的面板才使用卡片色。
                $child.ForeColor = $script:ThemeColors['Text']
                if ([string]$child.Tag -eq 'card') {
                    $child.BackColor = $script:ThemeColors['Card']
                } else {
                    $child.BackColor = $script:ThemeColors['Back']
                }
            }
            elseif ($child -is [System.Windows.Forms.TabControl]) {
                $child.BackColor = $script:ThemeColors['Back']
                $child.ForeColor = $script:ThemeColors['Text']
            }
            elseif ($child -is [System.Windows.Forms.TabPage]) {
                $child.BackColor = $script:ThemeColors['Back']
            }
            elseif ($child -is [System.Windows.Forms.CheckBox] -or
                    $child -is [System.Windows.Forms.RadioButton]) {
                $child.ForeColor = $script:ThemeColors['Text']
                $child.BackColor = [System.Drawing.Color]::Transparent
            }

            # 继续深入子控件（例如 TabPage、Panel 里的控件）。
            & $script:ApplyThemeRecurse $child
        }
    }

    $Form.BackColor = $script:ThemeColors['Back']
    & $script:ApplyThemeRecurse $Form
}

# 动态修改一个已创建按钮的角色和配色（例如空清单时高亮两个添加按钮）。
function Set-ButtonRole {
    param(
        [System.Windows.Forms.Button]$Button,
        [string]$Role
    )
    $Button.Tag = $Role
    $base = $script:ThemeColors['Card']
    $fore = $script:ThemeColors['Text']
    if ($Role -eq 'accent') {
        $base = $script:ThemeColors['Accent']
        $fore = [System.Drawing.Color]::White
    } elseif ($Role -eq 'danger') {
        $base = $script:ThemeColors['Danger']
        $fore = [System.Drawing.Color]::White
    }
    $Button.BackColor = $base
    $Button.ForeColor = $fore
    $Button.FlatAppearance.BorderColor = $script:ThemeColors['Border']
    $Button.FlatAppearance.MouseOverBackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.16
    $Button.FlatAppearance.MouseDownBackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.30
}

# 读取 theme.txt，返回一个含颜色和主题名的有序字典。
function Read-Theme {
    $theme = [ordered]@{
        Name       = 'light'
        Background = '#F3F3F3'
        Card       = '#FFFFFF'
        Accent     = '#007ACC'
        Text       = '#333333'
        Border     = '#D4D4D4'
        Danger     = '#C42B1C'
        ShortcutPromptShown = '0'
    }

    $lines = @(Read-NonEmptyLines $script:ThemeFile)
    foreach ($line in $lines) {
        if ($line -notmatch '=') { continue }
        $parts = $line -split '=', 2
        $key = $parts[0].Trim()
        $value = $parts[1].Trim()
        if ($key -eq 'Name') { $theme['Name'] = $value }
        elseif ($key -eq 'Background') { $theme['Background'] = $value }
        elseif ($key -eq 'Card') { $theme['Card'] = $value }
        elseif ($key -eq 'Accent') { $theme['Accent'] = $value }
        elseif ($key -eq 'Text') { $theme['Text'] = $value }
        elseif ($key -eq 'Border') { $theme['Border'] = $value }
        elseif ($key -eq 'Danger') { $theme['Danger'] = $value }
        elseif ($key -eq 'ShortcutPromptShown') { $theme['ShortcutPromptShown'] = $value }
    }
    return $theme
}

# 保存主题到 theme.txt。
function Save-Theme {
    param([hashtable]$Theme)
    $lines = @(
        "Name=$($Theme['Name'])",
        "Background=$($Theme['Background'])",
        "Card=$($Theme['Card'])",
        "Accent=$($Theme['Accent'])",
        "Text=$($Theme['Text'])",
        "Border=$($Theme['Border'])",
        "Danger=$($Theme['Danger'])",
        "ShortcutPromptShown=$($Theme['ShortcutPromptShown'])"
    )
    Write-TextFile $script:ThemeFile ($lines -join "`r`n")
}

# 把主题表中的十六进制颜色转换为可立即使用的 Color 对象。
function Apply-ThemeColors {
    param([hashtable]$Theme)
    $script:ThemeColors = @{
        Back   = Convert-HexToColor $Theme['Background'] ([System.Drawing.Color]::FromArgb(243, 243, 243))
        Card   = Convert-HexToColor $Theme['Card'] ([System.Drawing.Color]::White)
        Accent = Convert-HexToColor $Theme['Accent'] ([System.Drawing.Color]::FromArgb(0, 122, 204))
        Text   = Convert-HexToColor $Theme['Text'] ([System.Drawing.Color]::FromArgb(51, 51, 51))
        Border = Convert-HexToColor $Theme['Border'] ([System.Drawing.Color]::FromArgb(212, 212, 212))
        Danger = Convert-HexToColor $Theme['Danger'] ([System.Drawing.Color]::FromArgb(196, 43, 28))
    }
}

# ---------- 5. 数据文件读取与保存 ----------

# 读取仓库清单。repos.txt 中一行一个路径，最近使用排在前面。
function Read-Repos {
    return @(Read-NonEmptyLines $script:ReposFile)
}

# 保存仓库清单。传入的数组顺序会被原样写入。
function Write-Repos {
    param([string[]]$Repos)
    Write-TextFile $script:ReposFile ($Repos -join "`r`n")
}

# 把一个仓库路径移动到清单最前面（最近使用）。
function Move-RepoToFront {
    param([string]$Repo)
    $repos = @(Read-Repos)
    $repos = @($repos | Where-Object { $_ -ne $Repo })
    $repos = @($Repo) + $repos
    Write-Repos $repos
}

# 读取记忆文件 state.txt 中的仓库路径。
function Read-State {
    $lines = @(Read-NonEmptyLines $script:StateFile)
    if ($lines.Count -gt 0) { return $lines[0] }
    return ''
}

# 写入当前停留仓库到 state.txt。
function Write-State {
    param([string]$Repo)
    Write-TextFile $script:StateFile $Repo
}

# 清空 state.txt（返回仓库列表时调用）。
function Clear-State {
    Write-TextFile $script:StateFile ''
}

# 读取自定义指令。每行格式：
#   命令|||短名|||完整解释|||是否危险(0/1)
function Read-CustomCommands {
    $result = @()
    $lines = @(Read-NonEmptyLines $script:CustomFile)
    foreach ($line in $lines) {
        $parts = $line -split '\|\|\|', 4
        if ($parts.Count -lt 4) { continue }
        $result += [pscustomobject]@{
            Command = $parts[0]
            Name    = $parts[1]
            Help    = $parts[2]
            Danger  = ($parts[3] -eq '1')
        }
    }
    return @($result)
}

# 保存自定义指令到 custom.txt。
function Write-CustomCommands {
    param($Commands)
    $lines = @()
    foreach ($cmd in $Commands) {
        $dangerFlag = '0'
        if ($cmd.Danger) { $dangerFlag = '1' }
        $lines += ($cmd.Command + '|||' + $cmd.Name + '|||' + $cmd.Help + '|||' + $dangerFlag)
    }
    Write-TextFile $script:CustomFile ($lines -join "`r`n")
}

# ---------- 6. Git 相关工具 ----------

# 判断某个路径是否是一个 Git 仓库。
# 标准 Git 仓库一定有 .git 目录；worktree 场景下 .git 可能是一个文件，也仍然有效。
function Test-IsGitRepo {
    param([string]$Path)
    if (-not $Path) { return $false }
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { return $false }
    return (Test-Path -LiteralPath (Join-Path $Path '.git'))
}

# 检查系统是否能找到 git 命令。
function Test-GitAvailable {
    return $null -ne (Get-Command git -ErrorAction SilentlyContinue)
}

# 给单个命令行参数加引号，避免带空格的中文路径/说明被拆成多个参数。
function Quote-CmdArg {
    param([string]$Text)
    # 先把内部双引号转义成 \"，再用一对双引号包起来。
    $escaped = $Text -replace '"', '\"'
    return '"' + $escaped + '"'
}

# 在指定仓库目录中执行 Git 命令。
# 返回值是一个对象：
#   Output   字符串形式的输出
#   ExitCode git 进程退出码
#   Error    是否执行失败（未找到 git 或启动失败）
function Invoke-Git {
    param(
        [string]$Repo,
        [string[]]$Arguments
    )
    if (-not (Test-GitAvailable)) {
        return [pscustomobject]@{
            Output   = '未检测到 git 命令。请先安装 Git for Windows，并确保 git 已加入 PATH。'
            ExitCode = -1
            Error    = $true
        }
    }

    # 用 System.Diagnostics.Process 启动 git，比普通调用更可控：
    # 可以精确指定工作目录，也可以分别读取标准输出/错误输出，避免中文乱码。
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = 'git'
    $startInfo.Arguments = ($Arguments | ForEach-Object { Quote-CmdArg $_ }) -join ' '
    $startInfo.WorkingDirectory = $Repo
    $startInfo.UseShellExecute = $false
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $startInfo.CreateNoWindow = $true
    $startInfo.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $startInfo.StandardErrorEncoding = [System.Text.Encoding]::UTF8

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    try {
        [void]$process.Start()
    } catch {
        return [pscustomobject]@{
            Output   = ('启动 git 失败：' + $_.Exception.Message)
            ExitCode = -1
            Error    = $true
        }
    }

    $stdout = $process.StandardOutput.ReadToEnd()
    $stderr = $process.StandardError.ReadToEnd()
    $process.WaitForExit()
    $exitCode = $process.ExitCode
    $process.Dispose()

    $combined = ''
    if ($stdout) { $combined += $stdout }
    if ($stderr) {
        if ($combined) { $combined += "`r`n" }
        $combined += $stderr
    }
    return [pscustomobject]@{
        Output   = $combined
        ExitCode = $exitCode
        Error    = ($exitCode -ne 0)
    }
}

# 在指定目录中执行“自定义指令”。
# 自定义指令是一条固定命令行，因此交给 cmd.exe 执行最灵活，
# 同时把代码页切换成 UTF-8，尽量避免中文输出乱码。
function Invoke-ShellCommand {
    param(
        [string]$Repo,
        [string]$Command
    )
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = 'cmd.exe'
    $startInfo.Arguments = '/c chcp 65001 >nul & ' + $Command
    $startInfo.WorkingDirectory = $Repo
    $startInfo.UseShellExecute = $false
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $startInfo.CreateNoWindow = $true
    $startInfo.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $startInfo.StandardErrorEncoding = [System.Text.Encoding]::UTF8

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    try {
        [void]$process.Start()
    } catch {
        return [pscustomobject]@{
            Output   = ('启动自定义指令失败：' + $_.Exception.Message)
            ExitCode = -1
            Error    = $true
        }
    }

    $stdout = $process.StandardOutput.ReadToEnd()
    $stderr = $process.StandardError.ReadToEnd()
    $process.WaitForExit()
    $exitCode = $process.ExitCode
    $process.Dispose()

    $combined = ''
    if ($stdout) { $combined += $stdout }
    if ($stderr) {
        if ($combined) { $combined += "`r`n" }
        $combined += $stderr
    }
    return [pscustomobject]@{
        Output   = $combined
        ExitCode = $exitCode
        Error    = ($exitCode -ne 0)
    }
}

# 获取仓库的当前分支名。若仓库未初始化，返回空字符串。
function Get-RepoBranch {
    param([string]$Repo)
    if (-not (Test-IsGitRepo $Repo)) { return '' }
    $result = Invoke-Git $Repo @('rev-parse', '--abbrev-ref', 'HEAD')
    if ($result.Error) { return '' }
    return $result.Output.Trim()
}

# 统计未存档改动：M=修改、A=新增、D=删除。
# 返回一个含 M/A/D 计数的对象。
function Get-RepoChangeStats {
    param([string]$Repo)
    $stats = [pscustomobject]@{ M = 0; A = 0; D = 0 }
    if (-not (Test-IsGitRepo $Repo)) { return $stats }

    $result = Invoke-Git $Repo @('status', '--porcelain')
    if ($result.Error -and -not $result.Output) { return $stats }

    foreach ($line in ($result.Output -split "`r?`n")) {
        if ($line.Length -lt 2) { continue }
        $x = $line[0]
        $y = $line[1]
        # 未跟踪文件在 --porcelain 中显示为 ??，我们把它归入“新增”。
        if ($x -eq '?' -and $y -eq '?') { $stats.A++ }
        elseif ($x -eq 'A' -or $y -eq 'A') { $stats.A++ }
        elseif ($x -eq 'D' -or $y -eq 'D') { $stats.D++ }
        else { $stats.M++ }
    }
    return $stats
}

# 获取最近一次存档的简短描述。
function Get-LastCommitText {
    param([string]$Repo)
    if (-not (Test-IsGitRepo $Repo)) { return '尚未初始化' }
    $result = Invoke-Git $Repo @('log', '-1', '--pretty=format:%h %s (%ad)', '--date=short')
    if ($result.Error -or -not $result.Output.Trim()) { return '尚无存档' }
    return $result.Output.Trim()
}

# 检查当前仓库的作者身份（姓名 + 邮箱）。
# 返回对象：Name、Email、IsSet。
function Get-GitIdentity {
    param([string]$Repo)
    $name  = ''
    $email = ''
    if (Test-IsGitRepo $Repo) {
        $nameResult = Invoke-Git $Repo @('config', '--get', 'user.name')
        if (-not $nameResult.Error) { $name = $nameResult.Output.Trim() }
        $emailResult = Invoke-Git $Repo @('config', '--get', 'user.email')
        if (-not $emailResult.Error) { $email = $emailResult.Output.Trim() }
    }
    return [pscustomobject]@{
        Name  = $name
        Email = $email
        IsSet = (($name -ne '') -and ($email -ne ''))
    }
}

# 获取最近 15 条存档（供“存档选择窗口”使用）。
# 使用控制字符 Chr(31)（Unit Separator）作为分隔符，避免提交说明里含有 | 或空格时解析错位。
function Get-RecentCommits {
    param(
        [string]$Repo,
        [int]$Count = 15,
        [int]$Skip = 0
    )
    $sep = [char]31
    $format = "%h${sep}%ad${sep}%s${sep}%an"
    $args = @('log', "--max-count=$Count", "--skip=$Skip", '--date=short', "--pretty=format:$format")
    $result = Invoke-Git $Repo $args
    if ($result.Error) { return @() }

    $commits = @()
    foreach ($line in ($result.Output -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $parts = $line -split [string]$sep, 4
        if ($parts.Count -lt 4) { continue }
        $commits += [pscustomobject]@{
            Hash   = $parts[0]
            Date   = $parts[1]
            Subject = $parts[2]
            Author = $parts[3]
        }
    }
    return @($commits)
}

# 统一 Git 路径格式：去掉引号、统一使用 /、处理重命名箭头。
function Normalize-GitPath {
    param([string]$Path)
    if (-not $Path) { return '' }
    $value = $Path.Trim()
    $value = $value.Trim('"')
    # git status 重命名会显示 "旧路径 -> 新路径"，取新路径。
    if ($value -match ' -> ') {
        $value = ($value -split ' -> ', 2)[1]
    }
    $value = $value.Replace('\', '/')
    if ($value.StartsWith('./')) {
        $value = $value.Substring(2)
    }
    return $value
}

# 获取当前有改动的文件列表（含状态码、是否暂存、是否未跟踪）。
# Status: A=新增、M=修改、D=删除。
function Get-ChangedFiles {
    param([string]$Repo)
    $files = @()
    if (-not (Test-IsGitRepo $Repo)) { return $files }

    $result = Invoke-Git $Repo @('status', '--porcelain')
    if ($result.Error) { return $files }

    foreach ($line in ($result.Output -split "`r?`n")) {
        if ($line.Length -lt 3) { continue }
        $code = $line.Substring(0, 2)
        $path = Normalize-GitPath ($line.Substring(3))

        $isUntracked = ($code -eq '??')
        $isStaged = ($code[0] -ne ' ' -and $code[0] -ne '?')
        $isUnstaged = ($code[1] -ne ' ' -and $code[1] -ne '?')

        $status = 'M'
        if ($isUntracked) { $status = 'A' }
        elseif ($code[0] -eq 'A' -or $code[1] -eq 'A') { $status = 'A' }
        elseif ($code[0] -eq 'D' -or $code[1] -eq 'D') { $status = 'D' }

        # 未跟踪目录在 porcelain 里只显示 "dir/"；按文件粒度展开，避免 pathspec 指向目录失败。
        if ($path.EndsWith('/')) {
            $fullDir = Join-Path $Repo $path
            if (Test-Path -LiteralPath $fullDir -PathType Container) {
                $childFiles = @(Get-ChildItem -LiteralPath $fullDir -File -Recurse -Force -ErrorAction SilentlyContinue)
                foreach ($child in $childFiles) {
                    $childRelative = Normalize-GitPath ($child.FullName.Substring($Repo.Length))
                    $files += [pscustomobject]@{
                        Status      = 'A'
                        Path        = $childRelative
                        IsStaged    = $false
                        IsUnstaged  = $true
                        IsUntracked = $true
                    }
                }
            }
            continue
        }

        $files += [pscustomobject]@{
            Status      = $status
            Path        = $path
            IsStaged    = $isStaged
            IsUnstaged  = $isUnstaged
            IsUntracked = $isUntracked
        }
    }
    return @($files)
}

# 把 A/M/D 转成中文状态。
function Get-ChangeStatusChinese {
    param([string]$Status)
    switch ($Status) {
        'A' { return '新增' }
        'D' { return '删除' }
        default { return '修改' }
    }
}

# 生成一行“查看进度”的文件信息：状态 + 已暂存/未暂存标记 + 相对路径。
function Format-ChangeProgressLine {
    param($Item)
    $status = Get-ChangeStatusChinese $Item.Status
    $marks = @()
    if ($Item.IsStaged) { $marks += '[已暂存]' }
    if ($Item.IsUnstaged) { $marks += '[未暂存]' }
    if ($Item.IsUntracked) { $marks += '[未跟踪]' }
    $prefix = ($marks -join ' ')
    if ($prefix) { $prefix += ' ' }
    return ($status + ' ' + $prefix + $Item.Path)
}

# 获取当前 HEAD 的短编号。
function Get-RepoHeadHash {
    param([string]$Repo)
    $result = Invoke-Git $Repo @('rev-parse', '--short', 'HEAD')
    if ($result.Error) { return '' }
    return $result.Output.Trim()
}

# 以 UTF-8 无 BOM 写文本（专门用于 .gitignore）。
function Write-TextFileNoBom {
    param(
        [string]$Path,
        [string]$Text
    )
    $encoding = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Text, $encoding)
}

# 读取 .gitignore 内容；不存在则返回空字符串。
function Read-Gitignore {
    param([string]$Repo)
    $path = Join-Path $Repo '.gitignore'
    if (-not (Test-Path -LiteralPath $path)) { return '' }
    return [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
}

# 把一组文件写入 .gitignore，并取消其 Git 跟踪（只对已跟踪文件执行 git rm --cached）。
function Add-FilesToGitignore {
    param(
        [string]$Repo,
        [string[]]$Files
    )
    if ($Files.Count -eq 0) { return }

    $gitignorePath = Join-Path $Repo '.gitignore'
    $existing = Read-Gitignore $Repo
    $lines = @($existing -split "`r?`n" | ForEach-Object { $_.TrimEnd("`r") } | Where-Object { $_ -ne '' })

    $addedLines = @()
    foreach ($file in $Files) {
        $normalized = Normalize-GitPath $file
        if ($lines -notcontains $normalized) {
            $lines += $normalized
            $addedLines += $normalized
        }
    }
    Write-TextFileNoBom $gitignorePath (($lines -join "`r`n") + "`r`n")

    # 只对已经跟踪的文件执行取消跟踪；未跟踪文件只需写入 .gitignore。
    foreach ($file in $Files) {
        $normalized = Normalize-GitPath $file
        $tracked = Invoke-Git $Repo @('ls-files', '--error-unmatch', $normalized)
        if (-not $tracked.Error) {
            $rmResult = Invoke-Git $Repo @('rm', '--cached', '--', $normalized)
            if ($rmResult.Error) {
                Show-ErrorMessage ('取消跟踪失败：' + $normalized + ' ' + $rmResult.Output)
            }
        }
    }

    Show-InfoMessage ("已写入 .gitignore：`r`n" + ($addedLines -join "`r`n"))
}

# 获取仓库中所有“未被 .gitignore 忽略”的文件（含子目录），
# 同时包含已跟踪但未改动的文件，以及尚未跟踪的非忽略文件。
# 返回相对路径，统一使用 “/” 分隔。
function Get-AllFilesExceptGitignore {
    param([string]$Repo)
    $result = @()
    if (-not (Test-Path -LiteralPath $Repo -PathType Container)) { return $result }

    if (Test-IsGitRepo $Repo) {
        # 已跟踪文件 + 未被忽略的未跟踪文件；这是最准确、也最贴合 git 实际规则的做法。
        $gitResult = Invoke-Git $Repo @('ls-files', '--cached', '--others', '--exclude-standard')
        if (-not $gitResult.Error) {
            foreach ($line in ($gitResult.Output -split "`r?`n")) {
                $path = Normalize-GitPath $line
                if (-not $path) { continue }
                if ($path -eq '.gitignore') { continue }
                $result += $path
            }
            return @($result)
        }
    }

    # 兜底：仓库尚未初始化或 git 不可用时，直接扫描文件系统，排除 .git 目录和 .gitignore。
    $files = @(Get-ChildItem -LiteralPath $Repo -File -Recurse -Force -ErrorAction SilentlyContinue)
    foreach ($file in $files) {
        $relative = Normalize-GitPath ($file.FullName.Substring($Repo.Length))
        if ($relative -eq '.gitignore') { continue }
        if ($relative -like '.git/*') { continue }
        $result += $relative
    }
    return @($result)
}

# 判断当前是否已经有勾选（暂存）的改动。
function Test-HasStagedChanges {
    param([string]$Repo)
    if (-not (Test-IsGitRepo $Repo)) { return $false }
    $result = Invoke-Git $Repo @('diff', '--cached', '--name-only')
    if ($result.Error) { return $false }
    return (($result.Output.Trim()) -ne '')
}

# 生成“查看改动”弹窗所需的文本。
# 使用 git diff HEAD，同时覆盖已暂存和未暂存改动。
function Get-DiffSummary {
    param([string]$Repo)
    $lines = @()
    if (-not (Test-IsGitRepo $Repo)) {
        return @('当前文件夹还不是 Git 仓库，无法查看改动。')
    }

    $changed = @(Get-ChangedFiles $Repo)
    if ($changed.Count -eq 0) {
        return @('当前没有已跟踪文件的改动。')
    }

    foreach ($item in $changed) {
        $relative = $item.Path
        $full = Join-Path $Repo $relative

        $marks = @()
        if ($item.IsStaged) { $marks += '[已暂存]' }
        if ($item.IsUnstaged) { $marks += '[未暂存]' }
        if ($item.IsUntracked) { $marks += '[未跟踪]' }
        $markText = ''
        if ($marks.Count -gt 0) { $markText = ($marks -join ' ') + ' ' }

        if ($item.Status -eq 'D') {
            $lineText = '文件已删除'
        } elseif ($item.IsUntracked) {
            $lineText = '新增文件'
        } else {
            $diff = Invoke-Git $Repo @('diff', 'HEAD', '--unified=0', '--', $relative)
            $numbers = @()
            if (-not $diff.Error) {
                foreach ($line in ($diff.Output -split "`r?`n")) {
                    if ($line -match '^@@' -and $line -match '\+(\d+)(?:,(\d+))?') {
                        $start = [int]$Matches[1]
                        $count = 1
                        if ($Matches[2]) { $count = [int]$Matches[2] }
                        if ($count -gt 0) {
                            for ($n = $start; $n -lt ($start + $count); $n++) {
                                $numbers += [string]$n
                            }
                        }
                    }
                }
            }
            if ($numbers.Count -gt 0) {
                $lineText = '改动行：' + ($numbers -join ',')
            } else {
                $lineText = '改动行：无'
            }
        }

        $lines += ($markText + $relative + ' / ' + $full + ' / ' + $lineText)
    }
    return @($lines)
}

# ---------- 7. 主窗口：仓库列表 ----------

# 把“仓库卡片”绘制成一个 Panel。
# 卡片第一行是加粗路径，第二行是附加信息（分支 / 未初始化 / 最近使用）。
function New-RepoCard {
    param(
        [string]$Repo,
        [string]$Info,
        [bool]$IsContinue = $false
    )
    $card = New-Object System.Windows.Forms.Panel
    $card.Height = 68
    $card.Width = 300
    $card.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $card.Cursor = [System.Windows.Forms.Cursors]::Hand
    $card.Tag = $Repo
    $card.Margin = New-Object System.Windows.Forms.Padding(6, 4, 6, 4)

    $titleText = $Repo
    if ($IsContinue) { $titleText = '继续上次：' + $Repo }

    $titleLabel = New-UiLabel $titleText 11 ([System.Drawing.FontStyle]::Bold)
    $titleLabel.Location = New-Object System.Drawing.Point(12, 8)
    $titleLabel.Size = New-Object System.Drawing.Size(260, 24)
    $titleLabel.Anchor = 'Top,Left,Right'

    $infoLabel = New-UiLabel $Info 9
    $infoLabel.Location = New-Object System.Drawing.Point(12, 36)
    $infoLabel.Size = New-Object System.Drawing.Size(260, 22)
    $infoLabel.Anchor = 'Top,Left,Right'
    $infoLabel.ForeColor = Blend-Color $script:ThemeColors['Text'] $script:ThemeColors['Back'] 0.25

    [void]$card.Controls.Add($titleLabel)
    [void]$card.Controls.Add($infoLabel)

    # 鼠标进入/离开/按下/松开时，修改卡片背景，模拟主流软件的悬停与按压反馈。
    $card.Add_MouseEnter({ Set-CardHover $this })
    $card.Add_MouseLeave({ Set-CardLeave $this })
    $card.Add_MouseDown({ Set-CardDown $this })
    $card.Add_MouseUp({ Set-CardUp $this })

    # 单击选中；双击直接进入仓库。
    $card.Add_Click({
        Invoke-Safely {
            $p = $this
            $script:SelectedRepo = [string]$p.Tag
            Update-RepoCardsVisual
        }
    })
    $card.Add_DoubleClick({
        Invoke-Safely {
            $p = $this
            $script:SelectedRepo = [string]$p.Tag
            Enter-Repo $script:SelectedRepo
        }
    })

    # 点击卡片上的文字时，也应当等同于点击卡片。
    # 文字标签是卡片子控件，所以用 $this.Parent 取回卡片本身；
    # 不能直接引用局部变量 $card，因为事件触发时创建函数早已返回。
    $titleLabel.Add_Click({ Invoke-Safely { $p = $this.Parent; $script:SelectedRepo = [string]$p.Tag; Update-RepoCardsVisual } })
    $titleLabel.Add_DoubleClick({ Invoke-Safely { $p = $this.Parent; $script:SelectedRepo = [string]$p.Tag; Update-RepoCardsVisual; Enter-Repo $script:SelectedRepo } })
    $infoLabel.Add_Click({ Invoke-Safely { $p = $this.Parent; $script:SelectedRepo = [string]$p.Tag; Update-RepoCardsVisual } })
    $infoLabel.Add_DoubleClick({ Invoke-Safely { $p = $this.Parent; $script:SelectedRepo = [string]$p.Tag; Update-RepoCardsVisual; Enter-Repo $script:SelectedRepo } })

    # 给标签加鼠标事件，否则鼠标移到文字上时卡片不会变色。
    foreach ($lbl in @($titleLabel, $infoLabel)) {
        $lbl.Add_MouseEnter({ Set-CardHover $this.Parent })
        $lbl.Add_MouseLeave({ Set-CardLeave $this.Parent })
        $lbl.Add_MouseDown({ Set-CardDown $this.Parent })
        $lbl.Add_MouseUp({ Set-CardUp $this.Parent })
    }

    return $card
}

# 计算一张卡片在“正常状态”下应该显示的背景色。
# “继续上次”卡片和“已选中”卡片分别带不同深度的强调色。
function Get-CardBaseColor {
    param([System.Windows.Forms.Panel]$Card)
    $repo = [string]$Card.Tag
    $base = $script:ThemeColors['Card']
    if ($script:ContinueRepoPath -and $repo -eq $script:ContinueRepoPath) {
        $base = Blend-Color $base $script:ThemeColors['Accent'] 0.10
    }
    if ($script:SelectedRepo -and $repo -eq $script:SelectedRepo) {
        $base = Blend-Color $base $script:ThemeColors['Accent'] 0.20
    }
    return $base
}

# 以下四个函数统一处理仓库卡片的悬停/按压视觉状态，
# 供 Panel 自身和它内部 Label 的事件共用。
function Set-CardHover {
    param([System.Windows.Forms.Panel]$Card)
    $base = Get-CardBaseColor $Card
    $Card.BackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.16
}

function Set-CardLeave {
    param([System.Windows.Forms.Panel]$Card)
    $Card.BackColor = Get-CardBaseColor $Card
}

function Set-CardDown {
    param([System.Windows.Forms.Panel]$Card)
    $base = Get-CardBaseColor $Card
    $Card.BackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.30
}

function Set-CardUp {
    param([System.Windows.Forms.Panel]$Card)
    $base = Get-CardBaseColor $Card
    $Card.BackColor = Blend-Color $base $script:ThemeColors['Accent'] 0.16
}

# 刷新所有仓库卡片的背景色（选中状态变化后调用）。
function Update-RepoCardsVisual {
    foreach ($card in $script:RepoCardPanels) {
        $card.BackColor = Get-CardBaseColor $card
    }
}

# 判断 state.txt 中记录的仓库是否仍然有效。
# 有效条件：路径存在、是目录、并且在 repos.txt 清单中。
function Get-RecoverableRepo {
    $statePath = Read-State
    if (-not $statePath) { return $null }
    if (-not (Test-Path -LiteralPath $statePath -PathType Container)) { return $null }
    $repos = @(Read-Repos)
    if ($repos -notcontains $statePath) { return $null }
    return $statePath
}

# 重新构建主窗口的仓库卡片列表。
function Rebuild-MainList {
    $script:RepoCardPanels = @()
    $listPanel = $script:MainListPanel
    $listPanel.Controls.Clear()

    $repos = @(Read-Repos)
    $script:ContinueRepoPath = Get-RecoverableRepo

    if ($repos.Count -eq 0) {
        # 清单为空时，显示一句提示，并把两个“添加”按钮高亮。
        $emptyLabel = New-UiLabel '还没有仓库，请先添加' 13 ([System.Drawing.FontStyle]::Bold) ([System.Drawing.ContentAlignment]::MiddleCenter)
        $emptyLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
        $emptyLabel.ForeColor = Blend-Color $script:ThemeColors['Text'] $script:ThemeColors['Back'] 0.35
        [void]$listPanel.Controls.Add($emptyLabel)
        Set-ButtonRole $script:AddManualButton 'accent'
        Set-ButtonRole $script:AddScanButton 'accent'
        return
    }

    # 有仓库时，恢复两个添加按钮为普通样式。
    Set-ButtonRole $script:AddManualButton 'normal'
    Set-ButtonRole $script:AddScanButton 'normal'

    # 优先显示“继续上次”卡片。
    if ($script:ContinueRepoPath) {
        $branch = Get-RepoBranch $script:ContinueRepoPath
        if (Test-IsGitRepo $script:ContinueRepoPath) {
            $info = '当前分支：' + $branch
        } else {
            $info = '未初始化'
        }
        $info += ' · 继续上次'
        $card = New-RepoCard $script:ContinueRepoPath $info $true
        $card.Width = $listPanel.ClientSize.Width - 12
        [void]$listPanel.Controls.Add($card)
        $script:RepoCardPanels += $card
    }

    for ($i = 0; $i -lt $repos.Count; $i++) {
        $repo = $repos[$i]
        if ($script:ContinueRepoPath -and $repo -eq $script:ContinueRepoPath) {
            # 继续上次卡片已经显示，避免重复。
            continue
        }
        if (-not (Test-Path -LiteralPath $repo -PathType Container)) {
            # 路径已经不存在时仍显示卡片，但标记“路径不存在”。
            $info = '路径不存在'
        } elseif (-not (Test-IsGitRepo $repo)) {
            $info = '未初始化'
        } else {
            $info = '当前分支：' + (Get-RepoBranch $repo)
        }
        if ($i -eq 0) { $info += ' · 最近使用' }

        $card = New-RepoCard $repo $info $false
        $card.Width = $listPanel.ClientSize.Width - 12
        [void]$listPanel.Controls.Add($card)
        $script:RepoCardPanels += $card
    }
    Update-RepoCardsVisual
}

# 手动添加一个仓库路径。
function Add-RepoManual {
    $path = Show-InputWindow '手动添加仓库' '请输入文件夹完整路径：'
    if ($null -eq $path -or $path.Trim() -eq '') { return }

    $fullPath = [System.IO.Path]::GetFullPath($path.Trim())
    if (-not (Test-Path -LiteralPath $fullPath -PathType Container)) {
        Show-ErrorMessage '这个文件夹不存在，请检查路径。'
        return
    }

    $repos = @(Read-Repos)
    if ($repos -contains $fullPath) {
        Show-InfoMessage '这个仓库已经在清单里了。'
        return
    }
    $repos += $fullPath
    Write-Repos $repos
    $script:SelectedRepo = $null
    Rebuild-MainList
}

# 递归扫描一个文件夹，找出其中所有 Git 仓库（最多向下 3 层）。
function Find-GitRepos {
    param(
        [string]$Path,
        [int]$Depth = 0,
        [int]$MaxDepth = 3
    )
    $result = @()
    if (Test-IsGitRepo $Path) { $result += $Path }
    if ($Depth -ge $MaxDepth) { return @($result) }

    $subDirs = @(Get-ChildItem -LiteralPath $Path -Directory -Force -ErrorAction SilentlyContinue)
    foreach ($dir in $subDirs) {
        # 不要钻进 .git 内部，避免把 Git 自己的元数据目录当作普通文件夹扫描。
        if ($dir.Name -eq '.git') { continue }
        $result += Find-GitRepos $dir.FullName ($Depth + 1) $MaxDepth
    }
    return @($result)
}

# 扫描添加仓库。
function Add-RepoScan {
    $path = Show-InputWindow '扫描添加仓库' '请输入要扫描的文件夹完整路径：'
    if ($null -eq $path -or $path.Trim() -eq '') { return }

    $fullPath = [System.IO.Path]::GetFullPath($path.Trim())
    if (-not (Test-Path -LiteralPath $fullPath -PathType Container)) {
        Show-ErrorMessage '这个文件夹不存在，请检查路径。'
        return
    }

    $found = @(Find-GitRepos $fullPath)
    if ($found.Count -eq 0) {
        Show-InfoMessage '在这个文件夹（及往下 3 层）里没有找到任何 Git 仓库。'
        return
    }

    $repos = @(Read-Repos)
    $added = 0
    foreach ($repo in $found) {
        if ($repos -notcontains $repo) {
            $repos += $repo
            $added++
        }
    }
    Write-Repos $repos
    Show-InfoMessage ("扫描完成：共找到 {0} 个仓库，新加入 {1} 个。" -f $found.Count, $added)
    $script:SelectedRepo = $null
    Rebuild-MainList
}

# 删除仓库清单中的某条记录（只删记录，不删磁盘文件）。
function Remove-SelectedRepo {
    if (-not $script:SelectedRepo) {
        Show-InfoMessage '请先在列表里单击选中一个仓库。'
        return
    }
    $repo = $script:SelectedRepo

    # 危险操作使用“输入确认二字”的保护窗口。
    $confirmed = Show-ConfirmWindow '删除仓库' "确定要从清单中删除这个仓库吗？`r`n`r`n$repo" '这只会删除清单记录，不会删除磁盘上的任何文件。'
    if (-not $confirmed) { return }

    $repos = @(Read-Repos)
    $newList = @()
    foreach ($item in $repos) {
        if ($item -ne $repo) { $newList += $item }
    }
    Write-Repos $newList

    # 如果删除的正好是“上次停留”仓库，要清空记忆，避免恢复无效路径。
    if ((Read-State) -eq $repo) { Clear-State }
    $script:SelectedRepo = $null
    Rebuild-MainList
}

# 进入一个仓库：更新最近使用、写记忆、隐藏主窗口、打开指令窗口。
function Enter-Repo {
    param([string]$Repo)
    if (-not $Repo) {
        Show-InfoMessage '请先选中一个仓库。'
        return
    }
    if (-not (Test-Path -LiteralPath $Repo -PathType Container)) {
        Show-ErrorMessage '这个仓库路径已经不存在，无法进入。'
        return
    }

    # 在写入新的 state.txt 之前，先记下“是否是恢复上次”的标志。
    # 如果进入的仓库正好等于旧的记忆路径，说明本次属于“恢复上次界面”。
    $script:RecoveredRepoPath = Get-RecoverableRepo

    $script:CurrentRepo = $Repo
    $script:LastAddSucceeded = $false
    Move-RepoToFront $Repo
    Write-State $Repo

    $script:CommandBackPressed = $false
    $script:MainForm.Hide()
    $script:CommandForm = Build-CommandForm $Repo
    $script:CommandForm.Show()
}

# 打开设置窗口（三个页签：外观 / 自定义指令 / 桌面快捷方式）。
function Open-Settings {
    # 构建函数内部会立即以模态方式显示窗口；
    # 这样事件处理函数仍能访问构建时的局部控件变量。
    Build-SettingsForm | Out-Null
}

# ---------- 8. 通用子窗口：输入 / 确认 / 文件选择 / 存档选择 / 自定义指令 ----------

# 通用输入窗口。标题、提示文字、是否多行均可配置。
# 返回值：用户输入的内容；取消时返回 $null。
function Show-InputWindow {
    param(
        [string]$Title,
        [string]$Prompt,
        [string]$DefaultText = '',
        [bool]$Multiline = $false
    )
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(500, 210)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 28)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 12)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    [void]$form.Controls.Add($root)

    $promptLabel = New-UiLabel $Prompt 10
    $promptLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($promptLabel, 0, 0)

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $textBox.Font = New-UiFont 11
    $textBox.Text = $DefaultText
    $textBox.BackColor = $script:ThemeColors['Card']
    $textBox.ForeColor = $script:ThemeColors['Text']
    $textBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    if ($Multiline) {
        $textBox.Multiline = $true
        $textBox.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    }
    [void]$root.Controls.Add($textBox, 0, 1)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 34 10
    $ok = New-FlatButton '确定' 'accent' 92 34 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($ok)

    $form.AcceptButton = $ok
    $form.CancelButton = $cancel

    $form.Tag = $null
    $ok.Add_Click({ $form.Tag = $textBox.Text; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    # Esc = 取消，输入框内按 Esc 也等同取消。
    $textBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $form.Tag = $null
            $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $form.Close()
        }
    })

    $form.ShowDialog() | Out-Null
    if ($null -eq $form.Tag) { return $null }
    return ([string]$form.Tag).Trim()
}

# 通用危险操作确认窗口：红色警告 + 输入“确认”二字后才能点击“确认执行”。
function Show-ConfirmWindow {
    param(
        [string]$Title,
        [string]$Message,
        [string]$Hint = ''
    )
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(560, 330)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 6
    $root.Padding = New-Object System.Windows.Forms.Padding(16)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 36)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 76)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 40)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 44)))
    [void]$form.Controls.Add($root)

    $warning = New-UiLabel '⚠ 危险操作' 14 ([System.Drawing.FontStyle]::Bold)
    $warning.Dock = [System.Windows.Forms.DockStyle]::Fill
    $warning.ForeColor = $script:ThemeColors['Danger']
    [void]$root.Controls.Add($warning, 0, 0)

    # 注意：变量名不能叫 $message，否则会与参数 $Message 因 PowerShell 大小写不敏感而冲突，
    # 导致 Label 被强制转成字符串，随后 .Dock 报“找不到属性 Dock”。
    $messageLabel = New-UiLabel $Message 10
    $messageLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($messageLabel, 0, 1)

    $typeHint = New-UiLabel '请在下方输入“确认”二字后，再点击“确认执行”。' 10 ([System.Drawing.FontStyle]::Bold)
    $typeHint.Dock = [System.Windows.Forms.DockStyle]::Fill
    $typeHint.ForeColor = $script:ThemeColors['Danger']
    [void]$root.Controls.Add($typeHint, 0, 2)

    $hintLabel = New-UiLabel $Hint 9
    $hintLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $hintLabel.ForeColor = Blend-Color $script:ThemeColors['Text'] $script:ThemeColors['Back'] 0.35
    [void]$root.Controls.Add($hintLabel, 0, 3)

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $textBox.Font = New-UiFont 11
    $textBox.BackColor = $script:ThemeColors['Card']
    $textBox.ForeColor = $script:ThemeColors['Text']
    $textBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($textBox, 0, 4)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 5)

    $cancel = New-FlatButton '取消' 'normal' 100 36 10
    $confirm = New-FlatButton '确认执行' 'danger' 110 36 10
    $confirm.Enabled = $false
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($confirm)

    $form.AcceptButton = $confirm
    $form.CancelButton = $cancel

    $form.Tag = $false
    $textBox.Add_TextChanged({
        # 只有完全输入“确认”二字时，才允许点击确认执行按钮。
        $confirm.Enabled = ($textBox.Text -eq '确认')
    })
    $confirm.Add_Click({
        if ($textBox.Text -eq '确认') {
            $form.Tag = $true
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
        }
    })
    $cancel.Add_Click({
        $form.Tag = $false
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $form.Close()
    })
    $textBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $form.Tag = $false
            $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $form.Close()
        }
    })

    $form.ShowDialog() | Out-Null
    return [bool]$form.Tag
}

# 文件选择窗口。
# 用于：勾选文件(add)、撤销单文件(restore)、旧档覆盖的范围选择、看旧文件的文件选择。
# 返回值：
#   'ALL'        表示“全部文件”
#   '文件名'     表示单个文件
#   $null        表示取消
function Show-FileSelectWindow {
    param(
        [string]$Repo,
        [string]$Mode
    )
    $files = @(Get-ChangedFiles $Repo)
    if ($files.Count -eq 0) {
        Show-InfoMessage '没有改动。'
        return $null
    }

    $titles = @{
        add = '选择要存档的文件'
        restore = '选择要撤销的文件'
        'restore-source' = '选择要覆盖的范围'
        show = '选择要查看的文件'
    }
    $title = $titles[$Mode]
    if (-not $title) { $title = '选择文件' }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $title
    $form.Size = New-Object System.Drawing.Size(560, 430)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 14)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 44)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel '当前有改动的文件：' 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listBox.Font = New-UiFont 10
    $listBox.BackColor = $script:ThemeColors['Card']
    $listBox.ForeColor = $script:ThemeColors['Text']
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $listBox.DisplayMember = 'Display'

    $i = 0
    foreach ($file in $files) {
        $i++
        $display = '{0}. {1}  {2}' -f $i, $file.Status, $file.Path
        [void]$listBox.Items.Add([pscustomobject]@{ Display = $display; Path = $file.Path })
    }
    [void]$root.Controls.Add($listBox, 0, 1)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $manual = New-FlatButton '手动输入文件名' 'normal' 140 36 10
    $ok = New-FlatButton '确定' 'accent' 92 36 10
    $all = New-FlatButton '全部文件' 'accent' 110 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($manual)
    [void]$buttons.Controls.Add($ok)
    [void]$buttons.Controls.Add($all)

    $form.CancelButton = $cancel
    $form.AcceptButton = $ok

    $form.Tag = $null
    $all.Add_Click({ $form.Tag = 'ALL'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $ok.Add_Click({
        $item = $listBox.SelectedItem
        if ($null -eq $item) {
            Show-InfoMessage '请先单击选中一个文件，或点击“全部文件”。'
        } else {
            $form.Tag = $item.Path
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
        }
    })
    $manual.Add_Click({
        $name = Show-InputWindow '手动输入文件名' '请输入文件名（相对于仓库根目录）：'
        if ($null -ne $name -and $name -ne '') {
            $form.Tag = $name
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
        }
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $listBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $form.Tag = $null
            $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $form.Close()
        }
    })

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# 存档选择窗口专用的“加载下一页”辅助函数。
# 这里使用脚本级变量保存状态，避免事件/子作用域无法写回局部变量的问题。
function Add-CommitsToBox {
    $commits = @(Get-RecentCommits $script:CommitSelectRepo 15 $script:CommitSelectOffset)
    foreach ($commit in $commits) {
        $script:CommitSelectShownCount++
        $display = '{0}. {1}  {2}  {3}（{4}）' -f $script:CommitSelectShownCount, $commit.Hash, $commit.Date, $commit.Subject, $commit.Author
        [void]$script:CommitSelectListBox.Items.Add([pscustomobject]@{ Display = $display; Hash = $commit.Hash })
    }
    $script:CommitSelectOffset += $commits.Count
    if ($commits.Count -gt 0) {
        $script:CommitSelectPrompt.Text = ('已显示到第 {0} 条。' -f $script:CommitSelectShownCount)
    }
}

# 存档选择窗口。
# 一次列出最近 15 条，可点“查看更早的存档”继续翻页。
# 返回值：选中的短编号（commit hash 前 7 位左右，直接来自 git log %h）。
function Show-CommitSelectWindow {
    param([string]$Repo)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '选择旧存档'
    $form.Size = New-Object System.Drawing.Size(620, 480)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 14)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 44)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel '最近存档（一次显示 15 条）：' 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listBox.Font = New-UiFont 10
    $listBox.BackColor = $script:ThemeColors['Card']
    $listBox.ForeColor = $script:ThemeColors['Text']
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $listBox.DisplayMember = 'Display'
    [void]$root.Controls.Add($listBox, 0, 1)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $more = New-FlatButton '查看更早的存档（more）' 'normal' 190 36 10
    $ok = New-FlatButton '选这个存档' 'accent' 118 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($more)
    [void]$buttons.Controls.Add($ok)

    $form.CancelButton = $cancel
    $form.AcceptButton = $ok

    # 把本次窗口会用到的对象和状态保存到脚本级变量，
    # 让“加载下一页”辅助函数和事件处理函数都能可靠地读写它们。
    $script:CommitSelectRepo = $Repo
    $script:CommitSelectListBox = $listBox
    $script:CommitSelectPrompt = $prompt
    $script:CommitSelectOffset = 0
    $script:CommitSelectShownCount = 0

    Add-CommitsToBox
    if ($listBox.Items.Count -eq 0) {
        $prompt.Text = '这个仓库还没有任何存档。'
    }

    $form.Tag = $null
    $more.Add_Click({
        $before = $listBox.Items.Count
        Add-CommitsToBox
        if ($listBox.Items.Count -eq $before) {
            Show-InfoMessage '没有更早的存档了。'
        }
    })
    $ok.Add_Click({
        $item = $listBox.SelectedItem
        if ($null -eq $item) {
            Show-InfoMessage '请先单击选中一个存档。'
        } else {
            $form.Tag = $item.Hash
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
        }
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $listBox.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $form.Tag = $null
            $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
            $form.Close()
        }
    })

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# 添加自定义指令窗口。
# 返回值：一个含 Command/Name/Help/Danger 的对象；取消时返回 $null。
function Show-CustomCommandWindow {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '添加自定义指令'
    $form.Size = New-Object System.Drawing.Size(540, 330)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 2
    $root.RowCount = 6
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 130)))
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 12)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 42)))
    [void]$form.Controls.Add($root)

    $label1 = New-UiLabel '要执行的命令' 10 ([System.Drawing.FontStyle]::Bold)
    $label1.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($label1, 0, 0)
    $commandBox = New-Object System.Windows.Forms.TextBox
    $commandBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $commandBox.Font = New-UiFont 10
    $commandBox.BackColor = $script:ThemeColors['Card']
    $commandBox.ForeColor = $script:ThemeColors['Text']
    $commandBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($commandBox, 1, 0)

    $label2 = New-UiLabel '卡片短名' 10 ([System.Drawing.FontStyle]::Bold)
    $label2.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($label2, 0, 1)
    $nameBox = New-Object System.Windows.Forms.TextBox
    $nameBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $nameBox.Font = New-UiFont 10
    $nameBox.BackColor = $script:ThemeColors['Card']
    $nameBox.ForeColor = $script:ThemeColors['Text']
    $nameBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($nameBox, 1, 1)

    $label3 = New-UiLabel '完整中文解释' 10 ([System.Drawing.FontStyle]::Bold)
    $label3.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($label3, 0, 2)
    $helpBox = New-Object System.Windows.Forms.TextBox
    $helpBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $helpBox.Font = New-UiFont 10
    $helpBox.Multiline = $true
    $helpBox.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $helpBox.BackColor = $script:ThemeColors['Card']
    $helpBox.ForeColor = $script:ThemeColors['Text']
    $helpBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($helpBox, 1, 2)

    $dangerBox = New-Object System.Windows.Forms.CheckBox
    $dangerBox.Text = '这是危险操作（执行前需要输入“确认”）'
    $dangerBox.Font = New-UiFont 10
    $dangerBox.AutoSize = $true
    $dangerBox.ForeColor = $script:ThemeColors['Danger']
    $dangerBox.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($dangerBox, 1, 3)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 1, 5)

    $cancel = New-FlatButton '取消' 'normal' 92 34 10
    $ok = New-FlatButton '添加' 'accent' 92 34 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($ok)

    $form.CancelButton = $cancel
    $form.AcceptButton = $ok

    $form.Tag = $null
    $ok.Add_Click({
        if (-not $commandBox.Text.Trim()) {
            Show-InfoMessage '请填写要执行的命令。'
            return
        }
        if (-not $nameBox.Text.Trim()) {
            Show-InfoMessage '请填写卡片短名。'
            return
        }
        $form.Tag = [pscustomobject]@{
            Command = $commandBox.Text.Trim()
            Name    = $nameBox.Text.Trim()
            Help    = $helpBox.Text.Trim()
            Danger  = $dangerBox.Checked
        }
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $commandBox.Add_KeyDown({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() } })
    $nameBox.Add_KeyDown({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() } })
    $helpBox.Add_KeyDown({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) { $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() } })

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# ---------- 9. 仓库指令窗口 ----------

# 设置底部状态栏文字。
function Set-CommandStatus {
    param([string]$Text)
    if ($script:CommandStatusLabel) {
        $script:CommandStatusLabel.Text = $Text
    }
}

# 禁用/启用所有指令相关按钮，防止执行 Git 命令时重复点击。
function Set-CommandButtonsEnabled {
    param([bool]$Enabled)
    foreach ($button in $script:CommandButtonsAll) {
        $button.Enabled = $Enabled
    }
}

# 执行 Git 命令，并在完成后弹出“成功/失败”小提示。
function Run-GitAction {
    param(
        [string]$Repo,
        [string[]]$Arguments,
        [string]$StatusText,
        [string]$SuccessMessage,
        [string]$FailureMessage = '操作失败'
    )
    Set-CommandStatus "正在执行：$StatusText"
    Set-CommandButtonsEnabled $false

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $result = Invoke-Git $Repo $Arguments
    $stopwatch.Stop()

    Set-CommandButtonsEnabled $true
    Set-CommandStatus ("完成，用时 " + [Math]::Round($stopwatch.Elapsed.TotalSeconds, 2) + " 秒")

    if ($result.Error) {
        Show-ErrorMessage ($FailureMessage + '：' + $result.Output)
    } elseif ($SuccessMessage) {
        Show-InfoMessage $SuccessMessage
    }
    return $result
}

# 执行自定义固定命令，并弹出成功/失败提示。
function Run-ShellAction {
    param(
        [string]$Repo,
        [string]$Command,
        [string]$SuccessMessage
    )
    Set-CommandStatus "正在执行：$Command"
    Set-CommandButtonsEnabled $false

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $result = Invoke-ShellCommand $Repo $Command
    $stopwatch.Stop()

    Set-CommandButtonsEnabled $true
    Set-CommandStatus ("完成，用时 " + [Math]::Round($stopwatch.Elapsed.TotalSeconds, 2) + " 秒")

    if ($result.Error) {
        Show-ErrorMessage ('自定义指令执行失败：' + $result.Output)
    } elseif ($SuccessMessage) {
        Show-InfoMessage $SuccessMessage
    }
    return $result
}

# 弹出两个按钮的选择框：确认 / 取消。
function Show-TwoButtonPrompt {
    param(
        [string]$Title,
        [string]$Message,
        [string]$ConfirmText = '确认',
        [string]$CancelText = '取消'
    )
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(460, 180)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $label = New-UiLabel $Message 10
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 60
    $label.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$form.Controls.Add($label)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.Height = 56
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Padding = New-Object System.Windows.Forms.Padding(12)
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$form.Controls.Add($buttons)

    $cancel = New-FlatButton $CancelText 'normal' 100 36 10
    $confirm = New-FlatButton $ConfirmText 'accent' 110 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($confirm)

    $form.Tag = $false
    $confirm.Add_Click({ $form.Tag = $true; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $cancel.Add_Click({ $form.Tag = $false; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $form.CancelButton = $cancel
    $form.AcceptButton = $confirm

    $form.ShowDialog() | Out-Null
    return [bool]$form.Tag
}

# 弹出一个只读的多行文本窗口，用于“查看进度”和“查看改动”。
function Show-SimpleTextViewWindow {
    param(
        [string]$Title,
        [string[]]$Lines
    )
    $form = New-Object System.Windows.Forms.Form
    $form.Text = $Title
    $form.Size = New-Object System.Drawing.Size(700, 480)
    $form.MinimumSize = New-Object System.Drawing.Size(480, 320)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 2
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    [void]$form.Controls.Add($root)

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $textBox.Multiline = $true
    $textBox.ReadOnly = $true
    $textBox.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $textBox.WordWrap = $false
    $textBox.Font = New-UiFont 10
    $textBox.BackColor = $script:ThemeColors['Card']
    $textBox.ForeColor = $script:ThemeColors['Text']
    $textBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $textBox.Text = ($Lines -join "`r`n")
    [void]$root.Controls.Add($textBox, 0, 0)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 1)

    $close = New-FlatButton '关闭' 'accent' 100 36 10
    [void]$buttons.Controls.Add($close)
    $form.CancelButton = $close
    $close.Add_Click({ $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })

    $form.ShowDialog() | Out-Null
}

# 在面板中创建一组可勾选文件行。
function Add-CheckBoxRows {
    param(
        [System.Windows.Forms.FlowLayoutPanel]$Flow,
        $Items,
        [string[]]$SelectedPaths,
        [bool]$DisableUntracked = $false
    )
    foreach ($item in $Items) {
        $path = $item.Path
        $display = $path
        if ($item.Status) {
            $display = (Get-ChangeStatusChinese $item.Status) + '  ' + $path
        }
        $isDisabled = ($DisableUntracked -and $item.IsUntracked)
        if ($isDisabled) {
            $display += '（尚未跟踪，无法操作）'
        }

        $box = New-Object System.Windows.Forms.CheckBox
        $box.Text = $display
        $box.Font = New-UiFont 10
        if ($isDisabled) {
            $box.ForeColor = Blend-Color $script:ThemeColors['Text'] $script:ThemeColors['Back'] 0.45
        } else {
            $box.ForeColor = $script:ThemeColors['Text']
        }
        $box.BackColor = [System.Drawing.Color]::Transparent
        $box.AutoSize = $false
        $box.Height = 26
        $box.Width = [Math]::Max(100, $Flow.ClientSize.Width - 18)
        $box.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 2)
        $box.Tag = $path
        $box.CheckAlign = [System.Drawing.ContentAlignment]::MiddleRight
        $box.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
        $box.Enabled = -not $isDisabled
        if ($SelectedPaths -contains $path) { $box.Checked = $true }
        [void]$Flow.Controls.Add($box)
    }
}

# 文件勾选窗口：
# 上半部分显示“有改动的文件”，下半部分显示“其他文件”，每个文件右侧有勾选框。
function Show-FileChecklistWindow {
    param(
        [string]$Repo,
        [string]$Mode
    )
    $changed = @(Get-ChangedFiles $Repo)
    $allFiles = @(Get-AllFilesExceptGitignore $Repo)

    $changedMap = @{}
    foreach ($item in $changed) { $changedMap[$item.Path] = $item }

    $changedItems = @()
    foreach ($path in $allFiles) {
        if ($changedMap.ContainsKey($path)) {
            $changedItems += [pscustomobject]@{
                Path        = $path
                Status      = $changedMap[$path].Status
                IsUntracked = $changedMap[$path].IsUntracked
            }
        }
    }

    $otherItems = @()
    foreach ($path in $allFiles) {
        if (-not $changedMap.ContainsKey($path)) {
            $otherItems += [pscustomobject]@{ Path = $path; Status = $null; IsUntracked = $false }
        }
    }

    $disableUntracked = ($Mode -eq 'restore' -or $Mode -eq 'restore-source')

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '勾选文件'
    $form.Size = New-Object System.Drawing.Size(680, 600)
    $form.MinimumSize = New-Object System.Drawing.Size(520, 400)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 50)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    [void]$form.Controls.Add($root)

    $title = New-UiLabel '有改动的文件在上，其他文件在下；点右侧方框打勾或取消。' 10 ([System.Drawing.FontStyle]::Bold)
    $title.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($title, 0, 0)

    $changedFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $changedFlow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $changedFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $changedFlow.WrapContents = $false
    $changedFlow.AutoScroll = $true
    $changedFlow.BackColor = $script:ThemeColors['Card']
    $changedFlow.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($changedFlow, 0, 1)

    $otherFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $otherFlow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $otherFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $otherFlow.WrapContents = $false
    $otherFlow.AutoScroll = $true
    $otherFlow.BackColor = $script:ThemeColors['Card']
    $otherFlow.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($otherFlow, 0, 2)

    Add-CheckBoxRows $changedFlow $changedItems @() $disableUntracked
    Add-CheckBoxRows $otherFlow $otherItems @() $false

    # 让每个勾选框宽度跟随面板缩放。
    $changedFlow.Add_Resize({
        foreach ($control in $this.Controls) {
            if ($control -is [System.Windows.Forms.CheckBox]) { $control.Width = [Math]::Max(100, $this.ClientSize.Width - 18) }
        }
    })
    $otherFlow.Add_Resize({
        foreach ($control in $this.Controls) {
            if ($control -is [System.Windows.Forms.CheckBox]) { $control.Width = [Math]::Max(100, $this.ClientSize.Width - 18) }
        }
    })

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $clear = New-FlatButton '全不选' 'normal' 92 36 10
    $all = New-FlatButton '全选' 'normal' 92 36 10
    $ok = New-FlatButton '确定' 'accent' 92 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($clear)
    [void]$buttons.Controls.Add($all)
    [void]$buttons.Controls.Add($ok)

    $form.AcceptButton = $ok
    $form.CancelButton = $cancel
    $form.Tag = $null

    $all.Add_Click({
        foreach ($flow in @($changedFlow, $otherFlow)) {
            foreach ($control in $flow.Controls) {
                if ($control -is [System.Windows.Forms.CheckBox] -and $control.Enabled) { $control.Checked = $true }
            }
        }
    })
    $clear.Add_Click({
        foreach ($flow in @($changedFlow, $otherFlow)) {
            foreach ($control in $flow.Controls) {
                if ($control -is [System.Windows.Forms.CheckBox]) { $control.Checked = $false }
            }
        }
    })
    $ok.Add_Click({
        $selected = @()
        foreach ($flow in @($changedFlow, $otherFlow)) {
            foreach ($control in $flow.Controls) {
                if ($control -is [System.Windows.Forms.CheckBox] -and $control.Enabled -and $control.Checked) {
                    $selected += [string]$control.Tag
                }
            }
        }
        if ($selected.Count -eq 0) {
            Show-InfoMessage '请至少勾选一个文件。'
            return
        }
        $form.Tag = $selected
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    $form.ShowDialog() | Out-Null
    if ($null -eq $form.Tag) { return $null }
    return @($form.Tag)
}

# 删除最新存档前的二选一确认窗口。
function Show-DeleteCommitPrompt {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '删除最新存档'
    $form.Size = New-Object System.Drawing.Size(520, 220)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $label = New-UiLabel '删除最新存档时，请选择是否保留当前文件改动。' 10 ([System.Drawing.FontStyle]::Bold)
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 70
    $label.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$form.Controls.Add($label)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.Height = 72
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Padding = New-Object System.Windows.Forms.Padding(12)
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$form.Controls.Add($buttons)

    $cancel = New-FlatButton '取消' 'normal' 100 40 10
    $hard = New-FlatButton '连同改动一起删除（危险）' 'danger' 190 40 10
    $soft = New-FlatButton '保留文件改动' 'accent' 130 40 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($hard)
    [void]$buttons.Controls.Add($soft)

    $form.Tag = 'cancel'
    $soft.Add_Click({ $form.Tag = 'soft'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $hard.Add_Click({ $form.Tag = 'hard'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $cancel.Add_Click({ $form.Tag = 'cancel'; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $form.CancelButton = $cancel

    $form.ShowDialog() | Out-Null
    return [string]$form.Tag
}

# 删除最新一条存档。Mode: soft=保留改动；hard=连同改动一起删除。
function Reset-LatestCommit {
    param(
        [string]$Repo,
        [string]$Mode
    )
    if ($Mode -eq 'soft') {
        $result = Invoke-Git $Repo @('reset', '--soft', 'HEAD~1')
        if ($result.Error) {
            Show-ErrorMessage ('删除失败：' + $result.Output)
        } else {
            Show-InfoMessage '删除成功！文件改动已保留在暂存区。'
        }
        return $result
    }

    $confirmed = Show-ConfirmWindow '危险操作：连同改动一起删除' '将执行 git reset --hard HEAD~1，当前所有未存档改动都会被永久删除，且不可恢复。' '请在下方输入“确认”二字后执行。'
    if (-not $confirmed) { return $null }
    $result = Invoke-Git $Repo @('reset', '--hard', 'HEAD~1')
    if ($result.Error) {
        Show-ErrorMessage ('删除失败：' + $result.Output)
    } else {
        Show-InfoMessage '删除成功！'
    }
    return $result
}

# 历史存档窗口：显示最近 15 条，可回档、删除最新存档或打开“全部存档”窗口。
function Show-HistoryWindow {
    param([string]$Repo)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '历史存档'
    $form.Size = New-Object System.Drawing.Size(700, 540)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 28)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel '最近 15 条存档（最新在最上面）' 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listBox.Font = New-UiFont 10
    $listBox.BackColor = $script:ThemeColors['Card']
    $listBox.ForeColor = $script:ThemeColors['Text']
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $listBox.DisplayMember = 'Display'
    [void]$root.Controls.Add($listBox, 0, 1)

    $selectedLabel = New-UiLabel '尚未选择存档' 9
    $selectedLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $selectedLabel.ForeColor = $script:ThemeColors['Accent']
    [void]$root.Controls.Add($selectedLabel, 0, 2)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 40 10
    $delete = New-FlatButton '删除存档' 'danger' 110 40 10
    $more = New-FlatButton '更多存档' 'normal' 110 40 10
    $rollback = New-FlatButton '回档' 'accent' 92 40 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($delete)
    [void]$buttons.Controls.Add($more)
    [void]$buttons.Controls.Add($rollback)

    $form.CancelButton = $cancel
    $script:HistoryHeadHash = Get-RepoHeadHash $Repo
    $delete.Enabled = $false

    $reloadList = {
        $listBox.Items.Clear()
        $commits = @(Get-RecentCommits $Repo 15 0)
        foreach ($commit in $commits) {
            $display = '{0}  {1}  {2}（{3}）' -f $commit.Hash, $commit.Date, $commit.Subject, $commit.Author
            [void]$listBox.Items.Add([pscustomobject]@{ Display = $display; Hash = $commit.Hash })
        }
        if ($listBox.Items.Count -eq 0) {
            $prompt.Text = '这个仓库还没有任何存档。'
        } else {
            $prompt.Text = '最近 15 条存档（最新在最上面）'
        }
    }
    & $reloadList

    $script:HistorySelectedHash = $null
    $listBox.Add_SelectedIndexChanged({
        if ($listBox.SelectedItem) {
            $script:HistorySelectedHash = $listBox.SelectedItem.Hash
            if ($script:HistorySelectedHash -eq $script:HistoryHeadHash) {
                $delete.Enabled = $true
                $selectedLabel.Text = '已选择存档：' + $script:HistorySelectedHash
            } else {
                $delete.Enabled = $false
                $selectedLabel.Text = '已选择存档：' + $script:HistorySelectedHash + '（只能删除最新一条存档）'
            }
        }
    })

    $more.Add_Click({
        $newHash = Show-AllHistoryWindow $Repo
        if ($null -ne $newHash) {
            $script:HistorySelectedHash = $newHash
            if ($newHash -eq $script:HistoryHeadHash) {
                $delete.Enabled = $true
                $selectedLabel.Text = '已选择存档：' + $newHash
            } else {
                $delete.Enabled = $false
                $selectedLabel.Text = '已选择存档：' + $newHash + '（只能删除最新一条存档）'
            }
            foreach ($item in $listBox.Items) {
                if ($item.Hash -eq $newHash) {
                    $listBox.SelectedItem = $item
                    break
                }
            }
        }
    })

    $rollback.Add_Click({
        $hash = $script:HistorySelectedHash
        if (-not $hash -and $listBox.SelectedItem) { $hash = $listBox.SelectedItem.Hash }
        if (-not $hash) {
            Show-InfoMessage '请先选择一个存档。'
            return
        }
        $confirmed = Show-ConfirmWindow '回档' "将用存档 $hash 覆盖当前文件夹中的文件。" '这会覆盖当前工作区内容，请确认已经知道这一点。'
        if (-not $confirmed) { return }
        $result = Run-GitAction $Repo @('restore', '--source', $hash, '.') '回档' '回档成功！' '回档失败'
        if ($result.Error) { return }

        $choice = Show-TwoButtonPrompt '回档成功' '是否立即把回档结果存档？' '立即存档回档结果' '保持现状'
        if ($choice) {
            $addResult = Invoke-Git $Repo @('add', '-A')
            if ($addResult.Error) {
                Show-ErrorMessage ('暂存回档结果失败：' + $addResult.Output)
            } else {
                $commitResult = Invoke-Git $Repo @('commit', '-m', ('回档到 ' + $hash))
                if ($commitResult.Error) {
                    Show-ErrorMessage ('存档失败：' + $commitResult.Output)
                } else {
                    Show-InfoMessage '存档成功！'
                }
            }
            Update-CommandInfo
        } else {
            Show-InfoMessage '这些文件相对当前存档仍有差异，属正常现象；需要时可点“存档”。'
        }
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })

    $delete.Add_Click({
        if ($script:HistorySelectedHash -ne $script:HistoryHeadHash) {
            Show-InfoMessage '只能删除最新一条存档。'
            return
        }
        $mode = Show-DeleteCommitPrompt
        if ($mode -eq 'cancel') { return }
        $resetResult = Reset-LatestCommit $Repo $mode
        if ($resetResult -and -not $resetResult.Error) {
            & $reloadList
            $script:HistoryHeadHash = Get-RepoHeadHash $Repo
            $delete.Enabled = $false
            Update-CommandInfo
        }
    })

    $cancel.Add_Click({ $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $form.ShowDialog() | Out-Null
}

# 全部存档窗口：所有存档按时间从新到旧排列，滚动显示，并可删除最新存档。
function Show-AllHistoryWindow {
    param([string]$Repo)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '全部存档'
    $form.Size = New-Object System.Drawing.Size(780, 620)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 3
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel '全部存档（最新在最上面）' 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listBox.Font = New-UiFont 10
    $listBox.BackColor = $script:ThemeColors['Card']
    $listBox.ForeColor = $script:ThemeColors['Text']
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $listBox.DisplayMember = 'Display'
    [void]$root.Controls.Add($listBox, 0, 1)

    $script:HistoryHeadHash = Get-RepoHeadHash $Repo
    $reloadAll = {
        $listBox.Items.Clear()
        $commits = @(Get-RecentCommits $Repo 10000 0)
        foreach ($commit in $commits) {
            $display = '{0}  {1}  {2}（{3}）' -f $commit.Hash, $commit.Date, $commit.Subject, $commit.Author
            [void]$listBox.Items.Add([pscustomobject]@{ Display = $display; Hash = $commit.Hash })
        }
    }
    & $reloadAll

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 2)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $delete = New-FlatButton '删除存档' 'danger' 110 36 10
    $ok = New-FlatButton '确定' 'accent' 92 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($delete)
    [void]$buttons.Controls.Add($ok)

    $form.AcceptButton = $ok
    $form.CancelButton = $cancel
    $form.Tag = $null
    $delete.Enabled = $false

    $listBox.Add_SelectedIndexChanged({
        if ($listBox.SelectedItem) {
            $delete.Enabled = ($listBox.SelectedItem.Hash -eq $script:HistoryHeadHash)
        } else {
            $delete.Enabled = $false
        }
    })
    $ok.Add_Click({
        $item = $listBox.SelectedItem
        if ($null -eq $item) {
            Show-InfoMessage '请先选择一个存档。'
            return
        }
        $form.Tag = $item.Hash
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })
    $delete.Add_Click({
        if (-not $listBox.SelectedItem -or $listBox.SelectedItem.Hash -ne $script:HistoryHeadHash) {
            Show-InfoMessage '只能删除最新一条存档。'
            return
        }
        $mode = Show-DeleteCommitPrompt
        if ($mode -eq 'cancel') { return }
        $resetResult = Reset-LatestCommit $Repo $mode
        if ($resetResult -and -not $resetResult.Error) {
            & $reloadAll
            $script:HistoryHeadHash = Get-RepoHeadHash $Repo
            $delete.Enabled = $false
            Update-CommandInfo
        }
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# 旧存档文件勾选窗口：列出某个版本里的所有文件。
function Show-OldFileChecklistWindow {
    param(
        [string]$Repo,
        [string]$Sha
    )
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '选择旧文件'
    $form.Size = New-Object System.Drawing.Size(680, 600)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 3
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel ('存档 ' + $Sha + ' 中的文件（可多选）') 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $flow = New-Object System.Windows.Forms.FlowLayoutPanel
    $flow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $flow.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $flow.WrapContents = $false
    $flow.AutoScroll = $true
    $flow.BackColor = $script:ThemeColors['Card']
    $flow.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($flow, 0, 1)

    $fileResult = Invoke-Git $Repo @('ls-tree', '-r', '--name-only', $Sha)
    $filePaths = @()
    if (-not $fileResult.Error) {
        $filePaths = @($fileResult.Output -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    $items = @()
    foreach ($path in $filePaths) { $items += [pscustomobject]@{ Path = $path; Status = $null } }
    Add-CheckBoxRows $flow $items @()

    $flow.Add_Resize({
        foreach ($control in $this.Controls) {
            if ($control -is [System.Windows.Forms.CheckBox]) { $control.Width = [Math]::Max(100, $this.ClientSize.Width - 18) }
        }
    })

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 2)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $ok = New-FlatButton '确定' 'accent' 92 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($ok)

    $form.AcceptButton = $ok
    $form.CancelButton = $cancel
    $form.Tag = $null
    $ok.Add_Click({
        $selected = @()
        foreach ($control in $flow.Controls) {
            if ($control -is [System.Windows.Forms.CheckBox] -and $control.Checked) {
                $selected += [string]$control.Tag
            }
        }
        if ($selected.Count -eq 0) {
            Show-InfoMessage '请至少选择一个文件。'
            return
        }
        $form.Tag = $selected
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    $form.ShowDialog() | Out-Null
    if ($null -eq $form.Tag) { return $null }
    return @($form.Tag)
}

# 把旧存档里的文件导出到临时目录，并用记事本打开。
function Open-OldFiles {
    param(
        [string]$Repo,
        [string]$Sha,
        [string[]]$Files
    )
    $tempDir = Join-Path $env:TEMP ('gma_show_' + [System.Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $tempDir -Force)
    $i = 0
    foreach ($file in $Files) {
        $i++
        $result = Invoke-Git $Repo @('show', ($Sha + ':' + $file))
        if ($result.Error) {
            Show-ErrorMessage ('无法读取文件：' + $file + ' ' + $result.Output)
            continue
        }
        $name = [System.IO.Path]::GetFileName($file)
        if (-not $name) { $name = 'file' }
        $tempFile = Join-Path $tempDir ('{0}_{1}' -f $i, $name)
        [System.IO.File]::WriteAllText($tempFile, $result.Output, (New-Object System.Text.UTF8Encoding($true)))
        # 用系统默认程序打开导出后的临时文件；常见情况下就是记事本。
        Start-Process $tempFile
    }
}

# 获取所有本地分支。
function Get-LocalBranches {
    param([string]$Repo)
    $branches = @()
    $current = Get-RepoBranch $Repo
    $format = '%(refname:short)|%(objectname:short)|%(contents:subject)'
    $result = Invoke-Git $Repo @('for-each-ref', ('--format=' + $format), 'refs/heads')
    if ($result.Error) { return $branches }

    foreach ($line in ($result.Output -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $parts = $line -split '\|', 3
        if ($parts.Count -lt 1 -or -not $parts[0]) { continue }
        $name = $parts[0]
        $hash = ''
        $subject = ''
        if ($parts.Count -ge 2) { $hash = $parts[1] }
        if ($parts.Count -ge 3) { $subject = $parts[2] }
        $branches += [pscustomobject]@{
            Name      = $name
            Hash      = $hash
            Subject   = $subject
            IsCurrent = ($name -eq $current)
        }
    }
    return @($branches)
}

# 校验分支名。
function Test-ValidBranchName {
    param([string]$Name)
    if (-not $Name -or $Name.Trim() -eq '') { return $false }
    # 禁止空格以及这些非法字符：~ ^ : ? * [ ] \
    if ($Name -match '[ ~^:?*\[\]\\]') { return $false }
    return $true
}

# 新建分支窗口：输入名称 + 是否创建后立即切换。
function Show-NewBranchWindow {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '新建分支'
    $form.Size = New-Object System.Drawing.Size(520, 240)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 4
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 38)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 34)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 48)))
    [void]$form.Controls.Add($root)

    $label = New-UiLabel '分支名不能为空，不能含空格或 ~ ^ : ? * [ ] \ 等字符。' 10 ([System.Drawing.FontStyle]::Bold)
    $label.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($label, 0, 0)

    $textBox = New-Object System.Windows.Forms.TextBox
    $textBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $textBox.Font = New-UiFont 11
    $textBox.BackColor = $script:ThemeColors['Card']
    $textBox.ForeColor = $script:ThemeColors['Text']
    $textBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$root.Controls.Add($textBox, 0, 1)

    $switchBox = New-Object System.Windows.Forms.CheckBox
    $switchBox.Text = '创建后立即切换'
    $switchBox.Font = New-UiFont 10
    $switchBox.AutoSize = $true
    $switchBox.Checked = $true
    $switchBox.ForeColor = $script:ThemeColors['Text']
    $switchBox.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($switchBox, 0, 2)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 3)

    $cancel = New-FlatButton '取消' 'normal' 92 36 10
    $ok = New-FlatButton '确定' 'accent' 92 36 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($ok)

    $form.AcceptButton = $ok
    $form.CancelButton = $cancel
    $form.Tag = $null
    $ok.Add_Click({
        $name = $textBox.Text.Trim()
        if (-not (Test-ValidBranchName $name)) {
            Show-InfoMessage '分支名不合法，不能为空，也不能包含空格或 ~ ^ : ? * [ ] \ 等字符。'
            return
        }
        $form.Tag = [pscustomobject]@{ Name = $name; Switch = $switchBox.Checked }
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })
    $cancel.Add_Click({ $form.Tag = $null; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    $form.ShowDialog() | Out-Null
    return $form.Tag
}

# 切换分支前遇到未存档改动的三选一提示。
function Show-SwitchBranchPrompt {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '切换分支'
    $form.Size = New-Object System.Drawing.Size(560, 220)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $label = New-UiLabel '当前有未存档改动，切换可能失败或被带到新分支。建议先存档。' 10
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 64
    $label.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$form.Controls.Add($label)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.Height = 76
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Padding = New-Object System.Windows.Forms.Padding(12)
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$form.Controls.Add($buttons)

    $cancel = New-FlatButton '取消' 'normal' 90 40 10
    $direct = New-FlatButton '直接切换' 'normal' 110 40 10
    $commitFirst = New-FlatButton '先存档再切换' 'accent' 130 40 10
    [void]$buttons.Controls.Add($cancel)
    [void]$buttons.Controls.Add($direct)
    [void]$buttons.Controls.Add($commitFirst)

    $form.Tag = 'cancel'
    $commitFirst.Add_Click({ $form.Tag = 'commit'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $direct.Add_Click({ $form.Tag = 'direct'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $cancel.Add_Click({ $form.Tag = 'cancel'; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $form.CancelButton = $cancel

    $form.ShowDialog() | Out-Null
    return [string]$form.Tag
}

# 执行切换分支；失败时回退到 git checkout。
function Switch-GitBranch {
    param(
        [string]$Repo,
        [string]$Branch
    )
    $result = Invoke-Git $Repo @('switch', $Branch)
    if ($result.Error) {
        $result = Invoke-Git $Repo @('checkout', '-q', $Branch)
    }
    return $result
}

# 分支管理窗口。
function Show-BranchWindow {
    param([string]$Repo)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '分支管理'
    $form.Size = New-Object System.Drawing.Size(760, 560)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 3
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 28)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
    [void]$form.Controls.Add($root)

    $prompt = New-UiLabel '本地分支（当前分支带“当前”标记）' 10 ([System.Drawing.FontStyle]::Bold)
    $prompt.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$root.Controls.Add($prompt, 0, 0)

    $listBox = New-Object System.Windows.Forms.ListBox
    $listBox.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listBox.Font = New-UiFont 10
    $listBox.BackColor = $script:ThemeColors['Card']
    $listBox.ForeColor = $script:ThemeColors['Text']
    $listBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $listBox.DisplayMember = 'Display'
    [void]$root.Controls.Add($listBox, 0, 1)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Fill
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.WrapContents = $false
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$root.Controls.Add($buttons, 0, 2)

    $close = New-FlatButton '关闭' 'normal' 92 42 10
    $refresh = New-FlatButton '刷新' 'normal' 92 42 10
    $delete = New-FlatButton '删除分支' 'danger' 110 42 10
    $switch = New-FlatButton '切换分支' 'accent' 110 42 10
    $new = New-FlatButton '新建分支' 'accent' 110 42 10
    [void]$buttons.Controls.Add($close)
    [void]$buttons.Controls.Add($refresh)
    [void]$buttons.Controls.Add($delete)
    [void]$buttons.Controls.Add($switch)
    [void]$buttons.Controls.Add($new)

    $form.CancelButton = $close
    $delete.Enabled = $false

    $reload = {
        $listBox.Items.Clear()
        $branches = @(Get-LocalBranches $Repo)
        $current = $null
        foreach ($branch in $branches) {
            $tag = ''
            if ($branch.IsCurrent) { $tag = '  [当前]'; $current = $branch }
            $display = $branch.Name + '  ' + $branch.Hash + '  ' + $branch.Subject + $tag
            [void]$listBox.Items.Add([pscustomobject]@{
                Display   = $display
                Name      = $branch.Name
                Hash      = $branch.Hash
                Subject   = $branch.Subject
                IsCurrent = $branch.IsCurrent
            })
        }
        if ($current) {
            $currentItem = $listBox.Items | Where-Object { $_.IsCurrent } | Select-Object -First 1
            if ($currentItem) { $listBox.SelectedItem = $currentItem }
        }
    }
    & $reload

    $listBox.Add_SelectedIndexChanged({
        if ($listBox.SelectedItem) {
            $delete.Enabled = (-not $listBox.SelectedItem.IsCurrent)
        } else {
            $delete.Enabled = $false
        }
    })

    $new.Add_Click({
        $result = Show-NewBranchWindow
        if ($null -eq $result) { return }
        $exists = @(Get-LocalBranches $Repo | Where-Object { $_.Name -eq $result.Name })
        if ($exists.Count -gt 0) {
            Show-InfoMessage '分支名已存在，请换一个。'
            return
        }
        $create = Invoke-Git $Repo @('branch', $result.Name)
        if ($create.Error) {
            Show-ErrorMessage ('创建分支失败：' + $create.Output)
            return
        }
        if ($result.Switch) {
            $switchResult = Switch-GitBranch $Repo $result.Name
            if ($switchResult.Error) {
                Show-ErrorMessage ('分支已创建，但切换失败：' + $switchResult.Output)
            } else {
                Show-InfoMessage '分支已创建并切换！'
            }
        } else {
            Show-InfoMessage '分支已创建！'
        }
        & $reload
        Update-CommandInfo
    })

    $switch.Add_Click({
        $item = $listBox.SelectedItem
        if ($null -eq $item) { Show-InfoMessage '请先选择一个分支。'; return }
        if ($item.IsCurrent) { Show-InfoMessage '你已经在这个分支上。'; return }

        $changed = @(Get-ChangedFiles $Repo)
        if ($changed.Count -gt 0) {
            $mode = Show-SwitchBranchPrompt
            if ($mode -eq 'cancel') { return }
            if ($mode -eq 'commit') {
                $committed = Start-CommitFlow
                if (-not $committed) { return }
            }
        }
        $result = Switch-GitBranch $Repo $item.Name
        if ($result.Error) {
            Show-ErrorMessage ('切换分支失败：' + $result.Output)
        } else {
            Show-InfoMessage ('已切换到分支 ' + $item.Name + '！')
            & $reload
            Update-CommandInfo
        }
    })

    $delete.Add_Click({
        $item = $listBox.SelectedItem
        if ($null -eq $item) { Show-InfoMessage '请先选择一个分支。'; return }
        if ($item.IsCurrent) { Show-InfoMessage '不能删除当前所在分支。'; return }

        $mergedList = Invoke-Git $Repo @('branch', '--merged', 'HEAD')
        $mergedNames = @()
        if (-not $mergedList.Error) {
            $mergedNames = @($mergedList.Output -split "`r?`n" | ForEach-Object { $_.Trim().TrimStart('*').Trim() } | Where-Object { $_ })
        }
        if ($mergedNames -contains $item.Name) {
            $ok = Show-TwoButtonPrompt '删除分支' ('确定删除已合并分支 ' + $item.Name + ' 吗？') '删除' '取消'
            if (-not $ok) { return }
            $result = Invoke-Git $Repo @('branch', '-d', $item.Name)
        } else {
            $confirmed = Show-ConfirmWindow '删除未合并分支' ('分支 ' + $item.Name + ' 有未合并的存档，删除将永久丢失。') '请在下方输入“确认”二字后执行。'
            if (-not $confirmed) { return }
            $result = Invoke-Git $Repo @('branch', '-D', $item.Name)
        }
        if ($result.Error) {
            Show-ErrorMessage ('删除分支失败：' + $result.Output)
        } else {
            Show-InfoMessage '分支已删除！'
            & $reload
            Update-CommandInfo
        }
    })

    $refresh.Add_Click({ & $reload })
    $close.Add_Click({ $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $form.ShowDialog() | Out-Null
}

# 根据 Id 找到内置指令对象。
function Get-CommandObjectById {
    param([int]$Id)
    foreach ($cmd in $script:BuiltinCommands) {
        if ($cmd.Id -eq $Id) { return $cmd }
    }
    foreach ($cmd in $script:MoreCommands) {
        if ($cmd.Id -eq $Id) { return $cmd }
    }
    return $null
}

# 刷新指令窗口顶部信息卡片。
function Update-CommandInfo {
    $repo = $script:CurrentRepo
    if (-not $repo) { return }

    $isGit = Test-IsGitRepo $repo
    $branch = Get-RepoBranch $repo
    $changes = Get-RepoChangeStats $repo
    $lastCommit = Get-LastCommitText $repo
    $identity = Get-GitIdentity $repo

    $showRecovered = ($script:RecoveredRepoPath -and $script:RecoveredRepoPath -eq $repo)
    $y = 6
    if ($script:InfoRecoveredLabel) {
        if ($showRecovered) {
            $script:InfoRecoveredLabel.Text = '已恢复上次的仓库：' + $repo
            $script:InfoRecoveredLabel.ForeColor = $script:ThemeColors['Accent']
            $script:InfoRecoveredLabel.Visible = $true
            $y += 24
        } else {
            $script:InfoRecoveredLabel.Visible = $false
        }
    }
    if ($script:InfoPathLabel) {
        $script:InfoPathLabel.Text = '仓库路径：' + $repo
        $script:InfoPathLabel.Location = New-Object System.Drawing.Point(12, $y)
        $y += 26
    }
    if ($script:InfoBranchLabel) {
        if ($isGit -and $branch) {
            $script:InfoBranchLabel.Text = '当前分支：' + $branch
        } elseif ($isGit) {
            $script:InfoBranchLabel.Text = '当前分支：尚无分支'
        } else {
            $script:InfoBranchLabel.Text = '当前分支：未初始化'
        }
        $script:InfoBranchLabel.Location = New-Object System.Drawing.Point(12, $y)
        $y += 26
    }
    if ($script:InfoChangesLabel) {
        if ($isGit) {
            $script:InfoChangesLabel.Text = ('未存档改动：M={0}  A={1}  D={2}' -f $changes.M, $changes.A, $changes.D)
        } else {
            $script:InfoChangesLabel.Text = '未存档改动：未初始化'
        }
        $script:InfoChangesLabel.Location = New-Object System.Drawing.Point(12, $y)
        $y += 26
    }
    if ($script:InfoLastCommitLabel) {
        $script:InfoLastCommitLabel.Text = '最近存档：' + $lastCommit
        $script:InfoLastCommitLabel.Location = New-Object System.Drawing.Point(12, $y)
        $y += 26
    }
    if ($script:InfoIdentityLabel) {
        if ($identity.IsSet) {
            $script:InfoIdentityLabel.Text = '作者身份：已设置 ✓'
            $script:InfoIdentityLabel.ForeColor = [System.Drawing.Color]::FromArgb(16, 124, 16)
        } else {
            $script:InfoIdentityLabel.Text = '作者身份：未设置 ⚠'
            $script:InfoIdentityLabel.ForeColor = $script:ThemeColors['Danger']
        }
        $script:InfoIdentityLabel.Location = New-Object System.Drawing.Point(12, $y)
    }
}

# 重新读取 custom.txt 并重建指令卡片网格。
function Reload-CommandGrid {
    $script:CustomCommands = @(Read-CustomCommands)
    Build-CommandGrid
}

# 构建指令卡片网格：主指令 + 自定义指令 + 更多 + 添加自定义指令。
function Build-CommandGrid {
    $panel = $script:CommandGridPanel
    if (-not $panel) { return }
    [void]$panel.Controls.Clear()

    $script:CommandGridButtons = @()
    $script:CommandButtonsAll = @()
    $script:CommandActions = @{}

    $mainCommands = @($script:BuiltinCommands | Where-Object { $_.Id -le 6 })
    foreach ($cmd in $mainCommands) {
        Add-CommandCardButton $panel $cmd ('b' + $cmd.Id)
    }

    $i = 0
    foreach ($cmd in $script:CustomCommands) {
        $i++
        $wrapped = [pscustomobject]@{
            Id      = 100 + $i
            Name    = $cmd.Name
            Help    = $cmd.Help
            Custom  = $true
            Command = $cmd.Command
            Danger  = $cmd.Danger
        }
        Add-CommandCardButton $panel $wrapped ('c' + $i)
    }

    $moreButton = New-FlatButton '更多' 'normal' 190 58 10
    $moreButton.Margin = New-Object System.Windows.Forms.Padding(4)
    $moreButton.Name = 'more'
    $moreButton.AccessibleDescription = '点开或收起：撤销改动、旧档覆盖、编辑忽略名单、设置身份、初始化'
    $script:CommandToolTip.SetToolTip($moreButton, $moreButton.AccessibleDescription)
    $moreButton.Add_MouseEnter({ $script:CommandDescriptionLabel.Text = $this.AccessibleDescription })
    $moreButton.Add_Click({ $script:MorePanel.Visible = -not $script:MorePanel.Visible })
    [void]$panel.Controls.Add($moreButton)
    $script:CommandGridButtons += $moreButton
    $script:CommandButtonsAll += $moreButton

    $plus = New-FlatButton '＋ 添加自定义指令' 'accent' 190 58 10
    $plus.Margin = New-Object System.Windows.Forms.Padding(4)
    $plus.Name = 'plus'
    $script:CommandToolTip.SetToolTip($plus, '添加你自己的固定 Git 命令')
    $plus.Add_MouseEnter({ $script:CommandDescriptionLabel.Text = '添加自定义指令：填写一条固定命令、短名和解释。' })
    $plus.Add_Click({
        Invoke-Safely {
            $newCommand = Show-CustomCommandWindow
            if ($null -ne $newCommand) {
                $script:CustomCommands += $newCommand
                Write-CustomCommands $script:CustomCommands
                Reload-CommandGrid
                Show-InfoMessage '自定义指令已添加。'
            }
        }
    })
    [void]$panel.Controls.Add($plus)
    $script:CommandGridButtons += $plus
    $script:CommandButtonsAll += $plus

    # “更多”面板：默认收起。
    $morePanel = New-Object System.Windows.Forms.Panel
    $morePanel.Height = 156
    $morePanel.Width = $panel.ClientSize.Width - 8
    $morePanel.Visible = $false
    $morePanel.BackColor = $script:ThemeColors['Back']
    $morePanel.Margin = New-Object System.Windows.Forms.Padding(4)
    $morePanel.Tag = 'more-panel'

    $moreFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $moreFlow.Dock = [System.Windows.Forms.DockStyle]::Fill
    $moreFlow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $moreFlow.WrapContents = $true
    $moreFlow.AutoScroll = $true
    $moreFlow.BackColor = $script:ThemeColors['Back']
    [void]$morePanel.Controls.Add($moreFlow)

    foreach ($cmd in $script:MoreCommands) {
        $button = New-FlatButton $cmd.Name 'normal' 150 42 10
        $button.Margin = New-Object System.Windows.Forms.Padding(4)
        $button.Name = 'm' + $cmd.Id
        $button.AccessibleDescription = $cmd.Help
        $script:CommandActions[$button.Name] = $cmd
        $script:CommandToolTip.SetToolTip($button, $cmd.Help)
        $button.Add_MouseEnter({ $script:CommandDescriptionLabel.Text = $this.AccessibleDescription })
        $button.Add_Click({
            Invoke-Safely {
                $key = [string]$this.Name
                $command = $script:CommandActions[$key]
                $script:CommandDescriptionLabel.Text = $command.Help
                Invoke-CommandAction $command
            }
        })
        [void]$moreFlow.Controls.Add($button)
        $script:CommandButtonsAll += $button
    }

    [void]$panel.Controls.Add($morePanel)
    $script:MorePanel = $morePanel
    Layout-CommandCards
}

# 向网格添加一个指令卡片按钮。
function Add-CommandCardButton {
    param(
        [System.Windows.Forms.FlowLayoutPanel]$Panel,
        $Command,
        [string]$Key
    )
    $button = New-FlatButton $Command.Name 'normal' 190 58 10
    $button.Margin = New-Object System.Windows.Forms.Padding(4)
    $button.Name = $Key
    $button.AccessibleDescription = $Command.Help
    $script:CommandActions[$Key] = $Command
    $script:CommandToolTip.SetToolTip($button, $Command.Help)
    $button.Add_MouseEnter({ $script:CommandDescriptionLabel.Text = $this.AccessibleDescription })
    $button.Add_MouseLeave({ $script:CommandDescriptionLabel.Text = '悬停或点击某张指令卡片，可在这里查看它的完整解释。' })
    $button.Add_Click({
        Invoke-Safely {
            $key = [string]$this.Name
            $command = $script:CommandActions[$key]
            $script:CommandDescriptionLabel.Text = $command.Help
            Invoke-CommandAction $command
        }
    })
    [void]$Panel.Controls.Add($button)
    $script:CommandGridButtons += $button
    $script:CommandButtonsAll += $button
}

# 根据窗口宽度自动排列主指令卡片，并更新“更多”面板宽度。
function Layout-CommandCards {
    $panel = $script:CommandGridPanel
    if (-not $panel -or $panel.ClientSize.Width -le 0) { return }

    if ($script:CommandGridButtons -and $script:CommandGridButtons.Count -gt 0) {
        $columns = [int][Math]::Floor($panel.ClientSize.Width / 210)
        if ($columns -lt 2) { $columns = 2 }
        if ($columns -gt 4) { $columns = 4 }
        $available = $panel.ClientSize.Width - 8
        $width = [int][Math]::Floor(($available / $columns) - 8)
        foreach ($button in $script:CommandGridButtons) {
            $button.Width = $width
        }
    }
    if ($script:MorePanel) {
        $script:MorePanel.Width = [Math]::Max(200, $panel.ClientSize.Width - 8)
    }
}

# 执行一个指令（内置、自定义或“更多”面板中的指令）。
function Invoke-CommandAction {
    param($Cmd)
    $repo = $script:CurrentRepo
    if (-not $repo) { return }

    if ($Cmd.Custom) {
        if ($Cmd.Danger) {
            $confirmed = Show-ConfirmWindow '执行危险自定义指令' "即将执行：`r`n`r`n$($Cmd.Command)" '这是一条自定义的固定命令。'
            if (-not $confirmed) { return }
        }
        Run-ShellAction $repo $Cmd.Command '自定义指令执行成功！' | Out-Null
        Update-CommandInfo
        return
    }

    switch ($Cmd.Id) {
        1 {
            $changed = @(Get-ChangedFiles $repo)
            if ($changed.Count -eq 0) {
                Show-InfoMessage '当前没有改动但未存档的文件。'
            } else {
                $names = @($changed | ForEach-Object { Format-ChangeProgressLine $_ })
                Show-SimpleTextViewWindow '查看进度' $names
            }
        }
        2 {
            $lines = @(Get-DiffSummary $repo)
            Show-SimpleTextViewWindow '查看改动' $lines
        }
        3 {
            $files = Show-FileChecklistWindow $repo 'add'
            if ($null -eq $files -or $files.Count -eq 0) { return }
            $changeMap = @{}
            foreach ($item in @(Get-ChangedFiles $repo)) { $changeMap[$item.Path] = $item }
            $deletedFiles = @()
            $normalFiles = @()
            foreach ($file in $files) {
                if ($changeMap.ContainsKey($file) -and $changeMap[$file].Status -eq 'D') {
                    $deletedFiles += $file
                } else {
                    $normalFiles += $file
                }
            }

            $addOk = $true
            $addErrorText = ''
            if ($normalFiles.Count -gt 0) {
                $addResult = Run-GitAction $repo (@('add', '--') + $normalFiles) '勾选文件' '勾选成功！' '勾选失败'
                if ($addResult.Error) { $addOk = $false; $addErrorText += $addResult.Output }
            }
            if ($deletedFiles.Count -gt 0) {
                $delResult = Run-GitAction $repo (@('add', '-A', '--') + $deletedFiles) '勾选文件（删除）' '勾选成功！' '勾选失败'
                if ($delResult.Error) { $addOk = $false; $addErrorText += $delResult.Output }
            }

            if ($addOk) {
                # 按需求用“暂存文件列表是否非空”来确认 add 真的生效，而不是只看退出码。
                $verify = Invoke-Git $repo @('diff', '--cached', '--name-only')
                $script:LastAddSucceeded = (-not $verify.Error -and $verify.Output.Trim() -ne '')
                if (-not $script:LastAddSucceeded) {
                    Show-ErrorMessage ('勾选失败：暂存区没有检测到文件。' + $addErrorText)
                }
            } else {
                $script:LastAddSucceeded = $false
                Show-ErrorMessage ('勾选失败：' + $addErrorText)
            }
            Update-CommandInfo
        }
        4 {
            # 只有“刚才没有成功勾选过文件，并且现在也确实没有暂存内容”时，才提示。
            if (-not $script:LastAddSucceeded -and -not (Test-HasStagedChanges $repo)) {
                $go = Show-TwoButtonPrompt '存档确认' '当前未勾选文件，确认存档吗？'
                if (-not $go) { return }
            }
            $message = Show-InputWindow '存档' '请输入这次存档的说明：'
            if ($null -eq $message -or $message -eq '') {
                Show-InfoMessage '存档说明不能为空。'
                return
            }
            Run-GitAction $repo @('commit', '-m', $message) '存档' '存档成功！' '存档失败' | Out-Null
            Update-CommandInfo
        }
        5 {
            Show-HistoryWindow $repo
            Update-CommandInfo
        }
        6 {
            $sha = Show-CommitSelectWindow $repo
            if ($null -eq $sha) { return }
            $files = Show-OldFileChecklistWindow $repo $sha
            if ($null -eq $files -or $files.Count -eq 0) { return }
            Open-OldFiles $repo $sha $files
        }
        7 {
            $files = Show-FileChecklistWindow $repo 'restore'
            if ($null -eq $files -or $files.Count -eq 0) { return }
            $confirmed = Show-ConfirmWindow '撤销改动' '将撤销选中文件的未存档改动。' '这会让这些文件回到最近一次存档的状态。'
            if (-not $confirmed) { return }
            Run-GitAction $repo (@('restore', '--') + $files) '撤销改动' '撤销成功！' '撤销失败' | Out-Null
            Update-CommandInfo
        }
        8 {
            $sha = Show-CommitSelectWindow $repo
            if ($null -eq $sha) { return }
            $files = Show-FileChecklistWindow $repo 'restore-source'
            if ($null -eq $files -or $files.Count -eq 0) { return }
            $confirmed = Show-ConfirmWindow '旧档覆盖' "将用旧存档 $sha 覆盖选中文件。" '这会覆盖当前工作区内容，请确认。'
            if (-not $confirmed) { return }
            Run-GitAction $repo (@('restore', '--source', $sha, '--') + $files) '旧档覆盖' '覆盖成功！' '覆盖失败' | Out-Null
            Update-CommandInfo
        }
        9 {
            $ignorePath = Join-Path $repo '.gitignore'
            if (-not (Test-Path -LiteralPath $ignorePath)) {
                Write-TextFileNoBom $ignorePath ''
            }
            Show-InfoMessage '即将用记事本打开 .gitignore。注意：.gitignore 只对未跟踪文件生效；已跟踪文件必须先取消跟踪。'
            Start-Process notepad.exe -ArgumentList ('"{0}"' -f $ignorePath) -Wait
            if (Test-Path -LiteralPath $ignorePath) {
                $content = [System.IO.File]::ReadAllText($ignorePath, [System.Text.Encoding]::UTF8)
                if ($content) {
                    Show-InfoMessage ('已写入以下内容：' + "`r`n" + $content)
                } else {
                    Show-InfoMessage '.gitignore 当前为空。'
                }
            } else {
                Show-ErrorMessage '.gitignore 写入失败，文件不存在。'
            }
        }
        10 {
            Prompt-IdentitySetup
            Update-CommandInfo
        }
        12 {
            Run-GitAction $repo @('init') '初始化' '初始化成功！' '初始化失败' | Out-Null
            Update-CommandInfo
        }
        13 {
            $files = Show-FileChecklistWindow $repo 'add'
            if ($null -eq $files -or $files.Count -eq 0) { return }
            Add-FilesToGitignore $repo $files
            Update-CommandInfo
        }
        20 {
            Show-BranchWindow $repo
            Update-CommandInfo
        }
    }
}

# 执行一次完整存档流程；返回是否成功。
function Start-CommitFlow {
    $repo = $script:CurrentRepo
    if (-not $repo) { return $false }

    if (-not $script:LastAddSucceeded -and -not (Test-HasStagedChanges $repo)) {
        $go = Show-TwoButtonPrompt '存档确认' '当前未勾选文件，确认存档吗？'
        if (-not $go) { return $false }
    }

    $message = Show-InputWindow '存档' '请输入这次存档的说明：'
    if ($null -eq $message -or $message -eq '') {
        Show-InfoMessage '存档说明不能为空。'
        return $false
    }

    $result = Run-GitAction $repo @('commit', '-m', $message) '存档' '存档成功！' '存档失败'
    Update-CommandInfo
    return (-not $result.Error)
}

# 作者身份设置流程。
function Prompt-IdentitySetup {
    $name = Show-InputWindow '设置身份' '请输入姓名：'
    if ($null -eq $name -or $name -eq '') {
        Show-InfoMessage '姓名不能为空。'
        return
    }
    $email = Show-InputWindow '设置身份' '请输入邮箱：'
    if ($null -eq $email -or $email -eq '') {
        Show-InfoMessage '邮箱不能为空。'
        return
    }

    Run-GitAction $script:CurrentRepo @('config', '--global', 'user.name', $name) '设置姓名' '姓名设置成功！' '设置姓名失败' | Out-Null
    Run-GitAction $script:CurrentRepo @('config', '--global', 'user.email', $email) '设置邮箱' '邮箱设置成功！' '设置邮箱失败' | Out-Null
}

# 进入指令窗口后自动检查身份。
function Check-IdentityPrompt {
    $identity = Get-GitIdentity $script:CurrentRepo
    if ($identity.IsSet) {
        Update-CommandInfo
        return
    }
    if (Show-IdentityPrompt) {
        Prompt-IdentitySetup
    }
    Update-CommandInfo
}

# 身份未设置时的二选一弹窗。
function Show-IdentityPrompt {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '设置作者身份'
    $form.Size = New-Object System.Drawing.Size(460, 180)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $label = New-UiLabel ('还没有设置作者身份（姓名 + 邮箱）。' + "`r`n" + 'Git 需要知道“这个存档是谁存的”。') 10
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 60
    $label.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$form.Controls.Add($label)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.Height = 56
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Padding = New-Object System.Windows.Forms.Padding(12)
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$form.Controls.Add($buttons)

    $skip = New-FlatButton '跳过' 'normal' 100 36 10
    $setup = New-FlatButton '现在设置' 'accent' 120 36 10
    [void]$buttons.Controls.Add($skip)
    [void]$buttons.Controls.Add($setup)

    $form.Tag = $false
    $setup.Add_Click({ $form.Tag = $true; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $skip.Add_Click({ $form.Tag = $false; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })
    $form.CancelButton = $skip
    $form.AcceptButton = $setup

    $form.ShowDialog() | Out-Null
    return [bool]$form.Tag
}

# 构建仓库指令窗口。
function Build-CommandForm {
    param([string]$Repo)
    $script:CurrentRepo = $Repo

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '仓库指令'
    $form.Size = New-Object System.Drawing.Size(960, 640)
    $form.MinimumSize = New-Object System.Drawing.Size(720, 480)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.BackColor = $script:ThemeColors['Back']

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 5
    $root.Padding = New-Object System.Windows.Forms.Padding(10)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 44)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 164)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 30)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 26)))
    [void]$form.Controls.Add($root)

    $header = New-Object System.Windows.Forms.Panel
    $header.Dock = [System.Windows.Forms.DockStyle]::Fill
    $header.BackColor = [System.Drawing.Color]::Transparent
    $title = New-UiLabel '仓库指令' 15 ([System.Drawing.FontStyle]::Bold)
    $title.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$header.Controls.Add($title)

    $exitButton = New-FlatButton '退出' 'normal' 74 34 10
    $exitButton.Margin = New-Object System.Windows.Forms.Padding(6, 4, 0, 4)
    $exitButton.Add_Click({ $this.FindForm().Close() })
    $backButton = New-FlatButton '返回仓库列表' 'accent' 124 34 10
    $backButton.Margin = New-Object System.Windows.Forms.Padding(6, 4, 0, 4)
    $backButton.Add_Click({
        $script:CommandBackPressed = $true
        Clear-State
        $this.FindForm().Close()
    })

    $headerButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $headerButtons.Dock = [System.Windows.Forms.DockStyle]::Right
    $headerButtons.Width = 218
    $headerButtons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $headerButtons.WrapContents = $false
    $headerButtons.BackColor = [System.Drawing.Color]::Transparent
    [void]$headerButtons.Controls.Add($backButton)
    [void]$headerButtons.Controls.Add($exitButton)
    [void]$header.Controls.Add($headerButtons)
    [void]$root.Controls.Add($header, 0, 0)

    $infoPanel = New-Object System.Windows.Forms.Panel
    $infoPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $infoPanel.BackColor = $script:ThemeColors['Card']
    $infoPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $infoPanel.Tag = 'card'

    $script:InfoRecoveredLabel = New-UiLabel '' 9
    $script:InfoRecoveredLabel.Anchor = 'Top,Left,Right'
    $script:InfoRecoveredLabel.Location = New-Object System.Drawing.Point(12, 6)
    $script:InfoRecoveredLabel.Size = New-Object System.Drawing.Size(900, 20)
    [void]$infoPanel.Controls.Add($script:InfoRecoveredLabel)

    $script:InfoPathLabel = New-UiLabel '' 10 ([System.Drawing.FontStyle]::Bold)
    $script:InfoPathLabel.Anchor = 'Top,Left,Right'
    $script:InfoPathLabel.Location = New-Object System.Drawing.Point(12, 6)
    $script:InfoPathLabel.Size = New-Object System.Drawing.Size(900, 22)
    [void]$infoPanel.Controls.Add($script:InfoPathLabel)

    $script:InfoBranchLabel = New-UiLabel '' 9
    $script:InfoBranchLabel.Anchor = 'Top,Left,Right'
    $script:InfoBranchLabel.Location = New-Object System.Drawing.Point(12, 32)
    $script:InfoBranchLabel.Size = New-Object System.Drawing.Size(900, 20)
    [void]$infoPanel.Controls.Add($script:InfoBranchLabel)

    $script:InfoChangesLabel = New-UiLabel '' 9
    $script:InfoChangesLabel.Anchor = 'Top,Left,Right'
    $script:InfoChangesLabel.Location = New-Object System.Drawing.Point(12, 58)
    $script:InfoChangesLabel.Size = New-Object System.Drawing.Size(900, 20)
    [void]$infoPanel.Controls.Add($script:InfoChangesLabel)

    $script:InfoLastCommitLabel = New-UiLabel '' 9
    $script:InfoLastCommitLabel.Anchor = 'Top,Left,Right'
    $script:InfoLastCommitLabel.Location = New-Object System.Drawing.Point(12, 84)
    $script:InfoLastCommitLabel.Size = New-Object System.Drawing.Size(900, 20)
    [void]$infoPanel.Controls.Add($script:InfoLastCommitLabel)

    $script:InfoIdentityLabel = New-UiLabel '' 9
    $script:InfoIdentityLabel.Anchor = 'Top,Left,Right'
    $script:InfoIdentityLabel.Location = New-Object System.Drawing.Point(12, 110)
    $script:InfoIdentityLabel.Size = New-Object System.Drawing.Size(900, 20)
    [void]$infoPanel.Controls.Add($script:InfoIdentityLabel)
    [void]$root.Controls.Add($infoPanel, 0, 1)

    $gridPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $gridPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $gridPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $gridPanel.WrapContents = $true
    $gridPanel.AutoScroll = $true
    $gridPanel.Padding = New-Object System.Windows.Forms.Padding(4)
    $gridPanel.BackColor = $script:ThemeColors['Back']
    $script:CommandGridPanel = $gridPanel
    [void]$root.Controls.Add($gridPanel, 0, 2)

    $script:CommandDescriptionLabel = New-UiLabel '悬停或点击某张指令卡片，可在这里查看它的完整解释。' 9
    $script:CommandDescriptionLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:CommandDescriptionLabel.ForeColor = Blend-Color $script:ThemeColors['Text'] $script:ThemeColors['Back'] 0.25
    [void]$root.Controls.Add($script:CommandDescriptionLabel, 0, 3)

    $script:CommandStatusLabel = New-UiLabel '就绪' 9
    $script:CommandStatusLabel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:CommandStatusLabel.ForeColor = $script:ThemeColors['Accent']
    [void]$root.Controls.Add($script:CommandStatusLabel, 0, 4)

    $gridPanel.Add_Resize({ Layout-CommandCards })
    $form.KeyPreview = $true
    $form.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $script:CommandBackPressed = $true
            Clear-State
            $this.Close()
        }
    })

    $form.Add_FormClosed({
        if ($script:CommandBackPressed) {
            $script:CommandBackPressed = $false
            $script:MainForm.Show()
        } else {
            $script:ClosingFromCommand = $true
            [System.Windows.Forms.Application]::Exit()
        }
    })

    $script:CommandForm = $form
    $form.Add_Shown({
        Invoke-Safely {
            Update-CommandInfo
            Check-IdentityPrompt
        }
    })

    Build-CommandGrid
    Update-CommandInfo
    return $form
}

# ---------- 10. 设置窗口：外观 / 自定义指令 / 桌面快捷方式 ----------

# 桌面快捷方式路径。
function Get-DesktopShortcutPath {
    return Join-Path ([Environment]::GetFolderPath('Desktop')) 'Git菜单助手.lnk'
}

# 创建或更新桌面快捷方式。
function New-DesktopShortcut {
    $shortcutPath = Get-DesktopShortcutPath
    if (Test-Path -LiteralPath $shortcutPath) {
        if (-not (Show-YesNo '桌面快捷方式已存在，是否更新？')) { return }
    }

    try {
        $shell = New-Object -ComObject WScript.Shell
        $shortcut = $shell.CreateShortcut($shortcutPath)

        # 目标指向 Windows PowerShell 5.1 的可执行文件。
        $powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $shortcut.TargetPath = $powershell

        # 不写死盘符：用脚本运行时定位的 $PSScriptRoot 计算 .ps1 绝对路径。
        $ps1Path = Join-Path $script:ScriptDir 'Git菜单助手.ps1'
        $shortcut.Arguments = '-STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $ps1Path + '"'
        $shortcut.WorkingDirectory = $script:ScriptDir
        $shortcut.IconLocation = "$powershell,0"
        $shortcut.Description = 'Git 菜单助手'
        $shortcut.Save()
        Show-InfoMessage '桌面快捷方式创建成功。'
    } catch {
        Show-ErrorMessage ('创建桌面快捷方式失败：' + $_.Exception.Message)
    }
}

# 删除桌面快捷方式。
function Remove-DesktopShortcut {
    $shortcutPath = Get-DesktopShortcutPath
    if (-not (Test-Path -LiteralPath $shortcutPath)) {
        Show-InfoMessage '桌面上没有“Git菜单助手”快捷方式。'
        return
    }
    if (-not (Show-YesNo '确定删除桌面上的“Git菜单助手”快捷方式吗？')) { return }
    try {
        Remove-Item -LiteralPath $shortcutPath -Force
        Show-InfoMessage '桌面快捷方式已删除。'
    } catch {
        Show-ErrorMessage ('删除桌面快捷方式失败：' + $_.Exception.Message)
    }
}

# 首次启动时询问：是否在桌面创建快捷方式？（是 / 否 / 稍后）
function Prompt-ShortcutOnFirstRun {
    # 已经问过就不再打扰。
    if ($script:ThemeConfig['ShortcutPromptShown'] -eq '1') { return }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '创建桌面快捷方式'
    $form.Size = New-Object System.Drawing.Size(480, 190)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $label = New-UiLabel '是否在桌面创建“Git菜单助手”快捷方式？' 11 ([System.Drawing.FontStyle]::Bold)
    $label.Dock = [System.Windows.Forms.DockStyle]::Top
    $label.Height = 64
    $label.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$form.Controls.Add($label)

    $buttons = New-Object System.Windows.Forms.FlowLayoutPanel
    $buttons.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $buttons.Height = 62
    $buttons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $buttons.Padding = New-Object System.Windows.Forms.Padding(12)
    $buttons.BackColor = [System.Drawing.Color]::Transparent
    [void]$form.Controls.Add($buttons)

    $laterButton = New-FlatButton '稍后' 'normal' 92 38 10
    $noButton = New-FlatButton '否' 'normal' 92 38 10
    $yesButton = New-FlatButton '是' 'accent' 92 38 10
    [void]$buttons.Controls.Add($laterButton)
    [void]$buttons.Controls.Add($noButton)
    [void]$buttons.Controls.Add($yesButton)

    $form.AcceptButton = $yesButton
    $form.CancelButton = $laterButton

    $form.Tag = 'later'
    $yesButton.Add_Click({ $form.Tag = 'yes'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $noButton.Add_Click({ $form.Tag = 'no'; $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $laterButton.Add_Click({ $form.Tag = 'later'; $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel; $form.Close() })

    $form.ShowDialog($script:MainForm) | Out-Null
    $choice = [string]$form.Tag

    switch ($choice) {
        'yes' {
            New-DesktopShortcut
            $script:ThemeConfig['ShortcutPromptShown'] = '1'
            Save-Theme $script:ThemeConfig
        }
        'no' {
            # “否”表示不再询问；不创建快捷方式。
            $script:ThemeConfig['ShortcutPromptShown'] = '1'
            Save-Theme $script:ThemeConfig
        }
        'later' {
            # “稍后”不写入标记，下次启动时再问。
        }
    }
}

# 外观页的预设颜色。
function Set-PresetTheme {
    param([string]$Name)
    $script:ThemeConfig['Name'] = $Name
    if ($Name -eq 'dark') {
        $script:ThemeConfig['Background'] = '#1E1E1E'
        $script:ThemeConfig['Card']       = '#252526'
        $script:ThemeConfig['Accent']     = '#007ACC'
        $script:ThemeConfig['Text']       = '#CCCCCC'
        $script:ThemeConfig['Border']     = '#3F3F46'
        $script:ThemeConfig['Danger']     = '#F14C4C'
    } else {
        $script:ThemeConfig['Background'] = '#F3F3F3'
        $script:ThemeConfig['Card']       = '#FFFFFF'
        $script:ThemeConfig['Accent']     = '#007ACC'
        $script:ThemeConfig['Text']       = '#333333'
        $script:ThemeConfig['Border']     = '#D4D4D4'
        $script:ThemeConfig['Danger']     = '#C42B1C'
    }
}

# 应用并保存当前设置窗口中的主题。
function Apply-SettingsTheme {
    Save-Theme $script:ThemeConfig
    Apply-ThemeColors $script:ThemeConfig

    if ($script:MainForm) {
        Apply-ThemeToForm $script:MainForm
        Rebuild-MainList
    }
    if ($script:CommandForm) {
        Apply-ThemeToForm $script:CommandForm
        Build-CommandGrid
        Update-CommandInfo
    }
    if ($script:SettingsForm) {
        Apply-ThemeToForm $script:SettingsForm
        Set-SettingsColorButtons
    }
}

# 刷新自定义指令列表（设置窗口里的列表）。
function Refresh-SettingsCustomList {
    if (-not $script:SettingsCustomListBox) { return }
    $script:SettingsCustomListBox.Items.Clear()
    $i = 0
    foreach ($cmd in $script:CustomCommands) {
        $i++
        $display = '{0}. {1}  →  {2}' -f $i, $cmd.Name, $cmd.Command
        [void]$script:SettingsCustomListBox.Items.Add([pscustomobject]@{ Display = $display; Index = ($i - 1) })
    }
}

# 构建设置窗口。
function Build-SettingsForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '设置'
    $form.Size = New-Object System.Drawing.Size(620, 470)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $form.BackColor = $script:ThemeColors['Back']
    $form.MinimizeBox = $false
    $form.MaximizeBox = $false
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog

    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 2
    $root.Padding = New-Object System.Windows.Forms.Padding(10)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 46)))
    [void]$form.Controls.Add($root)

    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tabs.Font = New-UiFont 10
    $tabs.BackColor = $script:ThemeColors['Back']

    # ---- 外观页 ----
    $appearancePage = New-Object System.Windows.Forms.TabPage
    $appearancePage.Text = '外观'
    $appearancePage.BackColor = $script:ThemeColors['Back']

    $presetGroup = New-Object System.Windows.Forms.GroupBox
    $presetGroup.Text = '预设主题'
    $presetGroup.Font = New-UiFont 10
    $presetGroup.ForeColor = $script:ThemeColors['Text']
    $presetGroup.BackColor = $script:ThemeColors['Back']
    $presetGroup.Location = New-Object System.Drawing.Point(18, 18)
    $presetGroup.Size = New-Object System.Drawing.Size(250, 150)

    $lightRadio = New-Object System.Windows.Forms.RadioButton
    $lightRadio.Text = '浅色（默认，VS Code 浅色系）'
    $lightRadio.Font = New-UiFont 10
    $lightRadio.ForeColor = $script:ThemeColors['Text']
    $lightRadio.BackColor = [System.Drawing.Color]::Transparent
    $lightRadio.Location = New-Object System.Drawing.Point(14, 30)
    $lightRadio.AutoSize = $true

    $darkRadio = New-Object System.Windows.Forms.RadioButton
    $darkRadio.Text = '深色（#1E1E1E 系）'
    $darkRadio.Font = New-UiFont 10
    $darkRadio.ForeColor = $script:ThemeColors['Text']
    $darkRadio.BackColor = [System.Drawing.Color]::Transparent
    $darkRadio.Location = New-Object System.Drawing.Point(14, 62)
    $darkRadio.AutoSize = $true

    $customRadio = New-Object System.Windows.Forms.RadioButton
    $customRadio.Text = '自定义颜色'
    $customRadio.Font = New-UiFont 10
    $customRadio.ForeColor = $script:ThemeColors['Text']
    $customRadio.BackColor = [System.Drawing.Color]::Transparent
    $customRadio.Location = New-Object System.Drawing.Point(14, 94)
    $customRadio.AutoSize = $true

    [void]$presetGroup.Controls.Add($lightRadio)
    [void]$presetGroup.Controls.Add($darkRadio)
    [void]$presetGroup.Controls.Add($customRadio)
    [void]$appearancePage.Controls.Add($presetGroup)

    $colorGroup = New-Object System.Windows.Forms.GroupBox
    $colorGroup.Text = '自定义颜色'
    $colorGroup.Font = New-UiFont 10
    $colorGroup.ForeColor = $script:ThemeColors['Text']
    $colorGroup.BackColor = $script:ThemeColors['Back']
    $colorGroup.Location = New-Object System.Drawing.Point(290, 18)
    $colorGroup.Size = New-Object System.Drawing.Size(290, 150)

    $backColorButton = New-FlatButton '背景色' 'normal' 120 34 9
    $backColorButton.Location = New-Object System.Drawing.Point(18, 32)
    $cardColorButton = New-FlatButton '卡片色' 'normal' 120 34 9
    $cardColorButton.Location = New-Object System.Drawing.Point(18, 76)
    $accentColorButton = New-FlatButton '强调色' 'normal' 120 34 9
    $accentColorButton.Location = New-Object System.Drawing.Point(156, 32)
    $textColorButton = New-FlatButton '文字颜色' 'normal' 120 34 9
    $textColorButton.Location = New-Object System.Drawing.Point(156, 76)

    $script:SettingsColorBackButton = $backColorButton
    $script:SettingsColorCardButton = $cardColorButton
    $script:SettingsColorAccentButton = $accentColorButton
    $script:SettingsColorTextButton = $textColorButton

    [void]$colorGroup.Controls.Add($backColorButton)
    [void]$colorGroup.Controls.Add($cardColorButton)
    [void]$colorGroup.Controls.Add($accentColorButton)
    [void]$colorGroup.Controls.Add($textColorButton)
    [void]$appearancePage.Controls.Add($colorGroup)

    $applyThemeButton = New-FlatButton '应用并保存' 'accent' 130 40 10
    $applyThemeButton.Location = New-Object System.Drawing.Point(290, 190)
    $resetThemeButton = New-FlatButton '恢复默认浅色' 'normal' 140 40 10
    $resetThemeButton.Location = New-Object System.Drawing.Point(438, 190)
    [void]$appearancePage.Controls.Add($applyThemeButton)
    [void]$appearancePage.Controls.Add($resetThemeButton)

    # 预设单选按钮逻辑。
    if ($script:ThemeConfig['Name'] -eq 'dark') { $darkRadio.Checked = $true }
    elseif ($script:ThemeConfig['Name'] -eq 'custom') { $customRadio.Checked = $true }
    else { $lightRadio.Checked = $true }

    $lightRadio.Add_CheckedChanged({
        if ($lightRadio.Checked) { Set-PresetTheme 'light'; Set-SettingsColorButtons; }
    })
    $darkRadio.Add_CheckedChanged({
        if ($darkRadio.Checked) { Set-PresetTheme 'dark'; Set-SettingsColorButtons; }
    })
    $customRadio.Add_CheckedChanged({
        if ($customRadio.Checked) { $script:ThemeConfig['Name'] = 'custom' }
    })

    # 自定义颜色按钮：打开系统取色器。
    $backColorButton.Add_Click({
        Invoke-Safely {
            $dialog = New-Object System.Windows.Forms.ColorDialog
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:ThemeConfig['Background'] = Convert-ColorToHex $dialog.Color
                $script:ThemeConfig['Name'] = 'custom'
                $customRadio.Checked = $true
                Set-SettingsColorButtons
            }
        }
    })
    $cardColorButton.Add_Click({
        Invoke-Safely {
            $dialog = New-Object System.Windows.Forms.ColorDialog
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:ThemeConfig['Card'] = Convert-ColorToHex $dialog.Color
                $script:ThemeConfig['Name'] = 'custom'
                $customRadio.Checked = $true
                Set-SettingsColorButtons
            }
        }
    })
    $accentColorButton.Add_Click({
        Invoke-Safely {
            $dialog = New-Object System.Windows.Forms.ColorDialog
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:ThemeConfig['Accent'] = Convert-ColorToHex $dialog.Color
                $script:ThemeConfig['Name'] = 'custom'
                $customRadio.Checked = $true
                Set-SettingsColorButtons
            }
        }
    })
    $textColorButton.Add_Click({
        Invoke-Safely {
            $dialog = New-Object System.Windows.Forms.ColorDialog
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:ThemeConfig['Text'] = Convert-ColorToHex $dialog.Color
                $script:ThemeConfig['Name'] = 'custom'
                $customRadio.Checked = $true
                Set-SettingsColorButtons
            }
        }
    })

    $applyThemeButton.Add_Click({ Invoke-Safely { Apply-SettingsTheme } })
    $resetThemeButton.Add_Click({
        Invoke-Safely {
            Set-PresetTheme 'light'
            $lightRadio.Checked = $true
            Set-SettingsColorButtons
            Apply-SettingsTheme
        }
    })

    # ---- 自定义指令页 ----
    $customPage = New-Object System.Windows.Forms.TabPage
    $customPage.Text = '自定义指令'
    $customPage.BackColor = $script:ThemeColors['Back']

    $script:SettingsCustomListBox = New-Object System.Windows.Forms.ListBox
    $script:SettingsCustomListBox.Location = New-Object System.Drawing.Point(18, 18)
    $script:SettingsCustomListBox.Size = New-Object System.Drawing.Size(430, 280)
    $script:SettingsCustomListBox.Font = New-UiFont 10
    $script:SettingsCustomListBox.DisplayMember = 'Display'
    $script:SettingsCustomListBox.BackColor = $script:ThemeColors['Card']
    $script:SettingsCustomListBox.ForeColor = $script:ThemeColors['Text']
    $script:SettingsCustomListBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$customPage.Controls.Add($script:SettingsCustomListBox)

    $addCustomButton = New-FlatButton '添加指令' 'accent' 120 38 10
    $addCustomButton.Location = New-Object System.Drawing.Point(470, 18)
    $deleteCustomButton = New-FlatButton '删除选中指令' 'normal' 120 38 10
    $deleteCustomButton.Location = New-Object System.Drawing.Point(470, 66)
    [void]$customPage.Controls.Add($addCustomButton)
    [void]$customPage.Controls.Add($deleteCustomButton)

    $addCustomButton.Add_Click({
        Invoke-Safely {
            $newCommand = Show-CustomCommandWindow
            if ($null -ne $newCommand) {
                $script:CustomCommands += $newCommand
                Write-CustomCommands $script:CustomCommands
                Refresh-SettingsCustomList
                if ($script:CommandForm) { Reload-CommandGrid }
                Show-InfoMessage '自定义指令已添加。'
            }
        }
    })
    $deleteCustomButton.Add_Click({
        Invoke-Safely {
            $item = $script:SettingsCustomListBox.SelectedItem
            if ($null -eq $item) {
                Show-InfoMessage '请先选中一条自定义指令。'
                return
            }
            $index = [int]$item.Index
            if ($index -ge 0 -and $index -lt $script:CustomCommands.Count) {
                # 按位置删除，避免两条内容相同的自定义指令被一起删掉。
                $newList = @()
                for ($i = 0; $i -lt $script:CustomCommands.Count; $i++) {
                    if ($i -ne $index) { $newList += $script:CustomCommands[$i] }
                }
                $script:CustomCommands = $newList
                Write-CustomCommands $script:CustomCommands
                Refresh-SettingsCustomList
                if ($script:CommandForm) { Reload-CommandGrid }
                Show-InfoMessage '自定义指令已删除，其余指令已重新编号。'
            }
        }
    })

    # ---- 桌面快捷方式页 ----
    $shortcutPage = New-Object System.Windows.Forms.TabPage
    $shortcutPage.Text = '桌面快捷方式'
    $shortcutPage.BackColor = $script:ThemeColors['Back']

    $shortcutPathLabel = New-UiLabel '快捷方式位置：' + (Get-DesktopShortcutPath) 10
    $shortcutPathLabel.Location = New-Object System.Drawing.Point(18, 24)
    $shortcutPathLabel.Size = New-Object System.Drawing.Size(540, 24)
    [void]$shortcutPage.Controls.Add($shortcutPathLabel)

    $createShortcutButton = New-FlatButton '创建/更新桌面快捷方式' 'accent' 210 42 10
    $createShortcutButton.Location = New-Object System.Drawing.Point(18, 78)
    $deleteShortcutButton = New-FlatButton '删除桌面快捷方式' 'normal' 180 42 10
    $deleteShortcutButton.Location = New-Object System.Drawing.Point(240, 78)
    [void]$shortcutPage.Controls.Add($createShortcutButton)
    [void]$shortcutPage.Controls.Add($deleteShortcutButton)

    $createShortcutButton.Add_Click({ Invoke-Safely { New-DesktopShortcut } })
    $deleteShortcutButton.Add_Click({ Invoke-Safely { Remove-DesktopShortcut } })

    [void]$tabs.TabPages.Add($appearancePage)
    [void]$tabs.TabPages.Add($customPage)
    [void]$tabs.TabPages.Add($shortcutPage)
    [void]$root.Controls.Add($tabs, 0, 0)

    # 底部关闭按钮。
    $closeButton = New-FlatButton '关闭' 'normal' 100 38 10
    $closeButton.Dock = [System.Windows.Forms.DockStyle]::Right
    $closeButton.Margin = New-Object System.Windows.Forms.Padding(6, 4, 0, 4)
    $bottomPanel = New-Object System.Windows.Forms.Panel
    $bottomPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $bottomPanel.BackColor = [System.Drawing.Color]::Transparent
    [void]$bottomPanel.Controls.Add($closeButton)
    [void]$root.Controls.Add($bottomPanel, 0, 1)

    $closeButton.Add_Click({ $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
    $form.CancelButton = $closeButton

    Refresh-SettingsCustomList
    Set-SettingsColorButtons
    $script:SettingsForm = $form
    $form.ShowDialog($script:MainForm) | Out-Null
    return $form
}

# 更新设置窗口里的四个颜色按钮，让它们显示当前主题颜色。
function Set-SettingsColorButtons {
    if (-not $script:SettingsColorBackButton) { return }
    $script:SettingsColorBackButton.BackColor = Convert-HexToColor $script:ThemeConfig['Background']
    $script:SettingsColorCardButton.BackColor = Convert-HexToColor $script:ThemeConfig['Card']
    $script:SettingsColorAccentButton.BackColor = Convert-HexToColor $script:ThemeConfig['Accent']
    $script:SettingsColorTextButton.BackColor = Convert-HexToColor $script:ThemeConfig['Text']
}

# 构建主窗口，并返回 Form 对象。
function Build-MainForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Git 菜单助手'
    $form.Size = New-Object System.Drawing.Size(960, 640)
    $form.MinimumSize = New-Object System.Drawing.Size(720, 480)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.BackColor = $script:ThemeColors['Back']

    # 根布局：一个 3 行的 TableLayoutPanel。
    # 第 1 行：标题 + 设置按钮；第 2 行：仓库卡片列表；第 3 行：底部四个功能按钮。
    $root = New-Object System.Windows.Forms.TableLayoutPanel
    $root.Dock = [System.Windows.Forms.DockStyle]::Fill
    $root.ColumnCount = 1
    $root.RowCount = 3
    $root.Padding = New-Object System.Windows.Forms.Padding(12)
    [void]$root.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 54)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$root.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, 60)))
    [void]$form.Controls.Add($root)

    # 顶部栏：居中标题 + 右上角设置按钮。
    $header = New-Object System.Windows.Forms.Panel
    $header.Dock = [System.Windows.Forms.DockStyle]::Fill
    $header.BackColor = [System.Drawing.Color]::Transparent

    $title = New-UiLabel '仓库列表' 17 ([System.Drawing.FontStyle]::Bold) ([System.Drawing.ContentAlignment]::MiddleCenter)
    $title.Dock = [System.Windows.Forms.DockStyle]::Fill
    [void]$header.Controls.Add($title)

    $settingsButton = New-FlatButton '设置' 'normal' 86 34 10
    $settingsButton.Margin = New-Object System.Windows.Forms.Padding(6, 8, 0, 6)
    $settingsButton.Add_Click({ Invoke-Safely { Open-Settings } })
    $headerButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $headerButtons.Dock = [System.Windows.Forms.DockStyle]::Right
    $headerButtons.Width = 92
    $headerButtons.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $headerButtons.WrapContents = $false
    $headerButtons.BackColor = [System.Drawing.Color]::Transparent
    [void]$headerButtons.Controls.Add($settingsButton)
    [void]$header.Controls.Add($headerButtons)

    [void]$root.Controls.Add($header, 0, 0)

    # 仓库卡片列表区：FlowLayoutPanel 垂直排列、可滚动。
    $listPanel = New-Object System.Windows.Forms.FlowLayoutPanel
    $listPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listPanel.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $listPanel.WrapContents = $false
    $listPanel.AutoScroll = $true
    $listPanel.BackColor = $script:ThemeColors['Back']
    [void]$root.Controls.Add($listPanel, 0, 1)
    $script:MainListPanel = $listPanel

    # 底部功能按钮区。
    $footer = New-Object System.Windows.Forms.TableLayoutPanel
    $footer.Dock = [System.Windows.Forms.DockStyle]::Fill
    $footer.ColumnCount = 4
    $footer.RowCount = 1
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25)))
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25)))
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25)))
    [void]$footer.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25)))

    $selectButton = New-FlatButton '选择仓库' 'accent' 0 42 10
    $selectButton.Dock = [System.Windows.Forms.DockStyle]::Fill
    $selectButton.Margin = New-Object System.Windows.Forms.Padding(4)
    $selectButton.Add_Click({ Invoke-Safely { Enter-Repo $script:SelectedRepo } })

    $script:AddManualButton = New-FlatButton '手动添加仓库' 'normal' 0 42 10
    $script:AddManualButton.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:AddManualButton.Margin = New-Object System.Windows.Forms.Padding(4)
    $script:AddManualButton.Add_Click({ Invoke-Safely { Add-RepoManual } })

    $script:AddScanButton = New-FlatButton '扫描添加仓库' 'normal' 0 42 10
    $script:AddScanButton.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:AddScanButton.Margin = New-Object System.Windows.Forms.Padding(4)
    $script:AddScanButton.Add_Click({ Invoke-Safely { Add-RepoScan } })

    $deleteButton = New-FlatButton '删除仓库' 'normal' 0 42 10
    $deleteButton.Dock = [System.Windows.Forms.DockStyle]::Fill
    $deleteButton.Margin = New-Object System.Windows.Forms.Padding(4)
    $deleteButton.Add_Click({ Invoke-Safely { Remove-SelectedRepo } })

    [void]$footer.Controls.Add($selectButton, 0, 0)
    [void]$footer.Controls.Add($script:AddManualButton, 1, 0)
    [void]$footer.Controls.Add($script:AddScanButton, 2, 0)
    [void]$footer.Controls.Add($deleteButton, 3, 0)
    [void]$root.Controls.Add($footer, 0, 2)

    # 主窗口直接点 X 关闭：正常退出，并清空记忆，下次打开显示仓库列表。
    $form.Add_FormClosing({
        if (-not $script:ClosingFromCommand) {
            Clear-State
        }
    })

    # 主窗口第一次显示后：
    # 1) 按需弹出“创建桌面快捷方式”的首次询问；
    # 2) 如果上次是在仓库内部直接关闭，则自动直接进入该仓库。
    $form.Add_Shown({
        Invoke-Safely {
            Prompt-ShortcutOnFirstRun
            $recover = Get-RecoverableRepo
            if ($recover) { Enter-Repo $recover }
        }
    })

    # 窗口大小变化时重新计算卡片宽度。
    $listPanel.Add_Resize({
        foreach ($card in $script:RepoCardPanels) {
            $card.Width = $script:MainListPanel.ClientSize.Width - 12
        }
    })

    Rebuild-MainList
    return $form
}

# ---------- 11. 数据文件初始化与程序入口 ----------

# 确保 6 个数据文件都存在；不存在的按默认值创建。
function Initialize-DataFiles {
    # repos.txt / state.txt / custom.txt 初始为空。
    foreach ($file in @($script:ReposFile, $script:StateFile, $script:CustomFile)) {
        if (-not (Test-Path -LiteralPath $file)) {
            [System.IO.File]::WriteAllText($file, '', [System.Text.Encoding]::UTF8)
        }
    }

    # theme.txt 初始给一套 VS Code 浅色默认值。
    if (-not (Test-Path -LiteralPath $script:ThemeFile)) {
        $defaultTheme = @(
            'Name=light',
            'Background=#F3F3F3',
            'Card=#FFFFFF',
            'Accent=#007ACC',
            'Text=#333333',
            'Border=#D4D4D4',
            'Danger=#C42B1C',
            'ShortcutPromptShown=0'
        ) -join "`r`n"
        Write-TextFile $script:ThemeFile $defaultTheme
    }
}

# 把整段程序放进 try/catch，任何意外错误都弹中文 MessageBox，
# 绝不出现“双击后没有反应”的情况。
try {
    # 先补全数据文件，再读取配置，保证后续代码不会因为文件缺失而出错。
    Initialize-DataFiles

    $script:ThemeConfig = Read-Theme
    Apply-ThemeColors $script:ThemeConfig
    $script:CustomCommands = @(Read-CustomCommands)

    # 全局气泡提示控件：悬停指令卡片时显示完整解释。
    $script:CommandToolTip = New-Object System.Windows.Forms.ToolTip
    $script:CommandToolTip.AutoPopDelay = 10000
    $script:CommandToolTip.InitialDelay = 400
    $script:CommandToolTip.ReshowDelay = 200
    $script:CommandToolTip.ShowAlways = $true

    # 构建主窗口并进入 Windows 消息循环。
    $script:MainForm = Build-MainForm
    [System.Windows.Forms.Application]::Run($script:MainForm)
} catch {
    # 如果连窗口都还没建起来就出错，至少也要让用户看到原因。
    try {
        $errorText = ('程序发生错误：' + $_.Exception.Message)
        if ($_.ScriptStackTrace) {
            $errorText += "`r`n`r`n错误位置：`r`n" + $_.ScriptStackTrace
        }
        [System.Windows.Forms.MessageBox]::Show(
            $errorText,
            'Git 菜单助手',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    } catch {
        # 兜底：连 MessageBox 都不能用时，把错误写到控制台。
        Write-Output $_.Exception.Message
    }
}
