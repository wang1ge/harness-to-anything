# HTA 的 UIA 验收夹具：一个纯自绘的 WinForms 窗口，专门用来验证 type / keys / wait / menu。
# 不碰用户文档、也不依赖 Office。跑起来后用 hta 对窗口标题 "HTA UIA Fixture" 操作：
#
#   .\scripts\hta.cmd call uia.tree '{"title":"HTA UIA Fixture","depth":2}'
#
# 窗口 120 秒后自动关闭；也可以点「文件 > 退出」。

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$form = New-Object System.Windows.Forms.Form
$form.Text = 'HTA UIA Fixture'
$form.Size = New-Object System.Drawing.Size(560, 360)
$form.StartPosition = 'CenterScreen'

$menu = New-Object System.Windows.Forms.MenuStrip
$fileMenu = New-Object System.Windows.Forms.ToolStripMenuItem('文件')
$newItem = New-Object System.Windows.Forms.ToolStripMenuItem('新建')
$testItem = New-Object System.Windows.Forms.ToolStripMenuItem('测试项')
$exitItem = New-Object System.Windows.Forms.ToolStripMenuItem('退出')
$fileMenu.DropDownItems.AddRange(@($newItem, $testItem, $exitItem))
$menu.Items.Add($fileMenu) | Out-Null
$form.MainMenuStrip = $menu
$form.Controls.Add($menu) | Out-Null

$editor = New-Object System.Windows.Forms.TextBox
$editor.Multiline = $true
$editor.Dock = 'Fill'
$editor.ScrollBars = 'Vertical'
$editor.Name = 'editor'
$editor.ShortcutsEnabled = $true
$form.Controls.Add($editor) | Out-Null

$status = New-Object System.Windows.Forms.Label
$status.Text = 'ready'
$status.Name = 'status'
$status.Dock = 'Bottom'
$status.Height = 28
$form.Controls.Add($status) | Out-Null

$newItem.add_Click({ $editor.Clear(); $status.Text = 'new' })
$testItem.add_Click({ $status.Text = 'menu-ok' })
$exitItem.add_Click({ $form.Close() })

$form.add_Shown({
    $form.Activate()
    $editor.Focus()
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 120000
$timer.add_Tick({ $form.Close() })
$timer.Start()

[void]$form.ShowDialog()