# -*- coding: utf-8 -*-
# 生成"自造示例课件"（供讲义生成流程演示用）。
#
# 本课件的全部文字由本脚本写入，不含任何第三方课件内容；作者元数据在生成后由
# scripts/ 之外的元数据清理步骤改写为"示例课件"。
#
# 依赖：Windows + Microsoft PowerPoint（COM）。仅在想重新生成示例课件时需要，
# 使用本仓库的 skill 与脚本并不需要运行本文件。
#
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File .\make_courseware.ps1 [-Out <路径.pptx>]

param([string]$Out = (Join-Path $PSScriptRoot '示例课件_善意取得.pptx'))

$ErrorActionPreference = 'Stop'

function RGB([int]$r, [int]$g, [int]$b) { return $r + $g * 256 + $b * 65536 }

$NAVY = RGB 31 56 100
$GREEN = RGB 226 239 218
$RED = RGB 252 228 228
$YELLOW = RGB 255 242 204
$WHITE = RGB 255 255 255

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1
$pres = $app.Presentations.Add()
$pres.PageSetup.SlideWidth = 720
$pres.PageSetup.SlideHeight = 540

function New-Slide([int]$layout) {
    $s = $pres.Slides.Add($pres.Slides.Count + 1, $layout)
    $s.HeadersFooters.Footer.Visible = -1
    $s.HeadersFooters.Footer.Text = '示例课件 · 善意取得'
    $s.HeadersFooters.SlideNumber.Visible = -1
    return $s
}

function Set-Title($slide, [string]$text) {
    $slide.Shapes.Title.TextFrame.TextRange.Text = $text
}

function Set-Body($slide, $items) {
    $tr = $slide.Shapes.Placeholders.Item(2).TextFrame.TextRange
    $tr.Text = (($items | ForEach-Object { $_.Text }) -join "`r")
    for ($i = 0; $i -lt $items.Count; $i++) {
        $tr.Paragraphs($i + 1).IndentLevel = [int]$items[$i].Level
    }
}

function T([string]$text, [int]$level = 1) { return [pscustomobject]@{ Text = $text; Level = $level } }

function Add-Box($slide, $left, $top, $w, $h, [string]$text, $fill) {
    $sh = $slide.Shapes.AddShape(1, $left, $top, $w, $h)
    $sh.TextFrame.TextRange.Text = $text
    $sh.TextFrame.TextRange.Font.Size = 14
    $sh.TextFrame.TextRange.Font.Color.RGB = $NAVY
    $sh.Fill.ForeColor.RGB = $fill
    $sh.Line.ForeColor.RGB = $NAVY
    return $sh
}

function Add-Arrow($slide, $x1, $y1, $x2, $y2) {
    $c = $slide.Shapes.AddConnector(1, $x1, $y1, $x2, $y2)
    $c.Line.EndArrowheadStyle = 2
    $c.Line.ForeColor.RGB = $NAVY
    return $c
}

# 1 封面
$s = New-Slide 1
Set-Title $s '物权法专题：善意取得'
$s.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = '示例课件（自造，用于演示讲义生成流程）'

# 2 目录
$s = New-Slide 2
Set-Title $s '目录'
Set-Body $s @(
    T '一、问题的提出'
    T '二、构成要件'
    T '三、判断流程'
    T '四、特殊情形'
    T '五、思考题'
)

# 3 本讲范围（范围指令，R12）
$s = New-Slide 2
Set-Title $s '本讲范围'
Set-Body $s @(
    T '主要讲授第二部分与第三部分：构成要件与判断流程。'
    T '第四部分特殊情形略讲，只作对照。'
    T '拾得遗失物的费用负担不在本讲范围。'
)

# 4 问题的提出
$s = New-Slide 2
Set-Title $s '一、问题的提出'
Set-Body $s @(
    T '甲把借来的电脑卖给不知情的乙，甲没有处分权。'
    T '电脑的所有权人丙能否追回？'
    T '受让人乙能否取得所有权？'
    T '冲突的两端：所有权人的静的安全，交易相对人的动的安全。'
)

# 5 法条页
$s = New-Slide 2
Set-Title $s '二、构成要件（《民法典》第三百一十一条）'
Set-Body $s @(
    T '无处分权人将不动产或者动产转让给受让人的，所有权人有权追回；除法律另有规定外，符合下列情形的，受让人取得该不动产或者动产的所有权：'
    T '（一）受让人受让该不动产或者动产时是善意；'
    T '（二）以合理的价格转让；'
    T '（三）转让的不动产或者动产依照法律规定应当登记的已经登记，不需要登记的已经交付给受让人。'
)

# 6 要件拆解（多级项目符号）
$s = New-Slide 2
Set-Title $s '要件拆解'
Set-Body $s @(
    T '（一）受让人善意' 1
    T '善意：受让时不知道、也不应当知道出让人无处分权' 2
    T '恶意受让不适用' 2
    T '（二）以合理的价格转让' 1
    T '价格是否合理，按交易当时的市场行情判断' 2
    T '（三）已登记或者已交付' 1
    T '不动产：依照法律规定应当登记的已经登记' 2
    T '动产：不需要登记的已经交付给受让人' 2
    T '三项要件必须同时具备' 1
)

# 7 判断流程图（无图例、箭头并列，触发 R18 重绘）
$s = New-Slide 11
Set-Title $s '三、判断流程'
Add-Box $s 60 110 300 50 '受让人受让时是否善意？' $WHITE | Out-Null
Add-Box $s 60 190 300 50 '是否以合理的价格转让？' $WHITE | Out-Null
Add-Box $s 60 270 300 50 '是否已登记或者已交付？' $WHITE | Out-Null
Add-Box $s 60 360 300 60 '受让人取得所有权' $GREEN | Out-Null
Add-Box $s 440 115 220 40 '不取得：所有权人有权追回' $RED | Out-Null
Add-Box $s 440 195 220 40 '不取得：所有权人有权追回' $RED | Out-Null
Add-Box $s 440 275 220 40 '不取得：所有权人有权追回' $RED | Out-Null
Add-Arrow $s 210 160 210 190 | Out-Null
Add-Arrow $s 210 240 210 270 | Out-Null
Add-Arrow $s 210 320 210 360 | Out-Null
Add-Arrow $s 360 135 440 135 | Out-Null
Add-Arrow $s 360 215 440 215 | Out-Null
Add-Arrow $s 360 295 440 295 | Out-Null

# 8 表格页（后果列只有底色、无文字，触发 R7 视觉读取）
$s = New-Slide 11
Set-Title $s '四、三种情形的后果（后果见底色）'
$tbl = $s.Shapes.AddTable(4, 3, 60, 130, 600, 180).Table
$tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = '情形'
$tbl.Cell(1, 2).Shape.TextFrame.TextRange.Text = '后果（见底色）'
$tbl.Cell(1, 3).Shape.TextFrame.TextRange.Text = '依据'
$tbl.Cell(2, 1).Shape.TextFrame.TextRange.Text = '善意＋合理价格＋已登记或已交付'
$tbl.Cell(2, 2).Shape.Fill.ForeColor.RGB = $GREEN
$tbl.Cell(2, 3).Shape.TextFrame.TextRange.Text = '第三百一十一条第一款'
$tbl.Cell(3, 1).Shape.TextFrame.TextRange.Text = '受让人恶意'
$tbl.Cell(3, 2).Shape.Fill.ForeColor.RGB = $RED
$tbl.Cell(3, 3).Shape.TextFrame.TextRange.Text = '第三百一十一条第一款'
$tbl.Cell(4, 1).Shape.TextFrame.TextRange.Text = '遗失物被转让'
$tbl.Cell(4, 2).Shape.Fill.ForeColor.RGB = $YELLOW
$tbl.Cell(4, 3).Shape.TextFrame.TextRange.Text = '第三百一十二条'

# 9-11 同构页组（R6）
$s = New-Slide 2
Set-Title $s '特殊情形一：遗失物被转让'
Set-Body $s @(
    T '情形：遗失物通过转让被他人占有'
    T '规则：权利人有权追回；可以向无处分权人请求损害赔偿，或者自知道或者应当知道受让人之日起二年内向受让人请求返还原物'
    T '例外：受让人通过拍卖或者向具有经营资格的经营者购得的，请求返还时应当支付所付费用，支付后有权向无处分权人追偿'
)

$s = New-Slide 2
Set-Title $s '特殊情形二：动产上的原有权利'
Set-Body $s @(
    T '情形：善意受让人取得动产，该动产上存在原有权利'
    T '规则：原有权利消灭'
    T '例外：善意受让人在受让时知道或者应当知道该权利的除外'
)

$s = New-Slide 2
Set-Title $s '特殊情形三：其他物权'
Set-Body $s @(
    T '情形：当事人善意取得其他物权'
    T '规则：参照适用善意取得的规定'
    T '例外：法律另有规定的从其规定'
)

# 12 隐藏页（R8）
$s = New-Slide 2
Set-Title $s '补充：本讲未覆盖的两个问题'
Set-Body $s @(
    T '拾得遗失物的费用负担：本讲不讲，另行专题。'
    T '盗赃物能否适用善意取得：现行法无一般规定，学理与实务存在争议。'
)
$s.SlideShowTransition.Hidden = -1

# 13 空白页（R9）
$s = New-Slide 12
$null = $s

# 14 思考题（R11）
$s = New-Slide 2
Set-Title $s '五、思考题'
Set-Body $s @(
    T '1. 甲将借来的相机以明显低于市场的价格卖给不知情的乙，乙能否取得所有权？为什么？'
    T '2. 丙的电脑被偷走后卖给不知情的丁，丙能否请求丁返还？期限如何计算？'
    T '3. 善意取得成立后，原所有权人如何获得救济？'
)

$pageCount = $pres.Slides.Count
$pres.SaveAs($Out, 24)
$pres.Close()
$app.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
"已生成：$Out（$pageCount 页）"
