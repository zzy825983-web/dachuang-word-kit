param([Parameter(Mandatory=$true)][string]$JobPath)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$job = Get-Content -Raw -LiteralPath $JobPath -Encoding UTF8 | ConvertFrom-Json
$wordApp = $null
$wordDoc = $null
try {
    $wordApp = New-Object -ComObject Word.Application
    $wordApp.Visible = $false
    $wordApp.DisplayAlerts = 0
    $wordApp.AutomationSecurity = 3
    $installedFonts = @($wordApp.FontNames)
    foreach ($requiredFont in @('宋体','黑体','仿宋','Times New Roman','等线')) {
        if ($installedFonts -notcontains $requiredFont) { throw "缺少原模板字体：$requiredFont；请安装原字体，不进行替换。" }
    }
    $wordDoc = $wordApp.Documents.Open([string]$job.input_docx, $false, $false)
    foreach ($pictureJob in @($job.images)) {
        $pictureRange = $wordDoc.Content.Duplicate
        $pictureRange.Find.ClearFormatting()
        if (-not $pictureRange.Find.Execute([string]$pictureJob.token, $false, $false, $false, $false, $false, $true, 0)) {
            throw "找不到图片插入标记：$($pictureJob.token)"
        }
        $pictureStart = $pictureRange.Start
        $pictureRange.Text = ''
        $pictureRange.SetRange($pictureStart, $pictureStart)
        $picture = $wordDoc.InlineShapes.AddPicture([string]$pictureJob.path, $false, $true, $pictureRange)
        $picture.LockAspectRatio = -1
        $picture.Width = [single]([double]$pictureJob.width_cm * 72.0 / 2.54)
        if ($picture.Height -gt 480) { $picture.Height = 480 }
        $picture.AlternativeText = [string]$pictureJob.caption
    }
    foreach ($mathJob in @($job.equations)) {
        $mathRange = $wordDoc.Content.Duplicate
        $mathRange.Find.ClearFormatting()
        if (-not $mathRange.Find.Execute([string]$mathJob.token, $false, $false, $false, $false, $false, $true, 0)) {
            throw "找不到公式插入标记：$($mathJob.token)"
        }
        $mathRange.Text = [string]$mathJob.text
        $formula = $wordDoc.OMaths.Add($mathRange)
        $formula.OMaths.Item(1).BuildUp()
    }
    if ($wordDoc.Content.Text -match '\[\[(IMAGE|MATH):') { throw '仍存在未完成的图片或公式标记，拒绝导出。' }
    $wordDoc.Repaginate()
    $null = $wordDoc.Fields.Update()
    foreach ($wordSection in $wordDoc.Sections) {
        foreach ($wordFooter in $wordSection.Footers) { $null = $wordFooter.Range.Fields.Update() }
        foreach ($wordHeader in $wordSection.Headers) { $null = $wordHeader.Range.Fields.Update() }
    }
    $wordDoc.Repaginate()
    $null = $wordDoc.Fields.Update()
    foreach ($wordSection in $wordDoc.Sections) {
        foreach ($wordFooter in $wordSection.Footers) { $null = $wordFooter.Range.Fields.Update() }
    }
    $wordDoc.SaveAs2([string]$job.output_docx, 16)
    # Native Word export. Do not substitute a different renderer for this route.
    $wordDoc.ExportAsFixedFormat([string]$job.output_pdf, 17)
    $report = @{ engine='Microsoft Word'; version=[string]$wordApp.Version; pages=$wordDoc.ComputeStatistics(2);
                 fonts_checked=$true; images=$wordDoc.InlineShapes.Count; tables=$wordDoc.Tables.Count }
    $report | ConvertTo-Json | Set-Content -LiteralPath ([string]$job.report) -Encoding UTF8
    Write-Output ($report | ConvertTo-Json -Compress)
} catch {
    Write-Error ('Microsoft Word 导出失败：' + $_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $wordDoc) { $wordDoc.Close(0) }
    if ($null -ne $wordApp) {
        $wordApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wordApp) | Out-Null
    }
}
