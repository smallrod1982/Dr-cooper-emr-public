# build_review_tool.ps1
# Regenerates review_tool.html (the local, offline review page) from a list
# of review items, then opens it automatically -- the user should never have
# to go hunt for the file (see memory: feedback-review-tool-autoopen).
#
# Photos are resized to a small review-thumbnail size and embedded as base64
# data: URIs, so the page stays a single self-contained local file with
# nothing ever uploaded anywhere (these are patient photos / NHI cards).

Add-Type -AssemblyName System.Drawing

# Resize+recompress an image for embedding (keeps the html file small).
function Convert-ImageToReviewThumbnail {
    param([Parameter(Mandatory)][string]$ImagePath, [int]$MaxWidth = 700, [int]$Quality = 70)
    $img = [System.Drawing.Image]::FromFile($ImagePath)
    try {
        $ratio = $MaxWidth / $img.Width
        if ($ratio -gt 1) { $ratio = 1 }
        $newW = [Math]::Max(1, [int]($img.Width * $ratio))
        $newH = [Math]::Max(1, [int]($img.Height * $ratio))
        $bmp = New-Object System.Drawing.Bitmap($newW, $newH)
        try {
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            try {
                $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $g.DrawImage($img, 0, 0, $newW, $newH)
            } finally { $g.Dispose() }
            $ms = New-Object IO.MemoryStream
            try {
                $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
                $params = New-Object System.Drawing.Imaging.EncoderParameters(1)
                $params.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [int64]$Quality)
                $bmp.Save($ms, $codec, $params)
                return [Convert]::ToBase64String($ms.ToArray())
            } finally { $ms.Dispose() }
        } finally { $bmp.Dispose() }
    } finally { $img.Dispose() }
}

function ConvertTo-JsString {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return ($Text -replace '\\','\\' -replace '"','\"' -replace "`r`n","\n" -replace "`n","\n")
}

# $Matches / $Missing / $Check are arrays of hashtables/pscustomobjects.
# Matches fields: Id, Name, VisitDate, Code, Via, Confidence(high|mid|low), Source, Status, PhotoPath(optional)
# Missing/Check fields: Id, Name, VisitDate, Code, Note
function New-ReviewToolHtml {
    param(
        [array]$Matches = @(),
        [array]$Missing = @(),
        [array]$Check = @(),
        [string]$OutPath = "$PSScriptRoot\review_tool.html",
        [switch]$NoAutoOpen
    )

    $mi = 0
    $matchJs = foreach ($m in $Matches) {
        $mi++
        if ($env:DRCOOPER_PROGRESS) { Write-Host "##progress 4 $($mi - 1) $(@($Matches).Count) 第 $mi／$(@($Matches).Count) 張縮圖" }    # the launcher's progress bar
        $photoField = 'null'
        if ($m.PhotoPath -and (Test-Path $m.PhotoPath)) {
            $b64 = Convert-ImageToReviewThumbnail -ImagePath $m.PhotoPath
            $photoField = '"data:image/jpeg;base64,' + $b64 + '"'
        }
        @"
    {
      id: "$(ConvertTo-JsString $m.Id)", name: "$(ConvertTo-JsString $m.Name)", visitDate: "$(ConvertTo-JsString $m.VisitDate)", code: "$(ConvertTo-JsString $m.Code)",
      via: "$(ConvertTo-JsString $m.Via)", confidence: "$(ConvertTo-JsString $m.Confidence)",
      source: "$(ConvertTo-JsString $m.Source)",
      status: "$(ConvertTo-JsString $m.Status)",
      pick: "$(ConvertTo-JsString ([string]$m.Pick))",
      tooth: "$(ConvertTo-JsString ([string]$m.Tooth))",
      codes: "$(ConvertTo-JsString ([string]$m.Codes))",
      vcodes: "$(ConvertTo-JsString ([string]$m.VCodes))",
      photo: $photoField
    }
"@
    }

    $missingJs = foreach ($x in $Missing) {
        @"
    { id: "$(ConvertTo-JsString $x.Id)", name: "$(ConvertTo-JsString $x.Name)", visitDate: "$(ConvertTo-JsString $x.VisitDate)", code: "$(ConvertTo-JsString $x.Code)",
      note: "$(ConvertTo-JsString $x.Note)" }
"@
    }

    $checkJs = foreach ($x in $Check) {
        @"
    { id: "$(ConvertTo-JsString $x.Id)", name: "$(ConvertTo-JsString $x.Name)", visitDate: "$(ConvertTo-JsString $x.VisitDate)", code: "$(ConvertTo-JsString $x.Code)",
      note: "$(ConvertTo-JsString $x.Note)" }
"@
    }

    $dataJs = @"
const DATA = {
  matches: [
$($matchJs -join ",`n")
  ],
  missing: [
$($missingJs -join ",`n")
  ],
  check: [
$($checkJs -join ",`n")
  ]
};
"@

    $templatePath = "$PSScriptRoot\review_tool_shell.html"
    if (-not (Test-Path $templatePath)) {
        throw "找不到 review_tool_shell.html（版面樣板），應該跟 build_review_tool.ps1 放在同一個資料夾。"
    }
    $shell = [IO.File]::ReadAllText($templatePath, [Text.Encoding]::UTF8)
    $final = $shell.Replace('/*__DATA__*/', $dataJs)

    # review_tool.html is the same path every run (by design, so a
    # pinned/bookmarked tab keeps working) -- that means a previous
    # run's copy is often still open in a browser tab, which locks the
    # file for writing. Retry a few times instead of dying on it;
    # closing the old tab (or just letting the browser release the
    # lock on its own after a moment) is enough.
    $attempt = 0
    while ($true) {
        $attempt++
        try {
            [IO.File]::WriteAllText($OutPath, $final, (New-Object Text.UTF8Encoding($false)))
            break
        } catch [IO.IOException] {
            if ($attempt -ge 5) {
                throw "無法寫入 $OutPath（已重試 $attempt 次）：檔案可能還開在瀏覽器或其他程式裡，請關閉後再試一次。原始錯誤：$($_.Exception.Message)"
            }
            Write-Host "$OutPath 目前被其他程式鎖定（可能還開在瀏覽器裡），2 秒後重試（第 $attempt 次）..."
            Start-Sleep -Seconds 2
        }
    }

    Write-Host "已產生審核頁面: $OutPath"
    if (-not $NoAutoOpen) {
        Start-Process $OutPath
    }
    return $OutPath
}
