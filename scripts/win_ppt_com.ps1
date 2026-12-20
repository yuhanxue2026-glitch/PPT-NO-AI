param(
  [Parameter(Mandatory=$true)][ValidateSet("audit", "export-pdf", "export-video")][string]$Mode,
  [Parameter(Mandatory=$true)][string]$PptxPath,
  [string]$OutJson = "",
  [string]$RenderDir = "",
  [string]$OutFile = "",
  [string]$TargetPlayer = "office"
)

$ErrorActionPreference = "Stop"

function Group-ByPrefix($slide, [string]$prefix, [string]$groupName) {
  $names = New-Object System.Collections.ArrayList
  foreach ($sh in $slide.Shapes) {
    if ($sh.Name -and $sh.Name.StartsWith($prefix)) {
      [void]$names.Add($sh.Name)
    }
  }
  if ($names.Count -lt 2) {
    if ($names.Count -eq 1) { return $slide.Shapes.Item($names[0]) }
    return $null
  }
  [string[]]$arr = $names.ToArray([string])
  $grp = $slide.Shapes.Range($arr).Group()
  $grp.Name = $groupName
  return $grp
}

function Test-IsBridgeSlide($slide) {
  try {
    if ($slide.HasNotesPage -eq -1) {
      foreach ($sh in $slide.NotesPage.Shapes) {
        if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
          $nt = $sh.TextFrame.TextRange.Text
          if ($nt -and $nt.Contains("[AUTO_BRIDGE]")) { return $true }
        }
      }
    }
  } catch {}
  return $false
}

function Collect-TextBounds($shapes, [int]$sidx, [string]$pfx, [ref]$list) {
  foreach ($sh in $shapes) {
    if ($sh.Type -eq 6) {
      Collect-TextBounds $sh.GroupItems $sidx ($pfx + $sh.Name + "/") $list
    } elseif ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
      $tr = $sh.TextFrame.TextRange
      $bw = [Math]::Round([double]$tr.BoundWidth, 1)
      $bh = [Math]::Round([double]$tr.BoundHeight, 1)
      $sw = [Math]::Round([double]$sh.Width, 1)
      $shh = [Math]::Round([double]$sh.Height, 1)
      $txt = $tr.Text.Replace("`r", " / ").Replace("`n", " / ")
      if ($txt.Length -gt 60) { $txt = $txt.Substring(0, 60) + "..." }
      $ovW = ($bw -gt ($sw + 1.5))
      $ovH = ($bh -gt ($shh + 1.5))
      $tight = ((-not $ovH) -and ($bh -gt ($shh * 0.90)))
      $list.Value.Add([PSCustomObject]@{
        slide = $sidx
        shape = ($pfx + $sh.Name)
        bound_w = $bw
        box_w = $sw
        bound_h = $bh
        box_h = $shh
        overflow_w = $ovW
        overflow_h = $ovH
        tight = $tight
        text = $txt
      }) | Out-Null
    }
  }
}

$ppt = $null
$pres = $null
try {
  $ppt = New-Object -ComObject PowerPoint.Application

  if ($Mode -eq "audit") {
    $pres = $ppt.Presentations.Open($PptxPath, 0, 0, 0)
    $modified = $false

    # Inject clean grouped timeline animation on any slide containing p14_s1_* layers
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
      $sl = $pres.Slides.Item($i)
      $hasSeq = $false
      foreach ($sh in $sl.Shapes) {
        if ($sh.Name -and $sh.Name.StartsWith("p14_s1_")) { $hasSeq = $true; break }
      }
      if ($hasSeq) {
        $null = Group-ByPrefix $sl "p14_s0_" "Stage_Base"
        $ms = $sl.TimeLine.MainSequence
        while ($ms.Count -gt 0) { $ms.Item(1).Delete() }
        for ($stIdx = 1; $stIdx -le 5; $stIdx++) {
          $sg = Group-ByPrefix $sl ("p14_s" + $stIdx + "_") ("Stage_" + $stIdx)
          if ($sg -ne $null) {
            if ($stIdx -eq 1) {
              $ef = $ms.AddEffect($sg, 10, 0, 1) # Click
              $ef.Timing.Duration = 0.65
              $ef.Timing.TriggerDelayTime = 0.0
            } else {
              $ef = $ms.AddEffect($sg, 10, 0, 3) # AfterPrevious
              $ef.Timing.Duration = 0.65
              $ef.Timing.TriggerDelayTime = 1.60
            }
          }
        }
        $modified = $true
      }
    }

    if ($modified) { $pres.Save() }

    $bounds = New-Object System.Collections.Generic.List[object]
    $slideStats = New-Object System.Collections.Generic.List[object]
    if ($RenderDir -and -not (Test-Path $RenderDir)) { New-Item -ItemType Directory -Path $RenderDir -Force | Out-Null }

    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
      $sl = $pres.Slides.Item($i)
      $isBridge = Test-IsBridgeSlide $sl
      if (-not $isBridge) {
        Collect-TextBounds $sl.Shapes $i "" ([ref]$bounds)
      }
      $sst = $sl.SlideShowTransition
      $slideStats.Add([PSCustomObject]@{
        slide = $i
        transition_effect = [int]$sst.EntryEffect
        duration_sec = [Math]::Round([double]$sst.Duration, 2)
        animations = [int]$sl.TimeLine.MainSequence.Count
        advance_on_time = ($sst.AdvanceOnTime -eq -1)
        advance_time_sec = [Math]::Round([double]$sst.AdvanceTime, 2)
        is_bridge = [bool]$isBridge
      }) | Out-Null
      if ($RenderDir) {
        $pngPath = Join-Path $RenderDir ("slide_{0:D2}.png" -f $i)
        $sl.Export($pngPath, "PNG", 1280, 720)
      }
    }

    $overflows = @($bounds | Where-Object { $_.overflow_w -or $_.overflow_h })
    $tightList = @($bounds | Where-Object { $_.tight })
    $bridgeCount = @($slideStats | Where-Object { $_.is_bridge }).Count
    $report = [PSCustomObject]@{
      engine = "powerpoint_com"
      ppt_version = ($ppt.Version + " Build " + $ppt.Build)
      slide_count = $pres.Slides.Count
      bridge_count = $bridgeCount
      overflow_count = $overflows.Count
      tight_count = $tightList.Count
      overflows = $overflows
      tight_items = $tightList
      slides = $slideStats
    }
    $json = $report | ConvertTo-Json -Depth 6
    if ($OutJson) {
      [System.IO.File]::WriteAllText($OutJson, $json, [System.Text.Encoding]::UTF8)
    }
    Write-Output ("COM_AUDIT_OK slides=" + $pres.Slides.Count + " bridges=" + $bridgeCount + " overflows=" + $overflows.Count)
  }
  elseif ($Mode -eq "export-pdf") {
    $pres = $ppt.Presentations.Open($PptxPath, -1, 0, 0)
    $pres.SaveAs($OutFile, 32) # ppSaveAsPDF
    Write-Output ("COM_PDF_OK " + $OutFile)
  }
  elseif ($Mode -eq "export-video") {
    $tmp = [System.IO.Path]::ChangeExtension($OutFile, ".timed_tmp.pptx")
    Copy-Item -Path $PptxPath -Destination $tmp -Force
    $pres = $ppt.Presentations.Open($tmp, 0, 0, 0)
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
      $sl = $pres.Slides.Item($i)
      $isBridge = Test-IsBridgeSlide $sl
      $sst = $sl.SlideShowTransition
      if ($isBridge) {
        # Preserve calibrated cinema bridge auto-advance timing (0s..0.60s hold, never overwrite with 4.2s!)
        $sst.AdvanceOnTime = -1
        if ([double]$sst.AdvanceTime -gt 0.60) {
          $sst.AdvanceTime = [single]0.16
        }
        continue
      }
      $sst.AdvanceOnTime = -1
      $hasAutoSeq = ($sl.TimeLine.MainSequence.Count -ge 2)
      $sst.AdvanceTime = if ($hasAutoSeq) { [single]5.4 } else { [single]4.2 }
      if ($hasAutoSeq -and $sl.TimeLine.MainSequence.Item(1).Timing.TriggerType -eq 1) {
        $sl.TimeLine.MainSequence.Item(1).Timing.TriggerType = 2 # WithPrevious
        $sl.TimeLine.MainSequence.Item(1).Timing.TriggerDelayTime = 0.6
      }
    }
    $pres.Save()
    $pres.CreateVideo($OutFile, $true, 3, 1080, 60, 92)
    $elapsed = 0
    while ($true) {
      $st = $pres.CreateVideoStatus
      if ($st -eq 3) { break }
      if ($st -eq 4 -or $st -eq 0) { throw ("CreateVideo failed status=" + $st) }
      Start-Sleep -Seconds 2
      $elapsed += 2
      if ($elapsed -gt 300) { throw "CreateVideo timeout" }
    }
    $pres.Close(); $pres = $null
    if (Test-Path $tmp) { Remove-Item -Force $tmp }
    Write-Output ("COM_VIDEO_OK " + $OutFile)
  }
} finally {
  if ($pres -ne $null) { try { $pres.Close() } catch {} }
  if ($ppt -ne $null)  { try { $ppt.Quit() } catch {} }
}
