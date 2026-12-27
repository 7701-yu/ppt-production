param(
  [Parameter(Mandatory=$true)][string]$Src,
  [Parameter(Mandatory=$true)][string]$Out,
  [int]$Width = 1280,
  [int]$Height = 720,
  [string]$OfficeExe = "C:\Program Files\Microsoft Office\Root\Office16\POWERPNT.EXE"
)

# Export every slide to PNG using REAL Microsoft Office. No visible window, no WPS process.
#
# NOTE (v2.2.1): the DEFAULT render engine is now WPS - see scripts/render_pptx_wps.py.
# This script is the MS Office path: cross-software compatibility checks, or when the
# user asks for Office. Prefer calling it through:
#   python scripts/render_pptx_wps.py <pptx> <out_dir> --engine office
#
# Do NOT use New-Object -ComObject PowerPoint.Application on this machine:
# the ProgID "PowerPoint.Application" is overridden by WPS at the HKCU level
# (HKCU wins over HKLM), so CoCreateInstance launches wpp.exe and pops up a
# window that needs manual intervention. The only clean path is:
#   1) launch the real POWERPNT.EXE with /Automation
#   2) attach through the Running Object Table
# See references/master-notes.md (2026-12-07, measured).
#
# NOTE: this file is intentionally ASCII-only, because Windows PowerShell 5.1
# reads .ps1 files without a BOM as ANSI and would mangle any non-ASCII text.

$ErrorActionPreference = "Stop"
if (-not (Test-Path -LiteralPath $Src)) { throw "Source not found: $Src" }
New-Item -ItemType Directory -Force -Path $Out | Out-Null

if (-not ("Win32Win" -as [type])) {
Add-Type @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public class Win32Win {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  public static HashSet<int> VisiblePids() {
    var set = new HashSet<int>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      if (IsWindowVisible(h)) { uint pid; GetWindowThreadProcessId(h, out pid); set.Add((int)pid); }
      return true;
    }, IntPtr.Zero);
    return set;
  }
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, System.Text.StringBuilder s, int n);
  // A real Office automation instance owns a HIDDEN PPTFrameClass window.
  // A user GUI instance owns a VISIBLE PPTFrameClass (still visible when minimized).
  public static HashSet<int> AutomationFramePids() {
    var set = new HashSet<int>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      var sb = new System.Text.StringBuilder(256);
      GetClassName(h, sb, sb.Capacity);
      if (!IsWindowVisible(h) && sb.ToString() == "PPTFrameClass") {
        uint pid; GetWindowThreadProcessId(h, out pid); set.Add((int)pid);
      }
      return true;
    }, IntPtr.Zero);
    return set;
  }
}
"@
}

function Get-AttachedOffice {
  try { $a = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application") } catch { $a = $null }
  if ($a -ne $null) {
    try { $null = $a.Presentations.Count } catch { $a = $null }
  }
  if ($a -ne $null) {
    $p = ""
    try { $p = "$($a.Path)" } catch { }
    if ($p -match "(?i)kingsoft|wps") { throw ("COM object is WPS, not real MS Office: " + $p) }
    if ($p -notmatch "(?i)microsoft office") { throw ("Cannot confirm real MS Office path: " + $p) }
    Write-Output ("reused real Office: " + $p)
    return @{ App = $a; Owned = $false; Proc = $null }
  }

  # PowerPoint is single-instance: a leftover automation instance takes over the
  # command line and exits, so the new instance never registers in the ROT.
  # Only kill leftovers that have NO visible window; never touch a user instance.
  $vis = [Win32Win]::VisiblePids()
  $auto = [Win32Win]::AutomationFramePids()
  foreach ($proc in @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue)) {
    # Only windowless instances that carry the hidden automation frame are leftovers.
    # A user instance (even minimized) owns a VISIBLE frame and is never touched.
    if ((-not $vis.Contains($proc.Id)) -and $auto.Contains($proc.Id)) {
      try { $proc.Kill(); Write-Output ("killed stale windowless POWERPNT pid=" + $proc.Id) } catch { }
    }
  }
  Start-Sleep -Seconds 2

  if (-not (Test-Path -LiteralPath $OfficeExe)) { throw ("Real MS Office not found: " + $OfficeExe) }
  $started = Start-Process -FilePath $OfficeExe -ArgumentList "/Automation" -WindowStyle Hidden -PassThru
  Write-Output ("launched POWERPNT pid=" + $started.Id)
  $deadline = (Get-Date).AddSeconds(120)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Seconds 1
    try { $a = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application") } catch { $a = $null }
    if ($a -ne $null) {
      try { $null = $a.Presentations.Count } catch { $a = $null }
    }
    if ($a -ne $null) {
      $p = ""
      try { $p = "$($a.Path)" } catch { }
      if ($p -match "(?i)kingsoft|wps") { throw ("attached to WPS, not real Office: " + $p) }
      if ($p -notmatch "(?i)microsoft office") { throw ("Cannot confirm real MS Office path: " + $p) }
      Write-Output ("attached real Office: " + $p)
      return @{ App = $a; Owned = $true; Proc = $started }
    }
  }
  throw "Timed out attaching to real MS Office (120s)"
}

$h = Get-AttachedOffice
$app = $h.App
$owned = $h.Owned
$startedProc = $h.Proc
$pres = $app.Presentations.Open($Src, $true, $false, $false)
try {
  $pres.Export($Out, "PNG", $Width, $Height)
} finally {
  try { $pres.Close() } catch { }
  if ($owned) {
    try { $app.Quit() } catch { }
    if ($startedProc -ne $null) {
      $exited = $startedProc.WaitForExit(10000)
      if (-not $exited) { try { $startedProc.Kill() } catch { } }
    }
  }
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}
Write-Output ("rendered: " + $Out)
