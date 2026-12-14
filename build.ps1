# Build.ps1 -- build EdSharp 5.0 for .NET Framework 4.8, AnyCPU.
#
# Replaces the earlier Build.cmd batch logic, which died silently inside
# its ReverseMarkdown fetch (the log ended with no ERROR line -- the classic
# signature of a cmd parse casualty in a caret-continued PowerShell block).
# All logic now lives here in PowerShell, where every step runs inside
# try/catch and CANNOT fail without the reason landing in the log.
#
# What it does, in order:
#   1. Starts a fresh, detailed log: Build.log beside this script.
#   2. Records the environment and every effective setting.
#   3. Fetches NuGet dependencies that are not already present:
#      ReverseMarkdown 4.7.1 (and HtmlAgilityPack, which ReverseMarkdown 4.x
#      needs at run time). Each download is verified to really be a zip archive
#      before unpacking, so an error page saved as a file is caught and named.
#   4. Fetches nvdaControllerClient.dll if missing (optional; a warning, not
#      a failure, since the iss ships it with skipifsourcedoesntexist).
#   5. Finds a C# compiler: Roslyn csc from Visual Studio / Build Tools first
#      (via vswhere), then the .NET Framework 4 csc as a logged fallback
#      (which supports only C# 5 -- the log says which one it chose).
#   6. Compiles EdSharp.dll from the support sources, then EdSharp.exe from
#      EdSharp.cs, logging the full compiler command line and all output.
#   7. Compiles EdSharp_setup.exe with Inno Setup's ISCC when Inno Setup 6
#      is installed, following the buildHomerScribe pattern: a machine
#      without Inno Setup still finishes successfully, with a note saying
#      how to compile the installer by hand.
#   8. Ends with a report of every artifact and its size, and SUCCESS or
#      FAILED as the last word of the log.
#
# ASSUMPTIONS, marked so they are easy to correct:
#   A1. EdSharp.dll is built from: Lbc.cs, Say.cs, Inix.cs, KeyMap.cs, Web.cs
#       (whichever exist; missing ones are logged and skipped).
#   A2. EdSharp.exe is built from EdSharp.cs, referencing EdSharp.dll,
#       Tektosyne.dll, Ude.dll, ReverseMarkdown.dll, HtmlAgilityPack.dll.
#   A3. Target: .NET Framework 4.8, AnyCPU, /target:winexe, with
#       EdSharp.manifest and EdSharp.ico applied when present.
# If any assumption is wrong, the log will show exactly which compile step
# failed and with what message; report that back and the fix is small.
#
# Exit codes: 0 build succeeded; 1 build failed (see Build.log).

param(
  [string]$sMode = "",
  # Passed by build.cmd, which owns the kit contract: where the
  # Homer Development Kit is, the version it has already settled, and the
  # log it has already opened. Defaults keep this runnable on its own.
  [string]$HomerDev = "",
  [string]$Version = "",
  [string]$LogFile = ""
)

# "build console" makes a TEMPORARY DEBUGGING BUILD: the exe becomes a
# console program, so the class of failure that kills a windowed EdSharp in
# silence -- a type initializer or assembly that fails before the first line
# of Main -- prints itself to the command window instead. Console mode also
# implies nobump (debug builds must not burn release numbers) and skips the
# installer step (a console EdSharp must never ship). Run plain build
# afterward to restore the real, windowed build.
$bConsole = ($sMode -ieq "console")

# ---- constants --------------------------------------------------------------
# ReverseMarkdown 4.7.1 is compiled against HtmlAgilityPack 1.12.1, and a
# mismatched copy fails at runtime with a manifest-definition error the
# moment any HTML-to-Markdown path runs (Scott's crash of 25 August 2026).
# The pin therefore follows ReverseMarkdown's own reference.
$sHtmlAgilityPackVersion = "1.12.1"
# Markdig is pinned at the latest release (decision of 24 August 2026):
# the 1.x line still targets netstandard2.0, which .NET Framework 4.8
# loads through the netstandard facade, so the newest Markdig runs in the
# EdSharp binary. The core API used here (Markdown.ToHtml, ToPlainText,
# MarkdownPipelineBuilder.UseAdvancedExtensions) is unchanged from 0.x.
$sMarkdigVersion = "1.3.2"
$sNvdaClientUrl = "https://download.nvaccess.org/releases/stable/nvda_2026.1_controllerClient.zip"
# ReverseMarkdown is pinned at the last line that supports .NET Framework:
# the 4.x series ships netstandard2.0, which net48 consumes; 5.x and 6.x ship
# only net8.0 and later, which net48 cannot reference at all (proved by the
# 19 Aug 2026 build log). EdSharp.cs only ever compiled against a 4.x dll, so
# this is the API it is written to. Do not raise this to 5.x or 6.x while
# EdSharp targets .NET Framework 4.8.
$sReverseMarkdownVersion = "4.7.1"

# Hunspell, the spell checking engine behind LibreOffice and Firefox, as
# a managed C# port: no COM, no native library, and dictionaries that are
# plain files. EdSharp's first attempt used the spell checker built into
# Windows, which refused every interface offered to it on the developer's
# own machine; this needs nothing from Windows at all.
$sHunspellVersion = "7.0.1"
# UDE.CSharp, the Mozilla universal charset detector ported to C#: 1.1.0 is its last release (2013), so the pin is final.
$sUdeVersion = "1.1.0"


# The support sources; since the name-collision lesson they compile INTO
# EdSharp.exe rather than into a separate EdSharp.dll.
# THE SHARED CLASSES COME FROM THE KIT, NOT FROM THIS FOLDER.
# EdSharp used to carry its own copies of these, and every one of them had
# drifted from the kit's. They are named here by file name and resolved
# against $HomerDev\CSharp below, so there is one copy on the machine and a
# fix in the kit reaches EdSharp on its next build.
# Elevate.cs travels with Lbc.cs: Lbc's Help box carries the version section
# and the F11 update offer through it.
# Conversion.cs and Table.cs (kit 1.76.0): every file conversion goes through the kit.
# ConversionPage.cs (kit 1.87.1): every web page in the Homer page form, as in every app.
# The whole conversion bundle (kit 1.87.5): media, transcripts and speech as in every app.
$lDllSources = @("Conversion.cs", "ConversionMedia.cs", "ConversionPage.cs", "ConversionPdf.cs", "Elevate.cs", "Inix.cs", "KeyMap.cs", "KeyName.cs", "Lbc.cs", "Log.cs", "MarkdownEdit.cs", "Mdi.cs", "Media.cs", "Paths.cs", "PdfReader.cs", "Quality.cs", "Say.cs", "Table.cs", "Util.cs", "Voice.cs", "Web.cs")
$lExeReferences = @("System.dll", "System.Core.dll", "System.Data.dll", "System.Drawing.dll", "System.IO.Compression.dll", "System.IO.Compression.FileSystem.dll", "System.Web.dll", "System.Windows.Forms.dll", "System.Xml.dll", "Microsoft.VisualBasic.dll")
# UI Automation, which the support sources use (System.Windows.Automation and
# the provider interfaces such as IRawElementProviderSimple). On a machine
# without the .NET Framework Developer Pack these assemblies live in the WPF
# subfolder of the Framework runtime directory, so the compile steps add a
# /lib search path covering both the runtime directory and its WPF subfolder.
$lUiaReferences = @("UIAutomationClient.dll", "UIAutomationProvider.dll", "UIAutomationTypes.dll", "WindowsBase.dll")
$lLibTargetPreference = @("net48", "net472", "net462", "net461", "net46", "net45", "netstandard2.0")
# DEPENDENCIES ARE FETCHED TOO (11 October 2026). Markdig 1.3.2 targets netstandard2.0 and needs System.Memory, which
# needs System.Buffers, System.Runtime.CompilerServices.Unsafe and System.Numerics.Vectors; only Markdig.dll was
# fetched, so Markdown to HTML failed with "Could not load file or assembly 'System.Memory, Version=4.0.5.0'". Each
# package's .nuspec now names what it needs, for the lib target chosen; those are fetched in turn, recorded in the
# package's .fetched note, copied into exec, shipped, and given binding redirects in EdSharp.exe.config.
$script:lQueuedDeps = @()
$script:lLastDeps = @()
$script:lDependencyDlls = @()

# ---- paths and log ----------------------------------------------------------
$sScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
# THE LOG GOES IN logs\, named as every Homer log is. It used to be
# Build.log at the top of the folder, which is why a failed build on
# 25 September left nothing in logs\ to send: the evidence was sitting in a
# file nobody thought to look at. build.cmd passes the log it already
# opened, so the two halves of the build write one story.
if ($LogFile -ne "") { $sLogFile = $LogFile }
else {
  $sLogDir = Join-Path $sScriptDir "logs"
  if (-not (Test-Path -LiteralPath $sLogDir)) { New-Item -ItemType Directory -Path $sLogDir -Force | Out-Null }
  $sLogFile = Join-Path $sLogDir ("EdSharp-build-" + (Get-Date -Format "yyyyMMdd-HHmmss") + ".log")
}
# APPEND, NEVER EMPTY (1 October 2026): build.cmd has already written
# the kit check and the version step to this log; emptying it lost them.
if (-not (Test-Path -LiteralPath $sLogFile)) { Set-Content -LiteralPath $sLogFile -Value "" -Encoding UTF8 }

$bFailed = $false

function writeLog($sText) {
  # THE HOMER LOG LINE (HomerDev 1.43.21): an ISO 8601 time with milliseconds
  # and UTC offset, a five-character level -- ERROR or WARN when the text says
  # so -- then the text, as every Homer log writes it.
  $sStamp = Get-Date -Format "yyyy-MM-ddTHH:mm:ss.fffzzz"
  $sLevel = "INFO "
  if ($sText -match '\b(ERROR|FAIL|FAILED)\b') { $sLevel = "ERROR" } elseif ($sText -match '\bWARN(ING)?\b') { $sLevel = "WARN " }
  Add-Content -LiteralPath $sLogFile -Value "$sStamp $sLevel $sText" -Encoding UTF8
  Write-Host $sText
}
# ---- the Homer Development Kit ----------------------------------------------
# After the log exists, so a kit that cannot be found is recorded rather than
# printed to a console that scrolls away.
# THE NEWEST KIT FOUND IS USED (HomerDev 1.92.5), as build.cmd chooses it: the HomerDev variable, C:\HomerDev and
# this folder are each considered, and the highest version.txt wins. build.cmd passes its choice; this is for a run
# of build.ps1 on its own.
if ($HomerDev -eq "") {
  $nBest = [version]"0.0.0"
  foreach ($sTry in @($env:HomerDev, "C:\HomerDev", $sScriptDir)) {
    if (-not $sTry -or -not (Test-Path -LiteralPath (Join-Path $sTry "exec\CSharp\Lbc.cs"))) { continue }
    $nVersion = [version]"0.0.0"
    try { $nVersion = [version]((Get-Content -Raw -LiteralPath (Join-Path $sTry "version.txt")).Trim([char]0xFEFF, ' ', [char]13, [char]10)) } catch { }
    if ($HomerDev -eq "" -or $nVersion -gt $nBest) { $HomerDev = $sTry; $nBest = $nVersion }
  }
}
if ($HomerDev -eq "" -or -not (Test-Path -LiteralPath (Join-Path $HomerDev "exec\CSharp\Lbc.cs"))) {
  writeLog "ERROR: the Homer Development Kit was not found."
  throw "EdSharp needs the Homer Development Kit. Unzip HomerDev.zip into C:\HomerDev, or set the HomerDev environment variable."
}
$sHomerCSharp = Join-Path $HomerDev "exec\CSharp"
writeLog "Kit: $HomerDev"

# THE KIT'S SHARED SCRIPTS, REFRESHED AT EVERY BUILD (1 October 2026), as DbDo's,
# FileDir's and HomerScribe's builds do. EdSharp's build never copied them, so
# its scripts\release.ps1 stayed the old one, which judged "already on GitHub"
# by an exit code that gh.cmd does not report reliably -- and refused to publish
# 5.0.32, 5.0.33 and 5.0.34 as "ALREADY RELEASED". Each file copied is logged.
foreach ($sShared in @("buildTutorials.cmd", "buildTutorials.ps1", "check.cmd", "check.py", "checkTutorial.cmd",
                       "checkTutorial.py", "finish.cmd", "fixEncoding.cmd", "fixEncoding.py", "installCommon.cmd",
                       "installOllama.cmd", "installScreenReaderSupport.cmd", "makeTutorials.cmd", "makeTutorials.py",
                       "push.cmd", "release.cmd", "release.ps1", "tidy.cmd", "tidy.py", "uiCheck.cmd", "uiCheck.py",
                       "unpushed.cmd", "unpushed.py")) {
  $sFrom = Join-Path $HomerDev ("scripts\" + $sShared)
  $sTo = Join-Path $sScriptDir ("scripts\" + $sShared)
  if (-not (Test-Path -LiteralPath $sFrom)) { writeLog "Kit script not found, so not refreshed: $sFrom"; continue }
  try {
    Copy-Item -LiteralPath $sFrom -Destination $sTo -Force
    writeLog "Refreshed scripts\$sShared from the kit."
  } catch {
    writeLog "WARNING: could not refresh scripts\$sShared from the kit: $($_.Exception.Message)"
  }
}
# Where the build writes: the program, its libraries and the installer, and
# nothing else. Named in LocalFiles.txt, so none of it reaches the repository.
$sExecDir = Join-Path $sScriptDir "exec"
if (-not (Test-Path -LiteralPath $sExecDir)) { New-Item -ItemType Directory -Path $sExecDir -Force | Out-Null }
writeLog "Output folder: $sExecDir"
# THE KIT'S ROUTING TABLE GOES BESIDE THE PROGRAM (kit 1.76.0): Conversion reads
# exec\conversions.inix to choose the way for each conversion. Without it
# nothing converts, so a missing table stops the build here.
$sTableFrom = Join-Path $HomerDev "exec\conversions.inix"
if (-not (Test-Path -LiteralPath $sTableFrom)) { throw "The kit has no exec\conversions.inix at $HomerDev. Run build in the kit, then build again." }
Copy-Item -LiteralPath $sTableFrom -Destination (Join-Path $sExecDir "conversions.inix") -Force
writeLog "Copied conversions.inix from the kit into exec."


function runTool($sExeFile, $lArguments, $sPurpose) {
  # Runs one external command, logging the verbatim command line, every line
  # of its output, and its exit code. Returns the exit code.
  writeLog "RUN ($sPurpose): `"$sExeFile`" $($lArguments -join " ")"
  $sOutput = & $sExeFile @lArguments 2>&1 | Out-String
  $iExit = $LASTEXITCODE
  if ($sOutput.Trim() -ne "") { Add-Content -LiteralPath $sLogFile -Value $sOutput -Encoding UTF8; Write-Host $sOutput }
  writeLog "EXIT ($sPurpose): $iExit"
  return $iExit
}

function fetchNugetPackage($sPackageId, $sVersion) {
  # Downloads a nupkg from the official NuGet flat-container url, VERIFIES the
  # file is really a zip (an error body saved to disk is the failure that cost
  # an evening on the GetAudibleInfo build), unpacks it, and copies the best
  # lib DLLs for .NET Framework 4.8 into the script folder. Throws on failure;
  # the caller's catch puts the details in the log.
  $sIdLower = $sPackageId.ToLower()
  $sUrl = "https://api.nuget.org/v3-flatcontainer/$sIdLower/$sVersion/$sIdLower.$sVersion.nupkg"
  $sZipFile = Join-Path $env:TEMP "$sIdLower.$sVersion.zip"
  $sUnpackDir = Join-Path $env:TEMP "$sIdLower.$sVersion.unpack"

  writeLog "Fetching $sPackageId $sVersion from $sUrl"
  Invoke-WebRequest -Uri $sUrl -OutFile $sZipFile -UseBasicParsing -ErrorAction Stop
  $fZip = Get-Item -LiteralPath $sZipFile
  writeLog "Downloaded $($fZip.Length) bytes to $sZipFile"

  # A real zip begins with the bytes PK. Anything else is an error body.
  $binHeader = [System.IO.File]::ReadAllBytes($sZipFile)[0..1]
  if (-not ($binHeader[0] -eq 0x50 -and $binHeader[1] -eq 0x4B)) { throw "$sPackageId download is not a zip archive (first bytes are not PK). The url may be wrong or the server returned an error page: $sUrl" }
  writeLog "Zip signature verified for $sPackageId."

  if (Test-Path -LiteralPath $sUnpackDir) { Remove-Item -LiteralPath $sUnpackDir -Recurse -Force }
  Expand-Archive -LiteralPath $sZipFile -DestinationPath $sUnpackDir -Force -ErrorAction Stop
  writeLog "Unpacked to $sUnpackDir"

  $sChosenDir = ""
  foreach ($sTarget in $lLibTargetPreference) {
    $sCandidateDir = Join-Path $sUnpackDir "lib\$sTarget"
    if (Test-Path -LiteralPath $sCandidateDir) { $sChosenDir = $sCandidateDir; break }
  }
  if ($sChosenDir -eq "") {
    $lFound = Get-ChildItem -LiteralPath (Join-Path $sUnpackDir "lib") -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name }
    throw "$sPackageId $sVersion has no lib target usable for .NET Framework 4.8. Targets present: $($lFound -join ", ")"
  }
  writeLog "Chose lib target: $sChosenDir"
  # What this package needs on that target, from its own .nuspec.
  $script:lLastDeps = @()
  $fNuspec = Get-ChildItem -LiteralPath $sUnpackDir -Filter "*.nuspec" -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($fNuspec) {
    try {
      [xml]$xNuspec = Get-Content -LiteralPath $fNuspec.FullName -Raw
      $sLeaf = Split-Path $sChosenDir -Leaf
      $sWanted = ""
      if ($sLeaf -like "netstandard*") { $sWanted = ".NETStandard" + $sLeaf.Substring(11) }
      elseif ($sLeaf -match '^net(\d)(\d)(\d)?$') { $sWanted = ".NETFramework" + $Matches[1] + "." + $Matches[2] + $(if ($Matches[3]) { "." + $Matches[3] } else { "" }) }
      $oGroup = @($xNuspec.package.metadata.dependencies.group) | Where-Object { $_ -and $_.targetFramework -eq $sWanted } | Select-Object -First 1
      if ($oGroup) {
        foreach ($oDep in @($oGroup.dependency)) {
          if (-not $oDep) { continue }
          $sDepId = [string]$oDep.id
          if ($sDepId -like "NETStandard.Library*" -or $sDepId -like "Microsoft.NETCore*") { continue }
          $sDepVersion = ([regex]::Match([string]$oDep.version, '\d+(\.\d+)+')).Value
          if ($sDepVersion -ne "") { $script:lLastDeps += "$sDepId $sDepVersion" }
        }
      }
      writeLog "$sPackageId $sVersion needs on $sWanted`: $(if ($script:lLastDeps.Count) { $script:lLastDeps -join ', ' } else { 'nothing more' })"
    } catch { writeLog "WARNING: the .nuspec of $sPackageId could not be read: $($_.Exception.Message)" }
  }

  foreach ($fDll in Get-ChildItem -LiteralPath $sChosenDir -Filter "*.dll") {
    # A running EdSharp loads these libraries from this folder, and a locked
    # dll fails the copy with an unhelpful IOException. Name the culprit and
    # the remedy instead.
    $lLockers = @(Get-Process -Name EdSharp, ijs -ErrorAction SilentlyContinue | Where-Object { try { (Split-Path $_.Path -Parent) -ieq $sScriptDir } catch { $false } })
    if ($lLockers.Count -gt 0) {
      $sWho = ($lLockers | ForEach-Object { "$($_.ProcessName) (pid $($_.Id))" }) -join ", "
      throw "Cannot replace $($fDll.Name): $sWho is running from $sScriptDir and holds it. Close it and run the build again."
    }
    Copy-Item -LiteralPath $fDll.FullName -Destination (Join-Path $sScriptDir $fDll.Name) -Force
    writeLog "Copied $($fDll.Name) ($($fDll.Length) bytes) to the build folder."
  }
  Remove-Item -LiteralPath $sZipFile -Force -ErrorAction SilentlyContinue
  Remove-Item -LiteralPath $sUnpackDir -Recurse -Force -ErrorAction SilentlyContinue
}

function findCsc() {
  # Roslyn csc from Visual Studio or Build Tools first (modern C#), located
  # through vswhere; the .NET Framework csc (C# 5 only) as a logged fallback.
  $sVswhereFile = Join-Path ${env:ProgramFiles(x86)} "Microsoft Visual Studio\Installer\vswhere.exe"
  if (Test-Path -LiteralPath $sVswhereFile) {
    $sInstallDir = & $sVswhereFile -latest -products * -requires Microsoft.Component.MSBuild -property installationPath 2>$null | Select-Object -First 1
    if ($null -ne $sInstallDir -and $sInstallDir -ne "") {
      $sRoslynFile = Join-Path $sInstallDir "MSBuild\Current\Bin\Roslyn\csc.exe"
      if (Test-Path -LiteralPath $sRoslynFile) { writeLog "Compiler: Roslyn csc via vswhere: $sRoslynFile"; return $sRoslynFile }
    }
  }
  $sFrameworkFile = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
  if (Test-Path -LiteralPath $sFrameworkFile) { writeLog "Compiler: .NET Framework csc (C# 5 ONLY -- if the sources use newer syntax, install Visual Studio Build Tools): $sFrameworkFile"; return $sFrameworkFile }
  throw "No C# compiler found. Install Visual Studio Build Tools 2022 (https://visualstudio.microsoft.com/downloads/) or repair the .NET Framework."
}

function compareVersions($sLeft, $sRight) {
  # -1, 0, or 1, comparing dotted numbers part by part with missing parts as
  # zero. A part that is not a number makes its version compare as older,
  # so an odd tag can never become the base to count from.
  $lLeft = $sLeft.Split(".")
  $lRight = $sRight.Split(".")
  $iCount = [Math]::Max($lLeft.Count, $lRight.Count)
  for ($iPart = 0; $iPart -lt $iCount; $iPart++) {
    $iLeft = 0
    $iRight = 0
    if ($iPart -lt $lLeft.Count) { if (-not [int]::TryParse($lLeft[$iPart], [ref]$iLeft)) { return -1 } }
    if ($iPart -lt $lRight.Count) { if (-not [int]::TryParse($lRight[$iPart], [ref]$iRight)) { return 1 } }
    if ($iLeft -lt $iRight) { return -1 }
    if ($iLeft -gt $iRight) { return 1 }
  }
  return 0
}

function nextVersion($sCurrent) {
  # The last dotted part goes up by one; fewer than three parts gain one,
  # so 5.0 becomes 5.0.1 and a bare 7 becomes 7.0.1 (HomerScribe's rule).
  $lParts = $sCurrent.Split(".")
  if ($lParts.Count -ge 3) {
    $lParts[$lParts.Count - 1] = [string]([int]$lParts[$lParts.Count - 1] + 1)
    return ($lParts -join ".")
  }
  if ($lParts.Count -eq 2) { return "$sCurrent.1" }
  return "$sCurrent.0.1"
}

function findJsc() {
  # The JScript .NET compiler ships inside the .NET Framework itself, 64-bit
  # first. It builds the runtime evaluator, so a machine without it needs a
  # Framework repair, not a workaround.
  $sJscFile = Join-Path $env:SystemRoot "Microsoft.NET\Framework64\v4.0.30319\jsc.exe"
  if (Test-Path -LiteralPath $sJscFile) { return $sJscFile }
  $sJscFile = Join-Path $env:SystemRoot "Microsoft.NET\Framework\v4.0.30319\jsc.exe"
  if (Test-Path -LiteralPath $sJscFile) { return $sJscFile }
  return ""
}

function findIscc() {
  # Inno Setup 6's command-line compiler, in the two standard locations,
  # exactly as buildHomerScribe.cmd looks for it. Returns "" when absent,
  # which is a note rather than a failure.
  $sIsccFile = Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"
  if (Test-Path -LiteralPath $sIsccFile) { return $sIsccFile }
  $sIsccFile = Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe"
  if (Test-Path -LiteralPath $sIsccFile) { return $sIsccFile }
  return ""
}

function findNetstandardFacade() {
  # ReverseMarkdown 5.x ships as netstandard2.0; compiling a net48 program
  # against it needs the netstandard facade reference. Run time needs nothing
  # extra on 4.8. Returns "" when not found, and the compile step warns.
  $sFacadeFile = Join-Path ${env:ProgramFiles(x86)} "Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8\Facades\netstandard.dll"
  if (Test-Path -LiteralPath $sFacadeFile) { return $sFacadeFile }
  $sFacadeFile = Join-Path ${env:ProgramFiles(x86)} "Reference Assemblies\Microsoft\Framework\.NETFramework\v4.7.2\Facades\netstandard.dll"
  if (Test-Path -LiteralPath $sFacadeFile) { return $sFacadeFile }
  # The Framework's own copies, present on every 4.7.1+ machine even without
  # any Developer Pack: the GAC entry first, then the runtime Facades folder.
  $sFacadeFile = Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\netstandard\v4.0_2.0.0.0__cc7b13ffcd2ddd51\netstandard.dll"
  if (Test-Path -LiteralPath $sFacadeFile) { return $sFacadeFile }
  $sFacadeFile = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\Facades\netstandard.dll"
  if (Test-Path -LiteralPath $sFacadeFile) { return $sFacadeFile }
  return ""
}

# ---- main -------------------------------------------------------------------
try {
  Set-Location -LiteralPath $sScriptDir

  writeLog "EdSharp build starting."
  writeLog "Script: $($MyInvocation.MyCommand.Path)"
  writeLog "Command line: $($MyInvocation.Line)"
  writeLog "PowerShell: $($PSVersionTable.PSVersion), platform: $([System.Environment]::OSVersion.VersionString), 64-bit process: $([System.Environment]::Is64BitProcess)"
  writeLog "Working directory: $(Get-Location)"
  writeLog "Settings: ReverseMarkdown=$sReverseMarkdownVersion, HtmlAgilityPack=$sHtmlAgilityPackVersion, Markdig=$sMarkdigVersion, Hunspell=$sHunspellVersion, log=$sLogFile"

  # ---- version: bump the iss AppVersion past every released tag ----------
  # EdSharp's version lives in EdSharp_setup.iss (the plain AppVersion=
  # directive; that file is the single source, playing the role version.txt
  # plays for the other Homer Tools). v5.0 through v5.0.10 are already
  # released, so a build that leaves the number alone hands scripts\release a
  # version it must refuse. This is HomerScribe's takeNextVersion pattern:
  # increment the last dotted part, step over any number that already
  # carries a v-tag on origin, and rewrite the version lines in the iss.
  # Run "build nobump" to keep the current number.
  # THE VERSION IS SETTLED BEFORE THIS SCRIPT RUNS. build.cmd steps
  # version.txt, writes Version.cs from it and passes the number here; the
  # installer script reads version.txt directly; scripts\release reads it back
  # out of the built setup's own version resource. One source of truth.
  #
  # What was here instead: the number was read from AppVersion in the .iss,
  # compared with the release tags on the remote, incremented and written
  # back into the .iss. Two systems minting numbers -- version.txt said
  # 5.0.1 while this said 5.0.43 -- and on 25 September this one read the
  # literal "{#MyAppVersion}" as a version, because the .iss now computes
  # AppVersion from version.txt rather than stating it.
  if ($Version -ne "") {
    $sNewVersion = $Version
    writeLog "Version: $sNewVersion (from version.txt, by way of build.cmd)"
  } else {
    $sVersionFile = Join-Path $sScriptDir "version.txt"
    if (-not (Test-Path -LiteralPath $sVersionFile)) { throw "version.txt was not found. Run build.cmd, which owns the version." }
    $sNewVersion = ([System.IO.File]::ReadAllText($sVersionFile)).Trim()
    writeLog "Version: $sNewVersion (read from version.txt)"
  }

  [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
  writeLog "TLS 1.2 enabled for downloads."

  # ---- 2c1. configs\EdSharp.ini and configs\Hotkeys.ini are .inix (10 November 2026) ----
  # EdSharpDefaults.inix and Hotkeys.inix replace them and come in EdSharp.zip; once each new file is here, its old
  # one is removed, and logged. People's own settings are in %LOCALAPPDATA%\EdSharp, not in the project.
  foreach ($aPair in @(@("configs\EdSharp.ini", "configs\EdSharpDefaults.inix"), @("configs\Hotkeys.ini", "configs\Hotkeys.inix"))) {
    $sOldConfig = Join-Path $sScriptDir $aPair[0]
    $sNewConfig = Join-Path $sScriptDir $aPair[1]
    if ((Test-Path -LiteralPath $sOldConfig) -and (Test-Path -LiteralPath $sNewConfig)) {
      Remove-Item -LiteralPath $sOldConfig -Force
      writeLog ("retired " + $aPair[0] + "; " + $aPair[1] + " replaces it")
    }
  }

  # ---- 2c1b. FetchUde.ps1 is retired (12 December 2026) ----
  # The build now fetches Ude itself, from the UDE.CSharp package, and compiles the detection in, so the old fetch
  # script, left at the top of the project and packed into the installer by the last build, goes to notes\retired.
  $sOldUde = Join-Path $sScriptDir "FetchUde.ps1"
  if (Test-Path -LiteralPath $sOldUde) {
    $sRetiredDir = Join-Path $sScriptDir "notes\retired"
    New-Item -ItemType Directory -Force -Path $sRetiredDir | Out-Null
    Move-Item -LiteralPath $sOldUde -Destination (Join-Path $sRetiredDir "FetchUde.ps1") -Force
    writeLog "retired FetchUde.ps1 into notes\retired; the build fetches Ude itself"
  }

  # ---- 2c2. templates\snippets is templates\scripts (10 November 2026) ----
  # EdSharp and DbDo both invoke scripts, so the folder took that word. The new folder comes in EdSharp.zip; once it
  # holds every file the old one does, the old one is removed, logged file by file; until then it is left alone.
  $sOldScripts = Join-Path $sScriptDir "templates\snippets"
  $sNewScripts = Join-Path $sScriptDir "templates\scripts"
  if ((Test-Path -LiteralPath $sOldScripts -PathType Container) -and (Test-Path -LiteralPath $sNewScripts -PathType Container)) {
    $lMissing = @(Get-ChildItem -LiteralPath $sOldScripts -Recurse -File | Where-Object {
      -not (Test-Path -LiteralPath (Join-Path $sNewScripts $_.FullName.Substring($sOldScripts.Length).TrimStart([char]92)))
    })
    if ($lMissing.Count -eq 0) {
      foreach ($oFile in @(Get-ChildItem -LiteralPath $sOldScripts -Recurse -File)) { writeLog ("retired " + $oFile.FullName + "; templates\scripts has it") }
      Remove-Item -LiteralPath $sOldScripts -Recurse -Force
      writeLog "templates\snippets removed: templates\scripts holds every file it did"
    } else {
      writeLog ("templates\snippets kept: " + $lMissing.Count + " file(s) not yet in templates\scripts, such as " + $lMissing[0].FullName)
    }
  }

  # ---- 2d. Retire the old top-level Convert and Samples folders (9 October 2026) ----
  # Leftovers from the layout before configs\convert and templates\samples:
  # the program reads neither, every file in them but one was already kept,
  # word for word, where EdSharp does read, and the kit's layout check names
  # them as folders outside the Homer tree. Each file is moved into
  # notes\retired, never deleted, and each move is logged.
  # Snippets joined them on 9 October 2026: the installer ships templates\snippets, and the top-level Snippets
  # folder the old layout used was found by the kit's layout check once that check stopped crashing.
  foreach ($sOld in @("Convert", "Samples", "Snippets")) {
    $sOldDir = Join-Path $sScriptDir $sOld
    if (-not (Test-Path -LiteralPath $sOldDir -PathType Container)) { continue }
    $sRetired = Join-Path $sScriptDir ("notes\retired\" + $sOld)
    New-Item -ItemType Directory -Force -Path $sRetired | Out-Null
    foreach ($oFile in @(Get-ChildItem -LiteralPath $sOldDir -Recurse -File)) {
      $sRelative = $oFile.FullName.Substring($sOldDir.Length).TrimStart([char]92)
      $sTarget = Join-Path $sRetired $sRelative
      New-Item -ItemType Directory -Force -Path (Split-Path -Parent $sTarget) | Out-Null
      Move-Item -LiteralPath $oFile.FullName -Destination $sTarget -Force
      writeLog ("Retired: " + $sOld + "\" + $sRelative + " moved into notes\retired\" + $sOld)
    }
    Remove-Item -LiteralPath $sOldDir -Recurse -Force
    writeLog ("Retired: the top-level " + $sOld + " folder, which nothing reads, is gone; its files are in notes\retired\" + $sOld)
  }

  # ---- 2e. Retire the converters the Homer kit replaced (19 October 2026) ----
  # Open Other Format, Text Convert and Export use the kit's conversions first, so these scripts and
  # tools in configs\convert are reached by nothing: any2htm, any2md, any2txt, doc2txt, pdf2md with its
  # pdfRich.py, sheet2md, OfficeConvert and the copy of 2htm. As in 2d, each is moved into
  # notes\retired\convert, never deleted, and each move is logged. ROLLBACK: move them back.
  $sConvertDir = Join-Path $sScriptDir "configs\convert"
  $sRetiredConvert = Join-Path $sScriptDir "notes\retired\convert"
  # mdx2docx.cmd and mdx2htm.cmd joined the list on 12 December 2026: Homer Markdown is .md only, and the kit's own
  # conversions make inix tables in any .md file before Pandoc runs (kit 1.452.0).
  foreach ($sName in @("2htm", "any2htm.cmd", "any2md.cmd", "any2txt.cmd", "doc2txt.bat", "doc2txt.cmd", "mdx2docx.cmd", "mdx2htm.cmd", "OfficeConvert", "pdf2md.cmd", "pdfRich.py", "sheet2md.cmd")) {
    $sOldPath = Join-Path $sConvertDir $sName
    if (-not (Test-Path -LiteralPath $sOldPath)) { continue }
    New-Item -ItemType Directory -Force -Path $sRetiredConvert | Out-Null
    $sTarget = Join-Path $sRetiredConvert $sName
    if (Test-Path -LiteralPath $sTarget) { Remove-Item -LiteralPath $sTarget -Recurse -Force }
    Move-Item -LiteralPath $sOldPath -Destination $sTarget -Force
    writeLog ("Retired: configs\convert\" + $sName + " moved into notes\retired\convert; the kit's conversions replace it")
  }

  # ---- 2c. The spelling dictionary ----
  # Hunspell dictionaries are two plain text files, an affix file and a
  # word list, published by the LibreOffice project. About one megabyte
  # for American English, fetched once and then left alone.
  # WHERE EDSHARP READS THEM (9 October 2026): EdSharp opens data\dictionaries, and the installer ships
  # data\dictionaries\*, but this step fetched into a top-level Dictionaries folder, so the installer found nothing
  # to ship and the spell checker had no dictionary. They are fetched where they are read, and any already in the
  # old folder are moved there rather than fetched again.
  $sDictDir = Join-Path $sScriptDir "data\dictionaries"
  if (-not (Test-Path -LiteralPath $sDictDir)) { New-Item -ItemType Directory -Force -Path $sDictDir | Out-Null }
  $sOldDictDir = Join-Path $sScriptDir "Dictionaries"
  if (Test-Path -LiteralPath $sOldDictDir -PathType Container) {
    foreach ($oFile in @(Get-ChildItem -LiteralPath $sOldDictDir -File)) {
      $sTarget = Join-Path $sDictDir $oFile.Name
      if (Test-Path -LiteralPath $sTarget) { writeLog ("Dictionary " + $oFile.Name + " already in data\dictionaries; the old copy is dropped") }
      else { Move-Item -LiteralPath $oFile.FullName -Destination $sTarget -Force; writeLog ("Moved Dictionaries\" + $oFile.Name + " into data\dictionaries, where EdSharp reads it") }
    }
    Remove-Item -LiteralPath $sOldDictDir -Recurse -Force
    writeLog "The top-level Dictionaries folder is gone; the dictionaries are in data\dictionaries."
  }
  foreach ($sPair in @(@("en_US.aff", "https://raw.githubusercontent.com/LibreOffice/dictionaries/master/en/en_US.aff"),
                       @("en_US.dic", "https://raw.githubusercontent.com/LibreOffice/dictionaries/master/en/en_US.dic"))) {
    $sName = $sPair[0]
    $sUrl = $sPair[1]
    $sTarget = Join-Path $sDictDir $sName
    if (Test-Path -LiteralPath $sTarget) {
      writeLog "Dictionary $sName present; fetch skipped."
      continue
    }
    try {
      writeLog "Fetching $sName from $sUrl"
      Invoke-WebRequest -Uri $sUrl -OutFile $sTarget -UseBasicParsing
      writeLog "Fetched $sName ($([math]::Round((Get-Item $sTarget).Length / 1KB)) KB)"
    } catch {
      writeLog "WARNING: $sName could not be fetched: $($_.Exception.Message). Spell check will fall back to the Windows checker."
    }
  }

  # ---- 2a. Retire the LaTeX scripts at the source ----
  # The JAWS scripts folder in this repository still carries the Process
  # LaTeX feature, retired long ago: its key bindings claim F12 and its
  # neighbours, which EdSharp now uses for Chat with AI and Copy Log.
  # Every installation copies this folder into the user's JAWS settings,
  # so cleaning it here is the only permanent cure -- the installer's own
  # scrub cannot always write to those settings while JAWS is running.
  $sScriptsDir = Join-Path $sScriptDir "Scripts"
  if (Test-Path -LiteralPath $sScriptsDir) {
    $iScrubbed = 0
    foreach ($fileMap in @(Get-ChildItem -LiteralPath $sScriptsDir -File -Filter "*.jkm" -ErrorAction SilentlyContinue)) {
      $lKept = @(); $iDropped = 0
      foreach ($sLine in @(Get-Content -LiteralPath $fileMap.FullName)) {
        if (($sLine -match "=.*late[xc]") -or ($sLine -match "^\s*[^;=]*\bf12\b[^=]*=")) { $iDropped++ } else { $lKept += $sLine }
      }
      if ($iDropped -gt 0) {
        Set-Content -LiteralPath $fileMap.FullName -Value $lKept
        writeLog "Scripts: removed $iDropped retired binding(s) from $($fileMap.Name)"
        $iScrubbed += $iDropped
      }
    }
    foreach ($fileScript in @(Get-ChildItem -LiteralPath $sScriptsDir -File -Filter "*.jss" -ErrorAction SilentlyContinue)) {
      $sBody = [System.IO.File]::ReadAllText($fileScript.FullName)
      $sClean = [regex]::Replace($sBody, "(?ims)^[ \t]*Script[ \t]+\w*late[xc]\w*[ \t]*\(.*?^[ \t]*EndScript[ \t]*\r?\n?", "")
      if ($sClean -ne $sBody) {
        [System.IO.File]::WriteAllText($fileScript.FullName, $sClean)
        writeLog "Scripts: removed retired script block(s) from $($fileScript.Name)"
        $iScrubbed++
      }
    }
    if ($iScrubbed -eq 0) { writeLog "Scripts: no retired LaTeX bindings or scripts remain." }
    else { writeLog "Scripts: $iScrubbed retired item(s) removed; commit the Scripts folder." }
  }

  # ---- 2b. Source audit ----
  # Checks the compiler cannot make: shortcut collisions, dialog buttons
  # sharing an access key, compiler-table patterns that are not legal
  # expressions, conversion entries pointing at scripts that are gone,
  # brace balance, and which features still reach for Microsoft Office.
  # Each of these has broken EdSharp at least once. A failure stops the
  # build here, where it costs a second, rather than in a tester's hands.
  # THE SOURCE AUDIT IS THE KIT'S JOB NOW. auditEdSharp.py and the
  # repoPolicy behind it were EdSharp's own earlier edition of what
  # scripts\check does, and they know nothing of the folder layout
  # this app moved to -- which is exactly how the first build after the
  # migration failed, on 25 September, with "Tracked files are ones the
  # project needs". The kit's check runs from scripts\release, and by hand as
  # scripts\check --build, where a failure stops a release rather
  # than a build.
  #
  # EdSharp's own invariants that the kit does not cover -- duplicate
  # shortcuts, access keys, the compiler table, which features reach for
  # Office -- are worth keeping. They belong in the kit's check or in
  # accept.inix, not in a script the migration retired.

  # ---- 3. NuGet dependencies ----
  # PRESENT is not the same as RIGHT. A stray wrong-version Markdig once sat
  # where the pinned 0.42 belonged; the old exists-check trusted it, and every
  # EdSharp built that day died at startup wanting System.Memory -- silently,
  # because even the error dialog needed the broken library. So each pinned
  # dll is now verified by the version stamped inside it: the wrong version
  # is deleted and the pinned one fetched.
  foreach ($lPin in @(
      @("ReverseMarkdown", $sReverseMarkdownVersion),
      @("HtmlAgilityPack", $sHtmlAgilityPackVersion),
      @("Markdig", $sMarkdigVersion),
      @("WeCantSpell.Hunspell", $sHunspellVersion))) {
    $sPackageId = $lPin[0]
    $sPinVersion = $lPin[1]
    $sDllFile = Join-Path $sScriptDir "$sPackageId.dll"
    $bFetch = $true
    if (Test-Path -LiteralPath $sDllFile) {
      try {
        $sFound = [System.Reflection.AssemblyName]::GetAssemblyName($sDllFile).Version.ToString()
      } catch {
        $sFound = "unreadable ($($_.Exception.Message))"
      }
      # The pin "0.42.0" matches assembly version "0.42.0.0": compare on the
      # pin's own dotted parts.
      $lPinParts = $sPinVersion.Split(".")
      $lFoundParts = $sFound.Split(".")
      $bMatch = ($lFoundParts.Count -ge $lPinParts.Count)
      if ($bMatch) {
        for ($iPart = 0; $iPart -lt $lPinParts.Count; $iPart++) {
          if ($lFoundParts[$iPart] -ne $lPinParts[$iPart]) { $bMatch = $false }
        }
      }
      # The note left by the last fetch counts as proof, for the packages
      # whose assembly stamp does not match their package number.
      $sFetchedFile = Join-Path $sScriptDir "$sPackageId.fetched"
      # A note from before dependencies were recorded (no "deps:" line) is stale: fetch once more to learn them.
      $lNote = @()
      if (Test-Path -LiteralPath $sFetchedFile) { $lNote = @(Get-Content -LiteralPath $sFetchedFile) }
      if ($bMatch -and $lNote.Count -ge 2 -and $lNote[1].Trim() -eq "deps:") { $script:lQueuedDeps += @($lNote | Select-Object -Skip 2 | Where-Object { $_.Trim() -ne "" }) }
      elseif ($bMatch -and ($lNote.Count -lt 2 -or $lNote[1].Trim() -ne "deps:")) { writeLog "$sPackageId.fetched records no dependencies yet, so $sPackageId is fetched again to learn them."; $bMatch = $false }
      if ((-not $bMatch) -and $lNote.Count -ge 2 -and $lNote[1].Trim() -eq "deps:") {
        $sFetchedVersion = $lNote[0].Trim()
        if ($sFetchedVersion -eq $sPinVersion) {
          $script:lQueuedDeps += @($lNote | Select-Object -Skip 2 | Where-Object { $_.Trim() -ne "" })
          writeLog "$sPackageId.dll stamps itself $sFound but was fetched as $sPinVersion; fetch skipped."
          $bMatch = $true
        }
      }
      if ($bMatch) {
        writeLog "$sPackageId.dll present with the pinned version $sFound; fetch skipped."
        $bFetch = $false
      } else {
        writeLog "$sPackageId.dll present but WRONG VERSION: found $sFound, pinned $sPinVersion. Deleting and refetching."
        Remove-Item -LiteralPath $sDllFile -Force
      }
    }
    if ($bFetch) {
      fetchNugetPackage $sPackageId $sPinVersion
      $sAfter = [System.Reflection.AssemblyName]::GetAssemblyName($sDllFile).Version.ToString()
      writeLog "$sPackageId.dll fetched; version on disk is now $sAfter."
      # Some packages stamp their assembly with a rounder number than the
      # package version: Markdig 1.3.2 reports 1.3.0.0, and Hunspell
      # 7.0.1 reports 7.0.0.0. Without a note of what was actually
      # fetched, the version check above would find a mismatch and
      # download the same file on every build for ever. The note fixes
      # that, and deleting it forces a fresh fetch.
      Set-Content -LiteralPath (Join-Path $sScriptDir "$sPackageId.fetched") -Value (@($sPinVersion, "deps:") + $script:lLastDeps)
      $script:lQueuedDeps += $script:lLastDeps
    }
  }
  # ---- 3b. What the pinned packages need, and what that needs ----
  $dDone = @{}
  while ($script:lQueuedDeps.Count -gt 0) {
    $sEntry = $script:lQueuedDeps[0]
    $script:lQueuedDeps = @($script:lQueuedDeps | Select-Object -Skip 1)
    $sDepId, $sDepVersion = $sEntry.Trim().Split(" ", 2)
    if ($dDone.ContainsKey($sDepId)) { continue }
    $dDone[$sDepId] = $true
    $sDepDll = Join-Path $sScriptDir "$sDepId.dll"
    $sDepNote = Join-Path $sScriptDir "$sDepId.fetched"
    $lDepNote = @()
    if (Test-Path -LiteralPath $sDepNote) { $lDepNote = @(Get-Content -LiteralPath $sDepNote) }
    if ((Test-Path -LiteralPath $sDepDll) -and $lDepNote.Count -ge 2 -and $lDepNote[0].Trim() -eq $sDepVersion -and $lDepNote[1].Trim() -eq "deps:") {
      writeLog "Dependency $sDepId $sDepVersion present; fetch skipped."
      $script:lQueuedDeps += @($lDepNote | Select-Object -Skip 2 | Where-Object { $_.Trim() -ne "" })
    } else {
      fetchNugetPackage $sDepId $sDepVersion
      Set-Content -LiteralPath $sDepNote -Value (@($sDepVersion, "deps:") + $script:lLastDeps)
      $script:lQueuedDeps += $script:lLastDeps
      writeLog "Dependency $sDepId $sDepVersion fetched."
    }
    if (Test-Path -LiteralPath $sDepDll) { $script:lDependencyDlls += "$sDepId.dll" }
  }
  writeLog "Dependencies to ship: $(if ($script:lDependencyDlls.Count) { $script:lDependencyDlls -join ', ' } else { 'none' })"

  # ---- 4. NVDA controller client (optional) ----
  $sNvdaDllFile = Join-Path $sScriptDir "nvdaControllerClient.dll"
  # CARRIED BY THE REPOSITORY, SO RESTORED LIKE TEKTOSYNE. A tidy before kit
  # 1.43.11 moved it from the top of the project into notes; the copy the
  # build left in exec is taken back rather than fetching from an address
  # that dies with each NVDA release.
  if (-not (Test-Path -LiteralPath $sNvdaDllFile)) {
    $sNvdaKept = Join-Path $sExecDir "nvdaControllerClient.dll"
    if (Test-Path -LiteralPath $sNvdaKept) { Copy-Item -LiteralPath $sNvdaKept -Destination $sNvdaDllFile -Force; writeLog "nvdaControllerClient.dll restored from $sNvdaKept" }
  }
  if (Test-Path -LiteralPath $sNvdaDllFile) { writeLog "nvdaControllerClient.dll already present; fetch skipped." }
  else {
    try {
      writeLog "Fetching NVDA controller client from $sNvdaClientUrl"
      $sNvdaZipFile = Join-Path $env:TEMP "nvdaControllerClient.zip"
      $sNvdaUnpackDir = Join-Path $env:TEMP "nvdaControllerClient.unpack"
      Invoke-WebRequest -Uri $sNvdaClientUrl -OutFile $sNvdaZipFile -UseBasicParsing -ErrorAction Stop
      if (Test-Path -LiteralPath $sNvdaUnpackDir) { Remove-Item -LiteralPath $sNvdaUnpackDir -Recurse -Force }
      Expand-Archive -LiteralPath $sNvdaZipFile -DestinationPath $sNvdaUnpackDir -Force -ErrorAction Stop
      $fNvdaDll = Get-ChildItem -LiteralPath $sNvdaUnpackDir -Recurse -Filter "nvdaControllerClient64.dll" | Select-Object -First 1
      if ($null -eq $fNvdaDll) { $fNvdaDll = Get-ChildItem -LiteralPath $sNvdaUnpackDir -Recurse -Filter "nvdaControllerClient.dll" | Select-Object -First 1 }
      if ($null -eq $fNvdaDll) { writeLog "WARNING: no controller client dll found inside the NVDA archive; continuing without it." }
      else { Copy-Item -LiteralPath $fNvdaDll.FullName -Destination $sNvdaDllFile -Force; writeLog "Copied $($fNvdaDll.Name) as nvdaControllerClient.dll." }
      Remove-Item -LiteralPath $sNvdaZipFile -Force -ErrorAction SilentlyContinue
      Remove-Item -LiteralPath $sNvdaUnpackDir -Recurse -Force -ErrorAction SilentlyContinue
    } catch {
      writeLog "NOTE: the NVDA controller client could not be refreshed (the address carries the NVDA release number and moves with it); the copy in the repository ships ($($_.Exception.Message)); continuing, since the installer treats it as optional."
    }
  }

  # ---- 5. compiler ----
  $sCscFile = findCsc
  # Reference search path for assemblies that are not beside the compiler:
  # the Framework runtime directory and its WPF subfolder, which is where the
  # UI Automation and WindowsBase assemblies live when no Developer Pack is
  # installed.
  $sRuntimeDir = [System.Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory().TrimEnd("\")
  $sWpfDir = Join-Path $sRuntimeDir "WPF"
  $sLibSearch = "/lib:$sRuntimeDir,$sWpfDir"
  writeLog "Reference search path: $sRuntimeDir and $sWpfDir"
  $sFacadeFile = findNetstandardFacade
  if ($sFacadeFile -ne "") { writeLog "netstandard facade (required for Markdig): $sFacadeFile" }
  else { writeLog "WARNING: netstandard.dll facade not found anywhere; compiling against Markdig (netstandard2.0) will fail. Installing the .NET Framework 4.8 Developer Pack fixes this." }

  # ---- 6a. EdSharp.dll (assumption A1) ----
  $lDllExisting = @()
  # WHAT EdSharp.dll REALLY IS -- two lessons in one place.
  #
  # The name-collision lesson: the C# support sources must NOT be compiled
  # into a library called EdSharp.dll. Both assemblies would carry the simple
  # name "EdSharp", .NET binds weak-named assemblies by simple name, and
  # every runtime request for the library's types would be answered with the
  # exe itself -- a TypeLoadException the console build finally printed after
  # a day of silent deaths. The C# is therefore ONE assembly: every .cs file
  # compiles into EdSharp.exe.
  #
  # The evaluator lesson: EdSharp.dll nevertheless EXISTS, and always did --
  # it is the JScript .NET assembly compiled from EdSharp.js by jsc.exe,
  # giving EdSharp its runtime evaluation of expressions (the FileDir / DbDo
  # model). The C# never references it at compile time; it is loaded by
  # reflection from its path at run time, and in that LoadFrom context the
  # shared simple name is tolerated, as years of working EdSharp proved.
  # An earlier fix deleted this file as "stale" -- that would have cost the
  # evaluator; it is REBUILT here instead.
  # A running EdSharp holds EdSharp.exe and the loaded evaluator EdSharp.dll,
  # and both compilers then fail with a sharing violation (jsc's JS2008 was
  # the first sighting -- itself proof that the fixed EdSharp launched and
  # lived). The graceful window-close is used, never a kill: an unsaved-
  # changes prompt inside EdSharp still protects the work, and if it stays
  # open the build stops with a plain sentence instead of a compiler error.
  $lRunning = @(Get-Process -Name "EdSharp" -ErrorAction SilentlyContinue)
  if ($lRunning.Count -gt 0) {
    writeLog "EdSharp is running (process $(@($lRunning | ForEach-Object { $_.Id }) -join ', ')); asking it to close so the build can write its files."
    foreach ($processEdSharp in $lRunning) { [void]$processEdSharp.CloseMainWindow() }
    $iWaited = 0
    while ($iWaited -lt 10 -and @(Get-Process -Name "EdSharp" -ErrorAction SilentlyContinue).Count -gt 0) {
      Start-Sleep -Seconds 1
      $iWaited = $iWaited + 1
    }
    if (@(Get-Process -Name "EdSharp" -ErrorAction SilentlyContinue).Count -gt 0) {
      throw "EdSharp is still running and holds the build outputs. Save your work, close EdSharp, and run build again."
    }
    writeLog "EdSharp closed; the build continues."
  }

  $sJsFile = Join-Path $sScriptDir "EdSharp.js"
  if (-not (Test-Path -LiteralPath $sJsFile)) { throw "EdSharp.js was not found beside the build script; the runtime evaluator cannot be built." }
  $sJscFile = findJsc
  if ($sJscFile -eq "") { throw "jsc.exe was not found in the .NET Framework folders; repair the .NET Framework to build the runtime evaluator." }
  writeLog "JScript compiler: $sJscFile"
  $sEvaluatorFile = Join-Path $sScriptDir "EdSharp.dll"
  if (Test-Path -LiteralPath $sEvaluatorFile) { Remove-Item -LiteralPath $sEvaluatorFile -Force }
  if ((runTool $sJscFile @("/nologo", "/target:library", "/out:exec\\EdSharp.dll", "EdSharp.js") "compile EdSharp.dll from EdSharp.js") -ne 0) { throw "The evaluator build failed; the jsc output above names the reason." }

  # ---- 6b. EdSharp.exe (assumptions A2, A3) ----
  if (-not (Test-Path -LiteralPath (Join-Path $sScriptDir "EdSharp.cs"))) { throw "EdSharp.cs was not found beside the build script; nothing to compile." }

  # EdSharp.cs reads BuildVersion.Version, the standard Homer Tools scheme
  # (HomerDescribe, DbDo, bookFido): the build generates Version.cs declaring
  # a static class BuildVersion, gitignored and never committed, so the
  # version literal lives in one source. For EdSharp that source is the
  # AppVersion line of EdSharp_setup.iss. The class sits in the GLOBAL
  # namespace, which every namespace can see, so this works no matter how
  # EdSharp.cs is organized. The cleanup that removed the fetched dlls
  # evidently removed the generated Version.cs too, which is why the compile
  # suddenly could not find a name that had "always been there".
  # The number settled at the top of this script, which came from
  # version.txt. It is written here as well as by build.cmd so that
  # this script still produces a correct Version.cs when run on its own.
  $sVersion = $sNewVersion
  writeLog "Version for BuildVersion.Version: $sVersion (version.txt)"
  $sStaleFile = Join-Path $sScriptDir "BuildVersion.cs"
  if (Test-Path -LiteralPath $sStaleFile) { Remove-Item -LiteralPath $sStaleFile -Force; writeLog "Removed stale BuildVersion.cs from an earlier build revision." }
  $sBreak = [char]13 + [char]10
  $sVersionSource = "// Version.cs -- generated by Build.ps1 on every run; do not edit or commit." + $sBreak + "public static class BuildVersion" + $sBreak + "{" + $sBreak + "  public const string Version = `"$sVersion`";" + $sBreak + "}" + $sBreak
  Set-Content -LiteralPath (Join-Path $sScriptDir "Version.cs") -Value $sVersionSource -Encoding UTF8 -NoNewline
  writeLog "Generated Version.cs with BuildVersion.Version = $sVersion"
  # Keep the generated file out of the repository, the same way the other
  # Homer Tools do, so a stale committed copy can never rewind the number.
  $sGitignoreFile = Join-Path $sScriptDir ".gitignore"
  if (Test-Path -LiteralPath $sGitignoreFile) {
    $lIgnoreLines = Get-Content -LiteralPath $sGitignoreFile
    if ($lIgnoreLines -notcontains "Version.cs") { Add-Content -LiteralPath $sGitignoreFile -Value "Version.cs"; writeLog "Added Version.cs to .gitignore." }
    else { writeLog ".gitignore already lists Version.cs." }
  } else { writeLog "No .gitignore found; skipped the ignore entry." }
  $sTarget = "/target:winexe"
  if ($bConsole) {
    $sTarget = "/target:exe"
    writeLog "CONSOLE MODE: compiling EdSharp.exe as a console program so startup errors print. NOT for release."
  }
  $lArguments = @("/nologo", $sTarget, "/out:exec\\EdSharp.exe", "/platform:anycpu", "/optimize+", $sLibSearch)
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "EdSharp.ico")) { $lArguments += "/win32icon:EdSharp.ico" }
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "EdSharp.manifest")) { $lArguments += "/win32manifest:EdSharp.manifest" }
  foreach ($sReference in $lExeReferences) { $lArguments += "/r:$sReference" }
  foreach ($sReference in $lUiaReferences) { $lArguments += "/r:$sReference" }
  if ($sFacadeFile -ne "") { $lArguments += "/r:$sFacadeFile" }
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "ReverseMarkdown.dll")) { $lArguments += "/r:ReverseMarkdown.dll" }
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "HtmlAgilityPack.dll")) { $lArguments += "/r:HtmlAgilityPack.dll" }
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "Markdig.dll")) { $lArguments += "/r:Markdig.dll" }
  # PDFPIG, FOR THE KIT'S OWN PDFREADER (22 October 2026), as every converting Homer app reads PDFs.
  # The kit's getPdfPig fetches PdfPig, pinned, with every assembly its packages name, into exec;
  # its libraries are referenced by full path. PdfPig and Markdig share companions (System.Memory
  # and its kin): the copy into exec below never replaces a newer one with an older, and the
  # redirects in EdSharp.exe.config cover every strong-named library in exec, each to the version
  # on disk, so whichever version is there is the one that loads.
  $sKitPdfPig = Join-Path $HomerDev "scripts\getPdfPig.ps1"
  if (-not (Test-Path -LiteralPath $sKitPdfPig)) { throw "The kit has no scripts\getPdfPig.ps1. Update HomerDev to 1.88.2 or later." }
  Push-Location $sScriptDir
  try { $iPdfPig = runTool "powershell" @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $sKitPdfPig, "-App", "EdSharp") "fetch PdfPig" }
  finally { Pop-Location }
  if (-not (Test-Path -LiteralPath (Join-Path $sExecDir "pdfpig.name"))) { throw "PdfPig could not be found or fetched, so PDFs could not be read. The log says what was tried." }
  foreach ($oPdfLib in @(Get-ChildItem -LiteralPath $sExecDir -Filter "UglyToad.PdfPig*.dll")) { $lArguments += "/r:$($oPdfLib.FullName)" }
  foreach ($sCompanion in @("Microsoft.Bcl.HashCode.dll", "System.Buffers.dll", "System.Memory.dll", "System.Numerics.Vectors.dll", "System.Runtime.CompilerServices.Unsafe.dll", "System.ValueTuple.dll")) {
    $sCompanionPath = Join-Path $sExecDir $sCompanion
    if (Test-Path -LiteralPath $sCompanionPath) { $lArguments += "/r:$sCompanionPath" }
  }
  writeLog "PdfPig referenced from exec for the kit's PdfReader."
  # TEKTOSYNE CANNOT BE FETCHED. It is a 2007-era library with no NuGet
  # package and no download, which makes it the one library the repository
  # must carry -- RepoFiles.txt names it, and the reason the "nothing
  # binary" rule exists (fetched things bloating git) does not apply to a
  # thing that cannot be fetched. On 25 September the kit's tidy carried it into
  # notes\other because nothing named it, and the next build failed with
  # CS0246 on every "using Tektosyne". This looks in the places a tidy
  # might have put it and brings it home before the compile.
  $sTektosyne = Join-Path $sScriptDir "Tektosyne.dll"
  if (-not (Test-Path -LiteralPath $sTektosyne)) {
    foreach ($sCandidate in @((Join-Path $sExecDir "Tektosyne.dll"),
                              (Join-Path $sScriptDir "notes\other\Tektosyne.dll"),
                              (Join-Path $sScriptDir "notes\Tektosyne.dll"))) {
      if (Test-Path -LiteralPath $sCandidate) {
        Copy-Item -LiteralPath $sCandidate -Destination $sTektosyne -Force
        writeLog "Tektosyne.dll restored from $sCandidate"
        break
      }
    }
  }
  if (Test-Path -LiteralPath $sTektosyne) { $lArguments += "/r:Tektosyne.dll" }
  else { throw "Tektosyne.dll is missing and cannot be fetched. It should be in the repository; look for it in notes\other and put it beside EdSharp.cs." }
  # UDE, THE ENCODING DETECTOR, IS FETCHED AND COMPILED IN (12 December 2026, Jamal: "make sure that you still have
  # the code that uses a Nuget package to autodetect a file encoding"). Ude.dll was referenced only when it happened to
  # be here, and the HAVEUDE symbol that turns the detection on in EdSharp.cs was never defined, so the detector was
  # dead code. Now the build restores Ude.dll from exec, or fetches the UDE.CSharp package from nuget.org as FileDir's
  # build does, references it and defines HAVEUDE. A build without it stops: an EdSharp that cannot tell a Cyrillic
  # file from a Western European one would not do what the guide says.
  $sUdeFile = Join-Path $sScriptDir "Ude.dll"
  if (-not (Test-Path -LiteralPath $sUdeFile)) {
    $sUdeKept = Join-Path $sExecDir "Ude.dll"
    if (Test-Path -LiteralPath $sUdeKept) { Copy-Item -LiteralPath $sUdeKept -Destination $sUdeFile -Force; writeLog "Ude.dll restored from $sUdeKept" }
  }
  if (-not (Test-Path -LiteralPath $sUdeFile)) {
    $sUdeTemp = Join-Path $env:TEMP ("ude_" + [guid]::NewGuid().ToString("N"))
    try {
      New-Item -ItemType Directory -Path $sUdeTemp -Force | Out-Null
      $sUdePackage = Join-Path $sUdeTemp "package.zip"
      $sUdeUrl = "https://www.nuget.org/api/v2/package/UDE.CSharp/$sUdeVersion"
      writeLog "Fetching UDE.CSharp $sUdeVersion from $sUdeUrl"
      Invoke-WebRequest -Uri $sUdeUrl -OutFile $sUdePackage -UseBasicParsing -ErrorAction Stop
      Expand-Archive -LiteralPath $sUdePackage -DestinationPath $sUdeTemp -Force -ErrorAction Stop
      # An old package: its Ude.dll may sit in lib itself or in a net4 folder, so the net4 copy is preferred and any taken.
      $oUde = Get-ChildItem -Path (Join-Path $sUdeTemp "lib") -Recurse -Filter "Ude.dll" | Where-Object { $_.FullName -match "net4" } | Sort-Object FullName -Descending | Select-Object -First 1
      if (-not $oUde) { $oUde = Get-ChildItem -Path (Join-Path $sUdeTemp "lib") -Recurse -Filter "Ude.dll" | Sort-Object FullName -Descending | Select-Object -First 1 }
      if (-not $oUde) { throw "The UDE.CSharp package holds no Ude.dll." }
      Copy-Item -LiteralPath $oUde.FullName -Destination $sUdeFile -Force
      writeLog "Ude.dll taken from $($oUde.FullName)"
    } catch {
      writeLog "ERROR fetching UDE.CSharp: $($_.Exception.Message)"
    } finally {
      Remove-Item -LiteralPath $sUdeTemp -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
  if (-not (Test-Path -LiteralPath $sUdeFile)) { throw "Ude.dll is missing and could not be fetched from the UDE.CSharp package on nuget.org, so EdSharp could not detect encodings. The log says what was tried." }
  $lArguments += @("/r:Ude.dll", "/define:HAVEUDE")
  writeLog "Ude.dll referenced and HAVEUDE defined: encoding detection is compiled in."
  # Hunspell is referenced only when present, and the spell checking code
  # that uses it is compiled only then, so a build without the library
  # still succeeds -- it simply falls back to the Windows checker.
  if (Test-Path -LiteralPath (Join-Path $sScriptDir "WeCantSpell.Hunspell.dll")) {
    # Referenced so the library is found at run time; the spell checking
    # code reaches it by reflection, so no symbol is defined and a build
    # without the library still produces a working EdSharp.
    $lArguments += "/r:WeCantSpell.Hunspell.dll"
  }
  # One assembly: the main source, the support sources, and the generated
  # version, all inside EdSharp.exe.
  $lArguments += @("EdSharp.cs")
  foreach ($sSourceFile in $lDllSources) {
    # From the kit, by full path. A copy left in this folder is ignored on
    # purpose: the drifted copies are what this migration removed.
    $sKitSource = Join-Path $sHomerCSharp $sSourceFile
    if (Test-Path -LiteralPath $sKitSource) { $lArguments += $sKitSource }
    else { throw "The kit is missing $sSourceFile. Run build in $HomerDev, then build again." }
  }
  $lArguments += @("Version.cs")
  if ((runTool $sCscFile $lArguments "compile EdSharp.exe") -ne 0) { throw "EdSharp.exe compilation failed; the compiler output above names the lines." }

  # ---- 6b1. The libraries beside the program, in exec ----
  # THE PROGRAM LIVES IN exec NOW, AND SO MUST EVERYTHING IT LOADS. The
  # NuGet fetches above land beside this script, where the compiler finds
  # them by a relative /r: -- but a program in exec cannot load a library
  # from the folder above it, and the installer ships from exec. So every
  # library the program needs is copied in after the compile. The first
  # build after the migration on 25 September compiled cleanly and then
  # stopped in Inno Setup on "exec\EdSharp.exe does not exist"; fixing that
  # alone would have shipped a program with no libraries beside it.
  $lLibraries = @("HtmlAgilityPack.dll", "Markdig.dll", "ReverseMarkdown.dll", "Tektosyne.dll",
                  "Ude.dll", "WeCantSpell.Hunspell.dll", "nvdaControllerClient.dll",
                  "sqlean.dll", "sqlean.exe", "EdSharp.nvda-addon")
  $lLibraries += $script:lDependencyDlls
  foreach ($sLibrary in $lLibraries) {
    $sFrom = Join-Path $sScriptDir $sLibrary
    if (Test-Path -LiteralPath $sFrom) {
      $sTo = Join-Path $sExecDir $sLibrary
      # Never an older over a newer (22 October 2026): PdfPig's companions may already be here.
      $bKeep = $false
      if ((Test-Path -LiteralPath $sTo) -and $sLibrary.EndsWith(".dll")) {
        try {
          $vThere = [System.Reflection.AssemblyName]::GetAssemblyName($sTo).Version
          $vHere = [System.Reflection.AssemblyName]::GetAssemblyName($sFrom).Version
          if ($vThere -gt $vHere) { $bKeep = $true; writeLog "Kept exec\$sLibrary $vThere over the older $vHere." }
        } catch { }
      }
      if (-not $bKeep) {
        Copy-Item -LiteralPath $sFrom -Destination $sTo -Force
        writeLog "Copied $sLibrary into exec."
      }
    }
  }
  # ---- 6a2. Binding redirects for the dependencies (11 October 2026) ----
  # Libraries built against different versions of the same dependency each ask for their own; on .NET Framework a
  # redirect sends every request to the one shipped. Written from the shipped DLLs themselves, each build.
  $sConfigFile = Join-Path $sScriptDir "EdSharp.exe.config"
  if (Test-Path -LiteralPath $sConfigFile) {
    $sConfig = [System.IO.File]::ReadAllText($sConfigFile)
    $sConfig = [regex]::Replace($sConfig, '(?s)\s*<assemblyBinding.*?</assemblyBinding>', '')
    $sbBinding = New-Object System.Text.StringBuilder
    [void]$sbBinding.Append("`r`n    <assemblyBinding xmlns=""urn:schemas-microsoft-com:asm.v1"">")
    # EVERY VERSION TO THE ONE SHIPPED (8 November 2026): the range had ended at the shipped version, so a library
    # asking for a newer one -- System.Memory wants System.Runtime.CompilerServices.Unsafe 6.0.3.0, and 6.0.0.0 ships --
    # was refused, and HTML Format failed. Each redirect now sends every version to the copy on disk.
    # Every strong-named library in exec, each to the version on disk (22 October 2026): PdfPig's
    # companions as well as Markdig's, at whichever version the copy left there.
    # NATIVE LIBRARIES NEED NO REDIRECT (3 December 2026): nvdaControllerClient.dll and sqlean.dll are not .NET
    # assemblies, so GetAssemblyName throws BadImageFormatException for them. That is expected, not a warning; the
    # log now says so plainly, as the kit's getPdfPig step does. Only a different failure is still a WARNING.
    # The closing count had read the dependency list, not the redirects written; it now counts what was written.
    $iRedirects = 0
    foreach ($sLibrary in @(Get-ChildItem -LiteralPath $sExecDir -Filter "*.dll" | ForEach-Object { $_.Name })) {
      try {
        $oName = [System.Reflection.AssemblyName]::GetAssemblyName((Join-Path $sExecDir $sLibrary))
        $sToken = (($oName.GetPublicKeyToken() | ForEach-Object { $_.ToString("x2") }) -join "")
        if ($sToken -eq "") { continue }
        [void]$sbBinding.Append("`r`n      <dependentAssembly>`r`n        <assemblyIdentity name=""$($oName.Name)"" publicKeyToken=""$sToken"" culture=""neutral"" />`r`n        <bindingRedirect oldVersion=""0.0.0.0-65535.65535.65535.65535"" newVersion=""$($oName.Version)"" />`r`n      </dependentAssembly>")
        writeLog "Binding redirect: $($oName.Name) to $($oName.Version)"
        $iRedirects++
      } catch [System.BadImageFormatException] {
        writeLog "$sLibrary is a native library, not a .NET assembly, so it needs no redirect."
      } catch {
        if ($_.Exception.InnerException -is [System.BadImageFormatException]) { writeLog "$sLibrary is a native library, not a .NET assembly, so it needs no redirect."; continue }
        writeLog "WARNING: no redirect for $sLibrary`: $($_.Exception.Message)"
      }
    }
    [void]$sbBinding.Append("`r`n    </assemblyBinding>")
    $sConfig = $sConfig.Replace("</runtime>", $sbBinding.ToString() + "`r`n  </runtime>")
    # One line ending, CRLF, as every Homer text file has (8 November 2026); the header lines had been LF alone.
    $sConfig = ($sConfig -replace "`r`n", "`n") -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText($sConfigFile, $sConfig, (New-Object System.Text.UTF8Encoding($true)))
    $sRedirectNoun = "binding redirects"; if ($iRedirects -eq 1) { $sRedirectNoun = "binding redirect" }
    writeLog "EdSharp.exe.config carries $iRedirects $sRedirectNoun."
  }

  # ---- 6b2. The NVDA add-on carries EdSharp's version (29 September 2026) ----
  # The installer tells Install, Update and Reinstall apart for the add-on by
  # comparing the version in its manifest.ini with the installed add-on's. A
  # ready-made EdSharp.nvda-addon whose version never changed would read as
  # Reinstall after every EdSharp release, even when its contents had. So the
  # copy in exec -- the one the installer ships -- has its version set to
  # EdSharp's, and the log records the add-on's name and both versions.
  $sAddonFile = Join-Path $sExecDir "EdSharp.nvda-addon"
  if (Test-Path -LiteralPath $sAddonFile) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $oArchive = [IO.Compression.ZipFile]::Open($sAddonFile, [IO.Compression.ZipArchiveMode]::Update)
    try {
      $oEntry = $oArchive.GetEntry("manifest.ini")
      if (-not $oEntry) { throw "EdSharp.nvda-addon has no manifest.ini, so NVDA could not install it." }
      $oReader = New-Object IO.StreamReader($oEntry.Open())
      $sManifest = $oReader.ReadToEnd(); $oReader.Dispose()
      $sName = ""; $sOld = ""
      if ($sManifest -match '(?m)^\s*name\s*=\s*"?([^"\r\n]*)"?') { $sName = $Matches[1].Trim() }
      if ($sManifest -match '(?m)^\s*version\s*=\s*"?([^"\r\n]*)"?') { $sOld = $Matches[1].Trim() }
      if ($sName -eq "") { throw "EdSharp.nvda-addon's manifest.ini names no add-on, so it could not be recognized once installed." }
      $sNewManifest = [regex]::Replace($sManifest, '(?m)^(\s*version\s*=\s*)"?[^"\r\n]*"?', ('${1}' + $sNewVersion))
      if ($sOld -eq "") { $sNewManifest = $sNewManifest.TrimEnd() + "`r`nversion = $sNewVersion`r`n" }
      $oEntry.Delete()
      $oNew = $oArchive.CreateEntry("manifest.ini")
      $oWriter = New-Object IO.StreamWriter($oNew.Open(), (New-Object Text.UTF8Encoding($false)))
      $oWriter.Write($sNewManifest); $oWriter.Dispose()
      writeLog "NVDA add-on: name=$sName version $(if ($sOld) { $sOld } else { '(none)' }) -> $sNewVersion, in exec\EdSharp.nvda-addon"
    } finally {
      $oArchive.Dispose()
    }
  } else {
    writeLog "NVDA add-on: EdSharp.nvda-addon was not found beside the build script, so the installer will offer no NVDA add-on."
  }

  # ---- 5b. sqlean.dll: keep the SQLite extension bundle current ----
  # sqlean ships as TWO files in {app} (iss decision of 24 August 2026):
  # sqlean.exe, the sqlean SHELL from the nalgeon/sqlite builds project,
  # which is FROZEN upstream -- there is nothing newer to fetch, so the
  # copy beside this script ships as it is; and sqlean.dll, the
  # single-file extension bundle from nalgeon/sqlean, which is still
  # actively released -- the win-x64 zip asset of each release carries it.
  # This step asks the sqlean releases for the newest tag and refreshes
  # the DLL when it differs from the stamp in sqlean.version. The frozen
  # shell can .load the newer DLL, so refreshing the DLL is what keeps the
  # extension set current. Every failure -- offline, API limit, missing
  # asset -- is logged and leaves the existing copy in place: freshness is
  # wanted, but the build never breaks over it.
  $sSqleanDllFile = Join-Path $sScriptDir "sqlean.dll"
  $sStampFile = Join-Path $sScriptDir "sqlean.version"
  try {
    $oRelease = Invoke-RestMethod -Uri "https://api.github.com/repos/nalgeon/sqlean/releases/latest" -TimeoutSec 30
    $sLatest = "$($oRelease.tag_name)"
    $sHave = if (Test-Path -LiteralPath $sStampFile) { (Get-Content -LiteralPath $sStampFile -Raw).Trim() } else { "" }
    if ($sLatest -and ($sLatest -ne $sHave -or -not (Test-Path -LiteralPath $sSqleanDllFile))) {
      $oAsset = $oRelease.assets | Where-Object { $_.name -match "win.*x64.*\.zip$" } | Select-Object -First 1
      if ($null -eq $oAsset) {
        writeLog "sqlean $sLatest has no Windows x64 zip asset; the current sqlean.dll stays."
      } else {
        $sZipFile = Join-Path $env:TEMP "sqlean_fetch.zip"
        Invoke-WebRequest -Uri $oAsset.browser_download_url -OutFile $sZipFile -TimeoutSec 300
        $sUnpackDir = Join-Path $env:TEMP "sqlean_fetch"
        if (Test-Path -LiteralPath $sUnpackDir) { Remove-Item -LiteralPath $sUnpackDir -Recurse -Force }
        Expand-Archive -LiteralPath $sZipFile -DestinationPath $sUnpackDir -Force
        $oFound = Get-ChildItem -LiteralPath $sUnpackDir -Recurse -Filter "sqlean.dll" | Select-Object -First 1
        if ($null -eq $oFound) {
          writeLog "The sqlean $sLatest archive holds no sqlean.dll; the current copy stays."
        } else {
          Copy-Item -LiteralPath $oFound.FullName -Destination $sSqleanDllFile -Force
          Set-Content -LiteralPath $sStampFile -Value $sLatest
          writeLog "sqlean.dll refreshed to $sLatest. (sqlean.exe, the shell, is frozen upstream and ships as-is; it can .load the newer dll.)"
        }
      }
    } else {
      writeLog "sqlean.dll is current ($sHave)."
    }
  } catch {
    writeLog "sqlean freshness check skipped: $($_.Exception.Message). The current copies stay."
  }

  # ---- 6b2. configs\convert\inixVert.exe: the Inix table converter ----
  # Compiled from the thin wrapper plus the shared Inix.cs, so the Import
  # and Export tables can move data between .inix, .csv, .tsv, .md, and
  # .xlsx with no Office and no ACE provider (added 24 August 2026).
  # WRITTEN WHERE THE TABLES LOOK FOR IT. configs\EdSharp.inix runs
  # %ProgDir%\configs\convert\inixVert.exe, and the installer ships
  # configs\convert; until 26 September 2026 the build still wrote the
  # layout-before-the-kit's Convert\inixVert.exe, which nothing reads.
  $sConvertDir = Join-Path $sScriptDir "configs\convert"
  if (-not (Test-Path -LiteralPath $sConvertDir)) { New-Item -ItemType Directory -Path $sConvertDir | Out-Null }
  if (Test-Path -LiteralPath (Join-Path $sHomerCSharp "inixVert.cs")) {
    $lArguments = @("/nologo", "/target:exe", "/out:configs\convert\inixVert.exe", "/platform:anycpu", "/optimize+", $sLibSearch)
    foreach ($sReference in @("System.dll", "System.Core.dll", "System.IO.Compression.dll", "System.Xml.dll")) { $lArguments += "/r:$sReference" }
    $lArguments += @((Join-Path $sHomerCSharp "inixVert.cs"), (Join-Path $sHomerCSharp "Inix.cs"))
    if ((runTool $sCscFile $lArguments "compile configs\convert\inixVert.exe") -ne 0) { throw "The inixVert build failed; the compiler output above names the lines." }
  } else {
    writeLog "inixVert.cs is not present, so configs\convert\inixVert.exe is left as it is."
  }

  # ---- 6c. paired documentation: every tracked .md keeps a fresh .htm ----
  # Judgment call, 23 August 2026 (audit follow-up): the documentation set
  # pairs each Markdown file with an .htm made by pandoc, and a manual
  # conversion is a step someone forgets -- the shipped EdSharp.htm had
  # drifted behind EdSharp.md. So the build regenerates the .htm for every
  # GIT-TRACKED root .md whose .htm is missing or older. Tracked only, so
  # personal notes that live in the folder are never touched; a newly
  # created .md joins the rule at the first build after it is committed.
  # PANDOC IS A SHARED COMPONENT, installed machine-wide and found on the
  # PATH, as every one of EdSharp's conversions finds it. The build looked in
  # Convert\Pandoc, a folder the Homer layout no longer has, so the .htm pairs
  # had not been regenerated since the move: not the ReadMe, and never the
  # documents in help, which the rule below did not reach.
  # THE NEWEST PANDOC, NOT THE FIRST ON THE PATH (14 October 2026, from an audit by another AI): this took the first
  # pandoc on the PATH, which was Pandoc 2.19 in C:\bin while Pandoc 3.12.1 sat in Program Files, so History.htm was
  # made by the old one. The kit's newest.ps1 runs every copy it finds, logs each with its version and prints the
  # newest, as the other apps' builds now do; the PATH is the fallback without the kit.
  $sPandocFile = ""
  $sNewestScript = Join-Path $HomerDev "scripts\newest.ps1"
  if ($HomerDev -ne "" -and (Test-Path -LiteralPath $sNewestScript)) {
    # A process of its own: newest.ps1 writes its answer with [Console]::Out, which a call inside this script could not
    # capture, while a separate process's output is captured here, as the batch builds capture it.
    $sPandocFile = (& powershell -NoProfile -ExecutionPolicy Bypass -File $sNewestScript pandoc -Log $sLogFile | Select-Object -Last 1)
    if ($null -eq $sPandocFile) { $sPandocFile = "" }
    $sPandocFile = "$sPandocFile".Trim()
  }
  if ($sPandocFile -eq "") {
    $oPandoc = Get-Command pandoc -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($oPandoc) { $sPandocFile = $oPandoc.Source }
  }
  if ($sPandocFile -eq "") {
    writeLog "pandoc is not on the PATH, so the .htm documentation pairs are left as they are (run scripts\installPandoc to fetch it)."
  } else {
    writeLog "Pandoc: $sPandocFile"
    $lTrackedMd = @()
    try { $lTrackedMd = @(& git -c core.quotepath=false ls-files "*.md" 2>$null) } catch {}
    # The ReadMe and License at the top, and the documents in help.
    $lTrackedMd = @($lTrackedMd | Where-Object { $_ -and (($_ -notmatch "[/\\]") -or ($_ -match "^help[/\\][^/\\]+$")) })
    $iFresh = 0
    foreach ($sMdName in $lTrackedMd) {
      $sMdFile = Join-Path $sScriptDir $sMdName.Trim()
      if (-not (Test-Path -LiteralPath $sMdFile)) { continue }
      $sHtmFile = [System.IO.Path]::ChangeExtension($sMdFile, ".htm")
      $bMake = -not (Test-Path -LiteralPath $sHtmFile)
      if (-not $bMake) { $bMake = ((Get-Item -LiteralPath $sMdFile).LastWriteTime -gt (Get-Item -LiteralPath $sHtmFile).LastWriteTime) }
      if (-not $bMake) { continue }
      # A document with no title in its front matter -- History.md -- made a page with no <title>, and Pandoc
      # warned; such a page now takes its title from the program and the file's name (9 October 2026).
      # EVERY PAGE HAS A CONTENTS LIST (14 October 2026): without --toc a long guide had no list of its sections.
      $lPandocArguments = @($sMdFile, "-f", "gfm", "-t", "html", "-s", "--toc", "--toc-depth=2", "-o", $sHtmFile)
      if (-not ([System.IO.File]::ReadAllText($sMdFile) -match '(?m)^title:')) { $lPandocArguments += @("--metadata", ("pagetitle=EdSharp " + [System.IO.Path]::GetFileNameWithoutExtension($sMdFile))) }
      if ((runTool $sPandocFile $lPandocArguments "regenerate $([System.IO.Path]::GetFileName($sHtmFile))") -ne 0) {
        writeLog "WARNING: the .htm for $sMdName was not regenerated; pandoc's output above says why."
      } else {
        $iFresh++
        # THE HOMER ENCODING, APPLIED HERE. pandoc writes UTF-8 without a byte
        # order mark and with bare line feeds; fixEncoding has already run by
        # this point in build.cmd, so a page made here shipped without them and
        # failed the release check (help\Tutorials.htm, 5 and 6 October 2026).
        try {
          $sPage = [System.IO.File]::ReadAllText($sHtmFile)
          $sPage = $sPage -replace "\r?\n", "`r`n"
          [System.IO.File]::WriteAllText($sHtmFile, $sPage, (New-Object System.Text.UTF8Encoding($true)))
        } catch { writeLog "WARNING: could not set the encoding of $([System.IO.Path]::GetFileName($sHtmFile)): $_" }
      }
    }
    $sPairs = if ($iFresh -eq 1) { "pair" } else { "pairs" }
    writeLog "Documentation: $iFresh .htm $sPairs regenerated."
  }

  # ---- 7. installer, if Inno Setup is present (buildHomerScribe pattern) ----
  if ($bConsole) {
    writeLog "CONSOLE MODE: the installer step is skipped; run plain build for the release build."
    $sIsccFile = ""
  } else {
  $sIsccFile = findIscc
  if ($sIsccFile -eq "") {
    writeLog "Inno Setup was not found, so no installer was built. To produce EdSharp_setup.exe, install Inno Setup 6 or open EdSharp_setup.iss in Inno Setup and choose Compile."
  } else {
    writeLog "Inno Setup: $sIsccFile"
    if (-not (Test-Path -LiteralPath (Join-Path $sScriptDir "EdSharp_setup.iss"))) { throw "EdSharp_setup.iss was not found beside the build script, so the installer cannot be compiled." }
    # THE OLD CAPITALS GO FIRST (24 November 2026). The installer was EdSharp_Setup.exe and is now EdSharp_setup.exe,
    # as every Homer installer is spelled. Windows ignores capitals in a name, so a file left from an earlier build
    # could keep its old spelling when written over, and the release would publish it under the old name. Any copy
    # is removed before compiling, so Inno Setup writes the file new, with the new spelling.
    $sOldSetup = Join-Path $sScriptDir "EdSharp_setup.exe"
    if (Test-Path -LiteralPath $sOldSetup) {
      $sOldName = (Get-Item -LiteralPath $sOldSetup).Name
      Remove-Item -LiteralPath $sOldSetup -Force
      writeLog "Removed the previous installer, $sOldName, so the new one is written as EdSharp_setup.exe."
    }
    if ((runTool $sIsccFile @("EdSharp_setup.iss") "compile EdSharp_setup.exe") -ne 0) { throw "The installer build failed; the Inno Setup output above names the reason." }
    writeLog "Built EdSharp_setup.exe."
    # OLD STAND-ALONE JAWS SCRIPT INSTALLERS, which nothing builds now, are
    # removed (30 September 2026): EdSharp_Scripts_Setup.iss in scripts and in
    # scripts\jaws.
    foreach ($sOld in @((Join-Path $sScriptDir "scripts\EdSharp_Scripts_Setup.iss"), (Join-Path $sScriptDir "scripts\jaws\EdSharp_Scripts_Setup.iss"))) {
      if (Test-Path -LiteralPath $sOld) {
        Remove-Item -LiteralPath $sOld -Force
        writeLog "Removed $sOld, an old stand-alone JAWS script installer."
      }
    }
    # ONE INSTALLER, AT THE TOP (29 September 2026). The installer is built at
    # the top of the project (OutputDir=.), where the release takes it from. A
    # copy left in exec from before is removed: EdSharp's acceptance check was
    # passing on exec\EdSharp_setup.exe, an old installer, not the new one.
    $sStale = Join-Path $sScriptDir "exec\EdSharp_setup.exe"
    if (Test-Path -LiteralPath $sStale) {
      Remove-Item -LiteralPath $sStale -Force
      writeLog "Removed an old installer from exec: $sStale"
    }
  }

    }

  # ---- 8. report ----
  # EACH ARTIFACT WHERE IT IS MADE (14 October 2026, from an audit by another AI). The report looked for every file in
  # the project's own folder, so it said EdSharp.exe and EdSharp.dll were ABSENT while they sat in exec, where they are
  # built and where acceptance found them. The program and its libraries are looked for in exec, the installer in the
  # project folder, where Inno Setup writes it. A program or library genuinely missing now stops the build; the
  # installer may be missing only when Inno Setup was not found, which the build has already said, and the NVDA
  # controller DLL is optional, as step 4 says.
  writeLog "Artifacts:"
  $lMissing = @()
  foreach ($sArtifact in @("EdSharp.exe", "EdSharp.dll", "ReverseMarkdown.dll", "HtmlAgilityPack.dll", "Markdig.dll", "nvdaControllerClient.dll", "EdSharp_setup.exe")) {
    $sArtifactDir = if ($sArtifact -eq "EdSharp_setup.exe") { $sScriptDir } else { $sExecDir }
    $sArtifactFile = Join-Path $sArtifactDir $sArtifact
    if (Test-Path -LiteralPath $sArtifactFile) { writeLog "  $sArtifact  $((Get-Item -LiteralPath $sArtifactFile).Length) bytes, in $sArtifactDir" }
    elseif ($sArtifact -eq "EdSharp_setup.exe") { writeLog "  $sArtifact  not built (Inno Setup was not found)" }
    elseif ($sArtifact -eq "nvdaControllerClient.dll") { writeLog "  $sArtifact  not present (optional: NVDA speech falls back without it, as step 4 says)" }
    else { writeLog "  $sArtifact  MISSING from $sArtifactDir"; $lMissing += $sArtifact }
  }
  if ($lMissing.Count -gt 0) { throw "The build ended without $($lMissing -join ', ') in $sExecDir. Nothing was released; the log has each step." }
  writeLog "Build SUCCESS."
  exit 0
} catch {
  $bFailed = $true
  writeLog "FAILED: $($_.Exception.Message)"
  writeLog "At: $($_.InvocationInfo.PositionMessage)"
  writeLog "Details: $($_ | Out-String)"
  writeLog "Build FAILED. Send this whole file: $sLogFile"
  exit 1
}
