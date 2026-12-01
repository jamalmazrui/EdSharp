# buildTutorials.ps1 -- write the tutorials and speak them, in one command.
#
#   buildTutorials                    every Tutorial*.inix: documents, then audio
#   buildTutorials Tutorial_Tagging   just that one
#   buildTutorials -docs              documents and feed only, no speaking
#   buildTutorials -sapi              use Windows voices; fetch nothing
#   buildTutorials -live              perform it now through the screen reader, write no file
#   buildTutorials -fetch             allowed to download engines and voices: build
#                                     passes this; an app's build does not
#   buildTutorials -build             called from a build script; means nothing else
#
# WHAT IT DOES, IN ORDER
#
#   1. Makes sure there are two voices worth listening to (see below).
#   2. Runs makeTutorials.py: the sections of Tutorials.md and the feed.
#   3. Speaks each script into its own .mp3 in help\tutorials, and writes
#      Tutorials.m3u beside them.
#   4. Runs makeTutorials.py again, so the feed picks up the audio just made.
#
# ONE .mp3 PER TUTORIAL, IN help\tutorials, AND NO Tutorials.mkv (25 Sep 2026).
# A folder of audio files is found by anybody who looks in help, each file is
# recognised as audio by its extension, and a person plays the one they want.
# The single chaptered recording it used to make was one file that most
# players treated as one track.
#
# THE TWO VOICES, AND WHY THESE
#
# A walkthrough has two speakers and they must never be confused, because the
# whole point is knowing which words came from the program. So one voice should
# sound like a person and the other should sound like a screen reader.
#
# The narrator is PIPER, with the en_US-lessac-medium voice: a small neural
# engine from the Rhasspy project, free, MIT-licensed, entirely offline once
# fetched, and the best free English narration available for Windows. NVDA
# add-ons and other accessibility software use the same engine, so it is a
# known quantity rather than a novelty.
#
# The screen reader's stand-in is ESPEAK NG: free, tiny, and unmistakably
# synthetic -- the voice a listener recognises as a machine within two words.
# That is not a shortcoming here; it is the requirement.
#
# Neither is installed unless it is missing, both are fetched from their own
# projects, and -sapi skips all of it and uses the Windows voices instead. The
# log records every URL, every size and every exit code.
#
# THE SETTINGS, AND WHY THEY ARE NEARLY ALL DEFAULTS
#
# Narration is left at the voice's own rate and pitch. A narrator who sounds
# hurried is harder to follow than one who sounds ordinary, and a tutorial is
# listened to once by somebody who does not yet know the words.
#
# The screen reader's stand-in is the one thing set deliberately: FASTER than
# the narrator, because that is what a screen reader sounds like to the people
# this is for, and because the contrast does the work that a label would
# otherwise have to do. eSpeak runs at 260 words a minute here against a
# narrator near 150; with the Windows voices the same gap is rate 6 against
# rate 4.
#
# Volume stays equal. Making the reader quieter would suggest it matters less,
# and in a walkthrough it is the half that carries the answers. Pitch is left
# alone in both: two voices that already differ in engine and speed do not need
# a third difference, and pitch-shifted speech is tiring over three minutes.

$ErrorActionPreference = "Stop"
$sTool = Split-Path -Parent $MyInvocation.MyCommand.Path

# THE SCRIPTS LIVE IN help, THE TOOLING IN scripts.
#
# FileDir keeps both in one folder; the Homer layout does not, and this script
# was copied without noticing. $sHere is therefore the folder holding the
# tutorial scripts -- help -- and the audio, the playlist and Tutorials.mkv are
# written beside them, where a person looking for a tutorial looks. The tools,
# the voices and the log stay in scripts.
$sHere = Join-Path (Split-Path -Parent $sTool) "help"
if (-not (Test-Path -LiteralPath $sHere)) { $sHere = $sTool }
$sAudioDir = Join-Path $sHere "tutorials"
if (-not (Test-Path -LiteralPath $sAudioDir)) { New-Item -ItemType Directory -Path $sAudioDir | Out-Null }
$sLogDir = Join-Path (Split-Path -Parent $sTool) "logs"
if (-not (Test-Path -LiteralPath $sLogDir)) { New-Item -ItemType Directory -Path $sLogDir | Out-Null }
$sLog = Join-Path $sLogDir ((Split-Path -Leaf (Split-Path -Parent $sTool)) + "-tutorials-" + (Get-Date -Format "yyyyMMdd-HHmmss") + ".log")
# WHERE THE VOICES LIVE: ONE COPY, IN THE KIT'S exec FOLDER (25 Sep 2026).
#
# The rule for a shared component is one copy that every Homer app finds --
# never a copy inside an app's own tree, fetched again for the next app. For
# Whisper or Pandoc that copy is where their installer puts it; piper and
# sherpa-onnx have no installer, so there is no default location to look in.
# Every Homer app already relies on the kit for its shared classes, so
# the voices live there too, in exec: the Homer folder for binaries that are
# not in git, which is what a fetched engine and the model files it needs
# are -- the same shape as exiftool.exe with its runtime folder beside it.
# the kit's exec, fetched once, found by every app's build; LocalFiles.txt
# names it as never pushed, and the kit's own build skips it.
#
# The order, first found wins: HOMER_VOICES, for a machine that keeps them
# elsewhere; a Piper or sherpa-onnx folder somebody put under Program Files by
# hand; the kit's exec folder; and, only when no kit can be found, the old
# place beside this script. A script's [global] VoiceFolder still overrides
# all of it for that series.
function findKit() {
  # The kit wherever it is (1.46.0): only Windows and the folder name
  # HomerDev are assumed, never a drive or a depth. The HomerDev variable;
  # then the project folder and every folder above it, and this script's
  # folder and every folder above it, each either the kit or holding a
  # HomerDev folder; then a HomerDev folder at the top of any ready fixed drive.
  $fnIsKit = { param($sDir) $sDir -and ((Test-Path -LiteralPath (Join-Path $sDir "exec\CSharp\Lbc.cs")) -or (Test-Path -LiteralPath (Join-Path $sDir "exec\Python\lbc.py"))) }
  if (& $fnIsKit $env:HomerDev) { return $env:HomerDev }
  foreach ($sStart in @((Split-Path -Parent $sTool), $PSScriptRoot)) {
    $sDir = $sStart
    while ($sDir) {
      if (& $fnIsKit $sDir) { return $sDir }
      if (& $fnIsKit (Join-Path $sDir "HomerDev")) { return (Join-Path $sDir "HomerDev") }
      $sUp = Split-Path -Parent $sDir
      if (-not $sUp -or $sUp -eq $sDir) { break }
      $sDir = $sUp
    }
  }
  foreach ($oDrive in [System.IO.DriveInfo]::GetDrives()) {
    if ($oDrive.DriveType -ne "Fixed" -or -not $oDrive.IsReady) { continue }
    $sTry = Join-Path $oDrive.RootDirectory.FullName "HomerDev"
    if (& $fnIsKit $sTry) { return $sTry }
  }
  return ""
}
$sTools = ""
if ($env:HOMER_VOICES -and (Test-Path -LiteralPath $env:HOMER_VOICES)) { $sTools = $env:HOMER_VOICES }
if ($sTools -eq "") {
  foreach ($sTry in @((Join-Path $env:ProgramFiles "Piper"), (Join-Path $env:ProgramFiles "sherpa-onnx"))) {
    if (Test-Path -LiteralPath $sTry) { $sTools = $sTry; break }
  }
}
if ($sTools -eq "") {
  $sKit = findKit
  if ($sKit -ne "") { $sTools = Join-Path $sKit "exec" }
}
if ($sTools -eq "") { $sTools = Join-Path $sTool "voices" }

trap {
  $sWhere = ""
  try { $sWhere = " at line " + $_.InvocationInfo.ScriptLineNumber } catch { }
  try {
    Add-Content -LiteralPath $sLog -Value ((Get-Date).ToString("yyyy-MM-dd HH:mm:ss") + "  UNEXPECTED: " + $_.Exception.Message + $sWhere)
    Add-Content -LiteralPath $sLog -Value ($_.ScriptStackTrace)
  } catch { }
  Write-Host "Something unexpected stopped the script. The log has it."
  exit 1
}

function note([string] $sText) {
  Add-Content -LiteralPath $sLog -Value ((Get-Date).ToString("yyyy-MM-dd HH:mm:ss") + "  " + $sText)
}

function say([string] $sText) {
  Write-Host $sText
  note $sText
}

if (Test-Path -LiteralPath $sLog) { Remove-Item -LiteralPath $sLog -Force }
note "buildTutorials starting"
# FOUR KINDS OF HOMER RESOURCE (1.45.0). Tutorials walk through a program, so
# a page or a collection, which has none, is left alone. kind.py decides.
$sKindPy = Join-Path $sTool "kind.py"
if (-not (Test-Path -LiteralPath $sKindPy)) { $sKit0 = findKit; if ($sKit0 -ne "") { $sKindPy = Join-Path $sKit0 "scripts\kind.py" } }
if (Test-Path -LiteralPath $sKindPy) {
  $sKind = (& python $sKindPy (Split-Path -Parent $sTool) --word 2>$null | Select-Object -First 1)
  note ("kind: " + $sKind)
  if ($sKind -eq "collection" -or $sKind -eq "page") {
    say ("A " + $sKind + " has no program to walk through, so there are no tutorials to build.")
    exit 0
  }
}
note ("script: " + $MyInvocation.MyCommand.Path)
note ("PowerShell: " + $PSVersionTable.PSVersion.ToString())
note ("platform: " + [Environment]::OSVersion.VersionString)
note ("working directory: " + (Get-Location).Path)
note ("command line: " + [Environment]::CommandLine)
note ("voices folder: " + $sTools)

# ---- what was asked for ----

$bDocsOnly = $false
$bSapi = $false
$bLive = $false
# ONLY THE KIT'S BUILD FETCHES (25 Sep 2026). The voices are shared by every
# app and live in the kit's exec folder, so the kit's build is the one thing
# that downloads them: build passes -fetch. An app's build finds them
# there; when they are missing it says to run build, and speaks nothing.
$bFetch = $false
$sOnly = ""
foreach ($sArg in $args) {
  $sTrimmed = ("" + $sArg).Trim()
  if ($sTrimmed.Length -eq 0) { continue }
  if ($sTrimmed -eq "-docs") { $bDocsOnly = $true; continue }
  if ($sTrimmed -eq "-sapi") { $bSapi = $true; continue }
  if ($sTrimmed -eq "-live") { $bLive = $true; continue }
  if ($sTrimmed -eq "-fetch") { $bFetch = $true; continue }
  # -build says "called from a build script" and means nothing else. It exists
  # because cmd's %* is NOT reset by a bare "call": buildHomerScribe was run
  # as "buildHomerScribe nobump", called this tool with no arguments, and
  # "nobump" arrived here as a script name. A build always passes -build, so
  # %* is its own again. Any other dash-argument is noted and ignored.
  if ($sTrimmed -eq "-build") { continue }
  if ($sTrimmed.StartsWith("-")) { Write-Host ("Ignoring an argument this tool does not know: " + $sTrimmed); continue }
  if ($sTrimmed.StartsWith("-")) { note ("ignoring unknown switch " + $sTrimmed); continue }
  $sOnly = [System.IO.Path]::GetFileNameWithoutExtension($sTrimmed)
}
note ("docs only: " + $bDocsOnly + ", Windows voices: " + $bSapi + ", live: " + $bLive + ", fetch: " + $bFetch + ", only: " + $sOnly)

# ---- the scripts to build ----

# THE PATTERN OF TEN REPLACES TWO-DIGIT WALKS (kit 1.62.4): an app moving to
# one-digit walks gets them by unarchiving its zip, which adds files and deletes
# none, so its old Tutorial_00_... walks would be checked and spoken beside the
# new. Once the folder holds one-digit walks, the two-digit ones are retired
# here, on every app's build, as the kit's own build does for the kit.
$lsOneDigit = @(Get-ChildItem -LiteralPath $sHere -Filter "Tutorial_*.inix" -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^Tutorial_\d_' })
if ($lsOneDigit.Count -gt 0) {
  foreach ($f in @(Get-ChildItem -LiteralPath $sHere -Filter "Tutorial_*.inix" -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^Tutorial_\d\d_' })) {
    try { Remove-Item -LiteralPath $f.FullName -Force; say ("Retired " + $f.Name + ", a walk of the old two-digit pattern.") } catch { note ("could not retire " + $f.Name + ": " + $_) }
  }
}

$lsScripts = @()
if ($sOnly -ne "") {
  $sOne = Join-Path $sHere ($sOnly + ".inix")
  if (-not (Test-Path -LiteralPath $sOne)) {
    $lsHave = @(Get-ChildItem -LiteralPath $sHere -Filter "Tutorial*.inix" -ErrorAction SilentlyContinue | ForEach-Object { $_.BaseName })
    say ($sOnly + ".inix is not here. The scripts in " + $sHere + " are: " + $(if ($lsHave.Count -gt 0) { $lsHave -join ", " } else { "none" }))
    exit 1
  }
  $lsScripts = @($sOne)
}
else {
  $lsScripts = @(Get-ChildItem -LiteralPath $sHere -Filter "Tutorial*.inix" | Sort-Object Name | ForEach-Object { $_.FullName })
}
if ($lsScripts.Count -eq 0) { say "0 tutorial scripts here."; exit 1 }
note ("scripts: " + (($lsScripts | ForEach-Object { [System.IO.Path]::GetFileName($_) }) -join ", "))

# ---- running a voice, without its chatter ending the run ----
#
# THIS IS WHAT KILLED THE FIRST REAL RUN:
#
#   UNEXPECTED: [piper] [info] Loaded voice in 0.29 second(s)
#
# Not an error -- piper says it every time, on standard error, because that is
# where command-line tools put progress. But $ErrorActionPreference is "Stop",
# and PowerShell 5 turns a native program's standard error into a terminating
# error when it is piped. So the narrator announcing that it had loaded
# successfully ended the build.
#
# runVoice takes the whole thing back to what it should be: standard error goes
# to the log as text, the exit code decides whether anything went wrong, and
# nothing a tool says can stop the script.
function runVoice([string] $sExe, [string[]] $lsArgs, [object] $oInput, [string] $sLabel) {
  # NOTHING TO SAY MEANS NOTHING TO RUN.
  #
  # This is what hung the build partway through the eighth tutorial. Steps that
  # only explain something carry an empty Hear line, and piper reads its text
  # from standard input: handed nothing, it waits for input that never comes,
  # with no output and no exit.
  #
  # THE PARAMETER IS [object], NOT [string], AND THAT MATTERS. PowerShell
  # converts $null to "" when a parameter is typed [string], so the callers that
  # pass $null -- python, ffmpeg, everything that reads no standard input --
  # arrived here indistinguishable from an empty line of speech. The guard then
  # skipped them all, and the very next build wrote no documents at all:
  #
  #     makeTutorial skipped: nothing to say
  #     The documents could not be written.
  #
  # With [object] a null stays a null, and only a genuinely empty string is
  # treated as nothing to say.
  $sInput = $null
  if ($oInput -is [string]) { $sInput = [string] $oInput }
  if ($null -ne $sInput -and $sInput.Trim() -eq "") {
    note ("  " + $sLabel + " skipped: nothing to say")
    return 0
  }
  # FFMPEG NEVER WAITS ON THE KEYBOARD (kit 1.77.1). Without -nostdin, ffmpeg
  # watches its standard input for an interactive "q", and run from a script
  # with no input given it inherits the console and can wait there for good.
  # That is how EdSharp's build of 18 October 2026 stopped after "pieces: 128",
  # in the join that turns a walk's pieces into its mp3, and never finished.
  if ([System.IO.Path]::GetFileNameWithoutExtension($sExe) -ieq "ffmpeg") { $lsArgs = @("-nostdin") + $lsArgs }
  $sOut = ""
  $sPrevious = $ErrorActionPreference
  $ErrorActionPreference = "Continue"
  try {
    if ($null -eq $sInput) { $sOut = (& $sExe @lsArgs 2>&1 | Out-String) }
    else { $sOut = ($sInput | & $sExe @lsArgs 2>&1 | Out-String) }
  }
  catch {
    note (("  " + $sLabel + " threw: " + $_.Exception.Message))
  }
  finally { $ErrorActionPreference = $sPrevious }
  # sherpa-onnx writes its whole configuration, a progress line per chunk and
  # its timings to standard error; PowerShell wraps the first such line as a
  # "NativeCommandError". None of it is an error. Of a Kokoro run only the
  # timing lines and anything that looks wrong are kept in the log.
  # PowerShell wraps the first line a native program writes to standard error
  # in a NativeCommandError record: five lines of "At C:\...", "+ ...",
  # "CategoryInfo" and "FullyQualifiedErrorId" per piece, none of them from
  # the program. piper's "[info]" lines are its progress. A seven-walk run
  # logged 186 KB of this on 25 Sep 2026. Dropped; a real message survives.
  $bKokoroRun = $sLabel.StartsWith("kokoro")
  foreach ($sLine in ($sOut -split "`r?`n")) {
    $sTrim = $sLine.Trim()
    if ($sTrim -eq "") { continue }
    if ($sTrim -match "^(At line:|At [A-Z]:\\|\+ |CategoryInfo|FullyQualifiedErrorId|~+$)") { continue }
    if ($sTrim -match "\[info\]") { continue }
    if ($bKokoroRun -and -not ($sTrim -match "Elapsed seconds|RTF|error|fail|not found|cannot|unable")) { continue }
    note ("  " + $sLabel + " | " + $sTrim)
  }
  return $LASTEXITCODE
}

# ---- step 1 of 4: the documents ----

function runMake() {
  $sPython = ""
  foreach ($sTry in @("python.exe", "py.exe")) {
    $oFound = Get-Command $sTry -ErrorAction SilentlyContinue
    if ($oFound -and $sPython -eq "") { $sPython = $oFound.Source }
  }
  if ($sPython -eq "") { say "Python was not found, so the documents cannot be written."; return $false }
  note ("Python: " + $sPython)
  # Take the code runVoice RETURNS. $LASTEXITCODE is whatever the last native
  # command in this session set, which after a skipped or wrapped call is
  # nothing at all -- the log showed "exit code: " with a blank after it.
  $iExit = runVoice $sPython @((Join-Path $sTool "makeTutorials.py")) $null "makeTutorial"
  note ("makeTutorials.py exit code: " + $iExit)
  return ($iExit -eq 0)
}

say "Writing the tutorials into Tutorials.md ..."
if (-not (runMake)) { say "The documents could not be written. The log has why."; exit 1 }
if ($bDocsOnly) { say "Documents only, as asked. Nothing was spoken."; exit 0 }
# AN ACCEPTANCE BUILD SPEAKS NOTHING, IN EVERY APP (9 October 2026). check runs an app's build as an acceptance check
# with HomerAcceptance set (kit 1.54.2), and DbDo's and EdSharp's builds skipped their walks then, but HomerView's and
# HomerScribe's did not, so HomerView's acceptance build entered the voice queue and ran out its clock. The kit's
# builder now honours the flag itself: the walks are written, and the audio the ordinary build left is what ships.
if ($env:HomerAcceptance) { say "An acceptance build: the walks are written, and speaking is left to the ordinary build."; exit 0 }

# ---- step 2 of 4: the voices ----

$sFfmpeg = Join-Path $sTool "ffmpeg.exe"
if (-not (Test-Path -LiteralPath $sFfmpeg)) {
  $oFound = Get-Command ffmpeg.exe -ErrorAction SilentlyContinue
  if ($oFound) { $sFfmpeg = $oFound.Source }
}
note ("ffmpeg: " + $sFfmpeg)
if (-not $bLive -and -not (Test-Path -LiteralPath $sFfmpeg)) {
  say "ffmpeg was not found, and it is what joins the pieces into one file."
  say "Run installMediaTools.cmd in this folder."
  exit 1
}

function fetchTo([string] $sUrl, [string] $sPath) {
  # One download, with the whole story in the log: where from, where to, and
  # how big it turned out to be.
  note ("fetching " + $sUrl)
  note ("      to " + $sPath)
  try {
    $oOld = $ProgressPreference
    $ProgressPreference = "SilentlyContinue"
    Invoke-WebRequest -Uri $sUrl -OutFile $sPath -UseBasicParsing
    $ProgressPreference = $oOld
    note ("fetched " + (Get-Item -LiteralPath $sPath).Length + " bytes")
    return $true
  }
  catch {
    note ("fetch failed: " + $_.Exception.Message)
    return $false
  }
}

$sPiper = ""
$sPiperVoice = ""
$sEspeak = ""

if (-not $bSapi -and -not $bLive) {
  New-Item -ItemType Directory -Path $sTools -Force | Out-Null

  # PIPER: the narrator. A release zip and one voice, both fetched once.
  $sPiper = Join-Path $sTools "piper\piper.exe"
  if (-not (Test-Path -LiteralPath $sPiper) -and $bFetch) {
    say "Fetching the narrator voice. This happens once."
    $sZip = Join-Path $sTools "piper.zip"
    if (fetchTo "https://github.com/rhasspy/piper/releases/latest/download/piper_windows_amd64.zip" $sZip) {
      try {
        Expand-Archive -LiteralPath $sZip -DestinationPath $sTools -Force
        # THE DOWNLOAD GOES ONCE IT IS UNPACKED. 22 MB of it, sitting beside the
        # 63 MB voice model and the unpacked copy of itself, in a folder nobody
        # thinks to look in. A tool that fetches something should leave behind
        # only the thing it needed.
        try { Remove-Item -LiteralPath $sZip -Force; note ("removed " + $sZip) } catch { }
      }
      catch { note ("could not unpack piper: " + $_.Exception.Message) }
    }
  }
  if (-not (Test-Path -LiteralPath $sPiper)) {
    $oFound = Get-ChildItem -LiteralPath $sTools -Filter "piper.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($oFound) { $sPiper = $oFound.FullName }
  }
  note ("piper: " + $sPiper + ", present: " + (Test-Path -LiteralPath $sPiper))

  # KOKORO, THROUGH SHERPA-ONNX: the better voice, when it can be fetched.
  #
  # Re-investigated 25 September 2026. Kokoro-82M is an open-weight neural
  # voice model under Apache 2.0, trained on public-domain audio, audio under
  # permissive licences, and synthetic audio -- no share-alike clause and no
  # non-commercial clause anywhere in it, so audio made with it can be
  # published under MIT beside the program. It is markedly more natural than
  # piper's medium voices. sherpa-onnx (also Apache 2.0) runs it on Windows
  # as one executable, sherpa-onnx-offline-tts.exe, with the espeak data it
  # needs inside the model bundle: no Python, nothing to install.
  #
  # Both are fetched once into the voices folder: the newest sherpa-onnx
  # Windows x64 build (found through the GitHub API, preferring the static
  # one), and the int8 English Kokoro bundle. If either cannot be fetched,
  # piper does the job as before -- the log says which.
  $sSherpa = ""
  $sKokoroDir = Join-Path $sTools "kokoro-int8-en-v0_19"
  $oFound = Get-ChildItem -LiteralPath $sTools -Filter "sherpa-onnx-offline-tts.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($oFound) { $sSherpa = $oFound.FullName }
  # A WRONG PACKAGE, FETCHED ON 25 SEP 2026 AND CLEARED HERE: the "static-MD-
  # Debug-lib" package is libraries for linking, hundreds of megabytes and no
  # executable. The package with bin\sherpa-onnx-offline-tts.exe is the SHARED
  # one -- win-x64-shared.tar.bz2 -- so that is the only one taken now, and a
  # folder left by the wrong one is removed.
  foreach ($oOld in (Get-ChildItem -LiteralPath $sTools -Directory -Filter "sherpa-onnx-*" -ErrorAction SilentlyContinue)) {
    if ($oOld.Name -match "lib|Debug|static" -and -not (Get-ChildItem -LiteralPath $oOld.FullName -Filter "sherpa-onnx-offline-tts.exe" -Recurse -ErrorAction SilentlyContinue)) {
      try { Remove-Item -LiteralPath $oOld.FullName -Recurse -Force; note ("removed a sherpa-onnx package with no executable: " + $oOld.FullName) } catch { }
    }
  }
  if ($sSherpa -eq "" -and $bFetch) {
    say "Fetching the Kokoro voice engine. This happens once."
    $sUrl = ""
    try {
      $oRel = Invoke-RestMethod -Uri "https://api.github.com/repos/k2-fsa/sherpa-onnx/releases/latest" -Headers @{ "User-Agent" = "HomerDev-buildTutorials" } -UseBasicParsing
      $lsWin = @($oRel.assets | Where-Object { $_.name -match "win-x64" -and $_.name -match "\.tar\.bz2$" -and $_.name -notmatch "cuda|directml|arm|lib|Debug|no-tts" })
      $oPick = $lsWin | Where-Object { $_.name -match "win-x64-shared\.tar\.bz2$" } | Select-Object -First 1
      if (-not $oPick) { $oPick = $lsWin | Where-Object { $_.name -match "shared" } | Select-Object -First 1 }
      if ($oPick) { $sUrl = $oPick.browser_download_url; note ("sherpa-onnx asset: " + $oPick.name) }
      else { note ("no sherpa-onnx package with executables among: " + (($oRel.assets | ForEach-Object { $_.name }) -join ", ")) }
    }
    catch { note ("GitHub API could not be read for sherpa-onnx: " + $_.Exception.Message) }
    if ($sUrl -ne "") {
      $sTar = Join-Path $sTools "sherpa-onnx.tar.bz2"
      if (fetchTo $sUrl $sTar) {
        # Windows carries tar (libarchive) since 2018, and it reads bzip2.
        $iExit = runVoice "tar.exe" @("-xf", $sTar, "-C", $sTools) $null "tar-sherpa"
        note ("tar exit code: " + $iExit)
        try { Remove-Item -LiteralPath $sTar -Force } catch { }
        $oFound = Get-ChildItem -LiteralPath $sTools -Filter "sherpa-onnx-offline-tts.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($oFound) { $sSherpa = $oFound.FullName }
      }
    }
  }
  # The int8 bundle names its model model.int8.onnx; the fp32 one, model.onnx.
  # On 25 Sep 2026 the bundle was fetched and unpacked and then not recognised,
  # because only the second name was looked for.
  function kokoroModel() {
    foreach ($sName in @("model.int8.onnx", "model.onnx")) {
      $sTry = Join-Path $sKokoroDir $sName
      if (Test-Path -LiteralPath $sTry) { return $sTry }
    }
    return ""
  }
  if ($sSherpa -ne "" -and $bFetch -and (kokoroModel) -eq "") {
    say "Fetching the Kokoro voices. This happens once."
    $sTar = Join-Path $sTools "kokoro.tar.bz2"
    if (fetchTo "https://github.com/k2-fsa/sherpa-onnx/releases/download/tts-models/kokoro-int8-en-v0_19.tar.bz2" $sTar) {
      $iExit = runVoice "tar.exe" @("-xf", $sTar, "-C", $sTools) $null "tar-kokoro"
      note ("tar exit code: " + $iExit)
      try { Remove-Item -LiteralPath $sTar -Force } catch { }
    }
  }
  $sKokoroModel = kokoroModel
  $bKokoro = ($sSherpa -ne "") -and ($sKokoroModel -ne "")
  note ("kokoro: " + $bKokoro + ", engine " + $sSherpa + ", model folder " + $sKokoroDir)
  if (-not $bKokoro -and $bFetch) { say "Kokoro is not available, so piper speaks these." }
  # PHONON, THROUGH PTTS: THE READER'S VOICE SINCE 22 NOVEMBER 2026. Jamal found piper's john "too grumpy" and
  # chose, by ear from scripts\auditionVoices, reader 16: Phonon 31m's Russell. Phonon 31m and its runtime, ptts
  # (gradium-ai/xn-ptts), are under Apache 2.0 terms, so audio made with them can be published beside MIT code; the
  # non-commercial 40m models are never fetched. ptts.exe is fetched once into the voices folder, as auditionVoices
  # fetches it, and its 31m model downloads on first use. If it cannot be had, piper's john reads as before.
  # The reader's defaults are set again below with the other voice settings; they are needed here first, to decide
  # whether to fetch. A walk's [global] ReaderEngine=piper is read later, per walk, so the engine is fetched anyway.
  if ($null -eq $sReaderEngine) { $sReaderEngine = "phonon" }
  if ($null -eq $sPhononReader) { $sPhononReader = "Russell" }
  $sPtts = ""
  $oFound = Get-ChildItem -LiteralPath $sTools -Filter "ptts.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($oFound) { $sPtts = $oFound.FullName }
  if ($sPtts -eq "" -and $bFetch -and $sReaderEngine -eq "phonon") {
    say "Fetching the Phonon engine for the reader's voice. This happens once."
    try {
      $lsPttsReleases = @(Invoke-RestMethod -Uri "https://api.github.com/repos/gradium-ai/xn-ptts/releases" -Headers @{ "User-Agent" = "HomerDev-buildTutorials" } -UseBasicParsing)
      $oPttsAsset = $null
      foreach ($oPttsRelease in $lsPttsReleases) {
        $oPttsAsset = $oPttsRelease.assets | Where-Object { $_.name -match "x86_64-pc-windows-msvc\.zip$" } | Select-Object -First 1
        if ($oPttsAsset) { note ("ptts release " + $oPttsRelease.tag_name + ", asset " + $oPttsAsset.name); break }
      }
      if ($oPttsAsset) {
        $sPttsZip = Join-Path $sTools $oPttsAsset.name
        if (fetchTo $oPttsAsset.browser_download_url $sPttsZip) {
          Expand-Archive -LiteralPath $sPttsZip -DestinationPath (Join-Path $sTools "ptts") -Force
          try { Remove-Item -LiteralPath $sPttsZip -Force } catch { }
        }
      }
      else { note "no Windows x64 ptts archive among the releases" }
    }
    catch { note ("the ptts releases could not be read: " + $_.Exception.Message) }
    $oFound = Get-ChildItem -LiteralPath $sTools -Filter "ptts.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($oFound) { $sPtts = $oFound.FullName }
  }
  note ("ptts: " + $sPtts + "; reader engine " + $sReaderEngine + ", voice " + $sPhononReader)
  if ($sReaderEngine -eq "phonon" -and $sPtts -eq "") { say "The Phonon engine is not available, so piper's john reads instead." }

  # ONE LINE SAYING WHICH VOICES, AND FROM WHERE. On 25 Sep 2026 a build was
  # stopped by hand because its screen said nothing for three minutes and the
  # person took the silence for a second download of the voices.
  if ($bKokoro -and $sReaderEngine -eq "phonon" -and $sPtts -ne "") { say ("Voices: Kokoro for the narrator, Phonon " + $sPhononReader + " for the reader, from " + $sTools + ".") }
  elseif ($bKokoro) { say ("Voices: Kokoro for the narrator, piper for the reader, from " + $sTools + ". Nothing is downloaded.") }
  elseif ($sPiper -ne "" -and $sPiperVoice -ne "") { say ("Voices: piper, from " + $sTools + ". Nothing is downloaded.") }

  # TWO NEURAL VOICES, ONE ENGINE.
  #
  # fetchVoice takes a piper voice name -- speaker and quality -- and brings back
  # the model and its settings file, once.
  function fetchVoice([string] $sSpeaker, [string] $sQuality) {
    $sName = "en_US-" + $sSpeaker + "-" + $sQuality
    # Beside piper.exe, so exec holds one folder per engine.
    $sPiperDir = Join-Path $sTools "piper"
    if (-not (Test-Path -LiteralPath $sPiperDir)) { New-Item -ItemType Directory -Path $sPiperDir -Force | Out-Null }
    $sModel = Join-Path $sPiperDir ($sName + ".onnx")
    $sJson = $sModel + ".json"
    $sBase = "https://huggingface.co/rhasspy/piper-voices/resolve/main/en/en_US/" + $sSpeaker + "/" + $sQuality + "/"
    if (-not (Test-Path -LiteralPath $sModel)) {
      if (-not $bFetch) { return "" }
      if (-not (fetchTo ($sBase + $sName + ".onnx") $sModel)) { return "" }
    }
    if (-not (Test-Path -LiteralPath $sJson)) {
      if (-not (fetchTo ($sBase + $sName + ".onnx.json") $sJson)) { return "" }
    }
    return $sModel
  }

  if (Test-Path -LiteralPath $sPiper) {
    # THE VOICES ARE CHOSEN BY LICENCE FIRST, THEN BY SOUND.
    #
    # The audio these produce is published in DbDo's repository under MIT, so
    # the training data behind each voice matters as much as the voice does.
    # Most of piper's best-known English voices cannot be used that way:
    #
    #   lessac     Blizzard 2013 corpus -- research purposes only, and the
    #              licence explicitly excludes commercial use of anything
    #              derived from it.
    #   ryan       RyanSpeech, CC BY-NC-SA 4.0: non-commercial AND share-alike,
    #              which fights an MIT repository. It is also fine-tuned FROM
    #              lessac, so it carries that restriction too.
    #   hfc_male,  CC BY-NC-SA 4.0.
    #   hfc_female
    #   libritts_r CC BY 4.0 on the data, but fine-tuned from lessac.
    #
    # Bryce Beattie trained a set of voices for exactly this reason -- his
    # stated goal was voices without restrictive licences -- and those are the
    # ones used here. Both are public domain at the source, trained from scratch
    # or from each other, with no restricted ancestor anywhere in the lineage.
    #
    # THE NARRATOR: kristin, a US English female voice trained from scratch on
    # the LJ Speech dataset, which is public domain.
    $sPiperVoice = fetchVoice "kristin" "medium"

    # SR: john, a US English male voice built from LibriVox recordings, public
    # domain, fine-tuned from kristin. Same family, different sex, which is part
    # of why the two sit together well.
    $sReaderVoice = fetchVoice "john" "medium"
    if ($sReaderVoice -eq "") { $sReaderVoice = $sPiperVoice }
  }
  else { $sPiper = ""; $sReaderVoice = "" }

  # ESPEAK NG: the screen reader's stand-in. Already on the machine more often
  # than not, since other accessibility software carries it.
  $oFound = Get-Command espeak-ng.exe -ErrorAction SilentlyContinue
  if ($oFound) { $sEspeak = $oFound.Source }
  if ($sEspeak -eq "") {
    foreach ($sTry in @("$env:ProgramFiles\eSpeak NG\espeak-ng.exe",
                        "${env:ProgramFiles(x86)}\eSpeak NG\espeak-ng.exe")) {
      if ($sEspeak -eq "" -and (Test-Path -LiteralPath $sTry)) { $sEspeak = $sTry }
    }
  }
  if ($sEspeak -eq "" -and (Get-Command winget.exe -ErrorAction SilentlyContinue)) {
    # Already here? Then nothing is fetched. winget knows about packages it
    # installed; an espeak on the PATH or in its usual folder counts too.
    foreach ($sTry in @("$env:ProgramFiles\eSpeak NG\espeak-ng.exe",
                        "${env:ProgramFiles(x86)}\eSpeak NG\espeak-ng.exe")) {
      if ($sEspeak -eq "" -and (Test-Path -LiteralPath $sTry)) { $sEspeak = $sTry }
    }
    $oOnPath = Get-Command espeak-ng.exe -ErrorAction SilentlyContinue
    if ($sEspeak -eq "" -and $oOnPath) { $sEspeak = $oOnPath.Source }
    if ($sEspeak -ne "") { note ("espeak-ng already installed: " + $sEspeak) }
    if ($sEspeak -eq "") {
    say "Fetching the screen reader voice. This happens once, and takes a minute or two."
    # A FETCH THAT CANNOT FINISH MUST NOT BECOME A HANG.
    #
    # eSpeak NG installs from an MSI, and msiexec can sit waiting for something
    # nobody can see -- an elevation prompt on another desktop, a repair, another
    # installer holding the lock. On Jamal's machine it reached "Starting package
    # install..." and stopped there, with no way to tell a slow install from a
    # stuck one.
    #
    # So it runs as a job with a time limit. If the limit passes, the job is
    # stopped, the log says so, and the build carries on with the Windows voices
    # rather than waiting for something that is not coming. --disable-interactivity
    # tells winget not to ask anything it would otherwise ask.
    # WINDOWS MAY BE ASKING FOR PERMISSION IN A WINDOW YOU CANNOT SEE.
    #
    # This is what actually happened: the install reached "Starting package
    # install..." and stopped, and the reason was a User Account Control prompt
    # that had opened behind everything and taken no focus. Nothing was stuck --
    # it was waiting for an answer nobody knew it had asked for.
    #
    # A script that shells out to an installer has to say so. This one says it
    # before the wait begins, and again as soon as the UAC process appears, and
    # names the keystroke that finds the window.
    say "Windows may ask for permission in a window behind this one. If nothing happens, press Alt+Tab and look for User Account Control."
    $iWaitSeconds = 300
    $oJob = Start-Job -ScriptBlock {
      & winget.exe install --id eSpeak-NG.eSpeak-NG --accept-package-agreements `
        --accept-source-agreements --disable-interactivity --silent 2>&1
    }
    $bToldAgain = $false
    $iWaited = 0
    while ($oJob.State -eq "Running" -and $iWaited -lt $iWaitSeconds) {
      Start-Sleep -Seconds 2
      $iWaited = $iWaited + 2
      # consent.exe IS the User Account Control prompt. If it is running, the
      # answer is one Alt+Tab away rather than minutes away.
      if (-not $bToldAgain -and (Get-Process -Name "consent" -ErrorAction SilentlyContinue)) {
        say "Windows is asking for permission now. Press Alt+Tab to reach the User Account Control window and answer Yes."
        note "consent.exe seen: a UAC prompt is open"
        $bToldAgain = $true
      }
    }
    if ($oJob.State -eq "Running") {
      Stop-Job $oJob
      say ("The screen reader voice did not install within " + [int]($iWaitSeconds / 60) + " minutes, so the Windows voices will be used.")
      note ("winget timed out after " + $iWaitSeconds + " seconds; continuing without espeak")
    }
    else {
      Receive-Job $oJob | ForEach-Object { note ("  | " + $_) }
      note ("winget finished")
    }
    Remove-Job $oJob -Force -ErrorAction SilentlyContinue
    foreach ($sTry in @("$env:ProgramFiles\eSpeak NG\espeak-ng.exe",
                        "${env:ProgramFiles(x86)}\eSpeak NG\espeak-ng.exe")) {
      if ($sEspeak -eq "" -and (Test-Path -LiteralPath $sTry)) { $sEspeak = $sTry }
    }
    }
  }
  note ("espeak-ng: " + $sEspeak)
}

$bWindowsVoices = ($sPiper -eq "" -or $sPiperVoice -eq "")
if ($bWindowsVoices -and -not $bLive) {
  if (-not $bSapi) { say "Falling back to the Windows voices; the log says which fetch fell short." }
  note ("using Windows voices: piper=" + $sPiper + " voice=" + $sPiperVoice + " espeak=" + $sEspeak)
}

# Windows voices are needed for the fallback and for the live narration.
Add-Type -AssemblyName System.Speech
$oSpeaker = New-Object System.Speech.Synthesis.SpeechSynthesizer
$lsVoices = @($oSpeaker.GetInstalledVoices() | Where-Object { $_.Enabled } | ForEach-Object { $_.VoiceInfo.Name })
note ("Windows voices: " + ($lsVoices -join ", "))
$sSapiNarrator = if ($lsVoices.Count -gt 0) { $lsVoices[0] } else { "" }
$sSapiReader = ""
foreach ($sWanted in @("eloquence", "eti-eloquence", "ibmtts")) {
  foreach ($sVoice in $lsVoices) { if ($sSapiReader -eq "" -and $sVoice.ToLower().Contains($sWanted)) { $sSapiReader = $sVoice } }
}
if ($sSapiReader -eq "" -and $lsVoices.Count -gt 1) { $sSapiReader = $lsVoices[1] }
if ($sSapiReader -eq "") { $sSapiReader = $sSapiNarrator }
note ("Windows narrator: " + $sSapiNarrator + ", Windows reader: " + $sSapiReader)

$oJaws = $null
if ($bLive) {
  try { $oJaws = New-Object -ComObject FreedomSci.JawsApi; note "JAWS COM server attached" }
  catch {
    note ("JAWS COM server not available: " + $_.Exception.Message)
    say "JAWS is not running, or its COM server is not available."
    exit 1
  }
}

# SPEED. A screen reader user listens faster than a first-time listener. Piper
# takes a length scale, where less is quicker; eSpeak takes words a minute.
# length_scale is duration: less is quicker. The narrator sits just inside
# natural; SR runs noticeably faster, the way a screen reader does for somebody
# who listens all day. The gap is what tells them apart, along with the speaker.
# TWO VOICES, TOLD APART THREE WAYS: who is speaking, how fast, and how flat.
#
# The narrator is female, high quality, and keeps her natural variation -- the
# register is a colleague explaining something she likes, at a clip an
# experienced listener is comfortable with.
#
# SR is male, high quality, and deliberately even: same clarity, none of the
# expression, the way a screen reader sounds when it is doing its job.
#
# Faster than natural, both of them, because an experienced screen reader user
# listens above the rate a narrator would choose and a tutorial that dawdles is
# one nobody finishes.
# THE NARRATOR, TUNED FOR LISTENERS OF EVERY AGE.
#
# Hearing changes with age, and blind listeners are no exception. A beta tester
# found the narrator hard to follow at 0.72. Two things are known to matter:
#
#   Rate. Older listeners' hearing recovers more slowly between sounds, so
#   speech that is fast for a young ear runs sounds together for an older one.
#   0.80 is one step back from 0.72 -- still brisker than natural (1.0), since
#   slow speech tries the patience of the many listeners who hear well.
#
#   Pitch. Age-related hearing loss takes the high frequencies first, and a
#   woman's voice sits about an octave above a man's -- roughly 224 Hz against
#   132. So the narrator is lowered two semitones, to about 200 Hz: easier on an
#   older ear, still clearly a woman's voice, and still well apart from the
#   screen reader's. Keeping the two voices apart in pitch is itself an aid:
#   a difference in pitch is how any listener tells two voices apart.
#
# Both are [global] settings, NarratorScale and NarratorPitch, in semitones;
# 0 leaves the pitch alone.
$dNarratorScale = 0.80
$dNarratorPitch = -2

# THE READER HAS VOICE CONTEXTS, BECAUSE A SCREEN READER DOES.
#
# JAWS speaks through named voice contexts -- PC cursor, JAWS cursor, keyboard,
# tutor and message, menu and dialog, screen -- and its scripts route each
# kind of speech to one of them: a control's name, role, value and state go to
# the PC cursor voice; a tutor message and a program's own message to the tutor
# and message voice; a menu item or a dialog's title to the menu and dialog
# voice; an echoed keystroke to the keyboard voice. Each context has its own
# rate, pitch and volume in Voice Adjustment.
#
# Out of the box all six sound the same, apart from two things every JAWS does:
# a capital letter is spoken 20 percent higher in pitch, and spelling runs 20
# percent slower. What varies between listeners is the tutor-and-message voice,
# which many people raise a little so a message or a hint stands apart from
# what is on the screen. The walk does the same, and each context's offset is
# a [global] setting in semitones:
#
#   ReaderPitchMessage   tutor messages and the program's own announcements
#   ReaderPitchMenu      menu items and dialog titles
#   ReaderPitchKeyboard  a single echoed character
#   (the PC cursor voice is the reader's own, unshifted)
#
# Each Hear line is placed in a context by its shape, the way a listener places
# it by ear: "To activate press Spacebar" is a hint; "DbDo ready" and the other
# lines the program says are messages; "Open Database..., Control+O, O" is a
# menu item; "Filter Records dialog" is a dialog; a lone letter is the keyboard.
# Everything else is the PC cursor reading a control. A walk can force a
# context by starting a Hear line with @cursor:, @message:, @menu: or @key:.
$dReaderPitchMessage = 2
$dReaderPitchMenu = 0
$dReaderPitchKeyboard = 0
# READER SLOWER THAN IT WAS (25 Sep 2026). A beta tester asked for "a bit
# slower"; 0.56 was brisk even for a practised listener. 0.64 keeps the reader
# faster than the narrator, which is what tells them apart, and can be set per
# series with ReaderScale in [global].
# A LITTLE SLOWER AGAIN (1 November 2026, at Jamal's request, "to make it more
# understandable"): 0.70. Still faster than the narrator's 0.80, so the two stay
# apart by pace as well as by voice. The Windows-voice and eSpeak fallbacks step
# back with it, from rate 6 to 5 and from 260 to 240 words a minute.
$dReaderScale = 0.70
$dReaderNoise = 0.333
# KOKORO SPEAKERS, by index in the English v0.19 voice pack: 0 af, 1 af_bella,
# 2 af_nicole, 3 af_sarah, 4 af_sky, 5 am_adam, 6 am_michael, 7 bf_emma,
# 8 bf_isabella, 9 bm_george, 10 bm_lewis. The narrator is af_sarah, a clear
# American woman; the reader am_michael, an even American man -- the same
# pairing as piper's kristin and john, so the two are told apart the same way.
# KokoroNarrator and KokoroReader in [global] change them.
$iKokoroNarrator = 3
$iKokoroReader = 6
$bKokoroForReader = $false
# THE READER'S ENGINE (22 November 2026): phonon, Phonon 31m's Russell, chosen by Jamal by ear from auditionVoices
# (reader 16). ptts has no rate setting, so the reader is sped up by PhononTempo after it speaks, 1.3 as in the
# audition he chose from, which brings it near piper's 0.70 pace. ReaderEngine=piper in [global] goes back to john;
# PhononReader picks another Phonon voice.
$sReaderEngine = "phonon"
$sPhononReader = "Russell"
$dPhononTempo = 1.30
if ($null -eq $sPtts) { $sPtts = "" }
$dReaderGain = 1.0
if ($null -eq $bKokoro) { $bKokoro = $false }
if ($null -eq $sSherpa) { $sSherpa = "" }
if ($null -eq $sKokoroDir) { $sKokoroDir = "" }
if ($null -eq $sKokoroModel) { $sKokoroModel = "" }
# Silence before the first word of a script, and after each passage. The lead-in
# exists because the screen reader is usually still announcing that a program
# opened when the audio starts.
$dLeadIn = 2.0
$dGap = 0.3
$iEspeakRate = 240
$iSapiNarratorRate = 4
$iSapiReaderRate = 5

# ---- reading a SPEAK script ----

function readScript([string] $sPath) {
  $lsSections = New-Object System.Collections.Generic.List[hashtable]
  $dNow = $null
  foreach ($sRaw in (Get-Content -LiteralPath $sPath -Encoding UTF8)) {
    $sLine = $sRaw.Trim()
    if ($sLine.Length -eq 0 -or $sLine.StartsWith(";") -or $sLine.StartsWith("#")) { continue }
    if ($sLine.StartsWith("[") -and $sLine.EndsWith("]")) {
      $dNow = @{ "_name" = $sLine.Substring(1, $sLine.Length - 2).Trim().ToLower() }
      $lsSections.Add($dNow)
      continue
    }
    if ($null -eq $dNow) { continue }
    $iAt = $sLine.IndexOf("=")
    if ($iAt -lt 1) { continue }
    $sField = $sLine.Substring(0, $iAt).Trim()
    $sValue = $sLine.Substring($iAt + 1).Trim()
    if ($sValue.Length -eq 0) { continue }
    if (-not $dNow.ContainsKey($sField)) { $dNow[$sField] = New-Object System.Collections.Generic.List[string] }
    $dNow[$sField].Add($sValue)
  }
  return $lsSections
}

# ---- speaking one tutorial ----

# ---- [global]: the settings a whole demo script runs under ----
#
# A DEMO SCRIPT is an .inix whose sections are speech passages. Its FIRST
# section is [global], and what it holds applies to every passage after it: the
# voices, how fast each speaks, how flat the screen reader is, the silence
# before the first word and between passages, and where the engines live when
# they are somewhere unusual.
#
# Script 00 sets the series defaults. A later script may carry its own [global]
# to override any of them for itself.
#
# Every key is optional, so a demo script with no [global] behaves as before.
function resolveVoice([string] $sName) {
  # "kristin medium", "john medium" or "en_US-john-medium" all resolve.
  $lsParts = $sName -split "[\s\-]+" | Where-Object { $_ -ne "" -and $_ -ne "en" -and $_ -ne "US" -and $_ -ne "en_US" }
  if ($lsParts.Count -ge 2) {
    $sPath = fetchVoice $lsParts[$lsParts.Count - 2] $lsParts[$lsParts.Count - 1]
    if ($sPath -ne "") { return $sPath }
  }
  note ("[global] named a voice that could not be fetched: " + $sName)
  return ""
}

function applyGlobal($dGlobal) {
  if ($null -eq $dGlobal) { return }
  foreach ($sKey in @("NarratorVoice", "ReaderVoice", "NarratorPitch", "NarratorScale", "ReaderScale",
                      "ReaderFlatness", "LeadIn", "Gap", "VoiceFolder", "PiperPath", "FfmpegPath",
                      "KokoroNarrator", "KokoroReader", "Engine", "ReaderGain", "ReaderOnKokoro",
                      "ReaderEngine", "PhononReader", "PhononTempo")) {
    if (-not $dGlobal.ContainsKey($sKey)) { continue }
    $sValue = ([string] $dGlobal[$sKey][0]).Trim()
    if ($sValue -eq "") { continue }
    switch ($sKey) {
      "NarratorVoice"  { $sFound = resolveVoice $sValue; if ($sFound -ne "") { $script:sPiperVoice = $sFound } }
      "ReaderVoice"    { $sFound = resolveVoice $sValue; if ($sFound -ne "") { $script:sReaderVoice = $sFound } }
      "NarratorScale"  { $script:dNarratorScale = [double] $sValue }
      "NarratorPitch"  { $script:dNarratorPitch = [double] $sValue }
      "ReaderPitchMessage"  { $script:dReaderPitchMessage = [double] $sValue }
      "ReaderPitchMenu"     { $script:dReaderPitchMenu = [double] $sValue }
      "ReaderPitchKeyboard" { $script:dReaderPitchKeyboard = [double] $sValue }
      "ReaderScale"    { $script:dReaderScale = [double] $sValue }
      "ReaderFlatness" { $script:dReaderNoise = [double] $sValue }
      "LeadIn"         { $script:dLeadIn = [double] $sValue }
      "Gap"            { $script:dGap = [double] $sValue }
      "VoiceFolder"    { if (Test-Path -LiteralPath $sValue) { $script:sTools = $sValue } }
      "PiperPath"      { if (Test-Path -LiteralPath $sValue) { $script:sPiper = $sValue } }
      "FfmpegPath"     { if (Test-Path -LiteralPath $sValue) { $script:sFfmpeg = $sValue } }
      "KokoroNarrator" { $script:iKokoroNarrator = [int] $sValue }
      "KokoroReader"   { $script:iKokoroReader = [int] $sValue }
      "Engine"         { if ($sValue -eq "piper") { $script:bKokoro = $false } }
      "ReaderGain"     { $script:dReaderGain = [double] $sValue }
      "ReaderOnKokoro" { $script:bKokoroForReader = ($sValue -eq "1" -or $sValue.ToLower() -eq "yes") }
      "ReaderEngine"   { $script:sReaderEngine = $sValue.ToLower() }
      "PhononReader"   { $script:sPhononReader = $sValue }
      "PhononTempo"    { $script:dPhononTempo = [double] $sValue }
    }
    note ("[global] " + $sKey + " = " + $sValue)
  }
}

# THE AUDIO IS NAMED LIKE A CHAPTER, NOT LIKE A SCRIPT (5 October 2026):
# Tutorial_04_Open_and_Move.inix speaks to 04_Open_and_Move.mp3. The number
# and the title are what a listener reads in a folder or a player; the word
# Tutorial is the script's, and the folder is already called tutorials.
# AUDIO UNDER THE OLD NAMES -- Tutorial_04_X.mp3 -- is retired by the tool
# itself, so no app's build script has to know the naming changed.
# AUDIO NO WALK MAKES IS RETIRED TOO (kit 1.62.0, the pattern of ten): when the
# set moved from two-digit numbers (00_Overview_and_Table_of_Contents) to one
# digit (0_Overview), the old files would have stayed in the folder and the
# playlist. On a full run -- never when one walk is named, since then the list
# holds only that walk -- every mp3 and fingerprint whose name no current walk
# produces is retired, so the folder always holds exactly the set.
function retireOldAudio() {
  if (-not (Test-Path -LiteralPath $sAudioDir)) { return }
  foreach ($f in @(Get-ChildItem -LiteralPath $sAudioDir -Filter "Tutorial_*.mp3" -ErrorAction SilentlyContinue)) {
    try { Remove-Item -LiteralPath $f.FullName -Force; note ("  retired " + $f.Name + ", an old-style name") } catch { }
  }
  if ($sOnly -ne "") { return }
  $lsWanted = @($lsScripts | ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension((audioName $_)).ToLower() })
  foreach ($f in @(Get-ChildItem -LiteralPath $sAudioDir -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq ".mp3" -or $_.Extension -eq ".sha256" })) {
    if ($lsWanted -notcontains $f.BaseName.ToLower()) {
      try { Remove-Item -LiteralPath $f.FullName -Force; note ("  retired " + $f.Name + ", which no current walk makes") } catch { note ("  could not retire " + $f.Name) }
    }
  }
}

# Minutes and seconds as text, used by the progress line and the playlist.
function minutesText([int] $iSeconds) {
  if ($iSeconds -lt 0) { return "length unknown" }
  return ("" + [int][Math]::Floor($iSeconds / 60) + ":" + ("" + ($iSeconds % 60)).PadLeft(2, "0"))
}

function audioName([string] $sScript) {
  $sStem = [System.IO.Path]::GetFileNameWithoutExtension($sScript)
  if ($sStem -match '^Tutorial_(.+)$') { $sStem = $matches[1] }
  return ($sStem + ".mp3")
}

# WHETHER A WALK'S AUDIO IS CURRENT IS DECIDED BY ITS CONTENT, NOT ITS DATE
# (7 October 2026). The kit arrives in a zip, and a zip stores each file's time
# with no time zone: a kit zipped on a computer seven hours ahead unzips with
# every walk dated seven hours in the future, newer than any mp3, and the
# 14:08 build re-spoke all twelve walks for nothing. So each mp3 now has a
# fingerprint beside it, <name>.sha256, holding the SHA-256 of the walk it was
# spoken from; the walk is spoken again only when that changes. Audio without a
# fingerprint, from before this rule, is trusted once and its fingerprint
# recorded: no date test can settle it, since an unzipped walk can look newer
# than audio spoken from the very same text.
# THE VOICES ARE PART OF THE FINGERPRINT (1 November 2026). Only the walk's text
# was, so slowing the reader changed no fingerprint and no tutorial already spoken
# was spoken again at the new pace. The voice settings now join the walk's own
# hash, so a change of voice, pace or pitch respeaks every walk once, and an
# unchanged walk with unchanged voices is still left alone.
function voiceSettings() {
  $oInv = [System.Globalization.CultureInfo]::InvariantCulture
  # The reader's engine and voice joined on 22 November 2026, so the move to Phonon Russell respeaks every walk once.
  $sEngine = $sReaderEngine
  if ($sEngine -eq "phonon") { if ($sPtts -eq "") { $sEngine = "piper" } else { $sEngine = "phonon:" + $sPhononReader + "@" + [string]::Format($oInv, "{0:0.00}", $dPhononTempo) } }
  return [string]::Format($oInv, "reader={0};narrator={1};narratorPitch={2};message={3};menu={4};keyboard={5};sapiReader={6};sapiNarrator={7};espeak={8};readerEngine={9}",
    $dReaderScale, $dNarratorScale, $dNarratorPitch, $dReaderPitchMessage, $dReaderPitchMenu, $dReaderPitchKeyboard, $iSapiReaderRate, $iSapiNarratorRate, $iEspeakRate, $sEngine)
}

function walkFingerprint([string] $sScript) {
  try {
    $sWalk = (Get-FileHash -LiteralPath $sScript -Algorithm SHA256).Hash.ToLower()
    $oSha = [System.Security.Cryptography.SHA256]::Create()
    $aBytes = $oSha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($sWalk + "|" + (voiceSettings)))
    return ([System.BitConverter]::ToString($aBytes) -replace "-", "").ToLower()
  } catch { return "" }
}

# A CACHE OF SPOKEN WALKS (2 November 2026). An unzipped project can carry recordings older than its walks -- every
# DbDo.zip of 2 November did -- and each unzip then cost about three hours of speech on Jamal's laptop, Kokoro running
# at a third of real time. Every walk spoken is now also kept under %LOCALAPPDATA%\HomerDev\tutorialCache, named by
# its fingerprint, which already covers the walk's text and the voices. A walk whose recording is missing or stale is
# first looked for there, and copied back in seconds when the same text was spoken before. Recordings not used for
# 90 days are removed.
$sCacheDir = Join-Path $env:LOCALAPPDATA "HomerDev\tutorialCache"
$iCacheDays = 90

function cacheSpoken([string] $sScript, [string] $sOut) {
  try {
    $sPrint = walkFingerprint $sScript
    if ($sPrint -eq "" -or -not (Test-Path -LiteralPath $sOut)) { return }
    if (-not (Test-Path -LiteralPath $sCacheDir)) { New-Item -ItemType Directory -Path $sCacheDir -Force | Out-Null }
    Copy-Item -LiteralPath $sOut -Destination (Join-Path $sCacheDir ($sPrint + ".mp3")) -Force
    $dtOld = (Get-Date).AddDays(-$iCacheDays)
    Get-ChildItem -LiteralPath $sCacheDir -Filter "*.mp3" -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt $dtOld } | Remove-Item -Force -ErrorAction SilentlyContinue
  } catch { note ("  could not keep " + [System.IO.Path]::GetFileName($sOut) + " in the tutorial cache: " + $_) }
}

function restoreFromCache([string] $sScript, [string] $sOut) {
  try {
    $sPrint = walkFingerprint $sScript
    if ($sPrint -eq "") { return $false }
    $sCached = Join-Path $sCacheDir ($sPrint + ".mp3")
    if (-not (Test-Path -LiteralPath $sCached)) { return $false }
    Copy-Item -LiteralPath $sCached -Destination $sOut -Force
    (Get-Item -LiteralPath $sCached).LastWriteTime = Get-Date
    note ("  " + [System.IO.Path]::GetFileName($sOut) + ": the same walk was spoken before, with the same voices; restored from the tutorial cache " + $sCached)
    markSpoken $sScript $sOut
    return $true
  } catch {
    note ("  the tutorial cache could not restore " + [System.IO.Path]::GetFileName($sOut) + ": " + $_)
    return $false
  }
}

function writeMark([string] $sScript, [string] $sOut) {
  # The fingerprint, then "quotes safe": spoken since straight quotes stopped breaking Kokoro (kit 1.63.1).
  # THE MARK SHOWS ITS WORK (kit 1.323.0, 29 November 2026). Two more lines say what the fingerprint was made from:
  # "walk" and the SHA-256 of the walk's file, and "voices" and the voice settings. verifyTutorials recomputes the
  # fingerprint from them and compares the walk's hash with the walk on disk, so a build can prove each recording was
  # spoken from the walk as it stands, without knowing how this tool chooses its voices.
  $sMark = [System.IO.Path]::ChangeExtension($sOut, ".sha256")
  try {
    $sWalkHash = (Get-FileHash -LiteralPath $sScript -Algorithm SHA256).Hash.ToLower()
    [System.IO.File]::WriteAllText($sMark, (walkFingerprint $sScript) + "`r`nquotes safe`r`nwalk " + $sWalkHash + "`r`nvoices " + (voiceSettings) + "`r`n")
  } catch { note ("  could not write " + $sMark + ": " + $_) }
}

function markSpoken([string] $sScript, [string] $sOut) {
  writeMark $sScript $sOut
  cacheSpoken $sScript $sOut
}

function hasStraightQuote([string] $sScript) {
  # Whether any line of the walk holds a straight double quote, which Kokoro could not speak before kit 1.63.1.
  try { return ([System.IO.File]::ReadAllText($sScript).IndexOf([char]34) -ge 0) } catch { return $false }
}

function spokenCurrent([string] $sScript, [string] $sOut) {
  if (-not (Test-Path -LiteralPath $sOut)) { return (restoreFromCache $sScript $sOut) }
  $sMark = [System.IO.Path]::ChangeExtension($sOut, ".sha256")
  $sNow = walkFingerprint $sScript
  if (Test-Path -LiteralPath $sMark) {
    $sWas = ""
    $sMarkText = ""
    try { $sMarkText = [System.IO.File]::ReadAllText($sMark); $sWas = ($sMarkText -split "`n")[0].Trim().ToLower() } catch { }
    # SPOKEN BEFORE QUOTES WERE SAFE (kit 1.63.1): a walk with a straight double quote, spoken before the fix, may lack the
    # sentence Kokoro refused, as two HomerScribe walks did; it is spoken once more.
    if ($sWas -ne "" -and $sWas -eq $sNow -and $sMarkText.IndexOf("quotes safe") -lt 0 -and (hasStraightQuote $sScript)) {
      note ("  " + [System.IO.Path]::GetFileName($sOut) + ": spoken before straight quotes were safe, and the walk has some; speaking it again")
      return $false
    }
    if ($sWas -ne "" -and $sWas -eq $sNow) {
      note ("  " + [System.IO.Path]::GetFileName($sOut) + ": the walk is unchanged since it was spoken (same fingerprint)")
      # A mark from before kit 1.323.0 gains its walk and voices lines, so verifyTutorials can check it; the fingerprint
      # is the same, so nothing is spoken again.
      if ($sMarkText.IndexOf("`nwalk ") -lt 0) { writeMark $sScript $sOut; note ("  " + [System.IO.Path]::GetFileName($sMark) + ": its walk and voices lines were added") }
      return $true
    }
    note ("  " + [System.IO.Path]::GetFileName($sOut) + ": the walk has changed since it was spoken (fingerprint " + $sWas.Substring(0, [Math]::Min(12, $sWas.Length)) + " now " + $sNow.Substring(0, [Math]::Min(12, $sNow.Length)) + ")")
    return (restoreFromCache $sScript $sOut)
  }
  # Audio from before fingerprints is trusted once and its fingerprint recorded: dates cannot settle it, since an
  # unzipped walk can look newer than audio spoken from that same text. Delete an mp3 to have its walk spoken again.
  note ("  " + [System.IO.Path]::GetFileName($sOut) + ": spoken before fingerprints were kept; trusted once, and its fingerprint recorded (delete the mp3 to speak the walk again)")
  markSpoken $sScript $sOut
  return $true
}

function typographicQuotes([string] $sText) {
  # Each straight double quote becomes an opening or closing curly one, in turn.
  $oBuilder = New-Object System.Text.StringBuilder
  $bOpen = $true
  foreach ($c in $sText.ToCharArray()) {
    if ($c -eq [char]34) { [void]$oBuilder.Append($(if ($bOpen) { [char]0x201C } else { [char]0x201D })); $bOpen = -not $bOpen }
    else { [void]$oBuilder.Append($c) }
  }
  return $oBuilder.ToString()
}

function buildOne([string] $sScript) {
  $script:iLostPieces = 0
  $sStem = [System.IO.Path]::GetFileNameWithoutExtension($sScript)
  $sOut = Join-Path $sAudioDir (audioName $sScript)
  # SPEAK ONLY WHAT IS MISSING OR STALE. A walk whose mp3 is newer than the
  # walk itself is already spoken; re-speaking nineteen walks because four new
  # ones arrived would cost twenty minutes for nothing (5 October 2026). -live
  # performs regardless, since nothing is written.
  if (-not $bLive -and (spokenCurrent $sScript $sOut)) {
    note ("  " + $sStem + " is already spoken and current; skipped")
    say ("  " + $sStem + ": already spoken")
    return
  }
  $sWork = Join-Path $env:TEMP ("buildTutorial_" + [Guid]::NewGuid().ToString("N"))
  $script:iPiece = 0
  $script:lsPieces = New-Object System.Collections.Generic.List[string]
  if (-not $bLive) { New-Item -ItemType Directory -Path $sWork -Force | Out-Null }
  note ("building " + $sStem + ", work folder " + $sWork)
  $dtStarted = Get-Date

  function pieceFile() {
    $script:iPiece = $script:iPiece + 1
    return (Join-Path $sWork ("piece_{0:D4}.wav" -f $script:iPiece))
  }

  function kokoroChunks([string] $sText) {
    # LONG UNBROKEN TEXT IS WHAT MAKES KOKORO SLOW. On 25 Sep 2026 a web
    # address spelled out as words -- eighty characters with no full stop --
    # took 71 seconds for 8 seconds of speech, nine times real time, while an
    # ordinary sentence ran at two. The model's cost climbs with the length of
    # what it is handed at once. So the text is cut at sentence ends and, when
    # a sentence is still long, at commas, into pieces of about 120 characters,
    # spoken one after another and joined.
    $lsOut = New-Object System.Collections.Generic.List[string]
    $lsSentences = [regex]::Split($sText, "(?<=[.!?])\s+")
    foreach ($sSentence in $lsSentences) {
      $sSentence = $sSentence.Trim()
      if ($sSentence -eq "") { continue }
      if ($sSentence.Length -le 120) { $lsOut.Add($sSentence); continue }
      $sPending = ""
      foreach ($sPart in [regex]::Split($sSentence, "(?<=,)\s+")) {
        if ($sPending -ne "" -and ($sPending.Length + $sPart.Length) -gt 120) { $lsOut.Add($sPending.Trim()); $sPending = "" }
        $sPending = ($sPending + " " + $sPart).Trim()
      }
      if ($sPending -ne "") { $lsOut.Add($sPending) }
    }
    return $lsOut
  }

  function speakKokoro([string] $sText, [int] $iSpeaker, [double] $dScale, [string] $sFile, [string] $sLabel) {
    # sherpa-onnx writes a 24 kHz wave; every other piece is 22050 Hz mono, and
    # the join expects one format, so the piece is resampled in place. Each
    # chunk is spoken on its own and the chunks are joined into $sFile.
    #
    # THREADS: two. Measured on 25 Sep 2026: two threads gave 1.6 times real
    # time, every core gave 3 -- the model does not parallelise, and the extra
    # threads only fight each other.
    $sInv = [System.Globalization.CultureInfo]::InvariantCulture
    $lsParts = New-Object System.Collections.Generic.List[string]
    $iChunk = 0
    foreach ($sChunkIn in (kokoroChunks $sText)) {
      $iChunk = $iChunk + 1
      # STRAIGHT QUOTES BROKE THE ARGUMENT (8 October 2026): Windows PowerShell
      # does not escape a double quote inside an argument to a program, so
      # 'It says "Processing 3 of 9"' reached the engine as several arguments,
      # it refused, and the sentence was left out of the walk without a word.
      # Typographic quotes are spoken the same and cannot break the argument.
      $sChunk = typographicQuotes $sChunkIn
      $sRaw = $sFile + ".k" + $iChunk + ".wav"
      runVoice $sSherpa @(("--kokoro-model=" + $sKokoroModel),
                          ("--kokoro-voices=" + (Join-Path $sKokoroDir "voices.bin")),
                          ("--kokoro-tokens=" + (Join-Path $sKokoroDir "tokens.txt")),
                          ("--kokoro-data-dir=" + (Join-Path $sKokoroDir "espeak-ng-data")),
                          ("--kokoro-length-scale=" + [string]::Format($sInv, "{0:0.00}", $dScale)),
                          "--num-threads=2", ("--sid=" + $iSpeaker), ("--output-filename=" + $sRaw), $sChunk) $null $sLabel | Out-Null
      if (Test-Path -LiteralPath $sRaw) { $lsParts.Add($sRaw) }
      else {
        # A PIECE THAT MAKES NO AUDIO IS COUNTED, never skipped silently: the walk
        # is then not marked spoken, so the next build speaks it again.
        $script:iLostPieces = $script:iLostPieces + 1
        note ("  LOST: no audio for '" + $sChunk + "'")
      }
    }
    if ($lsParts.Count -eq 0) { return }
    if ($lsParts.Count -eq 1) {
      runVoice $sFfmpeg @("-y", "-loglevel", "error", "-i", $lsParts[0], "-ar", "22050", "-ac", "1", $sFile) $null "ffmpeg-resample" | Out-Null
    }
    else {
      $sList = $sFile + ".chunks.txt"
      Set-Content -LiteralPath $sList -Value ($lsParts | ForEach-Object { "file '" + $_.Replace("'", "'\''") + "'" }) -Encoding ASCII
      runVoice $sFfmpeg @("-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", $sList, "-ar", "22050", "-ac", "1", $sFile) $null "ffmpeg-chunks" | Out-Null
      try { Remove-Item -LiteralPath $sList -Force } catch { }
    }
    foreach ($sPart in $lsParts) { try { Remove-Item -LiteralPath $sPart -Force } catch { } }
  }

  function evenOut([string] $sFile, [double] $dGain) {
    # EVERY PIECE AT THE SAME LOUDNESS. Two engines, two speakers, two
    # settings: the narrator came out noticeably louder than the reader. Each
    # piece is brought to the same measured loudness before the join, and the
    # reader's pieces are then scaled by ReaderGain, 1.0 unless a series sets
    # it in [global].
    if (-not (Test-Path -LiteralPath $sFile)) { return }
    $sInv = [System.Globalization.CultureInfo]::InvariantCulture
    $sEven = $sFile + ".even.wav"
    $sFilter = "loudnorm=I=-16:TP=-1.5:LRA=11"
    if ($dGain -ne 1.0) { $sFilter = $sFilter + ",volume=" + [string]::Format($sInv, "{0:0.00}", $dGain) }
    $iEven = runVoice $sFfmpeg @("-y", "-loglevel", "error", "-i", $sFile, "-af", $sFilter, "-ar", "22050", "-ac", "1", $sEven) $null "ffmpeg-loudness"
    if ($iEven -ne 0 -or -not (Test-Path -LiteralPath $sEven)) { note ("  loudness NOT evened for " + [System.IO.Path]::GetFileName($sFile) + ", exit " + $iEven + "; the piece is used as spoken"); return }
    Move-Item -LiteralPath $sEven -Destination $sFile -Force
  }

  function speakNarrator([string] $sText) {
    if ($bLive) {
      $oSpeaker.SelectVoice($sSapiNarrator)
      $oSpeaker.Rate = $iSapiNarratorRate
      $oSpeaker.SetOutputToDefaultAudioDevice()
      $oSpeaker.Speak($sText)
      note ("live narrator: " + $sText)
      return
    }
    $sFile = pieceFile
    if ($bKokoro -and -not $bWindowsVoices) {
      speakKokoro $sText $iKokoroNarrator $dNarratorScale $sFile "kokoro"
    }
    elseif (-not $bWindowsVoices) {
      # Piper reads its text from standard input and writes one wave file.
      # The narrator keeps piper's own variation, which is what makes a voice
      # sound like somebody rather than something, and a half-second between
      # sentences so a point lands before the next one starts.
      runVoice $sPiper @("-m", $sPiperVoice, "--length_scale", "$dNarratorScale",
                         "--sentence_silence", "0.5", "-f", $sFile) $sText "piper" | Out-Null
      # Lower the pitch without changing the length: play it slower by the pitch
      # ratio, then speed the tempo back up by the same ratio. The voice models
      # speak at 22050 Hz.
      if ($dNarratorPitch -ne 0 -and (Test-Path -LiteralPath $sFile)) {
        $dRatio = [Math]::Pow(2.0, $dNarratorPitch / 12.0)
        $sInv = [System.Globalization.CultureInfo]::InvariantCulture
        $sRate = [string]::Format($sInv, "{0:0}", 22050 * $dRatio)
        $sTempo = [string]::Format($sInv, "{0:0.0000}", 1.0 / $dRatio)
        $sLowered = $sFile + ".low.wav"
        runVoice $sFfmpeg @("-y", "-loglevel", "error", "-i", $sFile,
                            "-af", ("asetrate=" + $sRate + ",aresample=22050,atempo=" + $sTempo),
                            $sLowered) $null "ffmpeg-pitch" | Out-Null
        if (Test-Path -LiteralPath $sLowered) { Move-Item -LiteralPath $sLowered -Destination $sFile -Force }
      }
    }
    else {
      $oSpeaker.SelectVoice($sSapiNarrator)
      $oSpeaker.Rate = $iSapiNarratorRate
      $oSpeaker.SetOutputToWaveFile($sFile)
      $oSpeaker.Speak($sText)
      $oSpeaker.SetOutputToNull()
    }
    evenOut $sFile 1.0
    if (Test-Path -LiteralPath $sFile) { $script:lsPieces.Add($sFile) }
    else { note ("no audio made for: " + $sText) }
    note ("narrator: " + $sText)
  }

  # readerContext: which of the reader's voices a line belongs to. Returns
  # cursor, message, menu or key. A leading @cursor:, @message:, @menu: or
  # @key: decides outright and is removed from what is spoken.
  function readerContext([string] $sText, [ref] $sSpoken) {
    $sSpoken.Value = $sText
    if ($sText -match '^@(cursor|message|menu|key):\s*(.*)$') {
      $sSpoken.Value = $Matches[2]
      return $Matches[1]
    }
    $sT = $sText.Trim()
    if ($sT.Length -eq 1) { return "key" }
    if ($sT -match '^(To |Press |Type in|Use the |Contains text)') { return "message" }
    if ($sT -match '^(Leaving menus|Menu bar)$') { return "message" }
    if ($sT -match '(dialog|sub menu|menu bar|context menu)\s*$') { return "menu" }
    if ($sT -match ',\s*(Control|Alt|Shift|F\d{1,2}|Insert)[^,]*,\s*[A-Za-z]\s*$') { return "menu" }
    if ($sT -match ',\s*[A-Za-z]\s*$' -and $sT -notmatch '\d+ of \d+') { return "menu" }
    if ($sT -match '^(DbDo ready|Marked|Unmarked|Copied|Saved|Filtered|Sorted|Row copied|Key Describer|No )') { return "message" }
    if ($sT -match '^[a-z_]+:\s') { return "message" }
    return "cursor"
  }

  # shiftPitch: raise or lower a piece by semitones without changing its
  # length -- the same asetrate-then-atempo pair the narrator uses.
  function shiftPitch([string] $sFile, [double] $dSemitones) {
    if ($dSemitones -eq 0 -or -not (Test-Path -LiteralPath $sFile)) { return }
    $dRatio = [Math]::Pow(2.0, $dSemitones / 12.0)
    $sInv = [System.Globalization.CultureInfo]::InvariantCulture
    $sRate = [string]::Format($sInv, "{0:0}", 22050 * $dRatio)
    $sTempo = [string]::Format($sInv, "{0:0.0000}", 1.0 / $dRatio)
    $sShifted = $sFile + ".shift.wav"
    runVoice $sFfmpeg @("-y", "-loglevel", "error", "-i", $sFile,
                        "-af", ("asetrate=" + $sRate + ",aresample=22050,atempo=" + $sTempo),
                        $sShifted) $null "ffmpeg-pitch" | Out-Null
    if (Test-Path -LiteralPath $sShifted) { Move-Item -LiteralPath $sShifted -Destination $sFile -Force }
  }

  function speakReader([string] $sTextIn) {
    $sText = ""
    $sContext = readerContext $sTextIn ([ref] $sText)
    $dShift = 0
    switch ($sContext) {
      "message" { $dShift = $dReaderPitchMessage }
      "menu"    { $dShift = $dReaderPitchMenu }
      "key"     { $dShift = $dReaderPitchKeyboard }
    }
    if ($bLive) {
      $oJaws.SayString($sText, $true) | Out-Null
      Start-Sleep -Milliseconds ([Math]::Max(400, $sText.Length * 38))
      note ("live JAWS: " + $sText)
      return
    }
    $sFile = pieceFile
    # THE READER SPEAKS THROUGH PIPER EVEN WHEN KOKORO IS HERE (25 Sep 2026).
    # Half the lines in a walk are the reader's, and piper speaks a line in a
    # second where Kokoro takes twenty; piper's john, flattened, is also what a
    # screen reader sounds like. Kokoro's naturalness goes where it is heard,
    # the narrator. ReaderOnKokoro=1 in [global] puts the reader on Kokoro too, as speaker KokoroReader
    # (corrected 15 November 2026: this line named KokoroReader, which picks the speaker, not the engine).
    # scripts\auditionVoices renders candidate readers side by side, to choose one by ear.
    $bSpoken = $false
    if ($sReaderEngine -eq "phonon" -and $sPtts -ne "" -and -not $bWindowsVoices) {
      # PHONON RUSSELL (22 November 2026). ptts writes its own sample rate at its own pace; ffmpeg brings it to the
      # walk's 22050 mono and speeds it by PhononTempo, so the pitch shift and loudness below treat it like any piece.
      # Straight quotes become curly ones, as for Kokoro, so a quote never splits the argument.
      $sRaw = $sFile + ".ptts.wav"
      runVoice $sPtts @("--lang", "en", "--voice", $sPhononReader, (typographicQuotes $sText), "-o", $sRaw) $null "ptts-sr" | Out-Null
      if (Test-Path -LiteralPath $sRaw) {
        $sInvTempo = [System.Globalization.CultureInfo]::InvariantCulture
        runVoice $sFfmpeg @("-y", "-loglevel", "error", "-i", $sRaw, "-af", ("atempo=" + [string]::Format($sInvTempo, "{0:0.00}", $dPhononTempo)),
                            "-ar", "22050", "-ac", "1", $sFile) $null "ffmpeg-ptts" | Out-Null
        try { Remove-Item -LiteralPath $sRaw -Force } catch { }
      }
      $bSpoken = (Test-Path -LiteralPath $sFile)
      if (-not $bSpoken) { note ("  Phonon gave no audio for this line, so piper's john reads it: " + $sText) }
    }
    if ($bSpoken) { }
    elseif ($bKokoro -and $bKokoroForReader -and -not $bWindowsVoices) {
      speakKokoro $sText $iKokoroReader $dReaderScale $sFile "kokoro-sr"
    }
    elseif (-not $bWindowsVoices) {
      # SR SPEAKS THROUGH THE SAME NEURAL ENGINE, faster and in another voice.
      #
      # eSpeak was the wrong choice and the research says why: NVDA's default on
      # Windows 10 and 11 is Windows OneCore -- "responsive, natural-sounding" --
      # and eSpeak is the default only on Windows 8.1 and earlier. Meanwhile the
      # Sonata add-on gives NVDA piper voices, so a piper voice IS a contemporary
      # screen reader voice rather than a stand-in for one.
      #
      # It stays distinguishable by speaker and speed, not by sounding broken.
      if ($sReaderVoice -ne "") {
        # NEUTRAL BY SETTING, NOT BY QUALITY.
        #
        # noise_scale is how much the voice varies in tone, noise_w how much it
        # varies in timing. Piper's defaults -- 0.667 and 0.8 -- are what make a
        # narrator sound alive. Lowering both flattens the delivery into the
        # even, unhurried sameness of a screen reader, using the same
        # high-quality model, so SR is clear AND neutral rather than clear OR
        # neutral.
        #
        # sentence_silence is cut to a fifth of a second: a screen reader does
        # not pause to let a sentence land.
        runVoice $sPiper @("-m", $sReaderVoice, "--length_scale", "$dReaderScale",
                           "--noise_scale", "$dReaderNoise", "--noise_w", "$dReaderNoise",
                           "--sentence_silence", "0.2", "-f", $sFile) $sText "piper-sr" | Out-Null
      }
      else {
        runVoice $sEspeak @("-v", "en-us", "-s", "$iEspeakRate", "-w", $sFile, $sText) $null "espeak" | Out-Null
      }
    }
    else {
      $oSpeaker.SelectVoice($sSapiReader)
      $oSpeaker.Rate = $iSapiReaderRate
      $oSpeaker.SetOutputToWaveFile($sFile)
      $oSpeaker.Speak($sText)
      $oSpeaker.SetOutputToNull()
    }
    shiftPitch $sFile $dShift
    evenOut $sFile $dReaderGain
    if (Test-Path -LiteralPath $sFile) { $script:lsPieces.Add($sFile) }
    else { note ("no audio made for: " + $sText) }
    note ("reader (" + $sContext + "): " + $sText)
  }

  function gap([double] $dSeconds) {
    if ($bLive) { Start-Sleep -Milliseconds ([int]($dSeconds * 1000)); return }
    $sFile = pieceFile
    runVoice $sFfmpeg @("-y", "-loglevel", "error", "-f", "lavfi", "-i", "anullsrc=r=22050:cl=mono",
                        "-t", "$dSeconds", $sFile) $null "ffmpeg" | Out-Null
    if (Test-Path -LiteralPath $sFile) { $script:lsPieces.Add($sFile) }
  }

  $lsSections = readScript $sScript
  $dAbout = $lsSections | Where-Object { $_["_name"] -eq "about" } | Select-Object -First 1
  # [global] first, so everything spoken below runs under it.
  applyGlobal ($lsSections | Where-Object { $_["_name"] -eq "global" } | Select-Object -First 1)
  $lsSteps = @($lsSections | Where-Object { $_["_name"] -eq "step" })
  if ($lsSteps.Count -eq 0) { say ($sStem + " holds 0 steps."); return $false }
  note ($sStem + ": steps " + $lsSteps.Count)
  say ("Creating " + (audioName $sScript) + ", " + $lsSteps.Count + " steps. A few minutes.")
  note ("loudness: every piece to loudnorm I=-16 TP=-1.5 LRA=11; reader gain " + $dReaderGain.ToString([System.Globalization.CultureInfo]::InvariantCulture))

  # A BEAT BEFORE ANYTHING IS SAID.
  #
  # The screen reader is usually still announcing that a program has opened when
  # the audio starts, so the first sentence lands underneath it and is lost.
  # Two seconds of nothing costs nothing and saves the opening line.
  gap $dLeadIn
  # The opening: what this is, in one sentence, with no names and no apology.
  # The voices are named once because they are somebody's work and public
  # domain -- and never again.
  # NO FIXED OPENING. It used to say which voices these are at the top of every
  # walkthrough -- fourteen times the same sentence. The introductions belong to
  # the first script only, where they are written as its first step.
  if ($dAbout -and $dAbout.ContainsKey("Title")) { speakNarrator $dAbout["Title"][0]; gap 0.35 }
  # SETUP IS WRITTEN, NOT SPOKEN. It used to be read aloud after the title, which
  # put three narrator sentences -- title, setup, first step -- before the screen
  # reader said anything. The listener hears the reader within one sentence now,
  # and the starting state is in the transcript for anybody who wants it.

  $iStepAt = 0
  $dtWalkStart = Get-Date
  $bSaidBusy = $false
  foreach ($dStep in $lsSteps) {
    $iStepAt = $iStepAt + 1
    if ($iStepAt -gt 1 -and (($iStepAt - 1) % 4) -eq 0) {
      # THE PROGRESS LINE CARRIES THE CLOCK, so a slow run is seen to be slow
      # and not taken for a hang: on 6 October 2026 four builds spoke at once
      # and each step took twenty seconds instead of five.
      $tsSoFar = (Get-Date) - $dtWalkStart
      $dPerStep = $tsSoFar.TotalSeconds / [Math]::Max(1, $iStepAt - 1)
      $iLeft = [int][Math]::Round($dPerStep * ($lsSteps.Count - $iStepAt + 1))
      say ("  step " + $iStepAt + " of " + $lsSteps.Count + ", " + (minutesText ([int]$tsSoFar.TotalSeconds)) + " elapsed, about " + (minutesText $iLeft) + " to go")
      if ($dPerStep -gt 12 -and -not $bSaidBusy) { say "  Slower than usual: the computer is busy, perhaps with another build speaking its tutorials."; $bSaidBusy = $true }
    }
    # Pause= is the one piece of timing a script can set for itself: seconds of
    # silence before the step is spoken. SSML calls this <break time="2s"/>; our
    # key is the same idea with the angle brackets left off. Everything else --
    # which voice, how fast, how flat -- stays in this script, because it is the
    # same for every passage and belongs in one place rather than in nine files.
    if ($dStep.ContainsKey("Pause")) {
      $dWait = 0.0
      if ([double]::TryParse($dStep["Pause"][0], [ref] $dWait)) { gap $dWait }
    }
    if ($dStep.ContainsKey("Say")) { speakNarrator $dStep["Say"][0]; gap 0.3 }
    if ($dStep.ContainsKey("Key")) { speakNarrator ("Press " + $dStep["Key"][0]); gap 0.35 }
    if ($dStep.ContainsKey("Hear")) {
      foreach ($sHeard in $dStep["Hear"]) { speakReader $sHeard }
      gap 0.4
    }
  }
  speakNarrator "End of the walk."
  if ($dAbout -and $dAbout.ContainsKey("Homework")) {
    gap 0.35
    speakNarrator ("Something to try. " + $dAbout["Homework"][0])
  }

  if ($bLive) { say ($sStem + " was spoken live. No file was written."); return $true }

  note ("pieces: " + $script:lsPieces.Count)
  note ("joining the pieces into " + [System.IO.Path]::GetFileName($sOut) + " with ffmpeg")
  $sList = Join-Path $sWork "pieces.txt"
  $lsLines = $script:lsPieces | ForEach-Object { "file '" + $_.Replace("'", "'\''") + "'" }
  Set-Content -LiteralPath $sList -Value $lsLines -Encoding ASCII
  runVoice $sFfmpeg @("-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", $sList,
                      "-ar", "22050", "-ac", "1", "-codec:a", "libmp3lame", "-q:a", "4", $sOut) $null "ffmpeg" | Out-Null
  $iExit = $LASTEXITCODE
  note ("ffmpeg exit code: " + $iExit)
  try { Remove-Item -LiteralPath $sWork -Recurse -Force } catch { note ("could not clear " + $sWork) }
  if ($iExit -ne 0 -or -not (Test-Path -LiteralPath $sOut)) { say ($sStem + " could not be joined."); return $false }
  $dTook = ((Get-Date) - $dtStarted).TotalSeconds
  $sTook = $(if ($dTook -lt 90) { ([int]$dTook).ToString() + " seconds" } else { ([int][Math]::Round($dTook / 60.0)).ToString() + " minutes" })
  if ($script:iLostPieces -gt 0) {
    # Not marked spoken, and its audio removed, so the next build speaks it again
    # rather than keeping a walk with sentences missing.
    say ([System.IO.Path]::GetFileName($sOut) + ": " + $script:iLostPieces + " piece" + $(if ($script:iLostPieces -eq 1) { "" } else { "s" }) + " could not be spoken, so it will be spoken again next build; the log names " + $(if ($script:iLostPieces -eq 1) { "it" } else { "them" }) + ".")
    try { Remove-Item -LiteralPath $sOut -Force } catch { }
    return $false
  }
  say ("Created " + [System.IO.Path]::GetFileName($sOut) + " in " + $sTook + ".")
  markSpoken $sScript $sOut
  return $true
}

# THE SCRIPTS ARE CHECKED BEFORE ANYTHING IS SPOKEN (25 Sep 2026). checkTutorial
# reads every script against the format and the reader's grammar -- a key with
# no reader line and no named silence, "Alt+T" where the reader says the words,
# a screen reader named, a file name written rather than said. Speaking a
# script with a problem in it wastes the minutes and publishes the mistake, so
# nothing is spoken while it reports one. -docs and -live skip this.
if (-not $bDocsOnly -and -not $bLive) {
  $sCheck = Join-Path $sTool "checkTutorial.py"
  $sPyForCheck = ""
  foreach ($sTry in @("python.exe", "py.exe")) {
    $oFound = Get-Command $sTry -ErrorAction SilentlyContinue
    if ($oFound -and $sPyForCheck -eq "") { $sPyForCheck = $oFound.Source }
  }
  if ((Test-Path -LiteralPath $sCheck) -and $sPyForCheck -ne "") {
    $iCheck = runVoice $sPyForCheck @($sCheck) $null "checkTutorial"
    note ("checkTutorial exit code: " + $iCheck)
    if ($iCheck -ne 0) {
      say "The tutorial scripts have problems; see above and the tutorials-check log. Nothing was spoken."
      exit 1
    }
  }
}

# NO VOICES AND NOT ALLOWED TO FETCH THEM: say where they come from, and stop.
if (-not $bSapi -and -not $bLive -and -not $bDocsOnly) {
  $bHaveVoice = ($bKokoro) -or ($sPiper -ne "" -and $sPiperVoice -ne "")
  if (-not $bHaveVoice) {
    say "No voices in $sTools. Run build: the kit's build fetches them, once, for every app."
    note "stopping: no voices and -fetch not given"
    exit 1
  }
}

# ---- step 3 of 4: speak them ----

# A TUTORIAL WHOSE .mp3 IS ALREADY HERE IS NOT SPOKEN AGAIN. Speaking is the slow
# part, and the only reliable signal that one needs redoing is that its audio is
# gone. Delete a Tutorial_NN_*.mp3 to have it spoken again; -live and a single
# script named on the command line always speak.
$iDone = 0
$iKept = 0
# ONE BUILD SPEAKS AT A TIME, MACHINE-WIDE. Kokoro takes the whole processor;
# two builds speaking together each crawl and both look hung. A named mutex
# serializes them, and the one that waits says so, and for how long.
$oMutex = $null
# WHO IS SPEAKING, AND HOW FAR (8 October 2026): four builds started within three
# minutes, and three waited up to 108 minutes hearing only "Another Homer build
# is speaking". The build holding the lock now writes its project and walk to a
# status file in the temporary folder, and a waiting build says what it read.
$sSpeakingFile = Join-Path ([System.IO.Path]::GetTempPath()) "HomerTutorialsSpeaking.txt"
$sThisProject = Split-Path -Leaf (Split-Path -Parent $sTool)
function speakingStatus([string] $sWhat) {
  try { [System.IO.File]::WriteAllText($sSpeakingFile, $sThisProject + " is speaking " + $sWhat + ", since " + (Get-Date -Format "h:mm")) } catch { }
}
function speakingNow() {
  try { if (Test-Path -LiteralPath $sSpeakingFile) { return ([System.IO.File]::ReadAllText($sSpeakingFile)).Trim() } } catch { }
  return ""
}
# WAIT ONLY TO SPEAK (9 October 2026): the lock was taken before asking whether anything needed speaking, so a build
# whose ten walks were all spoken and current waited 34 minutes behind another project's voices (HomerView behind
# HomerScribe), and its acceptance check timed out. The same test the loop below uses decides first; with nothing to
# speak, the lock is not taken at all.
$iToSpeak = @($lsScripts | Where-Object { $bLive -or $sOnly -ne "" -or -not (spokenCurrent $_ (Join-Path $sAudioDir (audioName $_))) }).Count
note ("walks needing speech: " + $iToSpeak + " of " + $lsScripts.Count)
# FIRST COME, FIRST SERVED (15 October 2026). A mutex is not handed to the build that has waited longest: whichever
# waiting build happened to check first took it. HomerScribe began waiting at 11:20 and spoke at 14:17, after eight
# builds that arrived later -- 177 minutes of waiting for 32 minutes of speaking. Each waiting build now writes a
# ticket named for the moment it arrived and its process number; only the build whose ticket is oldest waits on the
# lock, and the others sleep a minute at a time, so the lock goes to the builds in the order they came. A ticket
# whose process has ended is removed, so a build that stopped while waiting cannot hold up the line.
$sQueueDir = Join-Path ([System.IO.Path]::GetTempPath()) "HomerTutorialsQueue"
$sTicket = ""
function buildsAhead() {
  $iAhead = 0
  foreach ($oTicket in @(Get-ChildItem -LiteralPath $sQueueDir -Filter "*.txt" -ErrorAction SilentlyContinue | Sort-Object Name)) {
    if ($oTicket.FullName -eq $sTicket) { break }
    $sOwner = ($oTicket.BaseName -split "-")[-1]
    if (-not (Get-Process -Id $sOwner -ErrorAction SilentlyContinue)) {
      try { Remove-Item -LiteralPath $oTicket.FullName -Force; note ("removed a queue ticket left by a build that has ended: " + $oTicket.Name) } catch { }
      continue
    }
    $iAhead = $iAhead + 1
  }
  return $iAhead
}
function aheadWords([int] $iAhead) {
  if ($iAhead -eq 0) { return "" }
  return "; " + $iAhead + $(if ($iAhead -eq 1) { " build" } else { " builds" }) + " waiting ahead of this one"
}
if ($iToSpeak -gt 0) { try {
  # The two-argument constructor: New-Object cannot bind an out parameter.
  $oMutex = New-Object System.Threading.Mutex($false, "Global\HomerTutorialsSpeaking")
  try {
    New-Item -ItemType Directory -Force -Path $sQueueDir | Out-Null
    $sTicket = Join-Path $sQueueDir ((Get-Date -Format "yyyyMMddHHmmssfff") + "-" + $PID + ".txt")
    [System.IO.File]::WriteAllText($sTicket, $sThisProject)
    note ("queue ticket " + $sTicket)
  } catch { note ("no queue ticket, so this build waits on the lock alone: " + $_); $sTicket = "" }
  $iWaited = 0
  while ($true) {
    $iAhead = $(if ($sTicket) { buildsAhead } else { 0 })
    if ($iAhead -eq 0) {
      $bGot = $false
      try { $bGot = $oMutex.WaitOne(60000) }
      catch {
        # PowerShell may wrap the .NET exception, so the exception and the one inside it are both tested.
        if ($_.Exception -is [System.Threading.AbandonedMutexException] -or $_.Exception.InnerException -is [System.Threading.AbandonedMutexException]) {
          $bGot = $true; note "the lock was left by a build that ended while speaking; taken"
        } else { throw }
      }
      if ($bGot) { break }
    } else {
      Start-Sleep -Seconds 60
    }
    $iWaited = $iWaited + 1
    # STOP WAITING WHEN NOTHING IS LEFT TO SPEAK (2 November 2026, kit 1.103.0). DbDo's 11:41 cycle waited more than three
    # hours, first behind DbDo's own 10:34 cycle speaking the same walks into the same folder, then behind EdSharp, though
    # by 12:57 every walk it needed was spoken and current. Every five minutes the walks are tested again -- the test also
    # restores a walk from the tutorial cache -- and with nothing left to speak, the build leaves the line.
    if ($iWaited % 5 -eq 0) {
      $iStill = @($lsScripts | Where-Object { $bLive -or $sOnly -ne "" -or -not (spokenCurrent $_ (Join-Path $sAudioDir (audioName $_))) }).Count
      if ($iStill -eq 0) {
        say ("While this build waited, every walk became spoken and current, by another build or from the tutorial cache, so it stops waiting after " + $iWaited + " minutes and speaks nothing.")
        try { $oMutex.Dispose() } catch { }
        $oMutex = $null
        break
      }
    }
    $sNow = speakingNow
    if ($iWaited -eq 1) { say ("Another Homer build is speaking its tutorials" + $(if ($sNow) { ": " + $sNow } else { "" }) + (aheadWords $iAhead) + ". Waiting, so neither crawls; builds speak in the order they arrived.") }
    else { say ("  still waiting, " + $iWaited + " minutes" + $(if ($sNow) { "; " + $sNow } else { "" }) + (aheadWords $iAhead)) }
  }
  if ($sTicket) { try { Remove-Item -LiteralPath $sTicket -Force } catch { } }
  if ($iWaited -gt 0 -and $oMutex -ne $null) { say ("Its turn has come after " + $iWaited + $(if ($iWaited -eq 1) { " minute" } else { " minutes" }) + "; speaking now.") }
} catch { note ("tutorial mutex not available: " + $_); $oMutex = $null; if ($sTicket) { try { Remove-Item -LiteralPath $sTicket -Force } catch { } } } } else { note "every walk is already spoken and current, so no wait for the voices" }
retireOldAudio
$iWalk = 0
foreach ($sScript in $lsScripts) {
  $iWalk = $iWalk + 1
  speakingStatus ("walk " + $iWalk + " of " + $lsScripts.Count)
  $sHave = Join-Path $sAudioDir (audioName $sScript)
  # KEPT ONLY WHEN CURRENT: audio older than its walk is spoken again. The
  # earlier test kept any file that existed, so a changed walk kept its old
  # voice until someone deleted the folder (5 October 2026).
  if (-not $bLive -and $sOnly -eq "" -and (spokenCurrent $sScript $sHave)) {
    note ("kept " + $sHave + ", already spoken and current")
    $iKept = $iKept + 1
    $iDone = $iDone + 1
    continue
  }
  if (buildOne $sScript) { $iDone = $iDone + 1 }
}
try { if (Test-Path -LiteralPath $sSpeakingFile) { Remove-Item -LiteralPath $sSpeakingFile -Force } } catch { }
if ($oMutex -ne $null) { try { $oMutex.ReleaseMutex() } catch { } ; try { $oMutex.Dispose() } catch { } }
if ($iKept -gt 0) { say ("Kept " + $iKept + " tutorial" + $(if ($iKept -eq 1) { "" } else { "s" }) + " already spoken.") }
if ($oSpeaker -ne $null) { try { $oSpeaker.Dispose() } catch { } }

# ---- step 4 of 5: the playlist ----
#
# Tutorials.m3u, beside the .mp3 files in help\tutorials: a plain playlist in
# tutorial order, for any player that reads one -- the Homer Player in FileDir
# opens it as one track per tutorial, named for the tutorial. No Tutorials.mkv
# any more: see the note at the top.

# HOW LONG EACH WALK RUNS is read from the file with ffprobe, which comes with
# ffmpeg. The playlist carries it, the log names it, and a walk over the five
# minutes the guideline allows is said aloud, so the author hears which walk
# to cut before anyone else does (6 October 2026).
function audioSeconds([string] $sMp3) {
  try {
    $sProbe = Join-Path (Split-Path -Parent $sFfmpeg) "ffprobe.exe"
    if (-not (Test-Path -LiteralPath $sProbe)) { $oFound = Get-Command ffprobe.exe -ErrorAction SilentlyContinue; if ($oFound) { $sProbe = $oFound.Source } else { return -1 } }
    $sOut = & $sProbe -v error -show_entries format=duration -of default=noprint_wrappers=1:nokey=1 $sMp3 2>$null
    $d = 0.0
    if ([double]::TryParse(("" + $sOut).Trim(), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref] $d)) { return [int][Math]::Round($d) }
  } catch { }
  return -1
}

function writePlaylist() {
  $lsM3u = @("#EXTM3U")
  $iListed = 0
  $iTotal = 0
  $lsLong = @()
  $lsShort = @()
  foreach ($sScript in $lsScripts) {
    $sStem = [System.IO.Path]::GetFileNameWithoutExtension($sScript)
    $sMp3 = Join-Path $sAudioDir (audioName $sScript)
    if (-not (Test-Path -LiteralPath $sMp3)) { continue }
    $sTitle = $sStem
    # THE WALK'S OWN TITLE, FROM [about] (29 November 2026). The first Title line won, and an overview walk opens with a
    # [feed] section whose Title names the whole feed, so DbDo's playlist called walk 0 "DbDo Walkthroughs".
    $sSection = ""
    foreach ($sLine in (Get-Content -LiteralPath $sScript -Encoding UTF8)) {
      if ($sLine -match "^\s*\[(.+?)\]\s*$") { $sSection = $matches[1].ToLower(); continue }
      if ($sSection -eq "about" -and $sLine -match "^\s*Title\s*=\s*(.+?)\s*$") { $sTitle = $matches[1]; break }
    }
    $iSeconds = audioSeconds $sMp3
    if ($iSeconds -ge 0) { $iTotal = $iTotal + $iSeconds }
    note ("  " + (audioName $sScript) + " runs " + (minutesText $iSeconds))
    if ($iSeconds -gt 300) { $lsLong += ((audioName $sScript) + " at " + (minutesText $iSeconds)) }
    # PARTS 01 TO 10 WANT THREE TO FIVE MINUTES; 00 and 11 may be short.
    if ($iSeconds -ge 0 -and $iSeconds -lt 180 -and $sStem -match "^Tutorial_(0[1-9]|10)_") { $lsShort += ((audioName $sScript) + " at " + (minutesText $iSeconds)) }
    $lsM3u += ("#EXTINF:" + $(if ($iSeconds -ge 0) { $iSeconds } else { -1 }) + "," + $sTitle)
    $lsM3u += (audioName $sScript)
    $iListed = $iListed + 1
  }
  if ($iListed -eq 0) { say "No audio to list."; return $false }
  $sM3u = Join-Path $sAudioDir "Tutorials.m3u"
  [System.IO.File]::WriteAllLines($sM3u, $lsM3u, (New-Object System.Text.UTF8Encoding($false)))
  say ("Wrote Tutorials.m3u naming " + $iListed + " tutorial" + $(if ($iListed -eq 1) { "" } else { "s" }) + ", " + (minutesText $iTotal) + " in all.")
  foreach ($s in $lsLong) { say ("  Over five minutes: " + $s + ". The guideline says cut what an earlier walk taught, or split it.") }
  foreach ($s in $lsShort) { say ("  Under three minutes: " + $s + ". The guideline wants three to five for parts 01 to 10; give it more substance, not padding.") }
  return $true
}

if (-not $bLive -and $iDone -gt 0) { writePlaylist | Out-Null }

# ---- step 5 of 5: the feed, now that the audio exists ----

if (-not $bLive -and $iDone -gt 0) {
  say "Writing the feed ..."
  runMake | Out-Null
}

say ("" + $iDone + " of " + $lsScripts.Count + " tutorials built.")
if ($iDone -lt $lsScripts.Count) { exit 1 }
exit 0
