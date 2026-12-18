#!/usr/bin/env python3
r"""check.py -- gather evidence about a Homer app, without looking at it.

WHAT THIS IS FOR
================

A sighted developer checks by looking: skim the diff, glance at the window,
notice that a control is in the wrong place. A blind developer checks by
instrumenting. In AI-assisted development that is not an accommodation, it is
sound engineering, because nobody can eyeball generated code fast enough to
trust it.

This script is the instrument. It runs every check that can be made to answer
yes or no, records the command and the exit code for each, and writes an
evidence report saying three things:

    what was verified        a check ran and passed, and here is the command
    what was not checked     a check was skipped, and here is why
    what remains uncertain   the things no script can settle

The last list is the honest part. A report that claims everything is fine is
worth nothing; a report that says what it did not look at is worth a great deal.

USAGE

    check                    check the app in this folder
    check --path C:\JobDo    check another one
    check --build            build it first, and count that as evidence
    check --quiet            the report only, no console summary

WHAT IT CHECKS

  documents   the standard set, each with its .htm
  encoding    UTF-8 with a BOM and CRLF, except .cmd and .bat
  empty       no zero-byte file, because absence is more honest than emptiness
  version     version.txt present and agreeing with the installer script
  publish     RepoFiles.txt present and .gitignore generated from it
  logging     the program opens a log at startup
  mainthread  a WinForms program's Main carries [STAThread], with nothing between
  shipped     every program the installer runs is one it installs
  naming      no accessible name set to a caption a screen reader already reads
  keys        no Alt+Control binding, no letter claimed twice in one dialog
  build       the build script runs and returns zero            (--build)
  smoke       the program starts, answers --help, and exits zero (--build)
  accept      every check in accept.inix, run with its expected exit code

ACCEPTANCE CRITERIA belong to the app, not to this script. Put them in
accept.inix beside the source, one section each:

    [check]
    Name   = the help text names every switch
    Run    = JobDo.exe --help
    Expect = 0
    Wants  = --source

Run is a command, Expect its exit code, and Wants an optional string its output
must contain. That is the whole language, on purpose: a criterion nobody can
read is a criterion nobody writes.

The report goes in the project's logs folder as <App>-evidence-<stamp>.md,
and the detailed log beside it as <App>-check-<stamp>.log. Run it in the
project folder or in its scripts folder; both mean the project.
"""

import argparse
import datetime
import fnmatch
import glob
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback

# THE KIT'S kind.py, NOT AN APP'S COPY (1.65.5). Several apps' builds refreshed check.py from the kit but not
# kind.py, which it imports, so their checks ran against an old kind.py and quietly skipped the layout and
# installer findings ("kind.py has no standard folders", 9 October 2026). When the kit is on this computer, its
# scripts folder comes first; an app's own copy is used only when there is no kit.
# The development kit first (13 October 2026): beside or above the project, then C:\HomerDev; the HomerDev variable,
# which names the installed kit and lags it, last.
_lsKitPlaces = []
_sUp = os.getcwd()
while True:
    _lsKitPlaces.append(os.path.join(_sUp, "HomerDev", "scripts"))
    if os.path.basename(_sUp).lower() == "homerdev": _lsKitPlaces.append(os.path.join(_sUp, "scripts"))
    if os.path.dirname(_sUp) == _sUp: break
    _sUp = os.path.dirname(_sUp)
_lsKitPlaces += [r"C:\HomerDev\scripts", os.path.join(os.environ.get("HomerDev", ""), "scripts")]
for _sKitScripts in _lsKitPlaces:
    if _sKitScripts.strip("\\/") and os.path.isfile(os.path.join(_sKitScripts, "kind.py")) \
            and os.path.abspath(_sKitScripts) != os.path.dirname(os.path.abspath(__file__)):
        sys.path.insert(0, os.path.abspath(_sKitScripts))
        break

# The standard document set. ReadMe and License sit at the top of the project;
# everything else lives in help, which is where the Homer layout puts documents.
lsDocumentsTop = ["License", "ReadMe"]
# THE DEFAULT DOCUMENT SET (22 Aug 2026): ReadMe and License at the top; the
# app's own guide, Developer, History and Hotkeys in help. Tutorials only when
# the app has tutorial scripts. Announce and FAQ are welcome, never required:
# a check that demanded FAQ refused a release on 25 Sep 2026.
lsDocumentsHelp = ["Developer", "History", "Hotkeys"]
lsSkipFolders = [".git", ".venv", "__pycache__", "build", "dist", "notes", "venv"]
lsGeneratedFiles = ["version.py", "version.cs"]   # written by every build
lsTextExtensions = (".cs", ".py", ".ps1", ".md", ".htm", ".inix", ".txt", ".iss", ".cmd", ".bat")

sScriptDir = os.path.dirname(os.path.abspath(__file__))



def gitCarriedFiles(sProject):
    """The files git tracks or would add in a project, as whole paths, from git ls-files; [] when there is no repository
    or git cannot be run, and the caller then reads the whole tree."""
    if not os.path.isdir(os.path.join(sProject, ".git")): return []
    try:
        oRun = subprocess.run(["git", "-C", sProject, "ls-files", "-z", "--cached", "--others", "--exclude-standard"],
                              capture_output=True, timeout=300)
    except Exception as oError:
        logLine("git ls-files could not run: %s" % oError)
        return []
    logLine("git ls-files: exit %d, %d bytes" % (oRun.returncode, len(oRun.stdout)))
    if oRun.returncode != 0: return []
    lsFiles = sorted({s for s in oRun.stdout.decode("utf-8", "replace").split("\0") if s})
    return [os.path.join(sProject, s.replace("/", os.sep)) for s in lsFiles]


def projectRoot(sStart):
    """The project is the current folder, or its parent when the current
    folder is the project's scripts or exec folder. One rule for every tool;
    on 25 Sep 2026 this check, run from scripts, judged the scripts folder."""
    if os.path.basename(sStart).lower() in ("scripts", "exec", "tools"):
        sParent = os.path.dirname(sStart)
        if (os.path.isfile(os.path.join(sParent, "version.txt")) or os.path.isfile(os.path.join(sParent, "RepoFiles.txt"))
                or glob.glob(os.path.join(sParent, "*_setup.iss"))):
            return sParent
    return sStart


def loadKind():
    """The kit's kind.py (1.45.0): beside this script, or in the kit's scripts
    folder wherever the kit is (1.46.0): the HomerDev variable, then a folder
    named HomerDev above or beside where this runs, at any depth, then one at
    the top of any fixed drive. Without it the project is taken to be an app,
    as every script assumed before there were four kinds."""
    lsDirs = [os.path.dirname(os.path.abspath(__file__)), os.path.join(os.environ.get("HomerDev", ""), "scripts")]
    for sStart in (os.getcwd(), os.path.dirname(os.path.abspath(__file__))):
        sDir = os.path.abspath(sStart)
        while True:
            lsDirs.append(os.path.join(sDir, "scripts"))
            lsDirs.append(os.path.join(sDir, "HomerDev", "scripts"))
            sUp = os.path.dirname(sDir)
            if sUp == sDir: break
            sDir = sUp
    if os.name == "nt":
        import ctypes
        lsDirs += [sLetter + ":\\HomerDev\\scripts" for sLetter in "CDEFGHIJKLMNOPQRSTUVWXYZ"
                   if ctypes.windll.kernel32.GetDriveTypeW(sLetter + ":\\") == 3]
    # THE KIT BEFORE ANY COPY (9 October 2026). This list began with the folder beside this script, which in an app is
    # the app's own scripts folder; when an app's build refreshed check.py but not kind.py, that stale copy was found
    # first, put at the front of the path and imported, so the check crashed on a kind function it lacked (HomerScribe,
    # EdSharp and FileDir, 9 October). Folders named HomerDev\scripts, and the HomerDev variable's, now come first; a
    # copy beside this script or in the project serves only when no kit is found.
    # THE NEWEST KIT'S KIND.PY (1.93.4). The HomerDev variable's folder came first, and it names the installed kit in
    # Program Files, 1.77.6, whose kind.findKit took any folder with exec\\CSharp\\Lbc.cs for the kit; one was left at
    # the top of C:\\, so every app's check of 25 October was built "against the kit at C:\\" and could not find the
    # skills' scripts there, though C:\\HomerDev held 1.93.3. The folders are now ranked as the build scripts, tidy and
    # kind.findKit rank kits: a real kit (HomerDev.cs at the top of its scripts folder's parent) before any copy, then
    # the highest version.txt, then a folder named HomerDev, then a git repository.
    def kitRank(sDir):
        if not sDir: return (False, (), False, False)
        sParent = os.path.dirname(os.path.abspath(sDir))
        bKit = os.path.isfile(os.path.join(sParent, "HomerDev.cs"))
        try: tVersion = tuple(int(s) for s in re.findall(r"\d+", open(os.path.join(sParent, "version.txt"), encoding="utf-8-sig").read())[:3]) if bKit else ()
        except (OSError, ValueError): tVersion = ()
        return (bKit, tVersion, os.path.basename(sParent).lower() == "homerdev", os.path.isdir(os.path.join(sParent, ".git")))
    lsDirs = sorted(lsDirs, key=kitRank, reverse=True)
    for sDir in lsDirs:
        if sDir and os.path.isfile(os.path.join(sDir, "kind.py")):
            if sDir in sys.path: sys.path.remove(sDir)
            sys.path.insert(0, sDir)
            if "kind" in sys.modules and os.path.normcase(os.path.dirname(os.path.abspath(sys.modules["kind"].__file__))) != os.path.normcase(os.path.abspath(sDir)):
                del sys.modules["kind"]
            import kind
            return kind.projectKind
    return lambda sFolder: ("app", "kind.py was not found, so taken to be an app")


sRoot = projectRoot(os.getcwd())
sLogDir = os.path.join(sRoot, "logs")
os.makedirs(sLogDir, exist_ok=True)
sStamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
sLogPath = os.path.join(sLogDir, "%s-check-%s.log" % (os.path.basename(sRoot), sStamp))
oLog = None
lsFindings = []          # (sName, sVerdict, sEvidence)


# --- saying things ----------------------------------------------------------

def logLine(sText, sLevelGiven=None):
    """One event in the Homer log format (1.43.21), as log.py and Log.cs write:
    an ISO 8601 time with milliseconds and UTC offset, a five-character level,
    then the text; a line continuing the one above starts "| ", and no line is
    blank or unstamped. The level is ERROR or WARN when the text says so."""
    if oLog is None: return True
    import datetime as _datetime
    sText = (sText or "").replace("\r\n", "\n").rstrip("\n")
    if not sText.strip(): return True
    import re as _re
    sLevel = ("ERROR" if _re.search(r"\b(ERROR|FAIL|FAILED)\b", sText)
              else "WARN" if _re.search(r"\bWARN(ING)?\b", sText) else "INFO")
    # A LEVEL GIVEN IS THE LEVEL (1.69.2): a program's own output is quoted, not judged by its words, so extCheck's
    # help, which lists its FAIL verdicts, no longer wrote 123 ERROR lines into a check that passed.
    if sLevelGiven: sLevel = sLevelGiven
    # A LEADING LEVEL WORD IS THE LEVEL (1.43.33): "WARN: x" is written
    # "WARN  x", not "WARN  WARN: x".
    oLead = _re.match(r"(ERROR|WARN|WARNING)\b:?\s*", sText)
    if oLead: sText = sText[oLead.end():] or sText
    sPrefix = "%s %-5s " % (_datetime.datetime.now().astimezone().isoformat(timespec="milliseconds"), sLevel)
    lsOut = []
    for iAt, sOne in enumerate(sText.split("\n")):
        if iAt and not sOne.strip(): continue
        lsOut.append(sPrefix + ("| " if iAt else "") + sOne.rstrip())
    oLog.write("\n".join(lsOut) + "\n")
    oLog.flush()
    return True

def logValue(sValue):
    """A value as the Homer log format writes it: bare when it can be, quoted
    when it holds a space, a quote or an equals sign."""
    import re as _re
    s = "" if sValue is None else str(sValue)
    if s and not _re.search(r'[\s"=]', s): return s
    s = s.replace('"', '\\"')
    if s.endswith("\\"): s += "\\"
    return '"' + s + '"'


def logFact(sKey, sValue):
    """One environment fact: env key=value."""
    return logLine("env %s=%s" % (sKey, logValue(sValue)))

def logWindows():
    """The Windows actually running, worded as Log.cs and log.py word it:
    "Windows 11 25H2 (10.0.26200.9550)"."""
    try:
        import winreg as _winreg
        with _winreg.OpenKey(_winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion") as oKey:
            def read(sName):
                try: return str(_winreg.QueryValueEx(oKey, sName)[0])
                except OSError: return ""
            sBuild, sUbr, sDisplay = read("CurrentBuild"), read("UBR"), read("DisplayVersion")
        sName = "Windows 11" if sBuild.isdigit() and int(sBuild) >= 22000 else "Windows 10"
        return ("%s %s" % (sName, sDisplay)).strip() + " (10.0.%s%s)" % (sBuild, "." + sUbr if sUbr else "")
    except Exception:
        import platform as _platform
        return _platform.platform()




def sayLine(sText=""):
    print(sText)
    logLine("CONSOLE: " + sText)
    return True


def countNoun(iCount, sSingular, sPlural=None):
    if sPlural is None: sPlural = sSingular + "s"
    return "%d %s" % (iCount, sSingular if iCount == 1 else sPlural)


def finding(sName, sVerdict, sEvidence):
    """One check, its verdict, and what the verdict rests on.

    Four verdicts and no others. "pass" means a check ran and succeeded;
    "fail" means it ran and did not; "warn" means it ran and found things worth
    reading that do not block a release, and the evidence says how many; "skip"
    means it could not run, and the evidence says why. Nothing is ever recorded
    as passing because it was not looked at, and nothing that found something is
    recorded as passing (14 October 2026, from an audit by another AI: checkDocs
    exited 1 with findings and its stage still said PASS).
    """
    lsFindings.append((sName, sVerdict, sEvidence))
    logLine("%-10s %-5s %s" % (sName, sVerdict.upper(), sEvidence))
    return True


def sayConsoleRunning(sCommand):
    """One short console line for a command about to run."""
    try:
        print("  running: " + sCommand[:100], flush=True)
    except Exception:
        pass
    return True


def runCommand(lsArgs, sShell=""):
    """Run a command, log it with its exit code, return (iCode, sOutput).

    NOTHING IS WAITED FOR FROM THE KEYBOARD (1.43.17). A command's input is
    empty, so a "pause" or a prompt in it returns at once rather than waiting
    unseen: HomerView's checkHomerViewQuality.cmd ends with "Press any key",
    its output was captured, and its release sat silent until it was stopped
    by hand. The console names each command as it starts, so a long one is
    seen to be running.
    """
    sCmd = sShell or " ".join(lsArgs)
    nStarted = time.time()
    # AN ACCEPTANCE COMMAND KNOWS IT IS ONE (kit 1.54.2). A build run as an
    # acceptance check sees HomerAcceptance in its environment and leaves the
    # speaking of tutorials to the ordinary build: on 7 October 2026 DbDo's
    # acceptance build spoke twelve walks and ran out the fifteen-minute clock.
    dEnv = dict(os.environ); dEnv["HomerAcceptance"] = "1"
    logLine("run start cmd=" + logValue(sCmd))
    sayConsoleRunning(sShell or " ".join(lsArgs))
    try:
        if sShell:
            # A LINE THAT BEGINS "cmd /c" IS NOT WRAPPED IN A SECOND cmd /c.
            #
            # shell=True already runs the line through cmd /c. A line that
            # itself begins with "cmd /c if exist X (exit 0) else (exit 1)" was
            # therefore parsed twice, and the parentheses and the else came
            # apart on the second pass: the answer was 1 whatever was true.
            # EdSharp's seven acceptance checks and DbDo's nine all failed that
            # way on 25 September, on lines that were correct.
            #
            # So such a line is handed to cmd once, with /s so that the outer
            # quotes are stripped and nothing inside is re-parsed, and with
            # shell=False so Python does not add a wrapper of its own.
            import re as _re
            oCmd = _re.match(r"\s*cmd(?:\.exe)?\s+/c\s+(.*)$", sShell, _re.I | _re.S)
            if oCmd and os.name == "nt":
                oResult = runTree('cmd /s /c "' + oCmd.group(1).strip() + '"', False, dEnv)
            else:
                oResult = runTree(sShell, True, dEnv)
        else:
            oResult = runTree(lsArgs, False, dEnv)
    except Exception as oError:
        logLine("ERROR run failed message=%s cmd=%s ms=%d" % (logValue(str(oError)), logValue(sCmd), (time.time() - nStarted) * 1000))
        return (1, str(oError))
    logLine("run exit=%d ms=%d cmd=%s" % (oResult.returncode, (time.time() - nStarted) * 1000, logValue(sCmd)))
    sOut = (oResult.stdout or "") + (oResult.stderr or "")
    if sOut: logLine("OUTPUT:\n" + sOut[-4000:], "INFO")
    return (oResult.returncode, sOut)


def runTree(vCommand, bShell, dEnv, iTimeout=900):
    """A command with a time limit that stops everything it started (9 October 2026). subprocess.run's timeout
    ends only the process it launched; on Windows a build's own children kept the output pipes open, so a check
    reported "timed out after 900 seconds" thirty-five minutes in (HomerView). On timeout the whole process tree is
    ended -- taskkill /T on Windows, the process group elsewhere -- and TimeoutExpired is raised as before."""
    import signal
    dOptions = {"cwd": sRoot, "stdout": subprocess.PIPE, "stderr": subprocess.PIPE, "stdin": subprocess.DEVNULL,
                "text": True, "env": dEnv, "shell": bShell, "encoding": "utf-8", "errors": "replace"}
    if os.name == "nt": dOptions["creationflags"] = subprocess.CREATE_NEW_PROCESS_GROUP
    else: dOptions["start_new_session"] = True
    oProcess = subprocess.Popen(vCommand, **dOptions)
    try:
        sOut, sErr = oProcess.communicate(timeout=iTimeout)
    except subprocess.TimeoutExpired:
        if os.name == "nt":
            subprocess.run(["taskkill", "/T", "/F", "/PID", str(oProcess.pid)], capture_output=True)
        else:
            try: os.killpg(oProcess.pid, signal.SIGKILL)
            except Exception: oProcess.kill()
        try: oProcess.communicate(timeout=30)
        except Exception: pass
        raise subprocess.TimeoutExpired(vCommand, iTimeout)
    return subprocess.CompletedProcess(vCommand, oProcess.returncode, sOut, sErr)


# --- the app ----------------------------------------------------------------

def appName():
    return os.path.basename(os.path.normpath(sRoot)) or "this project"


def sourceFiles():
    """The project's own .cs and .py files: those RepoFiles.txt names, when it
    exists. A leftover in the folder -- EdSharp's pre-kit Samples folder, its
    fruitBasket.cs still on disk though no longer tracked -- is tidy's
    business, as it is for the encoding check (1.43.11)."""
    lsNamed = namedByProject()
    lsFiles = []
    for sDirPath, lsDirs, lsNames in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in lsSkipFolders]
        for sName in sorted(lsNames):
            if sName.lower().endswith((".cs", ".py")):
                sPath = os.path.join(sDirPath, sName)
                if lsNamed is not None and not isNamed(os.path.relpath(sPath, sRoot), lsNamed): continue
                lsFiles.append(sPath)
    return lsFiles


def isLibrary(sPath, sText):
    """Is this one of the kit's own modules rather than the app's code?

    A shared class sets accessible names and names key combinations on purpose;
    flagging those would make the checker cry wolf, and a checker that cries
    wolf is worse than none, because people learn to ignore it.
    """
    sShown = os.path.relpath(sPath, sRoot).replace(os.sep, "/").lower()
    if sShown.startswith(("exec/csharp/", "exec/python/", "csharp/", "homer/")): return True
    return "namespace Homer" in sText or "part of the shared Homer toolkit" in sText


def codeLines(sText):
    """The text with comment-only lines removed.

    A comment that explains a rule is not a breach of it. KeyName.cs says
    "Alt+Control+key is reserved" in a comment, and that sentence is the rule
    rather than a violation of it.
    """
    lsKept = []
    for sLine in sText.splitlines():
        sTrimmed = sLine.strip()
        if sTrimmed.startswith(("//", "#", ";", "rem ", "'")): continue
        lsKept.append(sLine)
    return "\n".join(lsKept)


def readText(sPath):
    try:
        return open(sPath, "rb").read().decode("utf-8-sig", errors="replace")
    except Exception:
        return ""


# --- the checks -------------------------------------------------------------

def checkDocuments():
    sApp = appName()
    lsHelp = sorted(lsDocumentsHelp + [sApp])
    if glob.glob(os.path.join(sRoot, "help", "Tutorial_*.inix")): lsHelp.append("Tutorials")
    lsWanted = ([(sRoot, s) for s in lsDocumentsTop] +
                [(os.path.join(sRoot, "help"), s) for s in lsHelp])
    lsMissing = [s for sFolder, s in lsWanted
                 if not os.path.exists(os.path.join(sFolder, s + ".md"))]
    lsNoHtm = [s for sFolder, s in lsWanted
               if os.path.exists(os.path.join(sFolder, s + ".md"))
               and not os.path.exists(os.path.join(sFolder, s + ".htm"))]
    if lsMissing or lsNoHtm:
        return finding("documents", "fail",
                       "missing: %s; no .htm for: %s" %
                       (", ".join(lsMissing) or "none", ", ".join(lsNoHtm) or "none"))
    return finding("documents", "pass", "%s present, each with its .htm" %
                   countNoun(len(lsWanted), "document"))


def namedByProject():
    """RepoFiles.txt entries, or None when there is no such file."""
    sPath = os.path.join(sRoot, "RepoFiles.txt")
    if not os.path.isfile(sPath): return None
    lsNamed = []
    for sLine in readText(sPath).splitlines():
        sLine = sLine.strip()
        if sLine and not sLine.startswith("#"): lsNamed.append(sLine.replace("\\", "/").lower())
    return lsNamed


def repoNamedFiles():
    """Every file on disk that a RepoFiles.txt line names: the file itself, everything under a named folder, or the files
    a pattern matches; [] when there is no RepoFiles.txt (1.469.4)."""
    sList = os.path.join(sRoot, "RepoFiles.txt")
    if not os.path.isfile(sList): return []
    lsNamed = [s.strip().replace("\\", "/").lstrip("/") for s in readText(sList).splitlines() if s.strip() and not s.strip().startswith("#")]
    lsOut = []
    for sNamed in lsNamed:
        if "*" in sNamed or "?" in sNamed:
            lsOut += [s for s in glob.glob(os.path.join(sRoot, sNamed.replace("/", os.sep)), recursive=True) if os.path.isfile(s)]
        elif sNamed.endswith("/"):
            sFolder = os.path.join(sRoot, sNamed.rstrip("/").replace("/", os.sep))
            for sDirPath, lsDirs, lsNames in os.walk(sFolder):
                lsDirs[:] = [d for d in lsDirs if d.lower() not in lsSkipFolders]
                lsOut += [os.path.join(sDirPath, n) for n in lsNames]
        else:
            sPath = os.path.join(sRoot, sNamed.replace("/", os.sep))
            if os.path.isfile(sPath): lsOut.append(sPath)
    return lsOut


def isNamed(sRelative, lsNamed):
    sLower = sRelative.replace("\\", "/").lower()
    for sNamed in lsNamed:
        if sNamed == sLower: return True
        if sNamed.endswith("/") and sLower.startswith(sNamed): return True
        if "*" in sNamed and re.match("^" + re.escape(sNamed).replace(r"\*", ".*") + "$", sLower): return True
    return False


def checkEncoding():
    # ONLY THE PROJECT'S OWN FILES, the ones RepoFiles.txt names. A stray in
    # the folder is tidy's business; 54 of the 72 faults that refused a
    # release on 25 Sep 2026 were strays the project never named.
    lsNamed = namedByProject()
    # KeepEncoding.txt names other people's files, which keep the encoding
    # they came with; fixEncoding leaves them alone, so the check does too.
    lsKeep = []
    sKeepPath = os.path.join(sRoot, "KeepEncoding.txt")
    if os.path.isfile(sKeepPath):
        for sLine in readText(sKeepPath).splitlines():
            sLine = sLine.strip()
            if sLine and not sLine.startswith(("#", ";")): lsKeep.append(sLine.replace("\\", "/").lower().lstrip("/"))
    lsWrong = []
    iChecked = 0
    for sDirPath, lsDirs, lsNames in os.walk(sRoot):
        # HARVESTED PAGES KEEP THEIR OWN ENCODING (1.208.0): data\\harvests holds other people's web pages as they were
        # fetched, read by the builder and never pushed; 111 of them refused AppHelpGuides' push on 11 November 2026.
        lsDirs[:] = [s for s in lsDirs if s.lower() not in lsSkipFolders and not (s.lower() == "harvests" and os.path.basename(sDirPath).lower() == "data")]
        for sName in sorted(lsNames):
            if sName.lower() in lsGeneratedFiles: continue
            if not sName.lower().endswith(lsTextExtensions): continue
            sPath = os.path.join(sDirPath, sName)
            if lsNamed is not None and not isNamed(os.path.relpath(sPath, sRoot), lsNamed): continue
            if lsKeep and isNamed(os.path.relpath(sPath, sRoot), lsKeep): continue
            sShown = os.path.relpath(sPath, sRoot).replace(os.sep, "/")
            try:
                binData = open(sPath, "rb").read()
            except Exception:
                continue
            if not binData: continue
            iChecked += 1
            bBom = binData.startswith(b"\xef\xbb\xbf")
            bWantBom = not sName.lower().endswith((".cmd", ".bat", "version.txt")) and sName.lower() not in (".gitattributes", ".gitignore")
            if bBom != bWantBom:
                lsWrong.append("%s: %s a byte order mark" %
                               (sShown, "should not have" if bBom else "needs"))
            if binData.count(b"\n") != binData.count(b"\r\n"):
                lsWrong.append("%s: not every line ending is CRLF" % sShown)
    for sLine in lsWrong: logLine("ENCODING: " + sLine)
    if lsWrong:
        return finding("encoding", "fail", "%s wrong, all listed in the log" %
                       countNoun(len(lsWrong), "file"))
    return finding("encoding", "pass", "%s in UTF-8 with a BOM and CRLF" %
                   countNoun(iChecked, "file"))


def checkBatchBlocks():
    """BATCH BLOCKS (12 October 2026). push.cmd carried echo ... (under 100 MB). inside an if block from 1.72.5 on:
    every push ended in a syntax error right after its staged list, took build_release with it before the cycle's
    lock was released, and left nothing in either log to say why. Each project batch file is read for that mistake."""
    lsBad = []
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from fixEncoding import blockBreakers
    except Exception as oError:
        return finding("batch", "skip", "the kit's fixEncoding.py, which holds the rule, could not be loaded: %s" % oError)
    for sDirPath, lsDirs, lsNames in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in lsSkipFolders and s.lower() not in ("logs", "notes")]
        for sName in sorted(lsNames):
            if not sName.lower().endswith((".cmd", ".bat")): continue
            sPath = os.path.join(sDirPath, sName)
            for iLine, sText in blockBreakers(sPath):
                lsBad.append("%s line %d" % (os.path.relpath(sPath, sRoot), iLine))
                logLine("BATCH BLOCK BROKEN: %s line %d: %s" % (os.path.relpath(sPath, sRoot), iLine, sText))
    if lsBad:
        return finding("batch", "fail", "a bracket in an echo closes its block early, a syntax error when the file runs (escape it as ^( ^)): " + ", ".join(lsBad[:10]))
    return finding("batch", "pass", "no batch file has a bracket that closes its block early")


def checkEmpty():
    """Zero-byte files among the project's own. logs is passed over (1.43.22):
    a run's record is not part of the project, and the kit's release was
    refused over three empty logs; tidy deletes those."""
    lsEmpty = []
    for sDirPath, lsDirs, lsNames in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in lsSkipFolders and s.lower() != "logs"]
        for sName in sorted(lsNames):
            sPath = os.path.join(sDirPath, sName)
            try:
                if os.path.getsize(sPath) == 0:
                    lsEmpty.append(os.path.relpath(sPath, sRoot))
            except OSError:
                pass
    if lsEmpty:
        return finding("empty", "fail", "zero bytes: " + ", ".join(lsEmpty[:10]))
    return finding("empty", "pass", "0 zero-byte files")


def checkVersion():
    sVersionPath = os.path.join(sRoot, "version.txt")
    if not os.path.exists(sVersionPath):
        return finding("version", "skip", "no version.txt; the build makes one")
    sVersion = readText(sVersionPath).strip()
    lsIss = glob.glob(os.path.join(sRoot, "*_setup.iss"))
    if not lsIss:
        return finding("version", "pass", "version.txt holds %s; no installer script here" % sVersion)
    sIss = readText(lsIss[0])
    if "version.txt" in sIss:
        return finding("version", "pass",
                       "version.txt holds %s, and %s reads that file rather than a literal"
                       % (sVersion, os.path.basename(lsIss[0])))
    return finding("version", "fail",
                   "%s carries its own version literal instead of reading version.txt"
                   % os.path.basename(lsIss[0]))


def checkDocumentsNotApp(sKind):
    """A page has one document named for the folder, with its .htm and a title
    in its front matter; a collection has a ReadMe and an .htm for every .md."""
    sApp = appName()
    # A PROJECT OF SEVERAL PAGES (1.65.4): MyPages keeps a folder per GitHub Page in pages\, so its documents are
    # judged there -- each folder holds one page -- and at the top only the ReadMe and License, each with its .htm.
    # A page with no title is noted, not failed: posting names it after its folder, as postPage.ps1 did.
    try:
        import kind
        bPages = kind.publishesPages(sRoot)
    except Exception:
        bPages = False
    if sKind == "page" and bPages:
        lsWrong, lsNoTitle, iPages = [], [], 0
        for sDoc in ("ReadMe", "License"):
            if not os.path.isfile(os.path.join(sRoot, sDoc + ".md")): lsWrong.append("no " + sDoc + ".md")
            elif not os.path.isfile(os.path.join(sRoot, sDoc + ".htm")): lsWrong.append("no " + sDoc + ".htm")
        sPages = os.path.join(sRoot, "pages")
        for sName in sorted(os.listdir(sPages), key=str.lower):
            sPage = os.path.join(sPages, sName)
            if not os.path.isdir(sPage): continue
            lsMd = [x for x in os.listdir(sPage) if x.lower().endswith(".md") and x.lower() not in ("readme.md", "index.md")]
            if not lsMd:
                lsWrong.append("pages\\%s holds no page" % sName)
                continue
            iPages += 1
            if len(lsMd) > 1: logLine("PAGES: pages\\%s holds %d Markdown files; the first by name, %s, is the page" % (sName, len(lsMd), sorted(lsMd, key=str.lower)[0]))
            sText = readText(os.path.join(sPage, sorted(lsMd, key=str.lower)[0])).replace("\r\n", "\n")
            if not re.match(r"\A---\s*\n(?:.*\n)*?title:", sText): lsNoTitle.append(sName)
        if lsNoTitle: logLine("PAGES: no title in the front matter of %s; each is posted under its folder's name" % ", ".join(lsNoTitle))
        if lsWrong: return finding("documents", "fail", "; ".join(lsWrong))
        return finding("documents", "pass", "%d page%s in pages\\, and the ReadMe and License with their .htm%s"
                       % (iPages, "" if iPages == 1 else "s", ("; untitled, so named for their folders: " + ", ".join(lsNoTitle)) if lsNoTitle else ""))
    if sKind == "page":
        sMd = os.path.join(sRoot, sApp + ".md")
        if not os.path.isfile(sMd):
            lsMd = [s for s in glob.glob(os.path.join(sRoot, "*.md")) if os.path.basename(s).lower() not in ("readme.md", "index.md", "self.md")]
            sMd = lsMd[0] if lsMd else ""
        if not sMd:
            return finding("documents", "fail", "no document to publish at the top")
        lsWrong = []
        if not os.path.isfile(sMd[:-3] + ".htm"): lsWrong.append("no %s.htm" % os.path.basename(sMd)[:-3])
        if not re.match(r"\A---\s*\n(?:.*\n)*?title:", readText(sMd).replace("\r\n", "\n")):
            lsWrong.append("no title in the front matter of %s" % os.path.basename(sMd))
        if lsWrong: return finding("documents", "fail", "; ".join(lsWrong))
        return finding("documents", "pass", "%s has a title and its .htm" % os.path.basename(sMd))
    lsMd = sorted(glob.glob(os.path.join(sRoot, "*.md")))
    bReadMe = any(os.path.splitext(s)[0].lower() == "readme" and os.path.splitext(s)[1].lower() in (".md", ".htm") for s in os.listdir(sRoot))
    lsNoHtm = [os.path.basename(s) for s in lsMd if not os.path.isfile(s[:-3] + ".htm")]
    if not bReadMe or lsNoHtm:
        return finding("documents", "fail", "%s%s" % ("" if bReadMe else "no ReadMe; ",
                       ("no .htm for: " + ", ".join(lsNoHtm[:10])) if lsNoHtm else "every .md has its .htm"))
    iHtm = len(glob.glob(os.path.join(sRoot, "*.htm")))
    return finding("documents", "pass", "a ReadMe and %s, every .md with its .htm" % countNoun(iHtm, "document"))


def checkLicense(sKind):
    """A resource names its license succinctly (1.48.0): an app or the kit has
    License.md with the MIT text; a page names its license in its front matter;
    a collection's ReadMe names its license."""
    if sKind == "app":
        sPath = os.path.join(sRoot, "License.md")
        if not os.path.isfile(sPath): return finding("license", "fail", "no License.md; run the kit's scripts\\relicense here")
        if "MIT License" not in readText(sPath): return finding("license", "fail", "License.md is not the MIT License; run the kit's scripts\\relicense here")
        # NOTHING ELSE CLAIMS ANOTHER LICENSE (1.50.2): a source header, an About
        # box or an installer page that still names the GPL or LGPL for the app
        # itself. Lines about other people's software are not claims.
        lsClaims = []
        try:
            # relicense.py lives in the kit; an app's check finds the kit
            # wherever it is (kind.findKit), or uses one beside itself.
            lsPlaces = [os.path.dirname(os.path.abspath(__file__))]
            try:
                import kind
                sKitDir = kind.findKit([sRoot])
                if sKitDir: lsPlaces.append(os.path.join(sKitDir, "scripts"))
            except Exception:
                pass
            lsPlaces.append(os.path.join(os.environ.get("HomerDev", ""), "scripts"))
            for sPlace in lsPlaces:
                if os.path.isfile(os.path.join(sPlace, "relicense.py")):
                    if sPlace not in sys.path: sys.path.insert(0, sPlace)
                    break
            import relicense
            lsClaims = relicense.rewriteClaims(sRoot, appName(), bDryRun=True)
        except Exception as oError:
            logLine("license: claims not searched: %s" % oError)
        for sClaim in lsClaims: logLine("LICENSE CLAIM: " + sClaim)
        if lsClaims:
            return finding("license", "fail", "%s another license (the log lists %s); run the kit's scripts\\relicense here" % ("1 line names" if len(lsClaims) == 1 else "%d lines name" % len(lsClaims), "it" if len(lsClaims) == 1 else "them"))
        return finding("license", "pass", "License.md holds the MIT License, and nothing claims another")
    if sKind == "page":
        sMd = os.path.join(sRoot, appName() + ".md")
        if not os.path.isfile(sMd): return finding("license", "skip", "no %s.md to read" % appName())
        sText = readText(sMd).replace("\r\n", "\n")
        oFront = re.match(r"\A---\s*\n(.*?)\n---", sText, re.S)
        if oFront and re.search(r"(?m)^license:", oFront.group(1)):
            return finding("license", "pass", "the front matter names the license")
        return finding("license", "fail", "no license: line in the front matter of %s.md" % appName())
    lsReadMe = [s for s in os.listdir(sRoot) if os.path.splitext(s)[0].lower() == "readme" and s.lower().endswith(".md")]
    if lsReadMe and re.search(r"(?i)licen[cs]e", readText(os.path.join(sRoot, lsReadMe[0]))):
        return finding("license", "pass", "%s names the license" % lsReadMe[0])
    return finding("license", "fail", "the ReadMe does not name a license")


def checkPublish():
    bRepoFiles = os.path.exists(os.path.join(sRoot, "RepoFiles.txt"))
    sGitignore = readText(os.path.join(sRoot, ".gitignore"))
    if not bRepoFiles:
        return finding("publish", "fail", "no RepoFiles.txt, so nothing names what may be pushed")
    if "THIS IS A WHITELIST" not in sGitignore:
        return finding("publish", "fail",
                       ".gitignore is not the generated whitelist; run tidy --gitignore")
    return finding("publish", "pass", "RepoFiles.txt names the whitelist and .gitignore was generated from it")


def checkLogging():
    # Evidence of a log: the kit's Log.start, or a program that opens a file
    # under a logs folder itself -- HomerScribe writes its own, and was refused
    # a release on 25 Sep 2026 for not calling the kit's.
    lsWith = [s for s in sourceFiles()
              if re.search(r"\bLog\.start\s*\(|\blog\.start\s*\(", readText(s))
              or (re.search(r"[\"'][^\"']*logs[\"'\\/]", readText(s)) and re.search(r"\.log\b", readText(s)))]
    if not lsWith:
        return finding("logging", "fail",
                       "no source file calls Log.start or log.start, so a failure would leave no record")
    return finding("logging", "pass", "%s opens a session log" %
                   ", ".join(os.path.basename(s) for s in lsWith))


def checkNaming():
    """An accessible name equal to a caption is read twice by a screen reader."""
    lsBad = []
    for sPath in sourceFiles():
        sText = readText(sPath)
        if isLibrary(sPath, sText): continue
        sText = codeLines(sText)
        lsCaptions = set(re.findall(r'add\w*\(\s*"([^"]+)"', sText))
        lsCaptions |= set(re.findall(r'\.Text\s*=\s*"([^"]+)"', sText))
        lsPlain = set(s.replace("&", "").strip().rstrip(":") for s in lsCaptions)
        for sName in re.findall(r'AccessibleName\s*=\s*"([^"]+)"', sText):
            if sName.replace("&", "").strip().rstrip(":") in lsPlain:
                lsBad.append("%s: accessible name %r repeats a caption" %
                             (os.path.basename(sPath), sName))
    for sLine in lsBad: logLine("NAMING: " + sLine)
    if lsBad:
        return finding("naming", "fail", "%s would be announced twice" %
                       countNoun(len(lsBad), "control"))
    return finding("naming", "pass", "0 accessible names repeat a caption")


def normalizeKey(sKey):
    """A key combination as a comparable string: modifiers sorted, lower case,
    Ctrl and Control alike -- "Ctrl+Alt+Shift+H" and "alt+control+shift+h"
    both become "alt+control+shift+h"."""
    lsParts = [s.strip().lower() for s in sKey.replace(" ", "").split("+") if s.strip()]
    if not lsParts: return ""
    lsParts = ["control" if s == "ctrl" else s for s in lsParts]
    return "+".join(sorted(lsParts[:-1]) + [lsParts[-1]])


def desktopShortcut():
    """The app's own desktop shortcut from its installer -- a #define HotKey
    or a HotKey: on an [Icons] line -- normalized; "" when there is none."""
    for sIss in glob.glob(os.path.join(sRoot, "*_setup.iss")):
        oMatch = re.search(r"(?im)(?:#define\s+s?HotKey\s+\"|\bHotKey\s*[:=]\s*\"?)((?:alt|ctrl|control|shift)(?:\+(?:alt|ctrl|control|shift))*\+\w+)", readText(sIss))
        if oMatch: return normalizeKey(oMatch.group(1))
    return ""


# Words that can stand where a declaration's type does but begin a statement.
lsNotTypes = ("await", "case", "catch", "else", "for", "foreach", "if", "lock", "new", "return",
                "sizeof", "switch", "throw", "typeof", "using", "while", "yield")


def checkLocal():
    r"""ONLY THE LOCAL TREE (1.43.49). A Homer app keeps its settings, data,
    scripts and logs under %LOCALAPPDATA%\<App>, never under %APPDATA% (the
    Roaming tree). Any use of the Roaming tree in the project's own code,
    installer or scripts fails -- except where it names JAWS's or NVDA's own
    folders, which live there and are theirs, not the app's. Comment-only lines
    do not count."""
    reRoaming = re.compile(r"SpecialFolder\.ApplicationData\b|\{userappdata\}|\$env:APPDATA\b|%APPDATA%|"
                           r"environ(?:\.get)?\s*[\(\[]\s*[\"']APPDATA[\"']|getenv\s*\(\s*[\"']APPDATA[\"']", re.I)
    reTheirs = re.compile(r"Freedom Scientific|\bJAWS\b|\bnvda\b", re.I)
    lsNamed = namedByProject()
    lsBad = []
    for sDirPath, lsDirs, lsNames in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in lsSkipFolders]
        for sName in sorted(lsNames):
            if not sName.lower().endswith((".cs", ".py", ".iss", ".ps1", ".cmd", ".js")): continue
            sPath = os.path.join(sDirPath, sName)
            if lsNamed is not None and not isNamed(os.path.relpath(sPath, sRoot), lsNamed): continue
            sText = readText(sPath)
            if isLibrary(sPath, sText): continue
            lsLines = sText.splitlines()
            for iAt, sLine in enumerate(lsLines, 1):
                if sLine.strip().startswith(("//", "#", ";", "rem ", "REM ", "'", "*", "(*", "{")): continue
                # Exempt: JAWS's or NVDA's own folders, named on this line or the
                # next (a path is often split across two), and the one-time move
                # of an earlier version's files out of Roaming, whose code names
                # the Roaming tree as what it is.
                sNext = lsLines[iAt] if iAt < len(lsLines) else ""
                if re.search(r"roaming", sLine, re.I) and "%APPDATA%" not in sLine: continue
                if reRoaming.search(sLine) and not reTheirs.search(sLine) and not reTheirs.search(sNext):
                    lsBad.append("%s line %d: %s" % (os.path.relpath(sPath, sRoot), iAt, sLine.strip()[:120]))
    for sLine in lsBad: logLine("ROAMING: " + sLine)
    if lsBad:
        return finding("local", "fail", "%s use the Roaming tree (%%APPDATA%%); a Homer app keeps its files under %%LOCALAPPDATA%%" %
                       countNoun(len(lsBad), "line"))
    return finding("local", "pass", "0 lines use the Roaming tree")


def finishEntries(sText):
    """The finish page's entries in an installer script: each [Run] entry with
    postinstall, its continued lines joined."""
    oRun = re.search(r"(?mi)^\[Run\]\s*$", sText)
    if not oRun: return []
    oEnd = re.search(r"(?m)^\[[A-Za-z]+\]\s*$", sText[oRun.end():])
    sRun = sText[oRun.end(): oRun.end() + oEnd.start()] if oEnd else sText[oRun.end():]
    lsEntries = []
    sCurrent = ""
    for sLine in sRun.splitlines():
        sStrip = sLine.strip()
        if not sStrip or sStrip.startswith(";"):
            if sCurrent and not sCurrent.rstrip().endswith("\\"): lsEntries.append(sCurrent); sCurrent = ""
            continue
        sCurrent += " " + sStrip.rstrip("\\")
        if not sStrip.endswith("\\"): lsEntries.append(sCurrent); sCurrent = ""
    if sCurrent: lsEntries.append(sCurrent)
    return [s.strip() for s in lsEntries if "postinstall" in s.lower()]


def checkFinishPage():
    r"""THE FINISH PAGE'S RULES (1.43.51; help\FinishPage.md). In every installer
    script: an Install or Update box is marked, a Reinstall box never is, and
    Launch is marked; every component box says Install, Update or Reinstall;
    nothing starts NVDA (opening an .nvda-addon or running nvda.exe), and no
    label says NVDA must be running. EdSharp's and DbDo's installers broke the
    first rule on 30 September after being called migrated."""
    lsBad = []
    # The installer the build compiles: <App>_setup.iss at the top of the project.
    for sDirPath, lsNames in [(sRoot, os.listdir(sRoot))]:
        for sName in sorted(lsNames):
            if not sName.lower().endswith("_setup.iss"): continue
            sPath = os.path.join(sDirPath, sName)
            sRel = os.path.relpath(sPath, sRoot)
            for sEntry in finishEntries(readText(sPath)):
                def field(sName):
                    oMatch = re.search(sName + r':\s*("(?:[^"]|"")*"|[^;]+)', sEntry, re.I)
                    return oMatch.group(1).strip().strip('"') if oMatch else ""
                sCheck = field("Check"); sFlags = field("Flags").lower(); sDesc = field("Description"); sFile = field("Filename")
                bUnmarked = "unchecked" in sFlags
                oVerb = re.search(r"is(Install|Update|Reinstall)|(?:Needs?)(Install|Update)|(IsCurrent|AreCurrent)|is\w*?Model(Install|Reinstall)", sCheck)  # any model box: isModelInstall, isVisionModelInstall (FileDir 1.469.27)
                sVerb = ""
                if oVerb:
                    lsGroups = oVerb.groups()
                    sVerb = lsGroups[0] or lsGroups[1] or ("Reinstall" if lsGroups[2] else "") or lsGroups[3] or ""
                elif re.match(r"^(Install|Update|Reinstall)\b", sDesc):
                    sVerb = sDesc.split()[0]
                sWhat = sDesc or sFile
                if sVerb in ("Install", "Update") and bUnmarked: lsBad.append("%s: %s box not marked: %s" % (sRel, sVerb, sWhat))
                if sVerb == "Reinstall" and not bUnmarked: lsBad.append("%s: Reinstall box marked: %s" % (sRel, sWhat))
                if re.search(r"launch", sDesc, re.I) and bUnmarked: lsBad.append("%s: Launch box not marked" % sRel)
                if not sVerb and not re.search(r"launch|open|guide|read|view", sDesc, re.I):
                    lsBad.append("%s: box without Install, Update or Reinstall: %s" % (sRel, sWhat))
                if re.search(r"nvda-addon|nvda\.exe|GetNvdaPath", sFile, re.I): lsBad.append("%s: box starts NVDA: %s" % (sRel, sFile))
                if re.search(r"must be running", sDesc, re.I): lsBad.append("%s: label says NVDA must be running" % sRel)
                # A SCRIPT ON THE FINISH PAGE IS TOLD noPause (1.78.1). Inno runs these after the wizard has closed, so a
                # script that pauses at its end leaves a console waiting for a key with no installer behind it: DbDo's
                # Ollama and model entries did, on 19 October 2026, through cmd /c with no noPause and no wait.
                sParams = field("Parameters")
                oScript = re.search(r"install\w*\.cmd", sFile + " " + sParams, re.I)
                if oScript and not re.search(r"\bnoPause\b|-bQuiet\b", sParams, re.I):  # installJawsScripts takes -bQuiet and never pauses
                    lsBad.append("%s: %s runs without noPause, so its console can wait for a key after the wizard closes" % (sRel, oScript.group(0)))
                if oScript and "nowait" in sFlags:
                    lsBad.append("%s: %s runs with nowait, so nothing waits for it to finish" % (sRel, oScript.group(0)))
    for sLine in lsBad: logLine("FINISH PAGE: " + sLine)
    if lsBad:
        return finding("finish", "fail", "%s on the finish page" % countNoun(len(lsBad), "rule broken", "rules broken"))
    return finding("finish", "pass", "every finish-page box follows the rules")


# THE MAIN THREAD OF A WINDOWS PROGRAM IS A SINGLE-THREADED APARTMENT (1.72.55, 15 October 2026). DbDo's Copy Cell
# said "Clipboard error: Current thread must be set to single thread apartment" because a function added between
# [STAThread] and Main took the attribute for itself, and Main ran without it. The compiler accepts that; the
# clipboard and the common file dialogs do not. So a WinForms source fails here when Main lacks the attribute or the
# attribute sits on anything but Main.
def checkMainThread():
    """[STAThread] directly on Main, in every C# source that uses Windows Forms."""
    lsBad, iMains = [], 0
    for sPath in sourceFiles():
        if not sPath.lower().endswith(".cs"): continue
        sText = readText(sPath)
        if "System.Windows.Forms" not in sText: continue
        sShown = os.path.relpath(sPath, sRoot)
        lsLines = sText.splitlines()
        for iAt, sLine in enumerate(lsLines):
            sTrim = sLine.strip()
            if sTrim.startswith("//"): continue
            if re.search(r"\bstatic\s+(?:int|void)\s+Main\s*\(", sTrim):
                iMains += 1
                iBack, bSta = iAt - 1, False
                while iBack >= 0:
                    sBack = lsLines[iBack].strip()
                    if not sBack or sBack.startswith("//"): iBack -= 1; continue
                    if sBack.startswith("["):
                        if re.match(r"\[\s*(?:System\.)?STAThread", sBack): bSta = True
                        iBack -= 1; continue
                    break
                if not bSta: lsBad.append("%s line %d: Main has no [STAThread]" % (sShown, iAt + 1))
            if re.match(r"\[\s*(?:System\.)?STAThread(?:Attribute)?\s*\]$", sTrim):
                iNext = iAt + 1
                while iNext < len(lsLines):
                    sNext = lsLines[iNext].strip()
                    if not sNext or sNext.startswith("//") or sNext.startswith("["): iNext += 1; continue
                    break
                if iNext >= len(lsLines) or not re.search(r"\bMain\s*\(", lsLines[iNext]):
                    lsBad.append("%s line %d: [STAThread] is on something other than Main" % (sShown, iAt + 1))
    for sLine in lsBad: logLine("MAIN THREAD: " + sLine)
    if lsBad:
        return finding("mainthread", "fail", "the clipboard and file dialogs need Main to carry [STAThread] directly: " + "; ".join(lsBad[:4]))
    if not iMains: return finding("mainthread", "skip", "no Windows Forms program with a Main method")
    return finding("mainthread", "pass", "%s with [STAThread] directly on it" % countNoun(iMains, "Main method"))


def newerPythonSyntax(sText):
    """[(line, what)] for each f-string that only Python 3.12 or later can read: a string inside its braces quoted with
    the same quote mark as the f-string itself. Read with tokenize, which from Python 3.12 gives an f-string's parts;
    on an older Python, compiling the file finds the same thing as a syntax error."""
    import io, tokenize
    lFound = []
    if sys.version_info < (3, 12):
        try: compile(sText, "<check>", "exec")
        except SyntaxError as oError: lFound.append((oError.lineno or 0, str(oError.msg)))
        return lFound
    def delimiter(sToken):
        sBody = sToken.lstrip("rRbBfFuU")
        return sBody[:3] if sBody[:3] in ('"""', "'''") else sBody[:1]
    def clashes(sInner, sOuter):
        # Before 3.12 a string inside an f-string ended it if it used the f-string's own delimiter: any use of the
        # quote mark inside a one-quote f-string, or the same three quotes inside a triple-quoted one.
        return sInner[:1] == sOuter if len(sOuter) == 1 else sInner == sOuter
    lsOpen = []
    try:
        for oToken in tokenize.generate_tokens(io.StringIO(sText).readline):
            if oToken.type == tokenize.FSTRING_START:
                sQuote = delimiter(oToken.string)
                if any(clashes(sQuote, s) for s in lsOpen): lFound.append((oToken.start[0], "an f-string inside an f-string with the same quote mark"))
                lsOpen.append(sQuote)
            elif oToken.type == tokenize.FSTRING_END:
                if lsOpen: lsOpen.pop()
            elif oToken.type == tokenize.STRING and lsOpen:
                sQuote = delimiter(oToken.string)
                if any(clashes(sQuote, s) for s in lsOpen): lFound.append((oToken.start[0], "a string quoted with %s inside an f-string quoted the same way" % sQuote))
    except (tokenize.TokenError, SyntaxError, IndentationError) as oError:
        lFound.append((0, "could not be read: %s" % oError))
    return lFound


def checkOldPython():
    """NVDA RUNS ITS OWN PYTHON (kit 1.310.0). NVDA 2025 runs Python 3.11, which cannot read an f-string holding a string
    in its own quote mark -- f"{d.get("x")}" -- though the Python 3.13 of a build reads it gladly. HomerView declared
    NVDA 2025.1 as its minimum, yet one such line in pageExplorer stopped it loading at all on NVDA 2025.3.2 (GitHub
    issue 4, August 2026), and nothing in the build noticed. Every .py file of an NVDA add-on -- in an addon folder or a
    scripts nvda folder -- is checked for syntax newer than Python 3.11."""
    lsBad, iFiles = [], 0
    for sPath in sourceFiles():
        sShown = os.path.relpath(sPath, sRoot).replace(os.sep, "/")
        if not sPath.lower().endswith(".py") or not re.search(r"(^|/)(addon|nvda)/", sShown.lower()): continue
        iFiles += 1
        for iLine, sWhat in newerPythonSyntax(readText(sPath)):
            lsBad.append("%s line %d: %s" % (sShown, iLine, sWhat))
    for sLine in lsBad: logLine("OLD PYTHON: " + sLine)
    if lsBad:
        return finding("oldpython", "fail", "NVDA 2025 runs Python 3.11, which cannot read: " + "; ".join(lsBad[:4]))
    if not iFiles: return finding("oldpython", "skip", "no NVDA add-on Python files")
    return finding("oldpython", "pass", "%s readable by NVDA 2025's Python 3.11" % countNoun(iFiles, "add-on Python file"))


def checkPageScripts():
    """A PAGE SCRIPT THAT DOES NOT PARSE IS A COMMAND THAT NEVER WORKS (kit 1.310.0). HomerView sends JavaScript to the
    page from Python strings; one stray brace in the page explorer's script made its Y command fail on every page for
    four months (GitHub issue 3, and pull request 2, which found the brace), and nothing in the build noticed, since to
    Python the script is only a string. Every triple-quoted string of a .py file that begins as a JavaScript function
    -- (() => or (function -- is given to Node's own syntax check. Without Node on this computer the check is skipped."""
    sNode = shutil.which("node")
    lsBad, iScripts = [], 0
    oScript = re.compile(r'(?:r|R)?"""\s*(\(\(\)\s*=>|\(function\b|\(async\s*\(\)\s*=>)')
    for sPath in sourceFiles():
        if not sPath.lower().endswith(".py"): continue
        sText = readText(sPath)
        for oMatch in oScript.finditer(sText):
            iEnd = sText.find('"""', oMatch.end())
            if iEnd < 0: continue
            iScripts += 1
            if not sNode: continue
            sScript = sText[oMatch.start(1):iEnd]
            iLine = sText.count("\n", 0, oMatch.start(1)) + 1
            sTemp = os.path.join(tempfile.gettempdir(), "homerPageScript-%d.js" % os.getpid())
            open(sTemp, "w", encoding="utf-8").write(sScript)
            try:
                oRun = subprocess.run([sNode, "--check", sTemp], capture_output=True, text=True, timeout=60)
                if oRun.returncode != 0:
                    sWhy = next((s for s in oRun.stderr.splitlines() if "Error" in s), "does not parse")
                    oAt = re.search(r":(\d+)\s*$", oRun.stderr.splitlines()[0]) if oRun.stderr else None
                    lsBad.append("%s, the script at line %d%s: %s" % (os.path.relpath(sPath, sRoot), iLine,
                                 (", its line %s" % oAt.group(1)) if oAt else "", sWhy.strip()))
            finally:
                try: os.remove(sTemp)
                except OSError: pass
    for sLine in lsBad: logLine("PAGE SCRIPT: " + sLine)
    if not iScripts: return finding("pagescripts", "skip", "no JavaScript page script in a Python string")
    if not sNode: return finding("pagescripts", "skip", "%s found, but Node is not on this computer to check them" % countNoun(iScripts, "page script"))
    if lsBad: return finding("pagescripts", "fail", "a page script that does not parse never runs: " + "; ".join(lsBad[:4]))
    return finding("pagescripts", "pass", "%s parsed by Node" % countNoun(iScripts, "page script"))


def issSectionEntries(sText, sSection):
    """Each entry of one section of an installer script, its continued lines joined."""
    oStart = re.search(r"(?mi)^\[%s\]\s*$" % re.escape(sSection), sText)
    if not oStart: return []
    oEnd = re.search(r"(?m)^\[[A-Za-z]+\]\s*$", sText[oStart.end():])
    sBody = sText[oStart.end(): oStart.end() + oEnd.start()] if oEnd else sText[oStart.end():]
    lsEntries, sCurrent = [], ""
    for sLine in sBody.splitlines():
        sStrip = sLine.strip()
        if not sStrip or sStrip.startswith(";") or sStrip.startswith("#"):
            continue
        sCurrent += " " + sStrip.rstrip("\\")
        if not sStrip.endswith("\\"): lsEntries.append(sCurrent.strip()); sCurrent = ""
    if sCurrent.strip(): lsEntries.append(sCurrent.strip())
    return lsEntries


def issField(sEntry, sName):
    oMatch = re.search(r"(?i)(?:^|;)\s*" + sName + r':\s*("(?:[^"]|"")*"|[^;]+)', sEntry)
    return oMatch.group(1).strip().strip('"') if oMatch else ""


# WHAT THE INSTALLER RUNS, IT INSTALLS (1.72.55, 15 October 2026). DbDo 1.0.287's finish page never offered the JAWS
# scripts, on a computer with JAWS running: its installer asked installScreenReaderSupport.cmd for their state, and no
# Source: line installed that script, so the question had no one to answer it and both screen reader boxes were hidden.
# Its mpv box ran installMpv.cmd, which the build never copied from the kit. HomerScribe failed the same way on 24
# September. Every Filename under {app} in [Icons], [Run] and [UninstallRun] must match a Source: line's installed path, and a
# script it names must be in the project.
def checkShipped():
    """Every program the installer runs is one the installer puts there."""
    lsBad, iRuns = [], 0
    for sIss in glob.glob(os.path.join(sRoot, "*_setup.iss")):
        sText = readText(sIss)
        dDefines = dict(re.findall(r'(?m)^\s*#define\s+(\w+)\s+"([^"]*)"', sText))
        def resolve(sValue):
            return re.sub(r"\{#(\w+)\}", lambda oMatch: dDefines.get(oMatch.group(1), oMatch.group(0)), sValue)
        lsInstalled = []
        for sEntry in issSectionEntries(sText, "Files"):
            sSource, sDest = resolve(issField(sEntry, "Source")), resolve(issField(sEntry, "DestDir"))
            if not sSource or not sDest or "external" in issField(sEntry, "Flags").lower(): continue
            sSource = sSource.replace("/", "\\")
            lsInstalled.append((sDest.rstrip("\\") + "\\" + sSource.split("\\")[-1], sSource))
        # [Icons] too (15 October 2026): HomerScribe's documentation shortcut named {app}\help\ReadMe.htm, which no
        # Source: line installs, so it was never made.
        for sSection in ("Icons", "Run", "UninstallRun"):
            for sEntry in issSectionEntries(sText, sSection):
                sFile = resolve(issField(sEntry, "Filename")).replace("/", "\\")
                if not sFile.lower().startswith("{app}\\"): continue
                iRuns += 1
                lsMatch = [sSource for sPattern, sSource in lsInstalled if fnmatch.fnmatch(sFile.lower(), sPattern.lower())]
                if not lsMatch:
                    lsBad.append("%s runs %s, but no Source: line installs it" % (os.path.basename(sIss), sFile))
                    continue
                sRelative = sFile[len("{app}\\"):]
                # The installer writes backslashes; the path is built with os.sep so the test reads the same anywhere.
                if sRelative.lower().startswith("scripts\\") and not os.path.isfile(os.path.join(sRoot, *sRelative.split("\\"))):
                    lsBad.append("%s runs %s, but %s is not in the project (the build copies kit scripts it names)" % (os.path.basename(sIss), sFile, sRelative))
    lsBad = sorted(set(lsBad), key=str.lower)
    for sLine in lsBad: logLine("SHIPPED: " + sLine)
    if lsBad:
        return finding("shipped", "fail", "%s: %s" % (countNoun(len(lsBad), "program the installer runs is", "programs the installer runs are") + " not installed", "; ".join(lsBad[:4])))
    if not iRuns: return finding("shipped", "skip", "the installer runs nothing from its own folder")
    return finding("shipped", "pass", "%s, each installed by a Source: line" % countNoun(iRuns, "program the installer runs", "programs the installer runs"))


def checkKeys():
    """Alt+Control is reserved, and one dialog must not claim a letter twice."""
    lsBad = []
    # The project's own .inix files only, as for the sources: FileDir's
    # pre-kit Hotkeys.inix at the top, superseded by configs\Hotkeys.inix,
    # still named keys the program no longer has (1.43.15).
    lsNamedInix = namedByProject()
    lsInix = [s for s in glob.glob(os.path.join(sRoot, "*.inix"))
              if lsNamedInix is None or isNamed(os.path.relpath(s, sRoot), lsNamedInix)]
    for sPath in sourceFiles() + lsInix:
        sText = readText(sPath)
        if isLibrary(sPath, sText): continue
        sText = codeLines(sText)
        sBase = os.path.basename(sPath)
        # An ampersand in Python is not an access key unless the file builds
        # WinForms controls (through pythonnet). An NVDA add-on's "&" is prose
        # or an operator, and HomerView's eight source files were being read
        # for trigger letters they cannot have.
        bCaptions = sPath.lower().endswith(".cs") or "System.Windows.Forms" in sText
        # ALT+CONTROL IS FOR DESKTOP SHORTCUTS -- with one family excepted (25 Sep
        # 2026): the navigation keys. Alt+Control with an arrow, Home, End, Page
        # Up or Page Down moves a cursor inside a window and takes nothing from
        # the desktop, which uses letters. A desktop shortcut's own letter --
        # Alt+Control+D opens DbDo -- is the sanctioned use and is not in source.
        lsNavigation = ("arrow", "arrows", "up", "down", "left", "right", "home", "end",
                          "pageup", "pagedown", "uparrow", "downarrow", "leftarrow", "rightarrow")
        # THE WHOLE COMBINATION IS READ (1.43.18): Alt+Control+Shift+H, not
        # "Alt+Control+Shift" with Shift taken for the key. And in Python the
        # keys are the gestures NVDA binds -- "kb:alt+control+shift+h" --
        # rather than every mention in a message or a docstring: HomerView
        # tells its user "Press Alt+Control+Shift+H" in eight places, and a
        # docstring still named a key the add-on no longer binds.
        if sPath.lower().endswith(".py"):
            lsCombos = ["+".join(p.capitalize() for p in s.split("+"))
                        for s in re.findall(r"(?i)\bkb:((?:alt\+control|control\+alt)(?:\+shift)?\+[^\"'\s,\]]+)", sText)]
        else:
            lsCombos = re.findall(r"\b(?:Alt\+Control|Control\+Alt)(?:\+Shift)?\+\w+", sText)
        for sKey in lsCombos:
            # A MODIFIER NAMED IN PROSE IS NOT A KEY (1 November 2026): "Alt+Control+Shift
            # with an arrow" names a set of modifiers, and the pattern took Shift for the
            # key. Number Pad 5 (NumPad5, Clear) is a navigation key with the arrows: the
            # screen readers' table keys use it to read the cell.
            sLast = sKey.rsplit("+", 1)[1].lower()
            if sLast in ("shift", "alt", "control", "ctrl"): continue
            # Number-pad 1 to 9, as NVDA names them, are Home, the arrows and the page keys with NumLock off
            # (2 November 2026): DbDo's NVDA add-on binds Alt+Control with them for the same table keys.
            if sLast in lsNavigation or sLast in ("numpad5", "clear", "number", "numpad") or re.match(r"^numpad[1-9]$", sLast): continue
            # The app's own desktop shortcut, as its installer declares it,
            # is the sanctioned use: FileDir's Hotkeys.inix lists Alt+Control+F
            # because that is how FileDir is opened, and HomerView's NVDA
            # add-on binds Alt+Control+Shift+H, its own shortcut's key.
            if normalizeKey(sKey) == desktopShortcut(): continue
            lsBad.append("%s: %s is reserved for Windows desktop shortcuts" % (sBase, sKey))
        # ACCESS LETTERS COMPETE ONLY WHERE THEY ARE PRESSED.
        #
        # A letter belongs to one menu or one dialog: File's O and Edit's O are
        # two different keys in two different places, and both are right.
        # Counting every "&X" in a source file works for an app with a single
        # dialog and fails every app with a menu bar -- DbDo, 175 items in eight
        # menus, produced 26 "problems", none of them real.
        #
        # So each label is counted against where it appears: the named container
        # when the call has one -- addItem(miFile, "&Open...") -- and otherwise
        # the method building that window. Labels in two different methods never
        # compete, because a person never sees them at once.
        dByOwner = {}
        sMethod = "(file)"
        if not bCaptions: sText = ""
        for sLine in sText.splitlines():
            oDef = re.match(r"\s{0,8}(?:public |private |internal |protected |static |override |virtual |async )+[\w<>\[\],\s\.]+?\s(\w+)\s*\(", sLine)
            # A PYTHON FUNCTION IS A WINDOW'S BUILDER TOO (1.43.0). Only a def at
            # the left margin starts a new owner: a nested def is a handler
            # inside the dialog being built, and its captions belong with it.
            # Without this, all of urlCheck.py's 7,000 lines were one owner.
            if not oDef: oDef = re.match(r"(?:async )?def (\w+)\s*\(", sLine)
            # A METHOD WITH NO MODIFIER STARTS AN OWNER TOO (1.43.14). FileDir
            # declares its handlers as "void menuEditRename_Click(object sender,
            # EventArgs e) {" at the left margin, with no public or private, and
            # none of them was seen: every caption after Delete_Recycle was
            # counted as Delete_Recycle's, 39 false "claimed twice" in one file.
            # A type and a name before "(", with no "=" ahead of it and not a
            # statement keyword, is a declaration.
            if not oDef:
                oDecl = re.match(r"\s{0,8}([\w<>\[\],\.]+)\s+(\w+)\s*\(", sLine)
                if oDecl and oDecl.group(1) not in lsNotTypes and "=" not in sLine[:oDecl.end()]:
                    oDef = re.match(r"\s{0,8}[\w<>\[\],\.]+\s+(\w+)\s*\(", sLine)
            if oDef: sMethod = oDef.group(1)
            # A CAPTION IS SHORT. An ampersand inside a sentence of help text is
            # prose that happens to hold the character; a control's caption is
            # a few words. Only strings of forty characters or fewer are read
            # as captions, so prose stops being counted as trigger letters.
            # An HTML entity -- &amp; &lt; &nbsp; -- is not a trigger letter
            # (1.43.0): a program that writes HTML reports is full of them.
            # A MENU ITEM'S VARIABLE NAMES ITS MENU (1.43.14). FileDir builds its
            # whole menu bar in one constructor with menuEditTagAll =
            # menu_Helper("Tag &All", ...) and menuHelpAbout =
            # menu_Helper("&About", ...): Tag All and About are in different
            # menus, and counting them in one owner made 16 false clashes. An
            # assignment to menuEdit... or miEdit... puts the caption in the
            # Edit menu; to menuEdit itself, on the menu bar.
            sLineOwner = ""
            oAssign = re.match(r"\s*(?:[\w<>\[\]]+\s+)?(?:this\.)?(menu|mi)([A-Z][a-z0-9]+)(\w*)\s*=", sLine)
            if oAssign:
                sLineOwner = "menu bar" if oAssign.group(3) == "" else "menu " + oAssign.group(2)
            # THE SAME CAPTION TWICE IS ONE CLAIM (1.43.14). Code that shows
            # ButtonDialog(..., {"&No", "&Yes"}) and then tests case "&No" or
            # sChoice == "&User" names one button several times; only two
            # DIFFERENT captions with one letter compete. Each letter keeps the
            # set of captions that claim it.
            for oHit in re.finditer(r'(?:\b\w+\(\s*(\w+)\s*,\s*)?"(?=([^"]{0,40})")[^"&]*&(?![A-Za-z]+;|#\d+;)([A-Za-z])', sLine):
                # The first argument names a menu only when it looks like one --
                # miFile, menuMain. A title or a prompt passed first, such as
                # promptText(sTitle, "&Question"), is not a container, and two
                # dialogs that both take sTitle are two dialogs.
                sArg = oHit.group(1) or ""
                sOwner = sArg if re.match(r"(mi|menu|m)[A-Z]", sArg) or sArg.lower().startswith("menu") else (sLineOwner or sMethod)
                sLetter = oHit.group(3).lower()
                sCaption = oHit.group(2).replace("&", "").strip().lower()
                dByOwner.setdefault(sOwner, {}).setdefault(sLetter, set()).add(sCaption)
        for sOwner in sorted(dByOwner):
            for sLetter, setCaptions in sorted(dByOwner[sOwner].items()):
                iCount = len(setCaptions)
                if iCount > 1:
                    lsBad.append("%s: the access key %s is claimed %d times in %s"
                                 % (sBase, sLetter, iCount, sOwner))
    for sLine in lsBad: logLine("KEYS: " + sLine)
    if lsBad:
        return finding("keys", "fail", "%s; every one is in the log" %
                       countNoun(len(lsBad), "key problem"))
    return finding("keys", "pass", "0 reserved combinations, 0 access keys claimed twice")


def checkLaunchWords():
    """ONE NAME, ONE SENTENCE IN EVERY LAUNCH APP (1.221.0, the author's ruling of 12 November 2026: the same command has
    the same name, description and binding in every launch app). Browse local source, Choose output directory, Use
    configuration and View output directory do the same thing in 2htm, BatCon, extCheck, HomerScribe, urlCheck and
    urlFido, so each takes the kit's sentence, passed as "" to LaunchDialog; an app that words its own fails. Source
    paths and Output directory say what the app reads and writes, so their tips are its own."""
    lsHits = []
    for sPath in sourceFiles():
        if not sPath.lower().endswith((".cs", ".py")): continue
        if os.path.dirname(os.path.abspath(sPath)) != os.path.abspath(sRoot): continue
        sText = readText(sPath)
        for sCall, lsWhich in (("addSourceBand", [(2, "Browse local source")]), ("addOutputBand", [(2, "Choose output directory")]),
                               ("addOperationBands", [(3, "Use configuration"), (5, "View output directory")])):
            for oCall in re.finditer(r"\b" + sCall + r"\s*\(", sText):
                lsArgs, sCur, iDepth, sQuote, k = [], "", 1, "", oCall.end()
                while k < len(sText) and iDepth:
                    ch = sText[k]
                    if sQuote:
                        if ch == "\\": sCur += sText[k:k + 2]; k += 2; continue
                        if ch == sQuote: sQuote = ""
                    elif ch in "\"'": sQuote = ch
                    elif ch in "([{": iDepth += 1
                    elif ch in ")]}":
                        iDepth -= 1
                        if not iDepth: break
                    elif ch == "," and iDepth == 1: lsArgs.append(sCur.strip()); sCur = ""; k += 1; continue
                    sCur += ch; k += 1
                lsArgs.append(sCur.strip())
                for iArg, sLabel in lsWhich:
                    if iArg < len(lsArgs) and lsArgs[iArg] not in ('""', "''", "null", "None"):
                        lsHits.append("%s: %s has its own tip, %s; pass \"\" for the kit's sentence" % (os.path.basename(sPath), sLabel, lsArgs[iArg][:60]))
    # THE STANDARD SWITCHES IN THE KIT'S WORDS (1.258.0, 18 November 2026). The 12 November alignment of -f, -u, -v, -d
    # and -h never reached four apps' repositories, and nothing failed: their help still said "exit" in one, "Overwrite
    # an existing csv" in another. A launch app's own code must now name each switch's sentence -- LaunchDialog's
    # constant, or its words -- read from the kit's Lbc.cs.
    lsLaunchCode = [p for p in sourceFiles() if p.lower().endswith((".cs", ".py")) and os.path.dirname(os.path.abspath(p)) == os.path.abspath(sRoot)]
    if any(re.search(r"\baddOperationBands\s*\(", readText(p)) for p in lsLaunchCode):
        try:
            import kind
            sKitLbc = os.path.join(kind.findKit([sRoot]) or "", "exec", "CSharp", "Lbc.cs")
        except Exception:
            sKitLbc = ""
        if sKitLbc and os.path.isfile(sKitLbc):
            sLbc = readText(sKitLbc)
            sCode = "\n".join(readText(p) for p in lsLaunchCode)
            for sConst, sSwitch in (("forceSwitch", "-f"), ("useConfigSwitch", "-u"), ("viewOutputSwitch", "-v"), ("defaultSettingsSwitch", "-d"), ("helpSwitch", "-h")):
                oConst = re.search(r"public const string " + sConst + r'\s*=\s*"((?:[^"\\]|\\.)*)"', sLbc)
                if not oConst: continue
                if ("LaunchDialog." + sConst) not in sCode and oConst.group(1) not in sCode:
                    lsHits.append("%s is not in the kit's words, \"%s\"; use LaunchDialog.%s" % (sSwitch, oConst.group(1)[:50], sConst))
        else:
            logLine("launch words: the kit's Lbc.cs was not found, so the switches were not compared")
    if not lsHits:
        return finding("launch words", "pass" if any(re.search(r"\baddOperationBands\s*\(", readText(p)) for p in sourceFiles() if p.lower().endswith((".cs", ".py"))) else "skip",
                       "the standard launch controls use the kit's sentences" )
    for sHit in lsHits: logLine("launch words: " + sHit)
    return finding("launch words", "fail", "; ".join(lsHits))


def checkReaderKeys():
    """THE READER'S OWN KEYS STAY THE READER'S (1.259.0, 18 November 2026). Homer never breaks a screen reader's key
    (the author's rule of 2 November 2026), and data\\KeyOwnership.inix marks JAWS's voice-rate keys, its mouse keys
    and the like "never bind". The suite's key gate reads only SuiteCommands.inix, so DbDo's grid keys, handled outside
    the router, went unread: Column Top and Column Bottom took Alt+Control+PageUp and PageDown, JAWS's temporary voice
    rate, and DbDo's JAWS key map handed them on, though Control+Home and Control+End did the same thing. This reads
    the app's own key file -- configs\\Hotkeys.inix, or the [Hotkeys] section of configs\\<App>.inix -- and fails a
    key that KeyOwnership.inix gives to Windows or a reader everywhere and does not approve. HomerView, which runs in
    the reader's own browser and adds keys only where its reader has none, is left to the suite gate."""
    if appName().lower() == "homerview": return finding("reader keys", "skip", "HomerView's keys are checked by the suite gate")
    lsFiles = [os.path.join(sRoot, "configs", "Hotkeys.inix"), os.path.join(sRoot, "configs", appName() + ".inix")]
    dKeys = {}
    for sPath in lsFiles:
        if not os.path.isfile(sPath): continue
        sSection = ""
        for sLine in readText(sPath).splitlines():
            sTrim = sLine.strip()
            if not sTrim or sTrim.startswith(";"): continue
            if sTrim.startswith("[") and sTrim.endswith("]"): sSection = sTrim[1:-1].strip().lower(); continue
            if os.path.basename(sPath).lower() != "hotkeys.inix" and sSection != "hotkeys": continue
            if "=" not in sTrim: continue
            sName, sValue = sTrim.split("=", 1)
            for sKey in re.split(r"\s+or\s+", sValue.split(",")[0].strip()):
                if sKey.strip(): dKeys.setdefault(sKey.strip().lower(), []).append(sName.strip())
    if not dKeys: return finding("reader keys", "skip", "no key file in configs")
    try:
        import kind
        sOwnership = os.path.join(kind.findKit([sRoot]) or "", "data", "KeyOwnership.inix")
    except Exception:
        sOwnership = ""
    if not os.path.isfile(sOwnership): return finding("reader keys", "skip", "the kit's KeyOwnership.inix was not found")
    lsBad = []
    sKey, dNow = "", {}
    lsEntries = []
    for sLine in readText(sOwnership).splitlines() + ["[end]"]:
        sTrim = sLine.strip()
        if sTrim.startswith("[") and sTrim.endswith("]"):
            if sKey: lsEntries.append((sKey, dNow))
            sKey, dNow = (sTrim[5:-1].strip() if sTrim.lower().startswith("[key ") else ""), {}
        elif "=" in sTrim and not sTrim.startswith(";"):
            sName, sValue = sTrim.split("=", 1); dNow[sName.strip().lower()] = sValue.strip()
    for sOwned, dOwner in lsEntries:
        if dOwner.get("kind", "") not in ("system", "reader global") or dOwner.get("disposition", "").startswith("approved"): continue
        lsNames = dKeys.get(sOwned.lower())
        if lsNames: lsBad.append("%s binds %s, %s's %s (%s)" % (", ".join(lsNames), sOwned, dOwner.get("owner", ""), dOwner.get("what", ""), dOwner.get("disposition", "")))
    # A KEY JAWS OWNS EVERYWHERE IS NEVER HANDED ON BY HAND. DbDo's key map passed Alt+Control+PageUp and PageDown to
    # DbDo with lines of its own, so JAWS lost its voice rate there; only the kit's pass-through block, written by tidy
    # from passThrough=yes, may hand such a key on.
    sJkm = os.path.join(sRoot, "scripts", "jaws", appName() + ".jkm")
    if os.path.isfile(sJkm):
        dGlobal = dict((s.lower(), d) for s, d in lsEntries if d.get("kind", "") == "reader global" and "jaws" in d.get("owner", "").lower() and d.get("passthrough", "").lower() != "yes")
        # A SCRIPT THAT FALLS BACK TO JAWS'S OWN IS NOT A TAKING (22 November 2026). EdSharp's latex-access scripts sit
        # on Alt+Control+PageUp and PageDown: in a math matrix they read the row or column, and everywhere else they
        # perform JAWS's own voice-rate script, so JAWS's key still does what JAWS says. A line naming a script of the
        # app's own whose body ends in PerformScript is logged as kept; TypeCurrentScriptKey and SilentKey, which hand
        # the key on, still fail.
        dWraps = {}
        sJawsDir = os.path.dirname(sJkm)
        for sJss in os.listdir(sJawsDir):
            if not sJss.lower().endswith(".jss"): continue
            for oMatch in re.finditer(r"(?ims)^\s*Script\s+(\w+)\s*\((.*?)^\s*EndScript", readText(os.path.join(sJawsDir, sJss))):
                if re.search(r"(?i)\bPerformScript\b", oMatch.group(2)) and not re.search(r"(?i)\bTypeCurrentScriptKey\b|\bTypeKey\b", oMatch.group(2)): dWraps[oMatch.group(1).lower()] = True
        for sLine in readText(sJkm).splitlines():
            sTrim = sLine.strip()
            if not sTrim or sTrim.startswith((";", "[")) or "=" not in sTrim: continue
            sJkmKey, sScript = [s.strip() for s in sTrim.split("=", 1)]
            if sJkmKey.lower() in dGlobal and sScript.lower() in dWraps:
                logLine("reader keys: kept %s=%s, which falls back to JAWS's own %s" % (sJkmKey, sScript, dGlobal[sJkmKey.lower()].get("what", "")))
                continue
            if sJkmKey.lower() in dGlobal:
                lsBad.append("%s.jkm hands %s to the app, taking JAWS's %s" % (appName(), sJkmKey, dGlobal[sJkmKey.lower()].get("what", "")))
    if not lsBad: return finding("reader keys", "pass", "no key of Windows's or a reader's own is bound")
    for sBad in lsBad: logLine("reader keys: " + sBad)
    return finding("reader keys", "fail", "; ".join(lsBad))


def checkColors():
    """SYSTEM COLORS, NOT FIXED ONES (1.426.0, from Community-Access's desktop accessibility skills: "Never hardcode
    colors"). A control given a fixed back or fore color keeps it when a low-vision user turns on a Windows contrast
    theme, so text can vanish into its background. Lbc and the kit's classes use the system's colors; this warns when
    an app's own code sets a fixed one. A warning, not a failure: a color may be deliberate, and a person decides."""
    lsHits = []
    reCs = re.compile(r"\b(?:Back|Fore)Color\s*=\s*(?:System\.Drawing\.)?Color\.(?!Empty\b|Transparent\b)\w+")
    rePy = re.compile(r"\bSet(?:Background|Foreground)Colou?r\s*\(\s*(?:wx\.Colou?r\s*\(|wx\.(?:BLACK|WHITE|RED|GREEN|BLUE)\b|[\"'])")
    for sPath in sourceFiles():
        sText = readText(sPath)
        if isLibrary(sPath, sText): continue
        rePattern = reCs if sPath.lower().endswith(".cs") else rePy
        for iLine, sLine in enumerate(sText.splitlines(), 1):
            sCode = sLine.strip()
            if sCode.startswith(("//", "#", "*")): continue
            if rePattern.search(sCode): lsHits.append("%s line %d" % (os.path.relpath(sPath, sRoot), iLine))
    for sHit in lsHits: logLine("COLORS: a fixed color at " + sHit)
    if not lsHits: return finding("colors", "pass", "no fixed back or fore color in the app's own code, so contrast themes apply")
    return finding("colors", "warn", "%s %s a fixed color, which a contrast theme cannot change; use SystemColors: %s"
                   % (countNoun(len(lsHits), "line"), "sets" if len(lsHits) == 1 else "set", "; ".join(lsHits[:6])))


def checkLbcMessages():
    """EVERY DIALOG ANSWERS SHIFT+F1 AND CONTROL+SLASH (1.258.0, 18 November 2026, the author's ruling: "Shift+F1 and
    Control+Slash should work in every dialog"). A Windows message box answers neither, and six launch apps showed
    forty-four of them -- sign-in pauses, "Create it?", errors. An app's own code asks through LbcMessage.show (C#) or
    lbcnet.message (Python), which take MessageBox.Show's own arguments, or through LaunchDialog.confirmOutput and
    LbcMessage.showOnTop; the kit's LbcMessage.native is the one sanctioned Windows box, for FileDir's Yes and No."""
    lsHits = []
    for sPath in sourceFiles():
        if not sPath.lower().endswith((".cs", ".py")) or os.path.basename(sPath).lower() == "lbc.cs": continue
        if os.path.dirname(os.path.abspath(sPath)) != os.path.abspath(sRoot): continue
        for iLine, sLine in enumerate(readText(sPath).splitlines(), 1):
            sCode = sLine.strip()
            if sCode.startswith(("//", "#", "*")): continue
            if re.search(r"(?<![\w.])MessageBox\.Show\s*\(", sCode): lsHits.append("%s line %d" % (os.path.basename(sPath), iLine))
    if not lsHits:
        return finding("Lbc messages", "pass", "every message is an Lbc dialog, so Shift+F1 and Control+Slash work in it")
    for sHit in lsHits: logLine("Lbc messages: a Windows message box at " + sHit)
    return finding("Lbc messages", "fail", "%d Windows message box%s, which answer neither Shift+F1 nor Control+Slash; use LbcMessage.show: %s"
                   % (len(lsHits), "" if len(lsHits) == 1 else "es", "; ".join(lsHits[:8])))


def isConsoleProject():
    """A command-line program, with no window of its own (kit 1.310.0): its build makes it with PyInstaller's --console,
    or its built program says so in its header. The dialog keys and screen reader scripts of a windowed app do not
    apply to it."""
    sBuild = readText(os.path.join(sRoot, "build.cmd"))
    if re.search(r'(?mi)^set "pyiMode=--console"', sBuild): return True
    # THE APP'S OWN PROGRAM, NOT THE FIRST ONE FOUND (kit 1.318.0, 29 November 2026): DbDo's exec folder also holds its
    # command-line helpers 2db32.exe and 2db64.exe, which sort first, so DbDo was taken for a command-line program and its
    # dialog help keys were passed over. exec\<project>.exe is asked first; any other program only when it is missing.
    sOwn = os.path.join(sRoot, "exec", os.path.basename(os.path.normpath(sRoot)) + ".exe")
    lsExe = [sOwn] if os.path.isfile(sOwn) else [s for s in glob.glob(os.path.join(sRoot, "exec", "*.exe")) if not s.lower().endswith("_setup.exe")]
    try: return bool(lsExe) and not isWindowed(lsExe[0])
    except Exception: return False


def checkHelpKeysDocumented():
    """THE DIALOG HELP KEYS, IN THE SUITE'S WORDS, IN EVERY HOTKEYS PAGE (1.258.0, 18 November 2026). FileDir, DbDo and
    EdSharp list What This Does (Shift+F1), Where Am I (Control+Slash) and Elevate Version (F11); the six launch apps
    called the first "Say the focus tip", "the tip for the field with the focus" or "read the tip for this field", called
    F11 "Check for a newer version", and did not list Control+Slash at all. An app whose help\\Hotkeys.md exists names
    each command with its key, within a few lines of each other, as the suite's pages do."""
    sPage = os.path.join(sRoot, "help", "Hotkeys.md")
    if not os.path.isfile(sPage): return finding("help keys", "skip", "no help\\Hotkeys.md")
    if isConsoleProject(): return finding("help keys", "skip", "a command-line program has no dialogs, so no dialog help keys")
    lsLines = readText(sPage).splitlines()
    lsMissing = []
    for sName, sKey in (("Elevate Version", "F11"), ("What This Does", "Shift+F1"), ("Where Am I", "Control+Slash")):
        bFound = False
        for iAt, sLine in enumerate(lsLines):
            if sName in sLine and any(re.search(r"(?<![\w+])" + re.escape(sKey) + r"(?![\w+])", s) for s in lsLines[max(0, iAt - 2):iAt + 3]): bFound = True; break
        if not bFound: lsMissing.append("%s (%s)" % (sName, sKey))
    if not lsMissing: return finding("help keys", "pass", "Hotkeys.md names Elevate Version, What This Does and Where Am I with their keys")
    return finding("help keys", "fail", "help\\Hotkeys.md does not name " + ", ".join(lsMissing) + " in the suite's words")


def checkConversions():
    """ONE COPY OF EVERY CONVERSION (1.74.0): an app converts files only through the kit's Conversion.

    Scans the app's own .cs files for private conversion code -- its own Pandoc finder, a 2htm call, an
    Office COM object, pymupdf4llm -- which the kit's Conversion.cs and exec\\conversions.inix replace.
    An app the manifest lists in conversionsMoved= (data\\SuiteCommands.inix, [Suite]) fails on any such
    line; any other app gets a warning that counts them, until its move.

    THE WHOLE CONVERSION BUNDLE (1.87.5): an app whose build compiles Conversion compiles all of
    ConversionMedia, ConversionPage, Media, Table and Voice too, so the same conversion is the same in
    every app -- a transcript, speech, the page form -- rather than missing where a file was left out.
    """
    sApp = os.path.basename(os.path.normpath(sRoot))
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    if not sKit or os.path.normcase(os.path.abspath(sKit)) == os.path.normcase(os.path.abspath(sRoot)):
        return finding("conversion", "skip", "this is the kit, whose Conversion.cs is the shared copy" if sKit else "the kit was not found")
    lsMoved = []
    sManifest = os.path.join(sKit, "data", "SuiteCommands.inix")
    if os.path.isfile(sManifest):
        oMatch = re.search(r"(?im)^\s*conversionsMoved\s*=\s*(.*)$", readText(sManifest))
        if oMatch: lsMoved = [s.strip().lower() for s in oMatch.group(1).split(",") if s.strip()]
    lsPatterns = [(r"pandoc\.exe", "its own Pandoc finder"), (r"2htm\.exe", "a 2htm call"),
                  (r"\"(Word|Excel|PowerPoint)\.Application\"", "an Office COM object"), (r"pymupdf4llm", "its own PDF reader"),
                  # ONLY VALID CONVERSIONS (1.220.0, the author's ruling of 12 November 2026): a picker of target formats
                  # lists what the chosen sources can become -- Conversion.targetsForPaths -- never every format.
                  (r"\ballTargets\s*\(", "a target list of every format; offer only what the sources can become, by Conversion.targetsForPaths")]
    lsHits = []
    for sPath in sourceFiles():
        if not sPath.lower().endswith(".cs"): continue
        if os.path.dirname(os.path.abspath(sPath)) != os.path.abspath(sRoot): continue
        for iLine, sLine in enumerate(readText(sPath).splitlines(), 1):
            if sLine.strip().startswith("//"): continue
            # NOT A CONVERSION (1.76.0): Office used for something else, such as Word's spelling or thesaurus, is
            # marked "// homer: not a conversion -- <why>" on its line. It is logged with its reason, never counted.
            oKept = re.search(r"//\s*homer:\s*not a conversion\b(.*)$", sLine, re.I)
            if oKept:
                logLine("conversion: %s line %d kept, not a conversion%s" % (os.path.basename(sPath), iLine, oKept.group(1).rstrip()))
                continue
            for sPattern, sWhat in lsPatterns:
                if re.search(sPattern, sLine, re.I):
                    lsHits.append("%s line %d: %s" % (os.path.basename(sPath), iLine, sWhat))
    for sHit in lsHits: logLine("conversion: " + sHit)
    sBuildText = ""
    for sName in ("build.cmd", "build.ps1"):
        sPath = os.path.join(sRoot, sName)
        if os.path.isfile(sPath): sBuildText += readText(sPath) + "\n"
    sBuildText = "\n".join(l for l in sBuildText.splitlines() if not re.match(r"\s*(rem\b|::|#)", l, re.I))
    lsMissing = []
    if re.search(r"\bConversion(\.cs)?\b", sBuildText):
        for sModule in ("ConversionMedia", "ConversionPage", "Media", "Table", "Voice"):
            if not re.search(r"\b" + sModule + r"(\.cs)?\b", sBuildText): lsMissing.append(sModule)
    if lsMissing:
        logLine("conversion: the build compiles Conversion but not " + ", ".join(lsMissing))
        return finding("conversion", "fail", "the build compiles Conversion without the rest of the bundle: " + ", ".join(lsMissing))
    # QUALITY WITH CONVERSION (1.92.0): Quality.cs holds extCheck's rules, which judge every file Conversion
    # makes; an app that compiles Conversion without it still converts, with fewer checks, so this warns.
    bNoQuality = bool(re.search(r"\bConversion(\.cs)?\b", sBuildText)) and not re.search(r"\bQuality(\.cs)?\b", sBuildText)
    if not lsHits and bNoQuality:
        return finding("conversion", "warn", "the build compiles Conversion without Quality, so the files it makes are not judged by extCheck's rules; add Quality to homerModules")
    if not lsHits:
        return finding("conversion", "pass", "every conversion goes through the kit's Conversion, with the whole bundle")
    sCount = countNoun(len(lsHits), "line") + " of private conversion code"
    if sApp.lower() in lsMoved:
        return finding("conversion", "fail", sCount + "; the kit's Conversion replaces it, and the log names each one")
    return finding("conversion", "warn", sCount + ", to move to the kit's Conversion; the log names each one")


def checkSuite():
    """The Homer Suite's command and key contract, for this app (1.73.1).

    Runs the kit's scripts\\checkKeys.py with --app and --gate. An app on the
    Homer frame (its source calls MdiFrame.runOrExport) is first started with
    /exportkeys, which writes every command and key it declares and ends
    before any window appears, so what is checked is what the program really
    does. A key bound twice with no reviewed exception, a key Windows or a
    screen reader takes, or a clash the program reported fails the check.
    An app neither in the suite manifest nor on the frame is skipped.
    """
    sApp = os.path.basename(os.path.normpath(sRoot))
    # THE DEVELOPMENT KIT, FOUND AS TIDY FINDS IT (1.73.7). This took the folder of the kind.py already loaded, which
    # can be the installed kit's in Program Files, older than the development kit and without checkKeys.py, so every
    # app's suite check skipped. kind.findKit prefers the development kit beside or above the project.
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    sKitScripts = os.path.join(sKit, "scripts") if sKit else ""
    sChecker = os.path.join(sKitScripts, "checkKeys.py") if sKitScripts else ""
    if not sChecker or not os.path.isfile(sChecker):
        return finding("suite", "skip", "the kit's checkKeys.py was not found")
    sManifest = os.path.join(os.path.dirname(sKitScripts), "data", "SuiteCommands.inix")
    bInManifest = os.path.isfile(sManifest) and ("[" + sApp.lower() + " ") in readText(sManifest).lower()
    bOnFrame = any("MdiFrame.runOrExport" in readText(sPath) for sPath in sourceFiles() if sPath.lower().endswith(".cs"))
    if not bInManifest and not bOnFrame:
        return finding("suite", "skip", "%s is not in the suite manifest and not on the Homer frame" % sApp)
    # The project folder goes along, so checkKeys can confirm that each command
    # the manifest marks shared= really calls the kit's SuiteCommands (1.74.0).
    lsArgs = [sys.executable, sChecker, "--gate", "--app", sApp, "--source", sRoot]
    if bOnFrame:
        sExe = next((s for s in (os.path.join(sRoot, "exec", sApp + ".exe"), os.path.join(sRoot, sApp + ".exe")) if os.path.isfile(s)), "")
        if not sExe:
            return finding("suite", "fail", "%s is on the Homer frame but %s.exe was not found to export its keys; build first" % (sApp, sApp))
        sExport = os.path.join(sLogDir, "%s-keys-%s.inix" % (sApp, datetime.datetime.now().strftime("%Y%m%d-%H%M%S")))
        try:
            oRun = subprocess.run([sExe, "/exportkeys", sExport], cwd=os.path.dirname(sExe), capture_output=True, text=True, timeout=120)
            logLine("suite: %s /exportkeys exit %d" % (sExe, oRun.returncode))
        except Exception as oError:
            return finding("suite", "fail", "%s could not export its keys: %s" % (sApp, oError))
        if oRun.returncode != 0 or not os.path.isfile(sExport):
            return finding("suite", "fail", "%s did not export its keys (exit %d)" % (sApp, oRun.returncode))
        lsArgs.append(sExport)
    try:
        oResult = subprocess.run(lsArgs, cwd=sRoot, capture_output=True, text=True, timeout=300)
    except Exception as oError:
        return finding("suite", "fail", "checkKeys could not run: %s" % oError)
    for sLine in (oResult.stdout + oResult.stderr).splitlines():
        logLine("suite: " + sLine)
    sSummary = next((s for s in oResult.stdout.splitlines() if s.startswith("checkKeys")), "checkKeys gave no summary")
    if oResult.returncode != 0:
        return finding("suite", "fail", sSummary + " The checkKeys log in the kit's logs folder names each one.")
    # THE JAWS KEY MAP HANDS ON WHAT THE SUITE ALLOWS (1.73.5). Tidy writes those lines before every push, so a key
    # still missing here means tidy could not, and the log of that tidy says why.
    try:
        if sKitScripts not in sys.path: sys.path.insert(0, sKitScripts)
        import jawsKeys
        lsMissing = jawsKeys.missing(sRoot, sApp, os.path.dirname(sKitScripts))
    except Exception as oError:
        lsMissing = []
        logLine("suite: the JAWS key map could not be read: %s" % oError)
    if lsMissing:
        return finding("suite", "fail", "%s The JAWS key map does not hand on %s; tidy writes it, so its log says why it could not." % (sSummary, ", ".join(lsMissing)))
    return finding("suite", "pass", sSummary)


def checkSkillChecks(sKind):
    """THE KIT EATS ITS OWN COOKING (1.64.0): the checks the kit's skills carry run on
    every project the kit checks, so a skill's rules are proved on the kit's own work
    before anyone else is asked to follow them. checkDocs (homer-docs) judges the
    documents; checkDb (homer-db) each DbDo database the project holds; summarizeLogs
    (homer-build-release) reports the project's recent runs into this log. A database
    that fails fails this check; document and log findings are recorded and named, not
    a reason to stop a release."""
    try:
        import kind
        sKit = kind.findKit([sRoot])
    except Exception:
        sKit = ""
    if not sKit:
        return finding("skills", "skip", "the HomerDev kit was not found, so its skills' checks could not run")
    sSkills = os.path.join(sKit, ".claude", "skills")
    lsNotes, lsFailed = [], []

    def runSkill(sSkill, sScript, lsArgs):
        sPath = os.path.join(sSkills, sSkill, "scripts", sScript)
        if not os.path.isfile(sPath):
            lsNotes.append(sScript + " missing from " + sSkill)
            return None, ""
        try:
            oDone = subprocess.run([sys.executable, sPath] + lsArgs, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
        except Exception as oError:
            lsNotes.append(sScript + " could not run: " + str(oError))
            return None, ""
        sOut = (oDone.stdout or "") + (oDone.stderr or "")
        logLine("skill %s/%s exit %d" % (sSkill, sScript, oDone.returncode))
        for sLine in sOut.strip().splitlines()[:200]: logLine("  %s| %s" % (sScript, sLine))
        return oDone.returncode, sOut

    iCode, sOut = runSkill("homer-docs", "checkDocs.py", [sRoot] + (["--app", appName()] if sKind == "app" else []))
    # THE DOCUMENTS HAVE A VERDICT OF THEIR OWN (14 October 2026, from an audit by another AI). checkDocs' findings were
    # a note on a PASS. Its findings -- a reading grade above the target, a long page with no contents list -- are advice,
    # not a broken build, so they are a warning: counted, listed, never hidden, and not a reason to stop a release. A
    # checkDocs that could not finish is a failure.
    if iCode == 0: finding("docs", "pass", "checkDocs found nothing to report in the documents")
    elif iCode == 1:
        mCount = re.search(r"(\d+) findings? in (\d+) documents?", sOut)
        finding("docs", "warn", (("%s in %s" % (countNoun(int(mCount.group(1)), "finding"), countNoun(int(mCount.group(2)), "document"))) if mCount else "findings")
                + " from checkDocs, advice that does not block a release; the log names each")
    elif iCode is not None: finding("docs", "fail", "checkDocs ended with exit code %d before it finished; the log has its output" % iCode)
    lsDatabases = [s for s in glob.glob(os.path.join(sRoot, "**", "*.db"), recursive=True) if "\\notes\\" not in s and "/notes/" not in s]
    # THE DATABASE CHECK FAILS CLOSED (1.65.32, from an audit). checkDb is required: it exits 1 on any failure and 0
    # otherwise, so its exit code decides, not a phrase matched in its output, which a crash before the summary
    # escaped. A missing checker, a timeout or a crash is a failure too, not a note; and every database is checked,
    # where only the first twenty were, though all were counted. checkDocs and summarizeLogs stay advisory.
    for sDb in lsDatabases:
        iCode, sOut = runSkill("homer-db", "checkDb.py", [sDb])
        if iCode is None: lsFailed.append("checkDb could not run on " + os.path.relpath(sDb, sRoot))
        elif iCode != 0: lsFailed.append("checkDb fails " + os.path.relpath(sDb, sRoot) + ("" if re.search(r"\b[1-9]\d* failures?\b", sOut) else " (exit code %d, no summary: a crash)" % iCode))
    if os.path.isdir(os.path.join(sRoot, "logs")) and glob.glob(os.path.join(sRoot, "logs", "*.log")):
        runSkill("homer-build-release", "summarizeLogs.py", [os.path.join(sRoot, "logs"), "--skip=" + os.path.basename(sLogPath)])
    # THE LAUNCH DIALOG (23 October 2026). checkLaunch (homer-launch-dialog) fails a launch app -- 2htm, BatCon,
    # extCheck, HomerScribe, urlCheck, urlFido and any new one -- that does not build its dialog with the kit's
    # LaunchDialog, does not end with the Results box, or keeps a retired control; it exits 0 for any other app.
    # Retired names left in the documents are warnings in the log, not a failure.
    if sKind == "app":
        iCode, sOut = runSkill("homer-launch-dialog", "checkLaunch.py", [sRoot, "--app", appName()])
        if iCode is None: lsFailed.append("checkLaunch could not run")
        elif iCode != 0:
            lsFailed.append("checkLaunch fails the launch dialog: " + "; ".join(s[5:] for s in sOut.splitlines() if s.startswith("FAIL "))[:600])
    sRan = "checkDocs" + (", checkDb on %d database%s" % (len(lsDatabases), "" if len(lsDatabases) == 1 else "s") if lsDatabases else "") + ", checkLaunch, summarizeLogs"
    if lsFailed:
        return finding("skills", "fail", "; ".join(lsFailed) + "; the log has each finding")
    return finding("skills", "pass", "ran " + sRan + ((" -- " + "; ".join(lsNotes) + "; the log names each") if lsNotes else ""))


def checkInstallerNames():
    """ONE NAME, ONE DEFINITION (1.64.4): a function the app's installer script and the kit's
    HomerComponents.iss would both compile stops the installer's compile, as HomerView's
    did on 8 October 2026 (Duplicate identifier LABELJAWS). Checked here, before Inno."""
    sIss = os.path.join(sRoot, appName() + "_setup.iss")
    if not os.path.isfile(sIss): return finding("installer", "skip", "no %s_setup.iss" % appName())
    sAppText = readText(sIss)
    if "HomerComponents.iss" not in sAppText: return finding("installer", "pass", "does not include the kit's components")
    try:
        import kind
        sKit = kind.findKit([sRoot])
        sComponents = os.path.join(sKit, "templates", "HomerComponents.iss") if sKit else ""
        if not os.path.isfile(sComponents): return finding("installer", "skip", "the kit's HomerComponents.iss was not found")
        lsClash = kind.issFunctionClashes(sAppText, readText(sComponents))
    except Exception as oError:
        return finding("installer", "skip", "could not compare: %s" % oError)
    if lsClash:
        return finding("installer", "fail", "%s defined both here and in the kit's components: %s; remove this copy, since the kit's copy is the one every installer shares" % (countNoun(len(lsClash), "function") if "countNoun" in globals() else str(len(lsClash)) + " functions", ", ".join(lsClash)))
    return finding("installer", "pass", "no function is defined both here and in the kit's components")


def localNames():
    """The lines of LocalFiles.txt, lowercased, with / for \\ (1.469.3)."""
    lsNames = []
    sPath = os.path.join(sRoot, "LocalFiles.txt")
    if os.path.isfile(sPath):
        for sLine in readText(sPath).splitlines():
            sLine = sLine.strip()
            if sLine and not sLine.startswith("#"): lsNames.append(sLine.replace("\\", "/").lstrip("/").lower())
    return lsNames


def isLocalName(sFile, lsLocal):
    """Whether a carried file is named by a LocalFiles.txt line: the file itself, a folder holding it, or a pattern."""
    sRel = os.path.relpath(sFile, sRoot) if os.path.isabs(sFile) else sFile
    sRel = sRel.replace("\\", "/").lower()
    for sName in lsLocal:
        if sName.endswith("/"):
            if sRel.startswith(sName) or ("/" + sName) in ("/" + sRel): return True
        elif any(c in sName for c in "*?["):
            if fnmatch.fnmatch(sRel, sName) or fnmatch.fnmatch(os.path.basename(sRel), sName): return True
        elif sRel == sName: return True
    return False


def declaredNames():
    """The lines of RepoFiles.txt and LocalFiles.txt, lowercased, with / for \\."""
    lsNames = []
    for sList in ("RepoFiles.txt", "LocalFiles.txt"):
        sPath = os.path.join(sRoot, sList)
        if os.path.isfile(sPath):
            for sLine in readText(sPath).splitlines():
                sLine = sLine.strip()
                if sLine and not sLine.startswith("#"): lsNames.append(sLine.replace("\\", "/").lower())
    return lsNames


def knownDebt(sKey):
    """The entries of the kit's conformanceBacklog.inix for this project under sKey
    (folders or shared), lowercased, and the plan -- the known departures that are
    reported rather than failed."""
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    for sDir in (os.path.join(sKit, "scripts"), os.path.dirname(os.path.abspath(__file__))):
        sPath = os.path.join(sDir, "conformanceBacklog.inix")
        if not os.path.isfile(sPath): continue
        sSection = ""
        dFound = {}
        for sLine in readText(sPath).splitlines():
            sLine = sLine.strip()
            if not sLine or sLine.startswith(";"): continue
            if sLine.startswith("[") and sLine.endswith("]"): sSection = sLine[1:-1].lower(); continue
            if sSection == appName().lower() and "=" in sLine:
                sName, sValue = [s.strip() for s in sLine.split("=", 1)]
                dFound[sName.lower()] = sValue
        lsItems = [s.strip().lower().replace("\\", "/") for s in dFound.get(sKey, "").split(",") if s.strip()]
        return lsItems, dFound.get("plan", "")
    return [], ""


def checkLayout(sKind):
    """THE HOMER TREE (1.65.0): a top-level folder outside the standard set for the
    project's kind fails, unless RepoFiles.txt or LocalFiles.txt declares it; a
    declared one is listed in the log, for the author to confirm he wanted it.
    Folders had been added to Homer projects unasked."""
    try:
        import kind
        setStandard = kind.standardFolders(sKind)
        if kind.publishesBooks(sRoot): setStandard.add("books")   # the book tools' own folder, by convention
        if kind.publishesPages(sRoot): setStandard.add("pages")   # a folder per GitHub Page, by convention (1.65.4)
    except Exception as oError:
        return finding("layout", "skip", "kind.py has no standard folders: %s" % oError)
    lsDeclared = declaredNames()
    lsBad, lsDeclaredExtra = [], []
    for sName in sorted(os.listdir(sRoot), key=str.lower):
        # PYTHON'S OWN CACHE (9 October 2026): __pycache__ appears wherever Python runs a script and is never part of
        # a project (every .gitignore excludes it); HomerView's check failed on one in its scripts folder.
        if not os.path.isdir(os.path.join(sRoot, sName)) or sName.lower() in setStandard or sName.lower() == "__pycache__": continue
        if any(s == sName.lower() + "/" or s.startswith(sName.lower() + "/") for s in lsDeclared): lsDeclaredExtra.append(sName)
        else: lsBad.append(sName)
    for s in lsDeclaredExtra: logLine("LAYOUT: %s is not a standard Homer folder, but the project declares it; confirm it was wanted" % s)
    lsKnown, sPlan = knownDebt("folders")
    lsListed = [s for s in lsBad if s.lower() in lsKnown]
    for s in lsListed: logLine("KNOWN: folder %s, in the kit's conformance backlog -- %s" % (s, sPlan))
    lsBad = [s for s in lsBad if s.lower() not in lsKnown]
    if lsListed and not lsBad:
        return finding("layout", "pass", "%d folder%s outside the tree, all in the kit's conformance backlog: %s" % (len(lsListed), "" if len(lsListed) == 1 else "s", ", ".join(lsListed)))
    if lsBad:
        return finding("layout", "fail", "%s outside the Homer tree and declared nowhere: %s" % (countNoun(len(lsBad), "folder") if "countNoun" in globals() else str(len(lsBad)) + " folders", ", ".join(lsBad)))
    # A DECLARED EXTRA FOLDER IS A WARNING, NOT A PASS (1.80.0). Declaring a folder let a project opt out of
    # "no new folders" silently: ChatGPT's BatCon declared kit and third-party and the check passed it. It now
    # warns, so the author sees the folders and confirms them; it does not fail, since he may have approved one.
    if lsDeclaredExtra:
        return finding("layout", "warn", "%s outside the standard Homer tree, declared by the project; confirm each was wanted: %s"
                       % (countNoun(len(lsDeclaredExtra), "folder"), ", ".join(lsDeclaredExtra)))
    return finding("layout", "pass", "every top-level folder is a standard one")


def checkKitUse():
    """THE KIT IS USED, NEVER COPIED (1.80.0). A project builds against the installed kit (C:\\HomerDev or
    wherever kind.findKit finds it). A copy of the kit inside a project fails: it drifts from the real kit, its
    changes never reach the other apps, and it hides the project from every check that compares it with the kit --
    ChatGPT's BatCon carried one, and the shared, installer, skills, suite and conversion checks all skipped. A kit
    that cannot be found fails too, rather than letting those checks skip unseen."""
    if os.path.isfile(os.path.join(sRoot, "exec", "CSharp", "Lbc.cs")):
        return finding("kituse", "skip", "this is the kit")
    lsCopies = []
    for sTop, lsDirs, lsFiles in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in (".git", "notes", "logs", "__pycache__", ".venv", "venv")]
        if os.path.isfile(os.path.join(sTop, "exec", "CSharp", "Lbc.cs")) and os.path.isfile(os.path.join(sTop, "exec", "conversions.inix")) \
                and os.path.normcase(os.path.abspath(sTop)) != os.path.normcase(os.path.abspath(sRoot)):
            lsCopies.append(os.path.relpath(sTop, sRoot)); lsDirs[:] = []
    if lsCopies:
        for s in lsCopies: logLine("KIT COPY: %s holds a copy of the HomerDev kit; build against the installed kit instead" % s)
        return finding("kituse", "fail", "%s a copy of the HomerDev kit: %s; build against the installed kit, and deliver any kit change as HomerDev.zip"
                       % ("this project holds" if len(lsCopies) == 1 else "these folders hold", ", ".join(lsCopies)))
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    if not sKit:
        return finding("kituse", "fail", "the HomerDev kit was not found, so the checks that compare this project with it cannot run; "
                       "install HomerDev or set the HomerDev variable")
    return finding("kituse", "pass", "built against the kit at %s, with no copy of it in the project" % sKit)


nCopyThreshold = 0.5


def sharedFraction(sPathA, sPathB):
    """The share of the shorter file's meaningful lines that also appear in the other."""
    def meaningful(sPath):
        return [s.strip() for s in readText(sPath).splitlines() if s.strip() and not s.strip().startswith(("#", "//"))]
    lsA, lsB = meaningful(sPathA), meaningful(sPathB)
    if not lsA or not lsB: return 0.0
    if len(lsA) > len(lsB): lsA, lsB = lsB, lsA
    setB = set(lsB)
    return sum(1 for s in lsA if s in setB) / float(len(lsA))


def classBody(sText, sClass):
    """The text of class sClass in sText, from its declaration to its closing brace."""
    oMatch = re.search(r"(?m)^[ \t]*(?:public\s+|internal\s+)?(?:static\s+|sealed\s+|partial\s+|abstract\s+)*class\s+" + sClass + r"\b[^{]*\{", sText)
    if not oMatch: return ""
    iDepth, i = 1, oMatch.end()
    while iDepth and i < len(sText):
        iDepth += (sText[i] == "{") - (sText[i] == "}")
        i += 1
    return sText[oMatch.start():i]


def classMembers(sBody):
    return set(re.findall(r"(?m)^\s*(?:public|internal)\s+(?:static\s+|override\s+|virtual\s+)*[\w<>\[\],\.]+\s+(\w+)\s*\(", sBody))


def checkIssComments():
    """An installer script's [Code] lines that begin with ; stop Inno's compile (1.65.5)."""
    try:
        import kind
    except Exception as oError:
        return finding("isscode", "skip", "kind.py could not be read: %s" % oError)
    lsBad = []
    for sIss in glob.glob(os.path.join(sRoot, "*.iss")):
        for iLine in kind.issCodeSemicolons(readText(sIss)): lsBad.append("%s line %d" % (os.path.basename(sIss), iLine))
    if lsBad:
        return finding("isscode", "fail", "a line inside [Code] begins with ;, which Inno does not take as a comment there (use //): " + ", ".join(lsBad[:6]))
    return finding("isscode", "pass", "no [Code] line begins with ;")


# THE HOMER INSTALLER PATTERN, CHECKED (1.65.21, 10 October 2026). Every installer was meant to share one Finish
# page -- each component's verb (Install, Update, Reinstall) and mark decided by the kit, so pressing Enter installs
# what is missing, updates what is stale and starts the app -- and to reuse the folder of an earlier install. The
# rule lived only in the homer-installer skill, and DbDo, EdSharp and HomerView kept code of their own: DbDo's JAWS
# box said Update on every new version though its scripts had not changed, and EdSharp asked for the folder again on
# every reinstall. This check fails an installer that departs from the pattern, naming each departure.
def installerFindings(sText):
    """Departures from the Homer installer pattern (homer-installer skill), each a short sentence; empty when conformant."""
    s = sText.replace("\r\n", "\n")
    lBad = []
    def setting(sName):
        m = re.search(r"(?mi)^\s*%s\s*=\s*(.+?)\s*$" % sName, s)
        return m.group(1) if m else ""
    if not re.search(r'(?mi)^\s*#include\b.*HomerComponents\.iss', s):
        lBad.append("does not include the kit's HomerComponents.iss")
    if setting("UsePreviousAppDir").lower() not in ("yes", "true", "1"):
        lBad.append("UsePreviousAppDir is not yes, so a reinstall may not reuse the folder")
    if setting("DisableDirPage").lower() != "auto":
        lBad.append("DisableDirPage is %s, not auto, so a reinstall asks for the folder again" % (setting("DisableDirPage") or "unset"))
    sAppId = setting("AppId")
    if not sAppId or "{#" in sAppId and "AppId" not in sAppId:
        lBad.append("AppId is %s, so Inno cannot recognize an earlier install" % (sAppId or "unset"))
    # THE PROGRAM STARTS AS THE PERSON (14 October 2026, from an audit by another AI): eight apps' installers started
    # the program with Exec, which, even through cmd, runs it with the installer's elevated rights. The kit's template
    # had used ExecAsOriginalUser since 1.43.42; the apps never took it up, so the pattern now requires it.
    mStart = re.search(r"(?mis)^procedure\s+startIfAsked\b.*?^end;", s)
    if mStart and re.search(r"(?mi)^\s*Exec\s*\(", mStart.group(0)):
        lBad.append("startIfAsked starts the program with Exec, which keeps the installer's elevated rights; use ExecAsOriginalUser")
    if re.search(r"(?i)echo\s+launch\s*>", s) and not re.search(r'(?i)md\s+""\{localappdata\}', s):
        lBad.append("writes its launch marker without creating the logs folder first, so on a first install the marker is never written")
    bReaders = bool(re.search(r"(?i)_JAWS\.zip|\bnvda\b.*addon|labelJaws|labelNvda|install-jaws-settings", s))
    if bReaders:
        if re.search(r"(?m)^\s*#define\s+HomerReaderWrappersInApp", s): lBad.append("defines HomerReaderWrappersInApp, so it uses its own screen reader wrappers, not the kit's")
        if re.search(r"(?mi)^\s*function\s+readerState\b", s): lBad.append("has its own readerState in place of the kit's homerReaderState")
        if re.search(r"(?mi)^\s*function\s+(labelJaws|labelNvda|isInstallJaws|isUpdateJaws|isReinstallJaws|isInstallNvda)\b", s): lBad.append("defines its own JAWS or NVDA label or check functions, which the kit supplies")
        if "jawsSettings.version" in s: lBad.append("keeps its own JAWS version stamp instead of the kit's fingerprint")
        mRun = re.search(r"(?ms)^\[Run\]\s*\n(.*?)(?=^\[[A-Za-z]+\]\s*$)", s)
        if mRun and re.search(r"(?m)^\s*Parameters:.*--install-jaws-settings", mRun.group(1)): lBad.append("installs JAWS scripts with its own command instead of the kit's installScreenReaderSupport.cmd")
        mScript = re.search(r'(?m)^\s*#define\s+HomerReaderScript\s+"([^"]+)"', s)
        sScript = mScript.group(1) if mScript else "installScreenReaderSupport.cmd"
        mRunAll = re.search(r"(?ms)^\[Run\]\s*\n(.*?)(?=^\[[A-Za-z]+\]\s*$)", s)
        if not mRunAll or sScript not in mRunAll.group(1): lBad.append("never runs %s, the script whose state decides its screen reader boxes" % sScript)
        if re.search(r"(?i)\b(jaws)\b", s) and not re.search(r"(?i)Check:\s*(?:homerFinishRuns\s+and\s+)?isInstallJaws", s): lBad.append("offers no Install box for the JAWS scripts")
    # EVERY VERB BEFORE THE CHECKBOXES (22 November 2026, a long-standing rule Jamal restated): what is installed is asked
    # in CurStepChanged(ssPostInstall), through the kit's homerProbeAll, so the finish page appears with each Install,
    # Update or Reinstall already known and nothing is checked after it.
    if re.search(r'(?mi)^\s*#include\b.*HomerComponents\.iss', s) and not re.search(r"(?i)\bhomerProbeAll\s*\(", s):
        lBad.append("never calls homerProbeAll in CurStepChanged(ssPostInstall), so its components are first asked while the finish page is being drawn")
    # CHECKED IN ALPHABETICAL ORDER (22 November 2026, Jamal's ruling): the kit's homerProbeAll sorts what it asks; an
    # installer that speaks its own "Checking ..." lines must say them in lowercase alphabetical order too, a leading
    # "the" set aside, so how far the names have got through the alphabet says how far the checking has got.
    lsSaid = [m.group(1) for m in re.finditer(r"homerSay\('Checking ([^']+)'", s)]
    lsKeys = [re.sub(r"^the\s+", "", x.lower()) for x in lsSaid if not x.lower().startswith("which ")]
    if lsKeys != sorted(lsKeys):
        lBad.append("says its own Checking lines out of alphabetical order: " + ", ".join(lsKeys))
    # FINISH-PAGE BOXES IN ALPHABETICAL ORDER TOO (22 November 2026). The order rule was in every installer's comments,
    # but nothing checked it: FileDir listed Whisper between ffmpeg and ImageMagick, so its boxes and its installs after
    # Finish said Whisper before PDF tools, and DbDo listed the NVDA add-on before mpv. Within each group of [Run]
    # entries (Install, Update, Reinstall), the boxes named by {code:labelX} or {code:descX} must be in lowercase
    # alphabetical order; an AI model, whose name varies, is left out.
    # PDF TOOLS ARE A PYTHON PACKAGE (22 November 2026): FileDir still registered them under winget's Python 3.13, as
    # HomerDev did before 3 November, so its box offered an Update that installPdfTools could never make.
    if re.search(r"homerAdd\(\s*'PDF tools'\s*,\s*'(?!pip:)", s):
        lBad.append("registers PDF tools under a winget id instead of pip:pymupdf4llm, so its box compares Python's versions")
    mRunBoxes = re.search(r"(?ms)^\[Run\]\s*\n(.*?)(?=^\[[A-Za-z]+\]\s*$)", s)
    if mRunBoxes:
        lsGroups = [[]]
        for sRunLine in mRunBoxes.group(1).splitlines():
            if re.match(r"\s*;\s*-{3,}", sRunLine): lsGroups.append([]); continue
            mLabel = re.search(r"\{code:(?:label|desc)(\w+)\}", sRunLine)
            if mLabel and "model" not in mLabel.group(1).lower(): lsGroups[-1].append(mLabel.group(1).lower())
        for lsGroup in lsGroups:
            if lsGroup != sorted(lsGroup):
                lBad.append("lists its finish-page boxes out of alphabetical order: " + ", ".join(lsGroup))
                break
    return lBad

def checkVersionInTitle():
    """NO VERSION IN A WINDOW'S TITLE (22 November 2026, a Homer guideline at Jamal's request). A screen reader says
    the title every time the window or dialog gains the focus, and a version number there is noise to the person
    using the program. The version belongs in the documents, the help screen (F1, About) and Elevate Version (F11).
    This fails a C# line that puts a version into a form's Text or an Lbc dialog's title."""
    oTitle = re.compile(r"(?:\bnew\s+LbcDialog\s*\(|\b(?:this|form|frame|dlg\.form)\.Text\s*=|^\s*Text\s*=)[^;\n]*\b(?:BuildVersion\.Version|sVersion|ProductVersion|Application\.ProductVersion|sAppVersion)\b", re.M)
    lsBad = []
    for sPath in sourceFiles():
        if not sPath.lower().endswith(".cs"): continue
        sText = readText(sPath)
        for oMatch in oTitle.finditer(sText):
            lsBad.append("%s line %d" % (os.path.relpath(sPath, sRoot), sText.count("\n", 0, oMatch.start()) + 1))
    for s in lsBad: logLine("VERSION IN TITLE: " + s)
    if lsBad:
        return finding("version in title", "fail", "%d window or dialog title%s name the version, which the reader repeats as noise; put it in the help and About instead: %s"
                       % (len(lsBad), "" if len(lsBad) == 1 else "s", ", ".join(lsBad[:6])))
    return finding("version in title", "pass", "no window or dialog title names the version")


def checkInstaller():
    """The Homer installer pattern: the kit's HomerComponents.iss, its screen reader functions and script, and a
    remembered install folder. Each departure is named."""
    lsBad = []
    for sIss in glob.glob(os.path.join(sRoot, "*_setup.iss")):
        for sProblem in installerFindings(readText(sIss)): lsBad.append("%s %s" % (os.path.basename(sIss), sProblem))
    if lsBad:
        return finding("pattern", "fail", "the installer departs from the Homer installer pattern (homer-installer skill): " + "; ".join(lsBad[:8]))
    return finding("pattern", "pass", "the installer follows the Homer installer pattern: the kit's components, screen reader functions and a remembered folder")


def checkHeadings():
    """ONE LEVEL-ONE HEADING PER PAGE (1.65.14): every .htm beside a .md -- a page built from Markdown -- must have
    exactly one <h1>. Pandoc gave two when a Markdown file had a front-matter title and a "# " line, and many when
    it used "# " for sections; fixEncoding repairs both when a build runs it after converting its documents, and
    this check fails a page that escaped it."""
    lsBad, iPages = [], 0
    for sDir, lsDirs, lsNames in os.walk(sRoot):
        # A library's own pages are not the project's (10 October 2026): a sample's .venv held wxPython's README and
        # CHANGELOG, which failed the kit's release; folders starting with a dot, venv and site-packages are skipped.
        lsDirs[:] = [s for s in lsDirs if not s.startswith(".") and s.lower() not in ("logs", "notes", "node_modules", "packages", "work", "__pycache__", "venv", "site-packages")]
        for sName in lsNames:
            sPath = os.path.join(sDir, sName)
            if not sName.lower().endswith(".htm") or not os.path.isfile(sPath[:-4] + ".md"): continue
            iPages += 1
            iCount = len(re.findall(r"(?i)<h1\b", readText(sPath)))
            if iCount != 1: lsBad.append("%s (%d)" % (os.path.relpath(sPath, sRoot), iCount))
    if lsBad:
        return finding("headings", "fail", "%s built from Markdown without exactly one level-one heading; run the build, whose encoding pass repairs them: %s"
                       % (countNoun(len(lsBad), "page") if "countNoun" in globals() else str(len(lsBad)) + " pages", ", ".join(lsBad[:6])))
    return finding("headings", "pass", "%s built from Markdown, each with one level-one heading" % (countNoun(iPages, "page") if "countNoun" in globals() else str(iPages) + " pages"))


def checkSharedCode():
    """ONE COPY OF EVERY SHARED CLASS (1.65.0): an app's own source that duplicates a
    kit module -- the same file name, or a C# class of the same name as a kit
    class -- fails, unless it is a byte-identical copy the build made. FileDir
    compiled its own drifted Media.cs and Mpv.cs; the kit's own wheel is the one
    to use."""
    try:
        import kind
        sKit = kind.findKit([sRoot])
    except Exception:
        sKit = ""
    if not sKit or os.path.abspath(sKit) == os.path.abspath(sRoot):
        return finding("shared", "skip", "no kit to compare with, or this is the kit")
    dKitFiles, dKitClasses = {}, {}
    for sLang in ("CSharp", "Python"):
        sDir = os.path.join(sKit, "exec", sLang)
        if not os.path.isdir(sDir): continue
        for sName in os.listdir(sDir):
            sPath = os.path.join(sDir, sName)
            if not os.path.isfile(sPath): continue
            dKitFiles[sName.lower()] = sPath
            if sName.lower().endswith(".cs"):
                for sClass in re.findall(r"(?m)^\s*(?:public\s+|internal\s+)?(?:static\s+|sealed\s+|partial\s+)*class\s+(\w+)", readText(sPath)):
                    dKitClasses[sClass] = sName
    lsBad = []
    for sDir, lsDirs, lsFiles in os.walk(sRoot):
        lsDirs[:] = [s for s in lsDirs if s.lower() not in (".git", "notes", "logs", "exec", "results", "__pycache__", ".claude")]
        for sName in lsFiles:
            sLower = sName.lower()
            if not sLower.endswith((".cs", ".py")): continue
            sPath = os.path.join(sDir, sName); sRel = os.path.relpath(sPath, sRoot)
            if sRel.lower().startswith("scripts" + os.sep): continue   # the kit's tools, copied by the build
            if sLower in dKitFiles:
                if open(sPath, "rb").read() == open(dKitFiles[sLower], "rb").read(): continue
                # A COPY, OR ONLY A NAME IN COMMON (1.65.2)? A file that shares a
                # substantial part of its lines with the kit's file of the same name
                # is a drifted copy; one that shares almost none is a different
                # module with a clashing name -- logged, not failed as a copy.
                # HomerView's own paths.py and elevate.py were first reported as copies.
                nShared = sharedFraction(sPath, dKitFiles[sLower])
                if nShared >= nCopyThreshold:
                    lsBad.append((sRel.replace(os.sep, "/").lower(), "%s is a copy of the kit's %s that has drifted (%d%% of its lines shared)" % (sRel, sName, round(nShared * 100))))
                else:
                    logLine("NAME: %s has the name of the kit's %s but different code (%d%% of lines shared); a different name would avoid confusion" % (sRel, sName, round(nShared * 100)))
                continue
            if sLower.endswith(".cs"):
                sText = readText(sPath)
                for sClass in re.findall(r"(?m)^\s*(?:public\s+|internal\s+)?(?:static\s+|sealed\s+|partial\s+)*class\s+(\w+)", sText):
                    if sClass not in dKitClasses or sClass in ("App", "Program"): continue
                    # A COPY, OR ONLY A NAME IN COMMON (1.65.3), as for files: a class
                    # sharing at least half its public members with the kit's class of
                    # that name is a drifted copy; otherwise it is a different class
                    # with a clashing name. EdSharp's MdiFrame is the editor itself,
                    # over 14,000 lines sharing no member with the kit's Mdi.
                    setApp = classMembers(classBody(sText, sClass))
                    setKit = classMembers(classBody(readText(os.path.join(sKit, "exec", "CSharp", dKitClasses[sClass])), sClass))
                    iSmaller = min(len(setApp), len(setKit))
                    nShared = (len(setApp & setKit) / float(iSmaller)) if iSmaller else 0.0
                    if nShared >= nCopyThreshold:
                        lsBad.append(((sRel.replace(os.sep, "/") + ":" + sClass).lower(), "%s defines class %s, a drifted copy of the kit's %s (%d%% of members shared)" % (sRel, sClass, dKitClasses[sClass], round(nShared * 100))))
                    else:
                        logLine("NAME: %s defines class %s, a different class from the kit's %s (%d%% of members shared); a different name would avoid confusion" % (sRel, sClass, dKitClasses[sClass], round(nShared * 100)))
    lsKnown, sPlan = knownDebt("shared")
    lsListed = [s for k, s in lsBad if k in lsKnown]
    lsBad = [s for k, s in lsBad if k not in lsKnown]
    for s in lsListed: logLine("KNOWN: %s, in the kit's conformance backlog -- %s" % (s, sPlan))
    for s in lsBad: logLine("SHARED: " + s)
    if lsListed and not lsBad:
        return finding("shared", "pass", "%d known duplicate%s of kit code, all in the kit's conformance backlog with a plan" % (len(lsListed), "" if len(lsListed) == 1 else "s"))
    if lsBad:
        return finding("shared", "fail", "%d duplicate%s of kit code; the log names each, and the kit's is the one to use" % (len(lsBad), "" if len(lsBad) == 1 else "s"))
    return finding("shared", "pass", "no app source duplicates a kit module or class")


def checkBuildName():
    """THE BUILD SCRIPT IS build.cmd (1.43.55). The folder already names the
    app, so build<App>.cmd said it twice. An old name fails the check and names
    the kit's renameBuild, which renames it and every reference to it."""
    sApp = os.path.basename(sRoot)
    # The kit follows the same rule since 1.43.58: its build script is
    # build.cmd too, and its build removes buildHomerDev.cmd and .py.
    lsOld = [s for s in os.listdir(sRoot) if s.lower() in (("build" + sApp + ".cmd").lower(), ("build" + sApp + ".ps1").lower())]
    if lsOld:
        for sName in lsOld: logLine("BUILD NAME: %s should be %s" % (sName, "build" + os.path.splitext(sName)[1].lower()))
        return finding("buildname", "fail", "%s still named after the app; run the kit's scripts\\renameBuild here" % " and ".join(lsOld))
    if os.path.isfile(os.path.join(sRoot, "build.cmd")):
        return finding("buildname", "pass", "the build script is build.cmd")
    return finding("buildname", "skip", "no build script here")


def checkBuild(bBuild):
    if not bBuild:
        return finding("build", "skip", "not asked for; run with --build to make the build itself evidence")
    # THE APP'S OWN BUILD SCRIPT: build.cmd (1.43.55; before, build<App>.cmd,
    # still run if not yet renamed). Any other build*.cmd -- buildTutorials.cmd,
    # say -- is a tool, not the build; on 25 Sep 2026 this ran
    # buildTutorials.cmd with "nobump" as a script name.
    sOwn = os.path.join(sRoot, "build.cmd")
    if not os.path.isfile(sOwn): sOwn = os.path.join(sRoot, "build" + os.path.basename(sRoot) + ".cmd")
    lsBuild = [sOwn] if os.path.isfile(sOwn) else [s for s in glob.glob(os.path.join(sRoot, "build*.cmd"))
                                                     if os.path.basename(s).lower() not in ("buildtutorials.cmd",)]
    if not lsBuild:
        return finding("build", "skip", "no build script here")
    sScript = os.path.basename(lsBuild[0])
    iCode, sOut = runCommand([], sShell='"%s" nobump' % sScript)
    if iCode == 0:
        return finding("build", "pass", "%s returned 0" % sScript)
    return finding("build", "fail", "%s returned %d; its own log has the compiler output" % (sScript, iCode))


def isWindowed(sPath):
    """True when the executable's PE header names the Windows GUI subsystem."""
    try:
        binHead = open(sPath, "rb").read(4096)
        iPe = int.from_bytes(binHead[0x3C:0x40], "little")
        if binHead[iPe:iPe + 4] != b"PE\0\0": return False
        # The optional header follows the 20-byte file header; Subsystem sits
        # at the same offset, 68, in both the 32-bit and 64-bit forms.
        iSubsystem = int.from_bytes(binHead[iPe + 24 + 68:iPe + 24 + 70], "little")
        return iSubsystem == 2
    except Exception:
        return False


def checkSmoke(bBuild):
    if not bBuild:
        return finding("smoke", "skip", "not asked for; comes with --build")
    # THE PROGRAM LIVES IN exec (the Homer layout, 21 Sep 2026); an app not yet
    # moved keeps it at the top. exec is looked in first, so a stale top-level
    # copy left from before the move is never the one tested.
    lsExe = [s for s in glob.glob(os.path.join(sRoot, "exec", "*.exe")) + glob.glob(os.path.join(sRoot, "*.exe"))
             if not s.lower().endswith("_setup.exe")]
    if not lsExe:
        return finding("smoke", "skip", "no executable here to start")
    sExe = os.path.relpath(lsExe[0], sRoot)
    # A WINDOWED PROGRAM IS NOT STARTED (1.43.4). It has no console to answer
    # --help on; started here it opens its window and waits for a person, and
    # the check sat for its full fifteen-minute timeout before calling that a
    # failure. The PE header says which kind a program is.
    if isWindowed(lsExe[0]):
        return finding("smoke", "skip", "%s is a windowed program, so it is started by hand, not here" % sExe)
    iCode, sOut = runCommand([], sShell='"%s" --help' % sExe)
    if iCode == 0 and sOut.strip():
        return finding("smoke", "pass", "%s --help returned 0 and wrote %s" %
                       (sExe, countNoun(len(sOut.splitlines()), "line")))
    if iCode == 0:
        return finding("smoke", "fail", "%s --help returned 0 but said nothing" % sExe)
    return finding("smoke", "fail", "%s --help returned %d" % (sExe, iCode))


def checkAccessibility(bScan):
    """ACCESSIBILITY SCAN (5 November 2026): a windowed program is started, its window scanned with Axe.Windows --
    the rule engine of Accessibility Insights for Windows -- and closed by WM_CLOSE, nothing pressed. The verdict is a
    warning at most, never a failure: a finding is a question to review, and the report says what to check first --
    above all, never an accessible name where a label before the control, its own caption, or the window title
    already names it, which the reader would then say twice. Findings reviewed and accepted go in a11yAccepted.txt."""
    # AT EVERY PUSH, SAID ALOUD (5 November 2026, night). It had opened DbDo silently for a minute, through a
    # command-line tool that scans a whole program; the kit's axeWindow now scans the main window by its handle, says
    # why the program opens and how the scan goes every 10 seconds, and gives up after two minutes, saying so.
    if not bScan:
        return finding("accessibility", "skip", "--noscan was given")
    if os.name != "nt":
        return finding("accessibility", "skip", "scans need Windows")
    lsExe = [s for s in glob.glob(os.path.join(sRoot, "exec", "*.exe")) + glob.glob(os.path.join(sRoot, "*.exe"))
             if not s.lower().endswith("_setup.exe")]
    sApp = appName()
    lsOwn = [s for s in lsExe if os.path.splitext(os.path.basename(s))[0].lower() == sApp.lower()]
    lsExe = lsOwn or lsExe
    if not lsExe or not isWindowed(lsExe[0]):
        return finding("accessibility", "skip", "no windowed program here to scan")
    oAxe = None
    sKit = ""
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    # THE KIT'S COPY FIRST, AND SAID WHICH (9 November 2026). An app's own scripts folder came first, so an old
    # axeWindow.py left there outranked the kit's: DbDo's main window kept the fingerprint and the 5-minute rescans the
    # kit had fixed. The kit's copy wins now, and the log names the file that ran.
    for sFolder in (os.path.join(sKit, "scripts") if sKit else "", os.path.dirname(os.path.abspath(__file__))):
        if sFolder and os.path.isfile(os.path.join(sFolder, "axeWindow.py")) and os.path.isfile(os.path.join(sFolder, "axeScan.py")):
            if sFolder in sys.path: sys.path.remove(sFolder)
            sys.path.insert(0, sFolder)
            import importlib
            if "axeWindow" in sys.modules: del sys.modules["axeWindow"]
            oAxe = importlib.import_module("axeWindow")
            logLine("accessibility: axeWindow from " + os.path.abspath(getattr(oAxe, "__file__", "?")))
            break
    if oAxe is None:
        return finding("accessibility", "skip", "the kit's axeWindow.py was not found")
    oAxe.useLog(logLine)
    try:
        sVerdict, sEvidence, sReport = oAxe.scanProgramWindow(os.path.abspath(lsExe[0]), sRoot, sApp, os.path.join(sRoot, "logs"))
    except Exception as oError:
        logLine("accessibility scan: " + traceback.format_exc())
        return finding("accessibility", "skip", "the scan could not run: %s" % oError)
    return finding("accessibility", sVerdict, sEvidence)


def checkMenuLetters():
    """HOMER'S LETTER RULES IN EVERY APP (10 November 2026, strengthened the same day after a walk of DbDo's menus).
    Reads each app's menu items as the app writes them -- DbDo's addItem, EdSharp's CreateMenuItem, FileDir's
    menu_Helper -- with the menu each is added to, and checks five rules:
      1. no two items in one menu share an access letter;
      2. an access letter starts a word of the item's name, never sits inside one;
      3. an item whose key is a letter has that letter as its access letter, if it has one -- Shift or not;
      4. an item whose key is a function key, an arrow or a symbol has no access letter;
      5. a key's letter starts a word of the item's name;
      6. a caption marks at most one access letter.
    Standing exceptions, as in DbDo's audit: X for the "ex" sound, V for "voke", Z for a toggle or status; Windows' own
    keys -- Control+X, C and V, Control+Z and Y -- and the keys built on them; a letter a command family shares, as
    Proper Case keeps Upper Case's U; and Shift, which keeps a command's letter for rule 5. A failure, so a break
    stops the release; each is logged."""
    global lMenuItemsRead, lMenuNamePairs
    lItems = []   # (sMenu, sCaption, sKeys)
    setSubmenus = set()   # captions of submenus and menus, which are not commands (for checkMenuNames)
    lMenuNamePairs = []   # (sCaption, sCommand) of each DbDo addItem, for checkMenuNames
    try:
        import menuCode
    except ImportError:
        menuCode = None
        logLine("menu letters: the kit's menuCode.py was not found, so dead branches and hidden items are read too")
    for sPath in glob.glob(os.path.join(sRoot, "*.cs")):
        sText = readText(sPath)
        sCode = "\n".join(s for s in sText.splitlines() if not s.lstrip().startswith("//"))
        # THE CODE THAT RUNS (3 December 2026): a branch a constant turns off, and an item made invisible, are left out;
        # DbDo's dead Hear Text branch put Read Headed in its Say menu twice.
        if menuCode: sCode = menuCode.liveCode(sCode)
        for oMatch in re.finditer(r'addItem\((mi[A-Za-z]+),\s*"([^"]*)",\s*"([^"]*)",\s*([^,]+?),', sCode):
            if menuCode and menuCode.hidden(sCode[oMatch.end():oMatch.end() + 400]): continue
            sMenu, sCaption, sCommand, sKeys = oMatch.groups()
            lItems.append((sMenu, sCaption, sKeys.replace("Keys.", "").replace(" | ", "+").replace("|", "+").strip()))
            lMenuNamePairs.append((sCaption, sCommand))
        dParent = {}
        for sParent, sList in re.findall(r'(\w+)\.DropDownItems\.AddRange\(new ToolStripItem\[\]\s*\{([^}]*)\}', sCode):
            for sChild in re.findall(r"\w+", sList): dParent[sChild] = sParent
        for sParent, sChild in re.findall(r'(\w+)\.DropDownItems\.Add\((\w+)\)', sCode): dParent[sChild] = sParent
        for sVar, sCaption, sKeys in re.findall(r'(\w+)\s*=\s*(?:CreateMenuItem|menu_Helper)\("([^"]*)",\s*"([^"]*)"', sCode):
            lItems.append((dParent.get(sVar, ""), sCaption, sKeys))
        # SUBMENUS AND MENUS TOO (10 November 2026): a submenu's own caption -- DbDo's Say, Tools and Bulk Marking, made
        # with new ToolStripMenuItem("...") -- and each menu on the menu bar share letters with the items beside them,
        # and were not counted: Query's Say and Show Schema both had S. They carry no key.
        for sParent, sList in re.findall(r'(\w+)\.Items\.AddRange\(new ToolStrip(?:Menu)?Item\[\]\s*\{([^}]*)\}', sCode):
            for sChild in re.findall(r"\w+", sList): dParent.setdefault(sChild, "menu bar")
        for sParent, sList in re.findall(r'(\w+)\.DropDownItems\.AddRange\(new ToolStripMenuItem\[\]\s*\{([^}]*)\}', sCode):
            for sChild in re.findall(r"\w+", sList): dParent[sChild] = sParent
        for sVar, sCaption in re.findall(r'(\w+)\s*=\s*(?:new\s+\w*MenuItem|CreateMenu|menu_Helper|addMenu)\("([^"]*)"\)', sCode):
            setSubmenus.add(sCaption.replace("&", "").replace("...", "").strip())
            lItems.append((dParent.get(sVar, "menu bar" if re.match(r"^&?[A-Za-z]+$", sCaption) and sVar in re.findall(r"\w+", " ".join(re.findall(r"Items\.AddRange\([^)]*\)", sCode))) else ""), sCaption, ""))
        for sVar, sCaption in re.findall(r'(mi[A-Za-z]+)\s*=\s*addMenu\("([^"]*)"\)', sCode):
            lItems.append(("menu bar", sCaption, ""))
    lMenuItemsRead = [(sMenu, sCaption, sKeys, sCaption.replace("&", "").replace("...", "").strip() in setSubmenus) for sMenu, sCaption, sKeys in lItems]
    if not lItems:
        return finding("menu letters", "skip", "no menu items found in the app's code")
    setWindows = {"X", "C", "V", "Z", "Y"}
    def mainKey(sKeys):
        lParts = [s for s in re.split(r"\+", sKeys.split(" or ")[0].strip()) if s]
        lMain = [s for s in lParts if s not in ("Alt", "Control", "Shift", "Ctrl")]
        return lMain[-1] if lMain else ""
    def keyLetter(sKeys):
        sMain = mainKey(sKeys)
        return sMain.upper() if len(sMain) == 1 and sMain.isalpha() else ""
    def symbolKey(sKeys):
        sMain = mainKey(sKeys)
        return sMain != "" and sMain != "None" and not (len(sMain) == 1 and sMain.isalnum()) and not re.match(r"^D\d$", sMain)
    def exempt(sLetter, sPlain):
        if sLetter == "X" and re.search(r"ex", sPlain, re.I): return True
        if sLetter == "V" and re.search(r"voke", sPlain, re.I): return True
        if sLetter == "Z" and re.search(r"toggle|status", sPlain, re.I): return True
        # K FOR A LINK (1.469.1): Control+K inserts a link in Word, Google Docs, Outlook and Markdown editors, and
        # SuiteCommands.inix records EdSharp's Insert Link as a sanctioned exception, like X for Export.
        if sLetter == "K" and re.search(r"\blink\b", sPlain, re.I): return True
        if sLetter in setWindows and re.search(r"cut|copy|paste|undo|redo|repeat", sPlain, re.I): return True
        return False
    lFacts = []
    for sMenu, sCaption, sKeys in lItems:
        sPlain = sCaption.replace("&", "").replace("...", "").strip()
        lFacts.append((sPlain, keyLetter(sKeys), set(s.lower() for s in re.findall(r"[A-Za-z][A-Za-z0-9']*", sPlain))))
    def family(sLetter, sPlain):
        setWords = set(s.lower() for s in re.findall(r"[A-Za-z][A-Za-z0-9']*", sPlain))
        for sOther, sOtherLetter, setOther in lFacts:
            if sOther == sPlain or sOtherLetter != sLetter: continue
            if sLetter.lower() in [s[0] for s in setOther] and setWords & setOther: return True
        return False
    lBreaks = []
    dByMenu = {}
    for sMenu, sCaption, sKeys in lItems:
        sPlain = sCaption.replace("&", "").replace("...", "").strip()
        lInitials = [s[0].upper() for s in re.findall(r"[A-Za-z][A-Za-z0-9']*", sPlain)]
        sHot = keyLetter(sKeys)
        oAmp = re.search(r"&([^&])", sCaption)
        if len(re.findall(r"&[^&]", sCaption.replace("&&", ""))) > 1:
            lBreaks.append("%s: more than one access letter is marked in its caption" % sPlain)
        if oAmp:
            sAmp = oAmp.group(1).upper()
            if sMenu: dByMenu.setdefault(sMenu, []).append((sAmp, sPlain))
            iAt = sCaption.index("&")
            if iAt > 0 and sCaption[iAt - 1].isalnum() and not exempt(sAmp, sPlain):
                lBreaks.append("%s: access letter %s is inside a word" % (sPlain, sAmp))
            if sHot and sAmp != sHot and not exempt(sHot, sPlain):
                lBreaks.append("%s: access letter %s, but its key %s has the letter %s" % (sPlain, sAmp, sKeys, sHot))
            if symbolKey(sKeys):
                lBreaks.append("%s: key %s is not a letter, so the item takes no access letter, but it has %s" % (sPlain, sKeys, sAmp))
        if sHot and sHot not in lInitials and not exempt(sHot, sPlain) and "Shift" not in sKeys and not family(sHot, sPlain):
            lBreaks.append("%s: key %s, and %s starts none of its words" % (sPlain, sKeys, sHot))
    for sMenu, lLetters in sorted(dByMenu.items()):
        dSeen = {}
        for sAmp, sPlain in lLetters: dSeen.setdefault(sAmp, []).append(sPlain)
        for sAmp, lNames in sorted(dSeen.items()):
            if len(lNames) > 1: lBreaks.append("%s menu: access letter %s is shared by %s" % (sMenu, sAmp, "; ".join(lNames)))
    for sBreak in lBreaks: logLine("MENU LETTER: " + sBreak)
    if lBreaks:
        # A GATE, NOT A WARNING (10 November 2026): Jamal heard shared letters and a letter that was not its key's in a
        # walk of DbDo's menus, and a warning had let them through; every app passes, so a break now stops the release.
        return finding("menu letters", "fail", "%d break(s) of Homer's letter rules among %d menu items; each is in the log" % (len(lBreaks), len(lItems)))
    return finding("menu letters", "pass", "%d menu items: no letter shared in a menu, each letter starts a word and matches its key, none on a function or symbol key" % len(lItems))


lMenuItemsRead = []
lMenuNamePairs = []

def checkMenuNames():
    """HOMER'S NAME RULES FOR MENU ITEMS (3 December 2026), on the items checkMenuLetters read. Jamal heard "Jump" in a
    walk of DbDo's menus and asked that every command's name have at least two words, and that a menu, the Alternate
    Menu, Control+F1 and the hotkey list use the same name. Four rules:
      1. no two items of one menu share a name (fails the release);
      2. a menu item's caption, without its & and "...", is its command's name, which the other lists use (fails);
      3. a command's name has at least two words -- a submenu's caption and the Help menu's documents are not commands,
         and Windows' own one-word commands, New, Open, Save, Copy and the rest, keep their names (a warning: EdSharp and
         FileDir have older one-word names, each named in the log, to rename in their turn);
      4. an ellipsis means the command needs more from the person before it acts, as Microsoft's guidelines say, so
         About, Help, Options, Properties and Settings, which only show a window, take none (a warning)."""
    try:
        import menuCode
    except ImportError:
        return finding("menu names", "skip", "the kit's menuCode.py was not found")
    if not lMenuItemsRead:
        return finding("menu names", "skip", "no menu items were read")
    lBreaks, lWarnings = [], []
    dByMenu = {}
    for sMenu, sCaption, sKeys, bSubmenu in lMenuItemsRead:
        sPlain = sCaption.replace("&", "").replace("...", "").strip()
        if sMenu and sMenu != "menu bar": dByMenu.setdefault(sMenu, []).append(sPlain)
        if not bSubmenu and sMenu != "menu bar" and menuCode.oneWord(sPlain):
            lWarnings.append("%s is one word; a command's name has at least two" % sPlain)
        if sCaption.rstrip().endswith("...") and re.search(r"(^About\b|\bHelp$|\bOptions$|\bProperties$|\bSettings$)", sPlain):
            lWarnings.append("%s has an ellipsis, but it only shows a window" % sPlain)
    for sMenu, lNames in sorted(dByMenu.items()):
        dSeen = {}
        for sName in lNames: dSeen.setdefault(sName.lower(), []).append(sName)
        for sKey, lSame in sorted(dSeen.items()):
            if len(lSame) > 1: lBreaks.append("%s menu: %s appears %d times" % (sMenu, lSame[0], len(lSame)))
    for sCaption, sCommand in lMenuNamePairs:
        sPlain = sCaption.replace("&", "").replace("...", "").strip()
        if sPlain != sCommand: lBreaks.append("the menu says %s, but the command is named %s" % (sPlain, sCommand))
    for sLine in lBreaks: logLine("MENU NAME: " + sLine)
    for sLine in lWarnings: logLine("MENU NAME (warning): " + sLine)
    if lBreaks:
        return finding("menu names", "fail", "%d break(s) of Homer's name rules; each is in the log" % len(lBreaks))
    if lWarnings:
        return finding("menu names", "warn", "%d name(s) to look at -- one word, or an ellipsis on a command that only shows a window; each is in the log" % len(lWarnings))
    return finding("menu names", "pass", "%d menu items: no name twice in a menu, every caption its command's name, every command two words or more" % len(lMenuItemsRead))


def checkDescriptions():
    """ONE VOICE IN EVERY DESCRIPTION (17 November 2026). The Key Describer, the Alternate Menu and Hotkeys.md read
    each command's description aloud, so the suite words them alike: an instruction that begins with its verb ("Say
    the current item's name"), with "the" before "current", no slash for "or", no exclamation mark, and short enough to
    hear in one breath. Jamal heard "Say date and time of current item" beside "Say the current item's size", and
    HomerView's "Says ..." beside every other app's "Say ...". This reads the app's key file and warns, never fails:
    a description is a judgment, and the log names each line to look at."""
    sApp = os.path.basename(os.path.normpath(sRoot))
    sKeyFile = os.path.join(sRoot, "configs", sApp + ".inix")
    if not (os.path.isfile(sKeyFile) and re.search(r"(?mi)^\[hotkeys\]", readText(sKeyFile))):
        sKeyFile = os.path.join(sRoot, "configs", "Hotkeys.inix")
    if not os.path.isfile(sKeyFile):
        return finding("command descriptions", "skip", "no key file in configs")
    # Verbs that end in s and are still instructions.
    setPlainS = set(["access", "address", "bypass", "cross", "dismiss", "focus", "pass", "press", "process", "toggle"])
    lsNotes, sSection, bFence = [], "", False
    for sLine in readText(sKeyFile).splitlines():
        sTrim = sLine.strip()
        if bFence:
            if sTrim == "`": bFence = False
            continue
        if not sTrim or sTrim.startswith(";"): continue
        if sTrim.startswith("["): sSection = sTrim.lower(); continue
        if sSection != "[hotkeys]" or "=" not in sTrim: continue
        if sTrim.endswith("=`"): bFence = True; continue
        sName, sRest = [x.strip() for x in sTrim.split("=", 1)]
        oMatch = re.match(r"^((?:[^,]|,(?=\s*or\s))*)(?:,\s*(.*))?$", sRest)
        sText = (oMatch.group(2) or "").strip() if oMatch else ""
        if not sText: continue
        sFirst = sText.split(" ")[0].strip(",.")
        lsWhy = []
        if sFirst[:1].islower() and not sFirst.lower().startswith("through"): lsWhy.append("begins in lower case")
        if sFirst.endswith("s") and sFirst.lower() not in setPlainS and len(sFirst) > 3: lsWhy.append("begins %s, not the verb as an instruction" % sFirst)
        if re.search(r"\b(of|to|in|on|from) current\b", sText): lsWhy.append("says \"current\" without \"the\"")
        if re.search(r"\w/\w", sText) and "://" not in sText: lsWhy.append("uses a slash for \"or\"")
        if "!" in sText: lsWhy.append("has an exclamation mark")
        if len(sText) > 160: lsWhy.append("is %d characters, long to hear" % len(sText))
        if lsWhy: lsNotes.append("%s: %s -- %s" % (sName, sText[:90], "; ".join(lsWhy)))
    for sNote in lsNotes: logLine("DESCRIPTION: " + sNote)
    if lsNotes:
        return finding("command descriptions", "warn", "%d description%s not worded as the suite words them; each is in the log" % (len(lsNotes), "" if len(lsNotes) == 1 else "s"))
    return finding("command descriptions", "pass", "every description begins with its verb, as the suite's do")


def checkMarkedWord():
    """MARKED, NOT TICKED (11 November 2026, and again 17 November 2026). Homer says a checkbox is "marked", as records
    and files are marked, never "ticked"; the rule was set on 11 November and some two hundred "tick" words were still
    in installers, guides, tutorials and messages six days later. This reads the project's installer, ReadMe and the
    other standard documents at the top, help pages (History, a record of what was, aside), configs and scripts, and
    fails on any "tick", "ticked" or "untick" as a word; a timer's Tick event and DateTime's Ticks are code, not words, and are not counted."""
    # ONLY WHAT THE PROJECT PUBLISHES (17 November 2026, evening). The first version read every file in the folder and
    # stopped DbDo's, EdSharp's and FileDir's pushes over files git does not hold: DbDo's own notes in help\self.md, and
    # stray older copies of summarizeSetup.ps1 and Developer.md at the top of EdSharp and FileDir, which tidy files away.
    # Words a person reads in the program, its installer or its pages are in git; so the check reads what git tracks,
    # and the folder only when there is no repository.
    oWord = re.compile(r"(?<![\w.$])(un)?tick(s|ed|ing)?(?!\w)", re.I)
    lsFound, lsPaths = [], []
    try:
        oGit = subprocess.run(["git", "-C", sRoot, "ls-files"], capture_output=True, text=True, timeout=60)
        if oGit.returncode == 0: lsPaths = [os.path.join(sRoot, s) for s in oGit.stdout.splitlines() if s.strip()]
    except Exception as oError:
        logLine("marked, not ticked: git ls-files did not run (%s); reading the folder" % oError)
    if not lsPaths:
        for sDir, lsDirs, lsFiles in os.walk(sRoot):
            lsDirs[:] = [s for s in lsDirs if s.lower() not in ("logs", ".git", "exec", "results", "work", "notes", "__pycache__", "bin", "obj")]
            lsPaths += [os.path.join(sDir, s) for s in lsFiles]
    # THE PROJECT'S OWN WORDS, AS THE RULE SAYS (kit 1.310.0): the installer, the standard documents at the top (ReadMe,
    # License and the like), and help, configs and scripts. Every tracked .md anywhere was read, so wcag_in_a_book, a
    # program that writes a book of the W3C's guidelines, failed on the W3C's own "tick a checkbox" in the book it makes.
    import kind as kindModule
    lsStandardStems = set(kindModule.lsStandardDocs)
    def isOwnWords(sPath):
        sRelative = os.path.relpath(sPath, sRoot).replace(os.sep, "/")
        sTop = sRelative.split("/")[0].lower()
        if "/" not in sRelative: return sRelative.lower().endswith(".iss") or os.path.splitext(sRelative)[0].lower() in lsStandardStems or sRelative.lower().endswith((".cmd", ".ps1"))
        return sTop in ("help", "configs", "scripts")
    for sPath in lsPaths:
        sFile = os.path.basename(sPath)
        if sFile.lower() in ("history.md", "tutorialfeed.xml") or not sFile.lower().endswith((".iss", ".md", ".inix", ".cmd", ".ps1")): continue
        if not isOwnWords(sPath): continue
        if not os.path.isfile(sPath): continue
        for iLine, sLine in enumerate(readText(sPath).splitlines(), 1):
            if oWord.search(sLine): lsFound.append("%s:%d: %s" % (os.path.relpath(sPath, sRoot), iLine, sLine.strip()[:100]))
    for sNote in lsFound: logLine("TICK: " + sNote)
    if lsFound:
        return finding("marked, not ticked", "fail", "%d line%s say tick where Homer says mark; each is in the log" % (len(lsFound), "" if len(lsFound) == 1 else "s"))
    return finding("marked, not ticked", "pass", "checkboxes are marked, never ticked, in the installer and the guides")


def checkSuiteCommands():
    """THE HOMER SUITE SPEAKS WITH ONE VOICE (10 November 2026). A command DbDo, EdSharp and FileDir share has one name,
    one suite key and one sentence, word for word but for the app's own words, as HomerDev\\data\\SuiteCatalog.inix
    keeps them. This reads the app's key file -- configs\\<App>.inix's [Hotkeys], else configs\\Hotkeys.inix -- and fails
    when a shared command lacks its suite key or says a different sentence. A command the catalog does not list is
    the app's own, and is not judged here."""
    # THE KIT AS THE OTHER CHECKS FIND IT (10 November 2026): kind is imported here, and findKit takes the folders to
    # look from; the first version called a kind never imported, with the wrong argument, and stopped every release.
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception as exceptionError:
        logLine("suite commands: the kit could not be found: %s" % exceptionError)
        sKit = ""
    sCatalog = os.path.join(sKit or "", "data", "SuiteCatalog.inix")
    if not sKit or not os.path.isfile(sCatalog):
        return finding("suite commands", "skip", "no SuiteCatalog.inix in the kit")
    sApp = os.path.basename(os.path.normpath(sRoot))
    sKeyFile = os.path.join(sRoot, "configs", sApp + ".inix")
    if not (os.path.isfile(sKeyFile) and re.search(r"(?mi)^\[hotkeys\]", readText(sKeyFile))):
        sKeyFile = os.path.join(sRoot, "configs", "Hotkeys.inix")
    if not os.path.isfile(sKeyFile):
        return finding("suite commands", "skip", "no key file in configs")
    # THE COMPARISON LIVES IN THE KIT (1.235.0): scripts\\suiteCatalog.py, which the kit's build proves with
    # testSuiteGate. Besides each shared command's key and sentence, it now fails a command the catalog gives this app
    # (apps=) that the key file leaves out, and a key file naming no shared command, which used to pass as "0 shared
    # commands" (the keyboard audit of 15 November, A2). [keys <App>] in the catalog still names a key an app keeps.
    sKitScripts = os.path.join(sKit, "scripts")
    if sKitScripts not in sys.path: sys.path.insert(0, sKitScripts)
    try:
        import suiteCatalog
    except Exception as exceptionError:
        return finding("suite commands", "fail", "the kit's scripts\\suiteCatalog.py could not be loaded: %s" % exceptionError)
    lBreaks, iShared = suiteCatalog.suiteBreaks(readText(sCatalog), readText(sKeyFile), sApp)
    for sBreak in lBreaks: logLine("SUITE: " + sBreak)
    if lBreaks:
        iDiffer = len(set(s.split(":", 1)[0] for s in lBreaks))   # commands, not breaks: one can differ in key and words
        return finding("suite commands", "fail", "%d shared command%s differ from the suite's catalog or are missing; each is in the log" % (iDiffer, "" if iDiffer == 1 else "s"))
    return finding("suite commands", "pass", "%d shared commands, each with the suite's key and sentence" % iShared)


def checkExportedKeys():
    """WHAT THE PROGRAM BINDS, AGAINST WHAT IT SHOWS (1.238.0, 15 November 2026, the keyboard audit's Phase 1 and A2).
    DbDo, EdSharp and FileDir now answer "/exportkeys <file>" by writing every command and key they declare, through the
    kit's KeyMap.exportAndExit, before any window shows or a running copy is asked. This runs the built program that
    way and compares the file with its key file -- configs\\<App>.inix's [Hotkeys], else configs\\Hotkeys.inix -- by
    command name: a key shown but not bound is a false alias, and a key bound but not shown is hidden.
    A FAILURE SINCE 1.240.0. The first comparisons (15 November 2026) were read and settled: spellings brought to one,
    commands handled outside the router named in the catalog's [handled <App>] sections, and the real findings fixed --
    after which DbDo, EdSharp and FileDir each showed no difference. A difference now stops a push, as A2 asks. A
    program that cannot export at all still warns, since a check that cannot run should not stop a release."""
    sApp = os.path.basename(os.path.normpath(sRoot))
    if not any("KeyMap.exportAndExit" in readText(sPath) for sPath in sourceFiles() if sPath.lower().endswith(".cs")):
        return finding("exported keys", "skip", "%s does not answer /exportkeys" % sApp)
    sExe = next((s for s in (os.path.join(sRoot, "exec", sApp + ".exe"), os.path.join(sRoot, sApp + ".exe")) if os.path.isfile(s)), "")
    if not sExe:
        return finding("exported keys", "warn", "%s.exe was not found to export its keys; build first" % sApp)
    sKeyFile = os.path.join(sRoot, "configs", sApp + ".inix")
    if not (os.path.isfile(sKeyFile) and re.search(r"(?mi)^\[hotkeys\]", readText(sKeyFile))):
        sKeyFile = os.path.join(sRoot, "configs", "Hotkeys.inix")
    if not os.path.isfile(sKeyFile):
        return finding("exported keys", "skip", "no key file in configs")
    sExport = os.path.join(sLogDir, "%s-keys-%s.inix" % (sApp, datetime.datetime.now().strftime("%Y%m%d-%H%M%S")))
    try:
        oRun = subprocess.run([sExe, "/exportkeys", sExport], cwd=os.path.dirname(sExe), capture_output=True, text=True, timeout=90)
        logLine("exported keys: %s /exportkeys %s, exit %d" % (sExe, sExport, oRun.returncode))
    except Exception as exceptionError:
        return finding("exported keys", "warn", "%s could not export its keys: %s" % (sApp, exceptionError))
    if oRun.returncode != 0 or not os.path.isfile(sExport):
        return finding("exported keys", "warn", "%s did not export its keys (exit %d); its own session log says why" % (sApp, oRun.returncode))
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
        sKitScripts = os.path.join(sKit, "scripts")
        if sKitScripts not in sys.path: sys.path.insert(0, sKitScripts)
        import suiteCatalog
    except Exception as exceptionError:
        return finding("exported keys", "warn", "the kit's scripts\\suiteCatalog.py could not be loaded: %s" % exceptionError)
    # HANDLED ELSEWHERE (1.239.0): the catalog's [handled <App>] names commands an app runs outside the kit's router --
    # by the item under the cursor, in a text box's own keys, or in a JAWS script -- which no export can contain.
    sCatalog = os.path.join(sKit, "data", "SuiteCatalog.inix")
    dHandled = suiteCatalog.readHandled(readText(sCatalog), sApp) if os.path.isfile(sCatalog) else {}
    logLine("exported keys: %d commands handled outside the router, by the catalog" % len(dHandled))
    lBreaks, iCompared = suiteCatalog.exportBreaks(readText(sExport), readText(sKeyFile), sApp, dHandled)
    for sBreak in lBreaks: logLine("EXPORTED KEYS: " + sBreak)
    if lBreaks:
        return finding("exported keys", "fail", "%d difference%s between the keys %s binds and the keys it shows, in %d commands compared; each is in the log"
                       % (len(lBreaks), "" if len(lBreaks) == 1 else "s", sApp, iCompared))
    return finding("exported keys", "pass", "%d commands: every key shown is bound, and every key bound is shown" % iCompared)


def checkKitClasses():
    """ONE COPY OF EACH SHARED CLASS (5 November 2026). Every Homer app is to use the kit's classes, compiled from
    C:\\HomerDev\\exec\\CSharp, not keep its own. This lists each class an app defines under a name the kit already
    provides -- its own MdiFrame, MdiChild, Util or KeyMap beside the kit's -- so the integration still to do is named
    at every push until none is left. A warning, not a failure: each is moved to the kit's in its own step."""
    sKit = ""
    try:
        import kind
        sKit = kind.findKit([sRoot]) or ""
    except Exception:
        sKit = ""
    if not sKit or os.path.normcase(os.path.abspath(sKit)) == os.path.normcase(os.path.abspath(sRoot)):
        return finding("kit classes", "skip", "this is the kit itself, or the kit was not found")
    # TOP-LEVEL CLASSES ONLY (6 November 2026): DbDo's KeyBinding and Result are helpers nested inside its own classes and
    # only share a name with the kit's; counting them overstated the work left. A class counts when it sits at the
    # file's outermost class indentation -- column 0, or inside one namespace.
    oClass = re.compile(r"^([ \t]*)(?:public\s+|internal\s+)?(?:static\s+|sealed\s+|abstract\s+|partial\s+)*class\s+([A-Za-z_]\w*)", re.M)
    def topClasses(sText):
        lFound = [(len(m.group(1).expandtabs(4)), m.group(2)) for m in oClass.finditer(sText)]
        if not lFound: return []
        iTop = min(i for i, _ in lFound)
        return [sName for i, sName in lFound if i == iTop]
    setKit = set()
    for sPath in glob.glob(os.path.join(sKit, "exec", "CSharp", "*.cs")):
        setKit.update(topClasses(readText(sPath)))
    dOwn = {}
    lKept = []
    for sPath in glob.glob(os.path.join(sRoot, "*.cs")):
        sText = readText(sPath)
        for sName in topClasses(sText):
            if sName not in setKit: continue
            # KEPT ON PURPOSE (10 November 2026): a class whose declaration has "KEPT ON PURPOSE" in the comment just
            # above it keeps the kit's name for a reason given there -- EdSharp's Util is the interface its scripts
            # call -- and is reported, not warned about.
            oDecl = re.search(r"((?:^[ \t]*//[^\n]*\n){1,6})[ \t]*(?:public\s+|internal\s+)?(?:static\s+|sealed\s+|abstract\s+|partial\s+)*class\s+" + re.escape(sName) + r"\b", sText, re.M)
            if oDecl and "KEPT ON PURPOSE" in oDecl.group(1): lKept.append("%s (%s)" % (sName, os.path.basename(sPath))); continue
            dOwn.setdefault(sName, os.path.basename(sPath))
    if lKept: logLine("kit classes: kept on purpose, as their comments say: " + ", ".join(lKept))
    if not dOwn:
        return finding("kit classes", "pass", "no class here repeats one of the kit's %d%s" % (len(setKit), "; kept on purpose: " + ", ".join(lKept) if lKept else ""))
    return finding("kit classes", "warn", "%d class%s here repeat%s the kit's, to move to the kit's: %s" % (
        len(dOwn), "" if len(dOwn) == 1 else "es", "s" if len(dOwn) == 1 else "",
        ", ".join("%s (%s)" % (k, v) for k, v in sorted(dOwn.items()))))


def checkWalk():
    """A WALK IS AN OCCASIONAL TEST; THE GATE SAYS WHEN ONE IS DUE (5 November 2026). recordWalk drives the app through
    the real screen reader and writes logs\\<App>-recordWalk-<time>.md. This reads the newest: a pass when it is under
    two weeks old and heard every expected line; a warning when it missed some, or is older; not checked when the app
    has no walks. Nothing to remember: the gate says when to run scripts\\recordWalk."""
    if not os.path.isdir(os.path.join(sRoot, "scripts", "walks")):
        return finding("walk", "skip", "this app has no walks in scripts\\walks")
    lsReports = glob.glob(os.path.join(sRoot, "logs", appName() + "-recordWalk-*.md"))
    if not lsReports:
        return finding("walk", "warn", "no walk has been recorded; run scripts\\recordWalk with the app installed")
    sNewest = max(lsReports, key=os.path.getmtime)
    nDays = (time.time() - os.path.getmtime(sNewest)) / 86400.0
    oMatch = re.search(r"\*\*(\d+) of (\d+) expected lines heard", readText(sNewest))
    sHeard = ("%s of %s lines heard" % (oMatch.group(1), oMatch.group(2))) if oMatch else "its count not read"
    if oMatch and oMatch.group(1) != oMatch.group(2):
        return finding("walk", "warn", "the newest walk, %s, %s; read it, or run scripts\\recordWalk again" % (os.path.basename(sNewest), sHeard))
    if nDays > 14:
        return finding("walk", "warn", "the newest walk is %d days old (%s); run scripts\\recordWalk" % (int(nDays), sHeard))
    return finding("walk", "pass", "the newest walk, %d day%s old, %s" % (int(nDays), "" if int(nDays) == 1 else "s", sHeard))


# THE CYCLE'S BUILD IS NOT RUN TWICE (kit 1.419.0, 7 December 2026). build_release ran the app's build, then tidy, then
# push, whose gate is this check -- and an app's accept.inix names its build as a check ("the build runs clean against
# the kit"), so DbDo built twice in every cycle: 8 minutes in the build step and 6 more inside push, with the same
# files. build_release now records a pass of its build step (check --record-build), with the fingerprint of every file
# git carries, taken just after the build. An accept check that runs the app's build is counted as passed when that
# record holds for exactly the files present now; anything tidy or a person changed since makes the build run again, as
# do --fresh and --build. Run on its own, push still builds, since no cycle recorded a build.
sBuildRunPattern = r'^"?(?:\.\\)?build\.(?:cmd|bat)"?(?:\s|$)'  # the app's own build, never build_release or buildBooks


def cycleBuildCache():
    """The kit's fingerprint cache and the fingerprint of every carried file now, or (None, "") without the kit."""
    try:
        import kind
        sKitForCache = kind.findKit([sRoot])
        if not sKitForCache: return None, ""
        sys.path.insert(0, os.path.join(sKitForCache, "scripts"))
        import fingerprint
        oCache = fingerprint.Cache(sRoot, logLine)
        # .GITIGNORE IS NOT A BUILD INPUT (1.469.2): tidy and push write it again from RepoFiles.txt, which is itself
        # counted. When its text changed, DbDo's push saw a changed input after tidy, ran the 25-minute build again inside
        # its acceptance check, and stopped at that check's 15-minute limit (14 December).
        # LOCAL FILES ARE NOT BUILD INPUTS EITHER (1.469.3): a folder newly named in LocalFiles.txt (DbDo's
        # templates/LedZeppelin and templates/Queen, 14 December) is untracked when the build records its fingerprint,
        # so git ls-files lists it; tidy then writes it into .gitignore, the files drop out of the list, and push's
        # acceptance check saw "gone" inputs, ran the 25-minute build again and stopped at its 15-minute limit. Files
        # LocalFiles.txt names are left out on both sides, so the record and the check count the same inputs.
        # NOR DOES A NEWLY NAMED REPO FILE (1.469.4): the opposite case. DbDo's makeOpenGov and data/OpenGov/Selection.tsv
        # (14 December) were new on disk and named in RepoFiles.txt, but the .gitignore the build saw still ignored them,
        # so its record left them out; tidy then let them in, push's check found them "added", ran the 72-minute build
        # again and stopped at its limit. So the inputs are git's files together with every file RepoFiles.txt names
        # that is on disk, whatever .gitignore says at the moment; LocalFiles.txt's still drop out.
        lsLocal = localNames()
        setInputs = set(gitCarriedFiles(sRoot) or [])
        if setInputs: setInputs.update(repoNamedFiles())
        # A FILE THAT IS NOT ON DISK IS NOT A BUILD INPUT (1.469.20): DbDo's build retired the renamed BestBooks files
        # (16 December), so git still listed data/BestBooks/*.tsv and scripts/makeBestBooks.* when the build recorded
        # its fingerprint; tidy then dropped them from git's list, push's acceptance check saw them "gone", ran the build
        # again and stopped at its 15-minute limit. Only files present are counted, on both sides, so a build that
        # deletes or moves a carried file no longer forces a second build.
        lsInputs = sorted(s for s in setInputs
                          if os.path.isfile(s) and os.path.basename(s).lower() != ".gitignore" and not isLocalName(s, lsLocal)) or [sRoot]
        return oCache, oCache.fingerprint(lsInputs, ["cycle build", platform.python_version()])
    except Exception as oError:
        logLine("cycle build: no fingerprint, so the build runs: %s" % oError)
        return None, ""


def recordCycleBuild():
    """build_release calls this after its build step passes."""
    oCache, sPrint = cycleBuildCache()
    if oCache is None: return 1
    oCache.record("cycle build", sPrint, [])
    logLine("cycle build recorded: fingerprint %s" % sPrint[:12])
    return 0


def cycleBuildCurrent(sRun, bFresh):
    """Whether an accept check running the build may count the cycle's recorded build instead."""
    if bFresh or not re.match(sBuildRunPattern, sRun.strip(), re.I): return False
    oCache, sPrint = cycleBuildCache()
    if oCache is None: return False
    bCurrent = oCache.isCurrent("cycle build", sPrint, [])
    logLine("cycle build: %s (fingerprint %s)" % ("current, so not run again" if bCurrent else "files changed since, or no record, so it runs", sPrint[:12]))
    return bCurrent


bAcceptFresh = False


def checkAccept():
    """The app's own acceptance criteria, which only the app can state."""
    sPath = os.path.join(sRoot, "accept.inix")
    if not os.path.exists(sPath):
        return finding("accept", "skip",
                       "no accept.inix, so nothing here states what done means")
    lsChecks = []
    dNow = None
    for sLine in readText(sPath).splitlines():
        sLine = sLine.strip()
        if not sLine or sLine.startswith(";") or sLine.startswith("#"): continue
        if sLine.startswith("[") and sLine.endswith("]"):
            dNow = {}
            if sLine[1:-1].strip().lower() == "check": lsChecks.append(dNow)
            continue
        if dNow is None or "=" not in sLine: continue
        sField, sValue = sLine.split("=", 1)
        dNow[sField.strip().lower()] = sValue.strip()

    # AN ACCEPTANCE FILE THAT RUNS NOTHING FAILS (1.66.1, from an audit). FileDir's accept.inix stated what done means
    # in prose, with no [check] section the checker can run, and was reported as "not checked" release after release,
    # so the promise it made was never tested. A file present but holding no runnable check is now a failure; an app
    # with no accept.inix at all is still reported as not checked.
    if not lsChecks:
        return finding("accept", "fail", "accept.inix holds 0 runnable checks: each needs a [check] section with a Run line")
    iPassed = 0
    for dCheck in lsChecks:
        sName = dCheck.get("name", dCheck.get("run", "unnamed"))
        sRun = dCheck.get("run", "")
        iExpect = int(dCheck.get("expect", "0") or 0)
        sWants = dCheck.get("wants", "")
        if not sRun:
            logLine("ACCEPT: %s has no Run line" % sName)
            continue
        if not sWants and iExpect == 0 and cycleBuildCurrent(sRun, bAcceptFresh):
            logLine("ACCEPT: %s -> reused: build_release's build passed with exactly these files: pass" % sName)
            iPassed += 1
            continue
        iCode, sOut = runCommand([], sShell=sRun)
        bOk = (iCode == iExpect) and (sWants == "" or sWants in sOut)
        logLine("ACCEPT: %s -> exit %d (wanted %d)%s: %s" %
                (sName, iCode, iExpect,
                 ", output wanted %r" % sWants if sWants else "",
                 "pass" if bOk else "fail"))
        if bOk: iPassed += 1
    if iPassed == len(lsChecks):
        return finding("accept", "pass", "%s passed" % countNoun(iPassed, "acceptance check"))
    return finding("accept", "fail", "%d of %s passed; the log names each one" %
                   (iPassed, countNoun(len(lsChecks), "acceptance check")))


# --- the report -------------------------------------------------------------

def writeReport():
    """The evidence report: what was verified, what was not, what is uncertain."""
    sStamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    sPath = os.path.join(sLogDir, "%s-evidence-%s.md" % (os.path.basename(sRoot), sStamp))
    lsPassed = [t for t in lsFindings if t[1] == "pass"]
    lsFailed = [t for t in lsFindings if t[1] == "fail"]
    lsSkipped = [t for t in lsFindings if t[1] == "skip"]
    lsWarned = [t for t in lsFindings if t[1] == "warn"]

    lsLines = [
        "---",
        'title: "Evidence report: %s"' % appName(),
        'date: "%s"' % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "---",
        "",
        "# Evidence report: %s" % appName(),
        "",
        "Written by check. Every line below rests on a command that ran,",
        "and the command and its exit code are in the check log beside this report.",
        "",
        "## What was verified",
        "",
    ]
    lsLines += ["- **%s** -- %s" % (s, e) for s, v, e in lsPassed] or ["- nothing"]
    lsLines += ["", "## What failed", ""]
    lsLines += ["- **%s** -- %s" % (s, e) for s, v, e in lsFailed] or ["- nothing"]
    lsLines += ["", "## What deserves a look", ""]
    lsLines += ["- **%s** -- %s" % (s, e) for s, v, e in lsWarned] or ["- nothing"]
    lsLines += ["", "## What was not checked", ""]
    lsLines += ["- **%s** -- %s" % (s, e) for s, v, e in lsSkipped] or ["- nothing"]
    lsLines += [
        "",
        "## What remains uncertain",
        "",
        "No script settles these, and a report that did not say so would be worse",
        "than no report:",
        "",
        "- **Whether the program does the right thing.** Every check above asks",
        "  whether it behaves as built, not whether what was built was wanted.",
        "- **What a screen reader actually says.** A passing naming check means no",
        "  caption is repeated in the source, not that the speech makes sense.",
        "  Somebody has to listen.",
        "- **Whether the keyboard flow is usable.** No conflict is not the same as",
        "  a good order.",
        "- **Whether generated code is secure or private.** Nothing here reads the",
        "  code for intent, credentials, or what it sends where.",
        "- **Whether it still works next month.** These checks ran today, against",
        "  today's dependencies.",
        "",
        "## How to read this",
        "",
        "A check that passed is evidence. A check that was skipped is not a pass,",
        "and it is listed separately for that reason. The honest summary of any",
        "run is the three lists together.",
        "",
    ]
    open(sPath, "wb").write(("\ufeff" + "\r\n".join(lsLines)).encode("utf-8"))
    return sPath


def main():
    global oLog, sRoot
    oParser = argparse.ArgumentParser(description="Gather evidence about a Homer app, page or collection.")
    oParser.add_argument("--build", action="store_true",
                         help="build the app first, and count the build as evidence")
    oParser.add_argument("--path", default="", help="the app folder; this one by default")
    oParser.add_argument("--scan", action="store_true", help=argparse.SUPPRESS)   # kept for old command lines; scans are on
    oParser.add_argument("--noscan", action="store_true", help="leave out the accessibility scan of the program's window")
    oParser.add_argument("--quiet", action="store_true", help="write the report, say little")
    oParser.add_argument("--fresh", action="store_true",
                         help="run every check even when a pass with exactly these files is on record")
    oParser.add_argument("--record-build", action="store_true",
                         help="record that the build just passed, for this cycle's push check; build_release runs it")
    dArguments = oParser.parse_args()
    if dArguments.path: sRoot = os.path.abspath(dArguments.path)
    global bAcceptFresh
    bAcceptFresh = bool(dArguments.fresh or dArguments.build)

    oLog = open(sLogPath, "w", encoding="utf-8")
    logLine("check start pid=%d" % os.getpid())
    logFact("script", os.path.abspath(__file__))
    logFact("python", platform.python_version())
    logFact("windows", logWindows())
    logFact("project", sRoot)
    logFact("arguments", " ".join(sys.argv[1:]))
    logLine("settings build=%s quiet=%s" % (dArguments.build, dArguments.quiet))
    if dArguments.record_build:
        iRecorded = recordCycleBuild()
        logLine("check end, build recorded" if iRecorded == 0 else "check end, build not recorded")
        return iRecorded

    # FOUR KINDS OF HOMER RESOURCE (1.45.0). check gathers evidence about an
    # app. The kit has its own checker; a page or a collection has no program,
    # so only the checks that fit a set of documents run, and the report says
    # which were left out and why.
    sKind, sWhy = loadKind()(sRoot)
    logLine("setting kind=%s reason=%s" % (sKind, logValue(sWhy)))
    if sKind == "kit":
        # THE KIT'S CHECK RUNS, NOT A POINTER TO IT (1.65.32, from an audit): this said "run checkHomerDev instead" and
        # returned 0, so release reported "The check passed" and tagged the kit with no check run at that point. It
        # now runs checkHomerDev and returns its exit code; a missing checkHomerDev is a failure, not a pass.
        sChecker = os.path.join(sRoot, "checkHomerDev.py")
        if not os.path.isfile(sChecker):
            sayLine("This is the kit, but checkHomerDev.py is missing, so it cannot be checked. The check fails.")
            logLine("check end, failed: no checkHomerDev.py")
            return 1
        sayLine("This is the kit; running checkHomerDev, which builds the samples ...")
        iCode = subprocess.call([sys.executable, sChecker], cwd=sRoot)
        logLine("checkHomerDev exit code %d" % iCode)
        # THE KIT'S OWN WINDOW IS SCANNED TOO (6 November 2026). The kit's gate stopped after checkHomerDev, so
        # HomerDev.exe -- the program that opens after installing the kit -- was never scanned, though every app's is.
        # It gets the same scan, with the same five-minute limit, spoken progress and fingerprint; a warning never
        # fails the kit's push, which checkHomerDev's result decides.
        try:
            checkAccessibility("--noscan" not in [sArg.lower() for sArg in sys.argv[1:]])
            sName, sVerdict, sEvidence = lsFindings[-1]
            if sVerdict in ("warn", "fail"): sayLine("  warning: %s -- %s" % (sName, sEvidence))
            else: logLine("the kit's own program: %s %s" % (sVerdict, sEvidence))
        except Exception:
            logLine("the kit's own program could not be scanned: " + traceback.format_exc())
        logLine("check end")
        return iCode

    # A PASS IS REUSED FOR THE SAME FILES (1.65.34). push runs this check, and release runs it again a minute later
    # with nothing changed between. Every file in the project is fingerprinted (logs, notes and git's own folder
    # left out); a pass recorded with the same fingerprint is reused, and the report says so. --fresh and --build
    # always run every check; a failure is never reused. The cache module is the kit's, so a project without the
    # kit at hand simply runs every check.
    oCache, sPrint = None, ""
    try:
        import kind
        sKitForCache = kind.findKit([sRoot])
        if sKitForCache:
            sys.path.insert(0, os.path.join(sKitForCache, "scripts"))
            import fingerprint
            # --FRESH MEANS EVERY FILE IS READ (14 October 2026, from an audit by another AI): a fresh check also verifies
            # the fingerprint, so a file changed without changing its size or time is not trusted by them.
            oCache = fingerprint.Cache(sRoot, logLine, True if dArguments.fresh else None)
            # ONLY WHAT GIT WOULD CARRY IS FINGERPRINTED (1.265.1, 20 November 2026). Every file in the project was read,
            # and with HomerVerify=1 read in full: AppHelpGuides holds gigabytes of harvested pages in data\harvests and
            # results, none of them pushed, and push's check sat 25 minutes on them, saying nothing, until it was stopped.
            # The pass now covers the files git tracks or would add, from git's own list; with no repository or no git,
            # the whole tree as before. The count is logged and said, so a long read is never silent.
            lsCheckInputs = gitCarriedFiles(sRoot) or [sRoot]
            logLine("fingerprint inputs: %s" % ("%d files git carries" % len(lsCheckInputs) if lsCheckInputs != [sRoot] else "the whole project, as git gave no list"))
            sPrint = oCache.fingerprint(lsCheckInputs, [sKind, platform.python_version()])
    except Exception as oError:
        logLine("fingerprint unavailable, so every check runs: %s" % oError)
        oCache = None
    bReusable = oCache is not None and not (dArguments.fresh or dArguments.build)
    if bReusable and oCache.isCurrent("check pass", sPrint, []):
        sWhen = oCache.d["jobs"]["check pass"].get("when", "?")
        finding("reused", "pass", "%s passed this check at %s with exactly these files (fingerprint %s); not run again. check --fresh runs it in full" % (appName(), sWhen, sPrint[:12]))
        # WHAT THE REUSED RUN DID NOT CHECK STILL WAS NOT CHECKED (13 October 2026, from an audit). Its skips are restored
        # with their reasons; a pass recorded before findings were kept says its coverage is unknown.
        lsKept = oCache.d["jobs"]["check pass"].get("findings")
        if lsKept is None: finding("original coverage", "skip", "this pass was recorded before findings were kept, so which checks it skipped is not known; check --fresh runs every check")
        else:
            for sKeptName, sKeptVerdict, sKeptEvidence in lsKept:
                if sKeptVerdict in ("skip", "warn"): finding(sKeptName, sKeptVerdict, sKeptEvidence + " (in the run reused here)")
        sReport = writeReport()
        if not dArguments.quiet:
            sayLine("%s passed this check at %s, and none of its files has changed since; not run again." % (appName(), sWhen))
            sayLine("check --fresh runs every check anyway. The report is %s." % os.path.basename(sReport))
        logLine("check end, reused")
        return 0

    if not dArguments.quiet: sayLine("Checking %s, %s %s, in %s" % (appName(), "an" if sKind[0] in "aeiou" else "a", sKind, sRoot))

    if sKind in ("collection", "page"):
        checkDocumentsNotApp(sKind)
        checkLicense(sKind)
        checkEncoding()
        checkBatchBlocks()
        checkEmpty()
        checkLayout(sKind)
        checkHeadings()
        checkSkillChecks(sKind)
        if os.path.isdir(os.path.join(sRoot, ".git")): checkPublish()
        else: finding("publish", "skip", "not a git repository; post keeps a page's repository")
        finding("program", "skip", "a %s has no program, so the version, logging, naming, local files, "
                "finish page, build name, keys, build, smoke run and acceptance checks do not apply" % sKind)
    else:
        checkDocuments()
        checkLicense("app")
        checkEncoding()
        checkBatchBlocks()
        checkEmpty()
        checkVersion()
        checkPublish()
        checkLogging()
        checkNaming()
        checkLocal()
        checkFinishPage()
        checkLayout("app")
        checkKitUse()
        checkHeadings()
        checkSharedCode()
        checkIssComments()
        checkInstaller()
        checkVersionInTitle()
        checkInstallerNames()
        checkShipped()
        checkMainThread()
        checkOldPython()
        checkPageScripts()
        checkSkillChecks("app")
        checkBuildName()
        checkKeys()
        checkSuite()
        checkConversions()
        checkLaunchWords()
        checkColors()
        checkLbcMessages()
        checkReaderKeys()
        checkHelpKeysDocumented()
        checkBuild(dArguments.build)
        checkSmoke(dArguments.build)
        checkAccessibility(not dArguments.noscan)
        checkWalk()
        checkKitClasses()
        checkMenuLetters()
        checkMenuNames()
        checkDescriptions()
        checkMarkedWord()
        checkSuiteCommands()
        checkExportedKeys()
        checkAccept()

    sReport = writeReport()
    iPassed = len([t for t in lsFindings if t[1] == "pass"])
    iFailed = len([t for t in lsFindings if t[1] == "fail"])
    iSkipped = len([t for t in lsFindings if t[1] == "skip"])
    iWarned = len([t for t in lsFindings if t[1] == "warn"])
    if not dArguments.quiet:
        sayLine()
        # Warnings come after "failed", so "N passed, N failed" reads as it always has to anything that counts them.
        sayLine("%s passed, %s failed, %s%s not checked." %
                (countNoun(iPassed, "check"), countNoun(iFailed, "check"),
                 ("%s with warnings, " % countNoun(iWarned, "check")) if iWarned else "",
                 countNoun(iSkipped, "check")))
        for sName, sVerdict, sEvidence in lsFindings:
            if sVerdict == "fail": sayLine("  failed: %s -- %s" % (sName, sEvidence))
            if sVerdict == "warn": sayLine("  warning: %s -- %s" % (sName, sEvidence))
        sayLine("The report is %s." % os.path.basename(sReport))
    if oCache is not None:
        if iFailed: oCache.forget("check pass")
        elif bReusable:
            # THE PASS IS RECORDED FOR THE FILES AS THE CHECK LEFT THEM (12 October 2026). The print taken before the
            # checks was recorded, but a passing check runs the app's acceptance build, which rewrites the program, the
            # installer and generated pages; so release's check, a minute after push's, found "its inputs changed" and
            # built DbDo a third time. The files as they stand after a pass are the ones that passed.
            oCache.record("check pass", oCache.fingerprint(gitCarriedFiles(sRoot) or [sRoot], [sKind, platform.python_version()]), [], lsFindings)
    logLine("check end")
    return 1 if iFailed else 0


if __name__ == "__main__":
    iCode = 1
    try:
        iCode = main()
    except Exception:
        try:
            logLine("TRACEBACK:\n" + traceback.format_exc())
        except Exception:
            pass
        print("Something went wrong. The details are in %s." % sLogPath)
    finally:
        if oLog is not None: oLog.close()
    sys.exit(iCode)
