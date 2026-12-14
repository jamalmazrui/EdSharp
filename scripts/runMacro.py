r"""runMacro.py -- play a Homer macro script: plain lines of commands, run in the real app, heard through the reader.

WHY THIS EXISTS (17 November 2026)

Jamal asked whether the Homer command set and the screen readers' command set, both named verb then noun, could be
the words of a macro a person reads and writes as easily as a to-do list, with no macro editor: any text editor
opens it, EdSharp included. This is that. A macro script is an .inix file whose header says FileTask = macroScript,
and whose [steps] section holds one plain line per step:

    FileTask = macroScript
    App = FileDir
    Name = Hear the filter and the position

    [steps]
    ; a line starting with a semicolon is a note
    Say Filter and Order
    Expect speech filter
    Say Position twice
    Press Escape
    Say Line
    Expect speech filter

Each line is one of these, matched in this order:

    a command of the app        its name as the menus give it, such as Say Filter and Order; run by its key, or
                                through the Alternate Menu when it has none. "twice" at the end presses its key twice.
    a screen reader command     its script name, with or without spaces, such as Say Line or SayWindowTitle; run by
                                the key JAWS gives it in its own key map (NVDA's key when NVDA is the reader)
    Expect focus <text>         the control with focus after the step before holds this text
    Expect speech <text>        the reader was heard saying this after the step before (most of its words);
                                either of two, split by a bar: Expect speech column | blank
    Expect window <text>        the window in front after the step before has this in its title
    JAWS <script>               a JAWS script by name, when the app has a command of the same name
    Press <key>                 a key by its Homer name, such as Control+Shift+F or Escape; "twice" presses it twice
    Run <command>               an app command by name, when a reader script has the same name
    Start <app>                 brings the app forward, started when it is not running (every macro does this first)
    Type <text>                 types the text, letter by letter; quotation marks around it are dropped
    Wait <seconds>              waits before the next step
    Wait for window <text>      the same as Expect window

A SCRATCH COPY, SO A TEST MAY CHANGE THINGS (5 December 2026, Jamal: "add a script to the next DbDo build_release
process that opens DbDo; opens the JobTrail database; opens a table; searches for a record; goes to a related record;
adds a record; closes DbDo"). A test that adds a record must not add it to a database a person keeps, nor to the
template the app ships. A header line names what to copy, relative to the app's folder:

    Scratch = templates\JobTrail

Before each play the file or folder is copied afresh to logs\<App>-scratch-<macro>, the old copy removed first, and
{scratch} in any step stands for that copy's full path ({project} for the app's folder), so a step can type it:

    Type "{scratch}\JobTrail.db"

WHAT IS HIDDEN FROM THE PERSON. Nothing in a macro says how long anything takes. Before each key the runner waits for
the reader to fall quiet; after it, it listens until the reader has finished, up to fifteen seconds; a window is given
five more seconds to appear. The kit's recordWalk does the pressing, the listening, the recording and the writing
down, so a macro and a tutorial walk are played by one engine, and the macro is first translated into a walk.

HOW A COMMAND BECOMES KEYS. The app's key file (configs\Hotkeys.inix, or DbDo's configs\DbDo.inix) names every
command and its keys; the first key without a reader key is pressed. A command with no key is run from the Alternate
Menu: Alt+F10, Control+F, the command's name, Enter to filter, Enter to run it. A reader command is looked up in JAWS's
own default.jkm, the user's copy first, so a reassigned key is followed.

USAGE

    runMacro                             every macro in the app's scripts\tests folder; from HomerDev, every app's
    runMacro path\to\macro.inix          play it, with the app in front; the report says what was heard and seen
    runMacro --check path\to\macro.inix  translate only: say which lines are not understood (exit 1 when any)
    runMacro --no-hear path\macro.inix   play it without writing the speech down (Expect speech is then not checked)
    runMacro --keep path\macro.inix      leave the app open at the end, even when the macro started it

Writes logs\<App>-runMacro-<stamp>.log and the walk it plays, logs\<App>-macro-<stamp>.inix, then recordWalk's report
and log. Exit code: 0 when every Expect line held, 1 when one did not, 2 when the macro could not be played.

TIDY RUNS THE IMPORTANT ONES. Macros in an app's scripts\tests folder are the app's live tests. Tidy calls
liveTests() here after every build: each test is played when its fingerprint -- the macro, the program, the key file
and these scripts -- has changed since its last pass, the app is closed (so the build just made is the one tested, and
nothing Jamal has open is touched), and a screen reader is running. A failed live test is reported, never a reason for
tidy to fail; it runs again on the next tidy, because only a pass is recorded.
"""

import argparse, datetime, glob, os, platform, re, subprocess, sys, time, traceback

sStamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
sScriptDir = os.path.dirname(os.path.abspath(__file__))
sFileTask = "macroScript"
iDefaultListen = 6
sLogPath = ""
fnOuterLog = None

# FileDir names a few keys by the character they type; each is the key that types it on a US keyboard.
dCharacterKeys = {"accent": "GraveAccent", "exclamation": "Shift+1", "leftbrace": "Shift+LeftBracket",
                  "leftparen": "Shift+9", "question": "Shift+Slash", "rightbrace": "Shift+RightBracket",
                  "rightparen": "Shift+0", "tilde": "Shift+GraveAccent"}
# Names people say for a reader command, by the name JAWS gives its script.
dReaderAliases = {"saycontrol": "saywindowpromptandtext", "sayfocus": "saywindowpromptandtext",
                  "saytitle": "saywindowtitle"}
# When JAWS's key map cannot be read, or NVDA is the reader: the few every reader user knows.
dJawsFallback = {"sayall": "Insert+DownArrow", "sayline": "Insert+UpArrow", "saywindowpromptandtext": "Insert+Tab",
                 "saywindowtitle": "Insert+T"}
dNvdaKeys = {"sayall": "NVDA+DownArrow", "sayline": "NVDA+UpArrow", "saywindowpromptandtext": "NVDA+Tab",
             "saywindowtitle": "NVDA+T"}


def logLine(sText):
    """One line to the detailed log, and to tidy's when tidy is the caller."""
    if fnOuterLog: fnOuterLog("runMacro: " + sText)
    if not sLogPath: return False
    with open(sLogPath, "a", encoding="utf-8-sig") as fLog:
        fLog.write(datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S") + "  " + sText + "\n")
    return True


def sayLine(sText):
    print(sText, flush=True)
    logLine("CONSOLE: " + sText)
    return True


def countNoun(iCount, sNoun):
    return "%d %s%s" % (iCount, sNoun, "" if iCount == 1 else "s")


def projectOf(sMacro):
    """The app's folder: the one holding a scripts folder, above the macro or the working folder."""
    for sStart in (os.path.dirname(os.path.abspath(sMacro)), os.getcwd()):
        sDir = sStart
        while sDir and os.path.dirname(sDir) != sDir:
            if os.path.isdir(os.path.join(sDir, "scripts")) and os.path.isdir(os.path.join(sDir, "configs")): return sDir
            sDir = os.path.dirname(sDir)
    return os.getcwd()


# ---- reading a macro ----

def readMacro(sPath):
    """(header dictionary, [(line number, step text)]). The header is the lines before the first section, read as
    .inix; the [steps] section is read line by line, as written, so a step may hold an equals sign."""
    with open(sPath, "r", encoding="utf-8-sig", errors="replace") as fIn:
        lsLines = fIn.read().splitlines()
    dHeader, lSteps, sSection = {}, [], ""
    for iLine, sRaw in enumerate(lsLines, 1):
        sLine = sRaw.strip()
        if not sLine or sLine.startswith(";") or sLine.startswith("#"): continue
        if sLine.startswith("[") and sLine.endswith("]"):
            sSection = sLine[1:-1].strip().lower()
            continue
        if sSection == "":
            if "=" in sLine:
                sName, sValue = [s.strip() for s in sLine.split("=", 1)]
                dHeader[sName.lower()] = sValue.strip('"')
        elif sSection == "steps":
            lSteps.append((iLine, sLine))
    return dHeader, lSteps


# ---- the app's commands ----

def keyFileOf(sProject, sApp):
    for sName in (sApp + ".inix", "Hotkeys.inix"):
        sPath = os.path.join(sProject, "configs", sName)
        if os.path.isfile(sPath) and "[hotkeys]" in open(sPath, encoding="utf-8-sig", errors="replace").read().lower(): return sPath
    return ""


def homerKey(sKey):
    """A key from a key file in the walk's spelling: FileDir's character names turned into keys, JAWSKey into JAWS."""
    lParts = [s.strip() for s in re.split(r"\+(?!$)", sKey.strip()) if s.strip()]
    if not lParts: return ""
    sLast = lParts[-1]
    if sLast.lower() in dCharacterKeys:
        lMore = dCharacterKeys[sLast.lower()].split("+")
        lParts = lParts[:-1] + [s for s in lMore[:-1] if s not in lParts[:-1]] + lMore[-1:]
    return "+".join("JAWS" if s.lower() == "jawskey" else s for s in lParts)


def appCommands(sKeyFile):
    """{lower-case command name: (name, first key or "")} from a key file's [Hotkeys] section. The first key that needs
    no reader key is the one pressed; a backtick-fenced value is skipped, as it is not a command."""
    dCommands = {}
    if not sKeyFile: return dCommands
    sSection, bFence = "", False
    for sRaw in open(sKeyFile, encoding="utf-8-sig", errors="replace").read().splitlines():
        sLine = sRaw.strip()
        if bFence:
            if sLine == "`": bFence = False
            continue
        if not sLine or sLine.startswith(";"): continue
        if sLine.startswith("["): sSection = sLine.lower(); continue
        if sSection != "[hotkeys]" or "=" not in sLine: continue
        if sLine.endswith("=`"): bFence = True; continue
        sName, sRest = [s.strip() for s in sLine.split("=", 1)]
        oMatch = re.match(r"^((?:[^,]|,(?=\s*or\s))*)", sRest)
        sKeys = oMatch.group(1).strip() if oMatch else ""
        lKeys = [] if sKeys.lower() in ("", "none", "no key") else [s.strip() for s in re.split(r"\s*,?\s+or\s+|\s*,\s*", sKeys) if s.strip()]
        lPlain = [homerKey(s) for s in lKeys if not re.search(r"(^|\+)(jaws|jawskey|nvda|insert|windows)\+", s, re.I)]
        dCommands[sName.lower()] = (sName, lPlain[0] if lPlain else "")
    return dCommands


# ---- the reader's commands ----

def processNames():
    """The lower-case program names of every running process, read from Windows directly.

    NOT TASKLIST (17 November 2026): with five build_release cycles running at once, tasklist took more than the 30
    seconds allowed, so FileDir's tidy read "no screen reader" with JAWS running. A process snapshot takes
    milliseconds."""
    import ctypes
    from ctypes import wintypes
    class ProcessEntry(ctypes.Structure):
        _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD), ("th32ProcessID", wintypes.DWORD),
                    ("th32DefaultHeapID", ctypes.c_size_t), ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                    ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", ctypes.c_long), ("dwFlags", wintypes.DWORD),
                    ("szExeFile", ctypes.c_wchar * 260)]
    oKernel = ctypes.windll.kernel32
    oKernel.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    hSnap = oKernel.CreateToolhelp32Snapshot(2, 0)  # TH32CS_SNAPPROCESS
    setNames = set()
    if not hSnap or hSnap == wintypes.HANDLE(-1).value: return setNames
    try:
        oEntry = ProcessEntry()
        oEntry.dwSize = ctypes.sizeof(ProcessEntry)
        bMore = oKernel.Process32FirstW(hSnap, ctypes.byref(oEntry))
        while bMore:
            setNames.add(oEntry.szExeFile.lower())
            bMore = oKernel.Process32NextW(hSnap, ctypes.byref(oEntry))
    finally:
        oKernel.CloseHandle(hSnap)
    return setNames


def readerRunning():
    """"jaws", "nvda" or "" -- from the running programs."""
    try:
        setNames = processNames()
    except Exception as oError:
        logLine("the running programs could not be read: %s" % oError)
        return ""
    if "jfw.exe" in setNames: return "jaws"
    if "nvda.exe" in setNames: return "nvda"
    return ""


def jawsKeyMaps():
    """JAWS's default.jkm files, the newest version's, the user's copy first so a reassigned key is followed."""
    lFound = []
    # JAWS's own folders: the user's settings live in the Roaming tree, which is theirs, not a Homer app's.
    for sJawsFolder in (os.path.join(os.environ.get("APPDATA", "") or "?", "Freedom Scientific", "JAWS"), os.path.join(os.environ.get("ProgramData", "") or "?", "Freedom Scientific", "JAWS")):
        lVersions = sorted(glob.glob(os.path.join(sJawsFolder, "*", "Settings", "enu", "default.jkm")),
                           key=lambda s: [int(x) if x.isdigit() else 0 for x in re.split(r"[.\\/]", s)], reverse=True)
        if lVersions: lFound.append(lVersions[0])
    return lFound


def readerCommands(sReader):
    """{script name in lower case, no spaces: key} for the running reader."""
    if sReader == "nvda": return dict(dNvdaKeys)
    dScripts = {}
    for sPath in jawsKeyMaps():
        sSection = ""
        try:
            for sRaw in open(sPath, encoding="utf-8-sig", errors="replace").read().splitlines():
                sLine = sRaw.strip()
                if sLine.startswith("["): sSection = sLine.lower(); continue
                if sSection not in ("[common keys]", "[desktop keys]") or "=" not in sLine or sLine.startswith(";"): continue
                sKey, sScript = [s.strip() for s in sLine.split("=", 1)]
                dScripts.setdefault(sScript.lower(), sKey)
            logLine("JAWS key map read: " + sPath)
        except OSError as oError:
            logLine("JAWS key map unreadable: %s: %s" % (sPath, oError))
    for sScript, sKey in dJawsFallback.items(): dScripts.setdefault(sScript, sKey)
    return dScripts


# ---- translating ----

def translate(lSteps, dCommands, dReader, sApp):
    """([walk step dictionaries], [problems]). Each step: sKey, sType, iPress, sSay, lHear, lWindow, lFocus, nPause."""
    lWalk, lsProblems = [], []
    nPause = 0.0
    def addStep(sSay, sKey="", sType="", iPress=1, bKeys=False):
        nonlocal nPause
        lWalk.append({"sKey": sKey, "sType": sType, "bKeys": bKeys, "iPress": iPress, "sSay": sSay, "lHear": [], "lWindow": [], "lFocus": [], "nPause": nPause})
        nPause = 0.0
    def expect(iLine, sKind, sText):
        if not lWalk:
            lsProblems.append("line %d: Expect %s comes before any step to expect it of" % (iLine, sKind))
            return
        lWalk[-1]["l" + sKind.capitalize()].append(sText)
    def runCommand(iLine, sName, sText, iPress):
        sShown, sKey = dCommands[sName.lower()]
        if sKey:
            addStep(sText, sKey=sKey, iPress=iPress)
            return
        # NO KEY: the Alternate Menu, filtered to the command's own line, which begins "<name>, ".
        addStep(sText + ": the Alternate Menu", sKey="Alt+F10")
        lWalk[-1]["lWindow"].append("Alternate Menu")
        addStep(sText + ": filter the list", sKey="Control+F")
        addStep(sText + ": its name", sType=sShown + ",", sKey="Enter")
        lWalk[-1]["lStopIf"] = ["0 matches"]   # not in the menu now: stop, rather than run whatever is selected
        addStep(sText + ": run it", sKey="Enter", iPress=iPress)
    def runReader(iLine, sName, sText, iPress):
        sScript = re.sub(r"\s+", "", sName).lower()
        sScript = dReaderAliases.get(sScript, sScript)
        if sScript not in dReader:
            lsProblems.append("line %d: the screen reader has no command called %s" % (iLine, sName))
            return
        addStep(sText, sKey=dReader[sScript], iPress=iPress)
    for iLine, sText in lSteps:
        sLine = re.sub(r"\s+", " ", sText).strip()
        iPress = 1
        oTwice = re.match(r"^(.*\S)\s+twice$", sLine, re.I)
        sBody = oTwice.group(1) if oTwice else sLine
        if oTwice: iPress = 2
        sLower = sBody.lower()
        oVerb = re.match(r"^(\w+)\s*(.*)$", sBody)
        sVerb, sRest = (oVerb.group(1).lower(), oVerb.group(2).strip()) if oVerb else ("", "")
        sArg = sRest[1:-1] if len(sRest) >= 2 and sRest[0] == sRest[-1] == '"' else sRest
        if sLower in dCommands: runCommand(iLine, sBody, sText, iPress)
        elif re.sub(r"\s+", "", sLower) in dReader or dReaderAliases.get(re.sub(r"\s+", "", sLower), "") in dReader:
            runReader(iLine, sBody, sText, iPress)
        elif sVerb == "expect":
            oKind = re.match(r"^(focus|speech|window)\b\s*(.*)$", sRest, re.I)
            if not oKind:
                lsProblems.append("line %d: Expect is followed by focus, speech or window: %s" % (iLine, sText)); continue
            sKind, sWhat = oKind.group(1).lower(), oKind.group(2).strip().strip('"')
            if not sWhat: lsProblems.append("line %d: Expect %s needs the text to look for" % (iLine, sKind)); continue
            expect(iLine, "hear" if sKind == "speech" else sKind, sWhat)
        elif sVerb == "jaws": runReader(iLine, sRest, sText, iPress)
        elif sVerb == "press":
            if not sArg: lsProblems.append("line %d: Press needs a key" % iLine); continue
            addStep(sText, sKey=homerKey(sArg), iPress=iPress)
        elif sVerb == "run":
            if sArg.lower() in dCommands: runCommand(iLine, sArg, sText, iPress)
            else: lsProblems.append("line %d: %s has no command called %s" % (iLine, sApp, sArg))
        elif sVerb == "start":
            if sArg and sArg.lower() != sApp.lower(): lsProblems.append("line %d: this macro plays in %s, not %s" % (iLine, sApp, sArg))
        elif sVerb == "type":
            # TYPE PUTS TEXT IN; TYPE KEYS PRESSES IT (5 December 2026). Type sets an edit box's text whole, as
            # recordWalk decides; "Type keys" presses each character, for a walk that tests what keystrokes do,
            # such as an autocomplete list or a grid's type-ahead search.
            oKeys = re.match(r'^keys\s+(.+)$', sRest, re.I)
            if oKeys:
                sKeysArg = oKeys.group(1).strip()
                sKeysArg = sKeysArg[1:-1] if len(sKeysArg) >= 2 and sKeysArg[0] == sKeysArg[-1] == '"' else sKeysArg
                addStep(sText, sType=sKeysArg, bKeys=True)
                continue
            if not sArg: lsProblems.append("line %d: Type needs text" % iLine); continue
            addStep(sText, sType=sArg)
        elif sVerb == "wait":
            oFor = re.match(r"^for\s+window\s+(.+)$", sRest, re.I)
            if oFor: expect(iLine, "window", oFor.group(1).strip().strip('"')); continue
            try: nPause += float(sArg.split()[0].rstrip("s"))
            except (ValueError, IndexError): lsProblems.append("line %d: Wait needs a number of seconds, or for window: %s" % (iLine, sText))
        else:
            lsProblems.append("line %d: not a command of %s, a screen reader command, or a step this runner knows: %s" % (iLine, sApp, sText))
    return lWalk, lsProblems


def writeWalk(sPath, lWalk, sMacro, iListen):
    lsLines = ["; written by runMacro from " + sMacro + ", " + sStamp, ""]
    for dStep in lWalk:
        lsLines += ["[step]", "Say=" + dStep["sSay"]]
        if dStep["sType"]: lsLines.append(("TypeKeys=" if dStep.get("bKeys") else "Type=") + dStep["sType"])
        if dStep["sKey"]: lsLines.append("Key=" + dStep["sKey"])
        if dStep["iPress"] > 1: lsLines.append("Press=" + str(dStep["iPress"]))
        if dStep["nPause"]: lsLines.append("Pause=" + str(dStep["nPause"]))
        lsLines.append("Wait=" + str(iListen + (2 if dStep["iPress"] > 1 else 0)))
        lsLines += ["Hear=" + s for s in dStep["lHear"]]
        lsLines += ["Window=" + s for s in dStep["lWindow"]] + ["Focus=" + s for s in dStep["lFocus"]]
        lsLines += ["StopIf=" + s for s in dStep.get("lStopIf", [])] + [""]
    with open(sPath, "w", encoding="utf-8-sig", newline="\r\n") as fOut:
        fOut.write("\n".join(lsLines))
    return sPath


# ---- the app's window ----

def appIsOpen(sApp):
    """True when <App>.exe is running, whichever copy."""
    try:
        return (sApp + ".exe").lower() in processNames()
    except Exception as oError:
        logLine("the running programs could not be read: %s" % oError)
        return False


def sandboxFor(sProject, sApp):
    """The folder that stands for %LOCALAPPDATA% in the app a build's walk starts (kit 1.462.0): work\\<App>-sandbox,
    kept between runs and put back after each by recordWalk, so no walk touches the person's own data or settings."""
    return os.path.join(sProject, "work", sApp + "-sandbox")


def frontWindowTitle():
    """The title of the window in front, for the log; "" when it cannot be read."""
    try:
        import ctypes
        hWindow = ctypes.windll.user32.GetForegroundWindow()
        oBuffer = ctypes.create_unicode_buffer(512)
        ctypes.windll.user32.GetWindowTextW(hWindow, oBuffer, 512)
        return oBuffer.value
    except Exception:
        return ""


def closeWalkApp(sApp, iWaitSeconds=15):
    """Closes the app a walk left open: asked first, ended if it will not go. Returns True when it is gone."""
    logLine("%s is still open after the walk that started it; the window in front is %r. Closing it." % (sApp, frontWindowTitle()))
    for lsArgs, sHow in ((["taskkill", "/im", sApp + ".exe"], "asked to close"), (["taskkill", "/f", "/im", sApp + ".exe"], "ended")):
        try:
            oRun = subprocess.run(lsArgs, capture_output=True, text=True, timeout=30)
            logLine("%s exit %d: %s" % (subprocess.list2cmdline(lsArgs), oRun.returncode, ((oRun.stdout or "") + (oRun.stderr or "")).strip()))
        except Exception as oError:
            logLine("%s did not run: %s" % (subprocess.list2cmdline(lsArgs), oError))
        nUntil = time.time() + iWaitSeconds
        while time.time() < nUntil and appIsOpen(sApp): time.sleep(0.5)
        if not appIsOpen(sApp):
            logLine("%s %s after the walk" % (sApp, sHow))
            sayLine("%s was left open by the walk, and was %s." % (sApp, sHow))
            return True
    logLine("%s could not be closed after the walk" % sApp)
    sayLine("%s was left open by the walk and could not be closed; close it before the next build." % sApp)
    return False


def findRecordWalk(sProject):
    """The kit's recordWalk first, then one beside runMacro, then the app's own.
    THE KIT'S COPY FIRST (kit 1.314.0, 28 November 2026). DbDo's push gate played its walk with C:\\DbDo\\scripts\\
    recordWalk.py, a copy DbDo's build had stopped refreshing, so none of kit 1.313.0's recordWalk fixes ran. recordWalk
    is the kit's tool; a copy in an app is only a fallback for a machine without the kit."""
    lsCandidates = []
    try:
        import kind as oKind
        sKit = oKind.findKit([sProject])
        if sKit: lsCandidates.append(os.path.join(sKit, "scripts", "recordWalk.py"))
    except Exception as oError:
        logLine("the kit was not looked for: %s" % oError)
    lsCandidates += [os.path.join(sScriptDir, "recordWalk.py"), os.path.join(sProject, "scripts", "recordWalk.py")]
    sFound = next((s for s in lsCandidates if os.path.isfile(s)), "")
    logLine("recordWalk: " + (sFound or "not found") + " (looked in " + ", ".join(lsCandidates) + ")")
    return sFound


# ---- playing ----

def scratchCopy(dHeader, sProject, sApp, sMacro, bCopy=True):
    """(the scratch copy's path, a problem or ""). The header's Scratch names a file or folder in the app's folder; it is
    copied to logs\\<App>-scratch-<macro>-<stamp>, earlier copies removed first, when bCopy. Without Scratch, ("", "")."""
    import shutil
    sSource = dHeader.get("scratch", "").strip()
    if not sSource: return "", ""
    sFrom = os.path.normpath(os.path.join(sProject, sSource.replace("\\", os.sep).replace("/", os.sep)))
    sName = os.path.basename(sFrom.rstrip("\\/"))
    # A NEW FOLDER EACH PLAY (5 December 2026). The JobTrail walk's fifth play opened its fresh copy of JobTrail.db and
    # DbDo said "actions, 1 row, filtered: job_id = 3": DbDo remembers each database's last filter by its path, in
    # %LOCALAPPDATA%, and the copy sat at the same path as the copy the fourth play had filtered. An app may remember
    # anything by path, so each play's copy gets a path of its own, stamped with the play's time; the earlier copies of
    # the same macro are removed, so the logs folder holds one.
    sPrefix = "%s-scratch-%s" % (sApp, os.path.splitext(os.path.basename(sMacro))[0])
    sTo = os.path.join(sProject, "logs", sPrefix + "-" + sStamp)
    sPath = sTo if os.path.isdir(sFrom) else os.path.join(sTo, sName)
    if not os.path.exists(sFrom): return sPath, "Scratch names %s, which is not there" % sFrom
    if not bCopy: return sPath, ""
    try:
        sLogs = os.path.join(sProject, "logs")
        for sOld in os.listdir(sLogs):
            sOldPath = os.path.join(sLogs, sOld)
            if os.path.isdir(sOldPath) and (sOld.lower() == sPrefix.lower() or sOld.lower().startswith(sPrefix.lower() + "-")):
                shutil.rmtree(sOldPath, ignore_errors=True)
                logLine("scratch copy: removed the earlier copy %s" % sOldPath)
        if os.path.isdir(sFrom): shutil.copytree(sFrom, sTo)
        else:
            os.makedirs(sTo, exist_ok=True)
            shutil.copy2(sFrom, sPath)
        logLine("scratch copy: %s copied to %s" % (sFrom, sTo))
    except Exception as oError:
        return sPath, "the scratch copy of %s could not be made: %s" % (sFrom, oError)
    return sPath, ""


def play(sMacro, bCheck=False, bHear=True, bKeep=False, sProject="", bStartProject=False):
    """Plays one macro; returns the exit code."""
    global sLogPath
    sMacro = os.path.abspath(sMacro)
    sProject = sProject or projectOf(sMacro)
    dHeader, lSteps = readMacro(sMacro)
    sApp = dHeader.get("app", "") or os.path.basename(sProject)
    os.makedirs(os.path.join(sProject, "logs"), exist_ok=True)
    if not sLogPath:
        sLogPath = os.path.join(sProject, "logs", sApp + "-runMacro-" + sStamp + ".log")
    logLine("runMacro: %s; Python %s; %s; cwd %s; command line %s" % (os.path.abspath(__file__), sys.version.split()[0], platform.platform(), os.getcwd(), " ".join(sys.argv)))
    logLine("settings: macro %s; project %s; app %s; check %s; hear %s; keep %s; start the project's build %s" % (sMacro, sProject, sApp, bCheck, bHear, bKeep, bStartProject))
    if dHeader.get("filetask", "").lower() != sFileTask.lower():
        sayLine("%s is not a macro script: its header needs FileTask = %s." % (os.path.basename(sMacro), sFileTask))
        return 2
    if not lSteps:
        sayLine("%s has no steps: they go under [steps], one to a line." % os.path.basename(sMacro))
        return 2
    sKeyFile = keyFileOf(sProject, sApp)
    dCommands = appCommands(sKeyFile)
    logLine("key file %s: %d commands" % (sKeyFile or "(none found)", len(dCommands)))
    sReader = readerRunning() if os.name == "nt" else ""
    dReader = readerCommands(sReader or "jaws")
    logLine("reader running: %s; %d reader commands known" % (sReader or "none", len(dReader)))
    sScratch, sScratchProblem = scratchCopy(dHeader, sProject, sApp, sMacro, bCopy=not bCheck)
    lSteps = [(iLine, sLine.replace("{scratch}", sScratch).replace("{project}", sProject)) for iLine, sLine in lSteps]
    lWalk, lsProblems = translate(lSteps, dCommands, dReader, sApp)
    if sScratchProblem: lsProblems.append(sScratchProblem)
    for sProblem in lsProblems: logLine("PROBLEM " + sProblem)
    try: iListen = max(1, min(30, int(dHeader.get("listen", "") or iDefaultListen)))
    except ValueError: iListen = iDefaultListen
    sWalk = writeWalk(os.path.join(sProject, "logs", sApp + "-macro-" + os.path.splitext(os.path.basename(sMacro))[0] + "-" + sStamp + ".inix"), lWalk, sMacro, iListen)
    logLine("walk written: %s, %s" % (sWalk, countNoun(len(lWalk), "step")))
    if lsProblems:
        sayLine("%s: %d line%s not understood, so it was not played:" % (os.path.basename(sMacro), len(lsProblems), "" if len(lsProblems) == 1 else "s"))
        for sProblem in lsProblems: sayLine("  " + sProblem)
        return 1 if bCheck else 2
    if bCheck:
        sayLine("%s: %s, all understood." % (os.path.basename(sMacro), countNoun(len(lWalk), "step")))
        return 0
    if os.name != "nt":
        sayLine("A macro plays only on Windows.")
        return 2
    sRecordWalk = findRecordWalk(sProject)
    if not sRecordWalk:
        sayLine("recordWalk.py was not found beside runMacro, in the app's scripts or in the kit, so nothing was played.")
        return 2
    bWasOpen = appIsOpen(sApp)
    lCommand = [sys.executable, sRecordWalk, "--walk", sWalk, "--app", sApp, "--no-axe"]
    if bKeep or bWasOpen: lCommand.append("--keep")       # what was open before stays open
    if not bHear: lCommand.append("--no-transcribe")
    sExe = os.path.join(sProject, "exec", sApp + ".exe")
    if bStartProject and os.path.isfile(sExe): lCommand += ["--exe", sExe]
    if bStartProject and not bWasOpen: lCommand += ["--sandbox", sandboxFor(sProject, sApp)]
    sayLine("Playing %s: %s in %s. Keep your hands off the keyboard; switch windows to stop." % (dHeader.get("name", os.path.basename(sMacro)), countNoun(len(lWalk), "step"), sApp))
    logLine("run: " + subprocess.list2cmdline(lCommand) + " in " + sProject)
    # A SCRATCH WALK LEAVES THE APP AS IT FOUND IT (kit 1.411.0, 6 December 2026). After the JobTrail walk, every DbDo
    # start opened the walk's scratch copy in C:\DbDo\logs -- Jamal's own launch after setup included -- since DbDo
    # remembers the last database in %LOCALAPPDATA%\DbDo\DbDo.inix, and the next walk deletes that copy. So a walk
    # with a scratch copy saves the app's settings file first and puts it back after, once the app is closed.
    sSettings = os.path.join(os.environ.get("LOCALAPPDATA", ""), sApp, sApp + ".inix") if sScratch else ""
    binSettings = None
    if sSettings and os.path.isfile(sSettings):
        try:
            with open(sSettings, "rb") as oFile: binSettings = oFile.read()
            logLine("settings file saved before the scratch walk: %s (%d bytes)" % (sSettings, len(binSettings)))
        except OSError as oError:
            logLine("settings file could not be saved before the walk: %s" % oError)
    try:
        iCode = subprocess.call(lCommand, cwd=sProject)
    except Exception:
        logLine("recordWalk did not start: " + traceback.format_exc())
        sayLine("recordWalk could not be started; the log says why.")
        return 2
    logLine("recordWalk exit code %d" % iCode)
    # A WALK THAT STARTED THE APP CLOSES IT, WHATEVER HAPPENED (kit 1.459.0, 13 December 2026). recordWalk stopped on a
    # NameError in DbDo's itemHints walk with the Open View dialog in front; DbDo stayed open after build_release,
    # Alt+F4 did not close it, and tidy's exploring and filming were skipped as "DbDo is open". When the app was not
    # open before the walk and the walk was not asked to keep it, the app left open now is the walk's own: it is asked
    # to close (taskkill without /f sends each window WM_CLOSE), then ended if it is still there after 15 seconds.
    if not (bKeep or bWasOpen) and appIsOpen(sApp): closeWalkApp(sApp)
    if binSettings is not None:
        if appIsOpen(sApp):
            logLine("settings file not put back: %s is still open, and would write its own on closing" % sApp)
        else:
            try:
                with open(sSettings, "wb") as oFile: oFile.write(binSettings)
                logLine("settings file put back as it was before the scratch walk: %s" % sSettings)
            except OSError as oError:
                logLine("settings file could not be put back: %s" % oError)
    return iCode


# ---- tidy's live tests ----

def liveTests(sProject, fnLog=None, fnSay=None):
    """Tidy's entry: the fixed tests, then a command or two never tried before.
    SOMETHING NEW EACH BUILD (3 December 2026): the fixed tests guard what is known, and play only when something
    changed, so most builds heard nothing new. The kit's exploreUi now follows them every tidy, trying commands not
    tried before and keeping what each did in notes\\<App>-uiLedger.inix, so the next build learns from it. Its own
    checks (app closed, a reader running, HomerLive, HomerExplore) are its own; a failure is reported, never raised."""
    # ONE APP'S LIVE TESTS AT A TIME (3 December 2026). Five build_release cycles started within a minute of each
    # other at 13:37, and their tidies played keys at the same moments: HomerView's walks ran inside EdSharp's, Edge came
    # forward in both EdSharp's and DbDo's, and exploreUi read the stolen front as the command's doing. A machine-wide
    # lock now lets one app's live tests run at a time; the others wait their turn, saying so each minute, for up to
    # twenty minutes, and then leave their live tests for the next tidy. The lock is Windows' own byte-range lock on
    # %LOCALAPPDATA%\HomerDev\liveTests.lock, so a process that dies releases it.
    fnSay = fnSay or sayLine
    oLock = liveLock(sProject, fnLog, fnSay)
    if oLock is None:
        return ["the live tests waited twenty minutes for another app's and were left for the next tidy"]
    try:
        lsDone = fixedTests(sProject, fnLog, fnSay)
        try:
            if sScriptDir not in sys.path: sys.path.insert(0, sScriptDir)
            import exploreUi
            lsDone += exploreUi.explore(sProject, fnLog, fnSay)
        except Exception:
            if fnLog: fnLog("exploreUi could not run: " + traceback.format_exc())
            lsDone.append("exploring the commands could not run; the tidy log says why")
        try:
            lsDone += filmTutorials(sProject, fnLog, fnSay)
        except Exception:
            if fnLog: fnLog("filmTutorials could not run: " + traceback.format_exc())
            lsDone.append("filming a tutorial could not run; the tidy log says why")
        return lsDone
    finally:
        liveUnlock(oLock, fnLog)


iLiveWaitSeconds = 1200


# ---- tidy's tutorial film ----

# FILMS ARE MADE BY THE CYCLE (kit 1.457.0, 12 December 2026). Jamal: "tasks should be put in the build_release cycle to
# maximize automation ... This should be a continuing partnership and duo and cycle of development." recordWalk could
# film a tutorial (--video) only when he ran it by hand, so none was made. Tidy now films one tutorial a build, after the
# live tests, while the app is closed and a screen reader runs, so the cycle makes and refreshes them by itself:
#   - due: a tutorial never filmed, one whose walk file changed since its film, or one whose film is iFilmDays old;
#   - one a build, the never-filmed first, then the oldest film, lowest tutorial number breaking ties, since a film takes
#     as long as the tutorial;
#   - kept as results\films\<App>-<walk>-live.mp4, with its .srt captions, replaced by the next film of that tutorial;
#   - checked from the logs alone: logs\<App>-film-<stamp>.log has ffprobe's account of the streams and length, and four
#     stills, logs\<App>-film-<stamp>-1.jpg to -4.jpg, show the picture at a fifth, two fifths, three fifths and four
#     fifths of the way, so the uploaded logs say whether the window was filmed, without uploading the film.
# HomerFilm=0 leaves filming out; ffmpeg is installed by the kit's installFfmpeg when it is missing.
iFilmDays = 14


def ffmpegPath():
    """ffmpeg on the PATH or in the kit's exec folder, installed by the kit when neither has it; "" when it cannot be."""
    import shutil
    def find():
        sFound = shutil.which("ffmpeg") or ""
        sKitExe = os.path.join(os.path.dirname(sScriptDir), "exec", "ffmpeg.exe")
        if not sFound and os.path.isfile(sKitExe): sFound = sKitExe
        return sFound
    sFfmpeg = find()
    if sFfmpeg or os.name != "nt": return sFfmpeg
    sInstall = os.path.join(sScriptDir, "installFfmpeg.cmd")
    if os.path.isfile(sInstall):
        oRun = subprocess.run(["cmd", "/c", sInstall, "noPause"], capture_output=True, text=True)
        logLine("installFfmpeg exit %d: %s" % (oRun.returncode, ((oRun.stdout or "") + (oRun.stderr or "")).strip()[-600:]))
        # winget puts ffmpeg on the PATH of new processes; this one reads the machine and user PATH again to find it.
        try:
            import winreg
            lsParts = []
            for oRoot, sKey in ((winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment"), (winreg.HKEY_CURRENT_USER, "Environment")):
                with winreg.OpenKey(oRoot, sKey) as oKey: lsParts.append(os.path.expandvars(winreg.QueryValueEx(oKey, "Path")[0]))
            os.environ["PATH"] = ";".join(lsParts + [os.environ.get("PATH", "")])
        except OSError: pass
    return find()


def tutorialNumber(sPath):
    oMatch = re.match(r"Tutorial_(\d+)_", os.path.basename(sPath), re.I)
    return int(oMatch.group(1)) if oMatch else -1


def hasKeys(sPath):
    """True when a tutorial walk presses at least one key, so there is something to film."""
    try:
        with open(sPath, encoding="utf-8-sig") as oFile: return bool(re.search(r"^\s*Key\s*=\s*\S", oFile.read(), re.M | re.I))
    except OSError: return False


def filmRefused(sPath):
    """The walk's own reason not to be filmed, or "": [about] Film = no, with any words after it as the reason.
    A WALK MAY SAY NO (kit 1.460.0, 13 December 2026). DbDo's Tutorial 2 narrates the installer, but a walk can only
    press keys in the app, so its film showed Enter, Tab and Space landing in RadioTrail's station list while the
    narration spoke of Setup's pages. A sighted viewer would be misled; such a walk says Film = no."""
    try:
        with open(sPath, encoding="utf-8-sig") as oFile: sText = oFile.read()
    except OSError: return ""
    oMatch = re.search(r"^\s*Film\s*=\s*no\b[,;:\s-]*(.*)$", sText, re.M | re.I)
    return (oMatch.group(1).strip() or "the walk says Film = no") if oMatch else ""


def filmTutorials(sProject, fnLog=None, fnSay=None):
    """Films the tutorial most due, one a build; returns one-line results. Never raises."""
    global fnOuterLog, sLogPath
    fnOuterLog = fnLog or fnOuterLog
    fnSay = fnSay or sayLine
    lsDone = []
    sApp = os.path.basename(os.path.normpath(sProject))
    if not sLogPath: sLogPath = os.path.join(sProject, "logs", sApp + "-runMacro-" + sStamp + ".log")
    lsWalks = sorted([s for s in glob.glob(os.path.join(sProject, "help", "Tutorial_*.inix")) if tutorialNumber(s) >= 0 and hasKeys(s)], key=tutorialNumber)
    for sWalk in [s for s in lsWalks if filmRefused(s)]:
        logLine("film: %s is not filmed: %s" % (os.path.basename(sWalk), filmRefused(sWalk)))
        lsWalks.remove(sWalk)
    if not lsWalks:
        logLine("film: no tutorial walk with keys in help, so nothing to film"); return lsDone
    if os.name != "nt": return lsDone
    if os.environ.get("HomerFilm", "") == "0" or os.environ.get("HomerLive", "") == "0":
        logLine("film: HomerFilm=0 or HomerLive=0, so no film this build"); return lsDone
    sExe = os.path.join(sProject, "exec", sApp + ".exe")
    if not os.path.isfile(sExe):
        logLine("film: no build at %s, so no film" % sExe); return lsDone
    sys.path.insert(0, sScriptDir)
    import fingerprint
    oCache = fingerprint.Cache(sProject, fnLog=logLine)
    sState = os.path.join(sProject, "notes", sApp + "-films.inix")
    dState = readSimpleInix(sState)
    sFilms = os.path.join(sProject, "results", "films")
    lDue = []
    oNow = datetime.datetime.now()
    for sWalk in lsWalks:
        sName = os.path.splitext(os.path.basename(sWalk))[0]
        dOne = dState.setdefault(sName, {})
        sPrint = oCache.fingerprint([sWalk], [])
        sFilm = os.path.join(sFilms, sApp + "-" + sName + "-live.mp4")
        try: oWhen = datetime.datetime.strptime(dOne.get("filmed", ""), "%Y-%m-%d %H:%M")
        except ValueError: oWhen = None
        if oWhen is None: sWhy, iRank = "never filmed", 0
        elif dOne.get("walkprint", "") != sPrint: sWhy, iRank = "its walk changed since its film", 1
        elif (oNow - oWhen).days >= iFilmDays: sWhy, iRank = "its film is %d days old" % (oNow - oWhen).days, 2
        # A FILM MOVED AWAY IS NOT FILMED AGAIN (kit 1.464.0, 13 December 2026). Kit 1.459.0 made a film missing from
        # results\films due first, as if never made. But Jamal gathers results and logs into temp.zip for each cycle,
        # which empties those folders, so every film he had already received was queued to be made again, one a build,
        # ahead of the tutorials never filmed. A film is made when its walk is new, changed or old; where its file went
        # afterwards is his business, and the log says so.
        elif not os.path.isfile(sFilm):
            logLine("film: %s was filmed %s; its file is no longer in %s, moved away after the film was made, so it is not made again until its walk changes or it is %d days old"
                    % (sName, dOne.get("filmed", ""), os.path.relpath(sFilms, sProject), iFilmDays)); continue
        else:
            logLine("film: %s was filmed %s and is current" % (sName, dOne.get("filmed", ""))); continue
        lDue.append((iRank, oWhen or datetime.datetime.min, tutorialNumber(sWalk), sWalk, sName, sPrint, sFilm, sWhy))
    if not lDue:
        logLine("film: every tutorial's film is current"); return lsDone
    lDue.sort(key=lambda t: (t[0], t[1], t[2]))
    for t in lDue[1:]: logLine("film: %s is due (%s), after this build's film" % (t[4], t[7]))
    iRank, oWhen, iNumber, sWalk, sName, sPrint, sFilm, sWhy = lDue[0]
    if appIsOpen(sApp):
        fnSay("%s is open, so filming %s waits for a tidy when it is closed." % (sApp, sName)); return lsDone
    if not readerRunning():
        fnSay("No screen reader is running, so filming %s waits for a tidy with JAWS or NVDA running." % sName); return lsDone
    sFfmpeg = ffmpegPath()
    if not sFfmpeg:
        lsDone.append("no film of %s: ffmpeg could not be found or installed; the log says why" % sName); return lsDone
    sRecordWalk = findRecordWalk(sProject)
    if not sRecordWalk:
        lsDone.append("no film of %s: recordWalk.py was not found" % sName); return lsDone
    nStart = time.time()
    lCommand = [sys.executable, sRecordWalk, str(iNumber), "--video", "--app", sApp, "--exe", sExe, "--sandbox", sandboxFor(sProject, sApp)]
    fnSay("Filming %s (%s): %s will open and play the tutorial while its window is filmed. Keep your hands off the keyboard and other windows away from it." % (sName, sWhy, sApp))
    logLine("film run: " + subprocess.list2cmdline(lCommand) + " in " + sProject)
    try: iCode = subprocess.call(lCommand, cwd=sProject)
    except Exception:
        logLine("film: recordWalk did not start: " + traceback.format_exc())
        lsDone.append("no film of %s: recordWalk could not be started" % sName); return lsDone
    nSeconds = time.time() - nStart
    lsMade = [s for s in glob.glob(os.path.join(sProject, "results", "recordWalk-*", "*-live.mp4")) if os.path.getmtime(s) >= nStart - 5]
    logLine("film: recordWalk exit %d after %d seconds; films made: %s" % (iCode, int(nSeconds), ", ".join(lsMade) or "none"))
    if not lsMade:
        lsDone.append("no film of %s: recordWalk made no .mp4 (exit %d); its log says why" % (sName, iCode)); return lsDone
    import shutil
    os.makedirs(sFilms, exist_ok=True)
    sMade = max(lsMade, key=os.path.getmtime)
    shutil.copyfile(sMade, sFilm)
    sCaptions = os.path.splitext(sMade)[0] + ".srt"
    if os.path.isfile(sCaptions): shutil.copyfile(sCaptions, os.path.splitext(sFilm)[0] + ".srt")
    sFilmLog = os.path.join(sProject, "logs", sApp + "-film-" + sStamp + ".log")
    lsReport = ["film of %s, %s, made %s by recordWalk exit %d in %d seconds" % (sName, sWhy, oNow.strftime("%Y-%m-%d %H:%M"), iCode, int(nSeconds)),
                "made: " + sMade, "kept: " + sFilm, "size: %d bytes" % os.path.getsize(sFilm)]
    nLength = 0.0
    sProbe = os.path.join(os.path.dirname(sFfmpeg), "ffprobe.exe" if sFfmpeg.lower().endswith(".exe") else "ffprobe")
    if not os.path.isfile(sProbe): sProbe = shutil.which("ffprobe") or ""
    if sProbe:
        oProbe = subprocess.run([sProbe, "-v", "error", "-show_entries", "format=duration:stream=index,codec_type,codec_name,width,height,r_frame_rate,sample_rate",
                                 "-of", "compact", sFilm], capture_output=True, text=True)
        lsReport.append("ffprobe exit %d:\n%s%s" % (oProbe.returncode, oProbe.stdout.strip(), ("\n" + oProbe.stderr.strip()) if oProbe.stderr.strip() else ""))
        oMatch = re.search(r"duration=([\d.]+)", oProbe.stdout)
        if oMatch: nLength = float(oMatch.group(1))
    if os.path.isfile(os.path.splitext(sFilm)[0] + ".srt"):
        with open(os.path.splitext(sFilm)[0] + ".srt", encoding="utf-8-sig", errors="replace") as oFile: sSrt = oFile.read()
        lsCues = re.split(r"\n\s*\n", sSrt.strip())
        lsReport.append("captions: %d, the first ones:\n%s" % (len(lsCues), "\n\n".join(lsCues[:6])))
    else:
        lsReport.append("captions: no .srt beside the film")
    for iStill in range(1, 5):
        if nLength <= 0: break
        sStill = os.path.join(sProject, "logs", "%s-film-%s-%d.jpg" % (sApp, sStamp, iStill))
        oStill = subprocess.run([sFfmpeg, "-v", "error", "-y", "-ss", "%.2f" % (nLength * iStill / 5.0), "-i", sFilm, "-frames:v", "1",
                                 "-vf", "scale='min(960,iw)':-2", "-q:v", "5", sStill], capture_output=True, text=True)
        lsReport.append("still %d at %.1f seconds: %s%s" % (iStill, nLength * iStill / 5.0, os.path.basename(sStill) if oStill.returncode == 0 else "not made, exit %d" % oStill.returncode,
                                                          (" " + oStill.stderr.strip()[:300]) if oStill.stderr.strip() else ""))
    try:
        with open(sFilmLog, "w", encoding="utf-8-sig") as oFile: oFile.write("\n".join(lsReport) + "\n")
    except OSError as oError:
        logLine("film log not written: %s" % oError)
    for s in lsReport: logLine("film: " + s)
    dOne = dState.setdefault(sName, {})
    dOne.update({"walkprint": sPrint, "filmed": oNow.strftime("%Y-%m-%d %H:%M"), "film": os.path.relpath(sFilm, sProject),
                 "seconds": str(int(nLength)), "bytes": str(os.path.getsize(sFilm)), "why": sWhy})
    writeSimpleInix(sState, dState, "; " + os.path.basename(sState) + " -- tidy's record of each tutorial's film: when it was made, from which walk, and its length.")
    lsDone.append("film of %s made: %s, %d minutes %d seconds, %.1f MB; %s and its stills are in logs" % (
        sName, os.path.relpath(sFilm, sProject), int(nLength) // 60, int(nLength) % 60, os.path.getsize(sFilm) / 1048576.0, os.path.basename(sFilmLog)))
    if len(lDue) > 1: lsDone.append(countNoun(len(lDue) - 1, "more tutorial") + " due for filming, one a build")
    return lsDone


def liveLock(sProject, fnLog, fnSay):
    """The machine-wide live-test lock, held through an open file; "" where there are no live tests to guard (not
    Windows), or None when another app held it for iLiveWaitSeconds."""
    if os.name != "nt": return ""
    import msvcrt, tempfile
    sDir = os.path.join(os.environ.get("LOCALAPPDATA", "") or tempfile.gettempdir(), "HomerDev")
    os.makedirs(sDir, exist_ok=True)
    sPath, sWho = os.path.join(sDir, "liveTests.lock"), os.path.join(sDir, "liveTests.who")
    sApp = os.path.basename(os.path.normpath(sProject))
    fLock = open(sPath, "a+")
    nStart, nSaid = time.time(), 0.0
    while True:
        try:
            fLock.seek(0)
            msvcrt.locking(fLock.fileno(), msvcrt.LK_NBLCK, 1)
            try:
                with open(sWho, "w", encoding="utf-8") as fOut: fOut.write("%s, process %d, since %s\n" % (sApp, os.getpid(), time.strftime("%H:%M:%S")))
            except OSError: pass
            if fnLog: fnLog("live-test lock taken by %s after %.0f s" % (sApp, time.time() - nStart))
            return fLock
        except OSError:
            if time.time() - nStart >= iLiveWaitSeconds:
                fLock.close()
                if fnLog: fnLog("live-test lock not had in %d s; the live tests are left for the next tidy" % iLiveWaitSeconds)
                fnSay("%s's live tests waited twenty minutes for another app's and are left for the next tidy." % sApp)
                return None
            if time.time() - nSaid >= 60:
                sHolder = ""
                try:
                    with open(sWho, encoding="utf-8") as fIn: sHolder = fIn.read().strip()
                except OSError: pass
                fnSay("%s's live tests wait for another app's to finish%s." % (sApp, (": " + sHolder.split(",")[0]) if sHolder else ""))
                nSaid = time.time()
            time.sleep(5)


def liveUnlock(oLock, fnLog):
    if not oLock: return
    try:
        import msvcrt
        oLock.seek(0)
        msvcrt.locking(oLock.fileno(), msvcrt.LK_UNLCK, 1)
    except Exception as oError:
        if fnLog: fnLog("live-test lock release: %s" % oError)
    try: oLock.close()
    except Exception: pass


iFeatureDays = 21
iFeatureTries = 2
iGuardEvery = 3


def isMacroFile(sPath):
    """False for scripts\\tests\\explore.inix, exploreUi's settings (kit 1.460.0), which sits beside the tests but is
    not one."""
    return os.path.basename(sPath).lower() != "explore.inix"


def readSimpleInix(sPath):
    """{section: {field: value}} from a small .inix kept by a script; {} when there is none."""
    dOut, sSection = {}, ""
    if not os.path.isfile(sPath): return dOut
    with open(sPath, encoding="utf-8-sig", errors="replace") as fIn:
        for sRaw in fIn.read().splitlines():
            sLine = sRaw.strip()
            if not sLine or sLine.startswith(";"): continue
            if sLine.startswith("[") and sLine.endswith("]"): sSection = sLine[1:-1].strip(); dOut.setdefault(sSection, {}); continue
            if sSection and "=" in sLine:
                sField, sValue = sLine.split("=", 1)
                dOut[sSection][sField.strip().lower()] = sValue.strip()
    return dOut


def writeSimpleInix(sPath, dSections, sComment=""):
    lsLines = [sComment, ""] if sComment else []
    for sSection in sorted(dSections, key=str.lower):
        lsLines.append("[" + sSection + "]")
        for sField, sValue in dSections[sSection].items():
            if sValue != "": lsLines.append("%s=%s" % (sField, str(sValue).replace("\r", " ").replace("\n", " | ")))
        lsLines.append("")
    os.makedirs(os.path.dirname(sPath), exist_ok=True)
    with open(sPath, "w", encoding="utf-8-sig", newline="\r\n") as fOut: fOut.write("\n".join(lsLines))


def fixedTests(sProject, fnLog=None, fnSay=None):
    """Plays the app's scripts\\tests\\*.inix macros whose fingerprint changed since their last pass. Returns a list of
    one-line results; never raises, so tidy goes on whatever happens here."""
    global fnOuterLog, sLogPath
    fnOuterLog = fnLog
    fnSay = fnSay or sayLine
    lsDone = []
    try:
        sApp = os.path.basename(os.path.normpath(sProject))
        lsTests = sorted([s for s in glob.glob(os.path.join(sProject, "scripts", "tests", "*.inix")) if isMacroFile(s)], key=str.lower)
        if not lsTests: return lsDone
        sLogPath = os.path.join(sProject, "logs", sApp + "-runMacro-" + sStamp + ".log")
        # Every test is first read and translated: a line nobody understands is a finding even when nothing is played.
        for sTest in lsTests:
            if play(sTest, bCheck=True, sProject=sProject) != 0: lsDone.append("%s has lines runMacro does not understand; the log names them" % os.path.basename(sTest))
        if lsDone: return lsDone
        if os.name != "nt": return lsDone
        if os.environ.get("HomerLive", "") == "0":
            logLine("HomerLive=0, so the live tests are not played"); return lsDone
        sExe = os.path.join(sProject, "exec", sApp + ".exe")
        if not os.path.isfile(sExe):
            logLine("no build at %s, so the live tests are not played" % sExe); return lsDone
        sKit = sScriptDir
        sys.path.insert(0, sKit)
        import fingerprint
        oCache = fingerprint.Cache(sProject, fnLog=logLine)
        # THE CODE, NOT THE BUILD (5 December 2026, Jamal: "fingerprint the code base, so if no code has changed, there
        # is no need to open the window at all"). The fingerprint was of exec\<App>.exe, which every build makes anew
        # with a new version stamped in, so sayBasics played after every build, edited or not. It is now the app's
        # code and settings (fingerprint.codeFiles: its programs, scripts, key file, templates' settings and these
        # tests), the kit's version, and the two scripts that play a test.
        lsInputs = fingerprint.codeFiles(sProject) + [os.path.join(sKit, "runMacro.py"), os.path.join(sKit, "recordWalk.py")]
        sKitVersion = ""
        try:
            with open(os.path.join(os.path.dirname(sKit), "version.txt"), encoding="utf-8-sig") as fIn: sKitVersion = fIn.read().strip()
        except OSError: pass
        logLine("live tests are fingerprinted by %d code files and kit %s" % (len(lsInputs), sKitVersion or "of unknown version"))
        # NEW FEATURES FIRST, OLD TESTS NOW AND THEN (kit 1.437.0, 10 December 2026). Jamal: the UI testing "seems
        # redundant with similar things being tried each run ... Priority should go to a new feature." Every test played
        # whenever the app's code changed, which is every build, so DbDo's JobTrail walk and Say basics took nine minutes
        # of each tidy and taught nothing new. A test now plays when:
        #   1. the test itself is new or changed (its own file's fingerprint), whatever else changed;
        #   2. it is a feature test -- New = yyyy-mm-dd in its header, within iFeatureDays of today -- and the code changed;
        #   3. or, as a guard, it is the one test played longest ago, at most iGuardEvery days since, and the code changed:
        #      one such test a build, so each old test is heard about once a fortnight.
        # notes\<App>-liveTests.inix keeps each test's file fingerprint and the day it last played.
        sState = os.path.join(sProject, "notes", sApp + "-liveTests.inix")
        dState = readSimpleInix(sState)
        lsDue, lGuards = [], []
        oToday = datetime.date.today()
        for sTest in lsTests:
            # THE TEST FILE'S OWN PRINT FIRST (kit 1.439.0): a fingerprint call leaves its file list behind for isCurrent to
            # say what changed, so the whole-input print must come last. Taken the other way round, DbDo's build of
            # 10 December 2026 said every input but the test was "gone".
            sFilePrint = oCache.fingerprint([sTest], [])
            sPrint = oCache.fingerprint([s for s in lsInputs + [sTest] if s and os.path.isfile(s)], ["kit " + sKitVersion])
            sKey = "live test " + os.path.basename(sTest)
            sName = os.path.basename(sTest)
            dOne = dState.setdefault(sName, {})
            dHeader, _ = readMacro(sTest)
            oNew = None
            try: oNew = datetime.date.fromisoformat((dHeader.get("new", "") or "").strip()[:10])
            except ValueError: oNew = None
            bFeature = oNew is not None and 0 <= (oToday - oNew).days <= iFeatureDays
            # A TEST PLAYED BEFORE THIS RECORD BEGAN is not new: its fingerprint is taken now, and the day it last passed is
            # read from the fingerprint store, so the first tidy with this kit plays only what is due, not every test.
            dJob = oCache.d.get("jobs", {}).get(sKey) or {}
            if not dOne.get("fileprint") and dJob:
                dOne["fileprint"] = sFilePrint
                dOne["played"] = (dJob.get("when", "") or "")[:16].replace("T", " ")
            try: oLast = datetime.date.fromisoformat(dOne.get("played", "")[:10])
            except ValueError: oLast = None
            if dOne.get("fileprint", "") != sFilePrint:
                dOne["fails"] = "0"
                logLine("%s: the test is new or changed, so it plays" % sKey)
                lsDue.append((sTest, sKey, sPrint, "new or changed test"))
            elif oCache.isCurrent(sKey, sPrint, []):
                logLine("%s: passed with these files before; not played again" % sKey)
            # A FEATURE TEST PLAYS UNTIL IT PASSES, NOT EVERY BUILD (kit 1.459.0, 13 December 2026). Jamal: "you keep
            # testing the same thing in MusicTrail instead of rotating among different key or feature groups." itemHints,
            # new 10 December, played in every tidy for three days, since the code changes every build and it never
            # passed. Now a feature test plays while it has not yet passed with its present file; once it has, it joins
            # the rotation of older tests; and after iFeatureTries failures in a row it waits, in the rotation too,
            # until its walk is changed, so one failing test cannot crowd out the rest.
            elif bFeature and dOne.get("passedfile", "") == sFilePrint:
                iAgo = (oToday - oLast).days if oLast else 9999
                lGuards.append((iAgo, sTest, sKey, sPrint))
                logLine("%s: a feature test that has passed with this walk, so it joins the rotation; last played %s" % (sKey, dOne.get("played", "") or "never"))
            elif bFeature and int(dOne.get("fails", "0") or 0) >= iFeatureTries:
                iAgo = (oToday - oLast).days if oLast else 9999
                lGuards.append((iAgo, sTest, sKey, sPrint))
                logLine("%s: a feature test that failed %s in a row with this walk; it waits in the rotation until the walk changes" % (sKey, dOne.get("fails")))
            elif bFeature:
                logLine("%s: a feature test (new %s) not yet passed with this walk, and the code changed, so it plays" % (sKey, oNew.isoformat()))
                lsDue.append((sTest, sKey, sPrint, "feature test"))
            else:
                iAgo = (oToday - oLast).days if oLast else 9999
                lGuards.append((iAgo, sTest, sKey, sPrint))
                logLine("%s: an older test, last played %s; a guard candidate" % (sKey, dOne.get("played", "") or "never"))
        lGuards.sort(key=lambda t: -t[0])
        if lGuards and lGuards[0][0] >= iGuardEvery:
            iAgo, sTest, sKey, sPrint = lGuards[0]
            lsDue.append((sTest, sKey, sPrint, "guard, last played %s" % ("never" if iAgo == 9999 else countNoun(iAgo, "day") + " ago")))
        # THE LOG SAYS WHY NONE PLAYED (kit 1.464.0, 13 December 2026). DbDo's tidy of 13 December logged "not played this
        # build; the rotation plays one older test a build" for both its tests and played neither, which read as a fault:
        # the oldest had played a day before, inside iGuardEvery, so none was due. Each line now says which case it is.
        bGuardDue = bool(lGuards) and lGuards[0][0] >= iGuardEvery
        for iAgo, sTest, sKey, sPrint in lGuards[1:] if bGuardDue else lGuards:
            if bGuardDue: logLine("%s: not played this build; the rotation plays one older test a build" % sKey)
            else: logLine("%s: not played this build; the rotation plays an older test once it is %s since its last play, and the oldest played %s"
                          % (sKey, countNoun(iGuardEvery, "day"), "never" if lGuards[0][0] == 9999 else ("today" if lGuards[0][0] == 0 else countNoun(lGuards[0][0], "day") + " ago")))
        writeSimpleInix(sState, dState, "; " + os.path.basename(sState) + " -- runMacro's record of each live test: its file's fingerprint and the day it last played.")
        if not lsDue: return lsDone
        if appIsOpen(sApp):
            fnSay("%s is open, so %s for a tidy when it is closed." % (sApp, "its live test waits" if len(lsDue) == 1 else "its %d live tests wait" % len(lsDue)))
            return lsDone
        if not readerRunning():
            fnSay("No screen reader is running, so %s's live tests wait for a tidy with JAWS or NVDA running." % sApp)
            return lsDone
        for sTest, sKey, sPrint, sWhy in lsDue:
            fnSay("Live test %s (%s): %s will open, and keys will be pressed in it for about a minute. Keep your hands off the keyboard." % (os.path.splitext(os.path.basename(sTest))[0], sWhy, sApp))
            iCode = play(sTest, sProject=sProject, bStartProject=True)
            dOne = dState.setdefault(os.path.basename(sTest), {})
            sPlayedPrint = oCache.fingerprint([sTest], [])
            dOne.update({"fileprint": sPlayedPrint, "played": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"), "why": sWhy,
                         "result": "passed" if iCode == 0 else "did not pass (exit %d)" % iCode})
            if iCode == 0: dOne.update({"passedfile": sPlayedPrint, "fails": "0"})
            else: dOne["fails"] = str(int(dOne.get("fails", "0") or 0) + 1)
            writeSimpleInix(sState, dState, "; " + os.path.basename(sState) + " -- runMacro's record of each live test: its file's fingerprint and the day it last played.")
            if iCode == 0:
                oCache.record(sKey, sPrint, [])
                lsDone.append("live test %s passed" % os.path.basename(sTest))
            else:
                lsDone.append("live test %s did not pass (exit %d); recordWalk's report in logs says what was heard" % (os.path.basename(sTest), iCode))
        for s in lsDone: fnSay(s[:1].upper() + s[1:] + ".")
    except Exception:
        logLine("live tests stopped on an error: " + traceback.format_exc())
        lsDone.append("the live tests stopped on an error; the log says why")
    return lsDone


def projectHere():
    """The project this is run from: the working folder, or the one above it, when it holds scripts and configs."""
    sHere = os.getcwd()
    for sDir in (sHere, os.path.dirname(sHere)):
        if os.path.isdir(os.path.join(sDir, "scripts")) and os.path.isdir(os.path.join(sDir, "configs")): return sDir
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def defaultMacros():
    """NO ARGUMENT IS NEEDED (17 November 2026): with no macro named, the most likely wish is the app's own tests --
    every .inix in scripts\\tests of the app this is run from, or, from HomerDev, of every Homer app beside it."""
    sHere = projectHere()
    lsFolders = [sHere]
    if os.path.basename(os.path.normpath(sHere)).lower() == "homerdev":
        lsFolders = [os.path.join(os.path.dirname(sHere), s) for s in ("DbDo", "EdSharp", "FileDir", "HomerView")]
    lsMacros = []
    for sFolder in lsFolders: lsMacros += sorted(s for s in glob.glob(os.path.join(sFolder, "scripts", "tests", "*.inix")) if isMacroFile(s))
    return lsMacros


def main():
    oParser = argparse.ArgumentParser(description="Play a Homer macro script in its app, heard through the screen reader.")
    oParser.add_argument("macro", nargs="*")
    oParser.add_argument("--check", action="store_true")
    oParser.add_argument("--no-hear", action="store_true")
    oParser.add_argument("--keep", action="store_true")
    oArgs = oParser.parse_args([s.lower() if s.startswith("--") else s for s in sys.argv[1:]])
    iWorst = 0
    if not oArgs.macro:
        # EVERY RUN LOGS, AND NO TESTS IS AN ANSWER, NOT A FAILURE (17 November 2026). In EdSharp, HomerView and
        # HomerDev, runMacro with no macro named found none, said so only on the console, wrote no log and ended with
        # code 2, which read as a failure. Now the run has its log from the first line, EdSharp has tests of its own,
        # and an app with none is told so plainly and ends with code 0.
        global sLogPath
        sProject = projectHere()
        sLogPath = os.path.join(sProject, "logs", os.path.basename(os.path.normpath(sProject)) + "-runMacro-" + sStamp + ".log")
        os.makedirs(os.path.dirname(sLogPath), exist_ok=True)
        logLine("runMacro started with no macro named; script=%s; Python %s; %s; cwd=%s; project=%s" % (
            os.path.abspath(__file__), sys.version.split()[0], platform.platform(), os.getcwd(), sProject))
        oArgs.macro = defaultMacros()
        logLine("macros found: " + ("; ".join(oArgs.macro) or "none"))
        if not oArgs.macro:
            sayLine("%s has no live tests in scripts\\tests yet, so nothing was played." % os.path.basename(os.path.normpath(sProject)))
            return 0
        sayLine("No macro was named, so the %s in scripts\\tests %s %s." % (countNoun(len(oArgs.macro), "live test"), "is" if len(oArgs.macro) == 1 else "are", "checked" if oArgs.check else "played"))
    for sMacro in oArgs.macro:
        if not os.path.isfile(sMacro):
            sayLine("No macro at %s." % sMacro); iWorst = max(iWorst, 2); continue
        iWorst = max(iWorst, play(sMacro, bCheck=oArgs.check, bHear=not oArgs.no_hear, bKeep=oArgs.keep))
    return iWorst


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception:
        logLine("ERROR " + traceback.format_exc())
        print("runMacro stopped on an error; the log says why: " + sLogPath)
        sys.exit(2)
