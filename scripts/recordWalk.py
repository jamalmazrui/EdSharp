r"""recordWalk.py -- drive a Homer app through a walk, record what the screen reader says, and compare.

WHY THIS EXISTS (3 November 2026)

uiCheck drives a program through Windows UI Automation and checks what appears, and says plainly that it
does not hear speech. The tutorials' Hear lines are what a screen reader should say, written by hand and
marked "confirm with a live run". This script is that live run: it presses each step's keys in the real
program while JAWS (or NVDA) runs as usual, records the computer's own sound, writes it down with a local
speech recognizer, and sets beside it, step by step, what the walk expected, what UI Automation says has
focus, and what the app itself said in its speech log.

WHAT IT NEEDS. Python 3 and the internet the first time, to install pywinauto, comtypes, soundcard, numpy
and faster-whisper with pip, for this user only, and to download the speech model (about 500 MB for small.en,
once). No administrator rights. The app must be running, or installed where Windows can start it.

WHILE IT RUNS, keep your hands off the keyboard: it presses keys in the app. To stop it, switch to any
other window -- before every step it checks that the app is still in front, and stops if not.

THE WALK. The same format as a tutorial walk: [step] sections with Key=, Hear= and Say= lines, plus two of
its own, both optional:

    Type=seahawks       text typed before the Key, letter by letter
    Wait=6              seconds to listen after the key, instead of the default
    Press=2             the key pressed twice in quick succession, a double press

recordWalk menus walks every menu item and the Alternate Menu without a walk file; --menus and --items set how far.

USAGE

    recordWalk                          WITH NO ARGUMENTS, THE SENSIBLE WHOLE: the pilot walk, each window scanned once with
                                        Axe.Windows, and then Tutorial 1 performed live -- the menus through the real screen
                                        reader -- when its recording is missing or older than the tutorial or the program
    recordWalk --walk C:\path\walk.inix another walk
    recordWalk --steps 3                only the first three steps
    recordWalk --wait 5                 listen five seconds after each key (default 4)
    recordWalk --model base.en          a smaller, faster, less accurate recognizer (default small.en)
    recordWalk --no-transcribe          record and report, and write nothing down
    recordWalk --no-axe                 leave out the scans
    recordWalk 1                        the same as recordWalk --tutorial --walk 1: Tutorial 1 performed live
    recordWalk --tutorial --walk 1       (or the tutorial's path; a number finds help\Tutorial_1_*.inix)
                                        perform a tutorial live: the host's lines in one Windows voice, the real screen
                                        reader recorded at each key, joined into one recording, <walk>-live.wav and .mp3
    recordWalk --keep                   leave the app open at the end; by default it is closed, so its closing says the run is over
    recordWalk --speaker Headphones     record the sound output whose name holds Headphones (the log names them all)
    recordWalk --app DbDo               the app, when the folder does not say
    recordWalk 2 --video                Tutorial 2 performed live AND filmed: the app's window recorded while the keys are
                                        pressed and the real screen reader speaks, the host's lines in the first voice, and
                                        captions of every line and key, as <walk>-live.mp4 with <walk>-live.srt beside it
                                        -- a tutorial a sighted friend, assistant or technologist can watch

Writes logs\<App>-recordWalk-<stamp>.log, logs\<App>-recordWalk-<stamp>.md (the report), and one .wav per
step under results\recordWalk-<stamp>. Exit code 0 when every step was heard as expected, 1 otherwise.
"""

import argparse, ctypes, datetime, difflib, glob, json, os, platform, re, shutil, subprocess, sys, time, traceback, urllib.request, wave, zipfile
# A TEST LAUNCH SAYS NOTHING ABOUT VERSIONS (kit 1.413.0): every Homer app now says "Latest version" or "F11 to elevate"
# four seconds after it opens, which would land in a walk's recording. The apps this script starts inherit this.
os.environ["HomerLaunchCheck"] = "0"

iDefaultWait, iSampleRate, nMatchNeeded = 4, 16000, 0.6
# Listening (3 November 2026): chunks of a quarter second; speech is a chunk louder than 0.01 (JAWS peaked 0.13 to 0.22);
# half a second of quiet before a key, 0.8 after speech ends, at most ten seconds to settle and fifteen to listen.
nChunkSeconds, nMaxListen, nMaxSettle, nQuietAfter, nQuietBefore, nSpeechLevel = 0.25, 15, 10, 0.8, 0.5, 0.01
sDefaultModel = "small.en"

sStamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
sScriptDir = os.path.dirname(os.path.abspath(__file__))
# THE APP'S FOLDER (5 November 2026): recordWalk lives in the kit's scripts, and is run from the app's folder; that
# folder, when it has a scripts folder of its own, is the app's. Run from the app's own scripts, the folder above it.
sProject = os.getcwd() if (os.path.isdir(os.path.join(os.getcwd(), "scripts"))
                           and os.path.normcase(os.path.abspath(os.getcwd())) != os.path.normcase(os.path.dirname(sScriptDir))) \
    else os.path.dirname(sScriptDir)

sLogPath = ""
sStartExe = ""
lsReport = []


def logLine(sText):
    """Writes one line to the detailed log."""
    if not sLogPath: return False
    with open(sLogPath, "a", encoding="utf-8") as fLog:
        fLog.write(datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3] + "  " + sText + "\n")
    return True


def sayLine(sText=""):
    """Writes a line to the console, which JAWS reads, and to the log."""
    print(sText, flush=True)
    logLine("CONSOLE: " + sText)
    return True


# ---- the menus, read and checked (10 November 2026) ----
#
# WHY. recordWalk menus pressed Down Arrow 25 times in every menu, so a short menu wrapped and repeated, a submenu was
# never opened, and nothing was checked: the report held only what the recognizer made of JAWS's speech. Now the
# menus are read first through UI Automation -- each menu's items, a submenu's items, each item's access letter and
# key -- and the walk is made from what is there: Down Arrow once per item, Right Arrow into a submenu and Left Arrow
# out, Escape and Right Arrow to the next menu. Homer's menu rules are checked on what was read, and the findings
# lead the report.
lsMenuAudit = []

def uiaKeyOf(oElement, sProperty):
    """An element's AccessKey or AcceleratorKey, as UI Automation reports it; "" when it has none."""
    try: return (getattr(oElement.element_info.element, "Current" + sProperty) or "").strip()
    except Exception: return ""

def importMenuCode():
    """The kit's menuCode module (3 December 2026), from beside this script, else from the kit -- above the project,
    C:\\HomerDev or the HomerDev variable -- since an app's build may copy this script without it. None when absent."""
    try:
        import menuCode
        return menuCode
    except ImportError:
        pass
    lsPlaces, sUp = [], os.getcwd()
    while True:
        lsPlaces.append(os.path.join(sUp, "HomerDev", "scripts"))
        if os.path.dirname(sUp) == sUp: break
        sUp = os.path.dirname(sUp)
    lsPlaces += [r"C:\HomerDev\scripts", os.path.join(os.environ.get("HomerDev", ""), "scripts")]
    for sPlace in lsPlaces:
        if os.path.isfile(os.path.join(sPlace, "menuCode.py")):
            sys.path.insert(0, os.path.abspath(sPlace))
            try:
                import menuCode
                return menuCode
            except ImportError:
                return None
    return None


def letterOf(sKey):
    """The letter of a key such as "Alt+F" or "Control+O"; "" when the key is not a letter."""
    sLast = re.split(r"[+ ]", sKey.strip())[-1] if sKey.strip() else ""
    return sLast.upper() if len(sLast) == 1 and sLast.isalpha() else ""

def hasSubmenu(oItem):
    try: return oItem.iface_expand_collapse.CurrentExpandCollapseState != 3   # 3 is a leaf, with nothing to open
    except Exception: return False

def menuItemsOf(oItem, iDepth):
    """The items of the menu oItem opens, a submenu's items one level down; oItem is closed again after."""
    lItems = []
    try:
        oItem.expand(); time.sleep(0.5)
    except Exception as exceptionError:
        logLine("menu audit: " + oItem.window_text() + " did not open: " + str(exceptionError)); return lItems
    lKids = oItem.children(control_type="MenuItem")
    if not lKids:
        # Windows Forms may put an open menu under the desktop, as its own Menu window.
        try:
            from pywinauto import Desktop
            for oMenu in Desktop(backend="uia").windows(control_type="Menu"):
                lKids = oMenu.children(control_type="MenuItem")
                if lKids: break
        except Exception as exceptionError: logLine("menu audit: no open menu found: " + str(exceptionError))
    for oKid in lKids:
        dItem = {"name": oKid.window_text().strip(), "access": letterOf(uiaKeyOf(oKid, "AccessKey")), "key": uiaKeyOf(oKid, "AcceleratorKey"),
                 "enabled": oKid.is_enabled(), "items": []}
        if iDepth < 1 and hasSubmenu(oKid): dItem["items"] = menuItemsOf(oKid, iDepth + 1)
        lItems.append(dItem)
    try: oItem.collapse()
    except Exception: pass
    return lItems

def menuTreeFromCode(sRoot):
    """The app's menus as its code builds them (10 November 2026): each menu's items in order, a submenu's items one
    level down, hidden items left out, and each item's access letter and key. UI Automation found Windows Forms
    menus but none of their items, twice, so the walk fell back to pressing Down Arrow 25 times, and short menus
    wrapped and repeated; the code is the same source the release gate checks. [] when no menu is found."""
    sCode = ""
    for sPath in sorted(glob.glob(os.path.join(sRoot, "*.cs"))):
        try:
            with open(sPath, encoding="utf-8-sig", errors="replace") as fIn: sText = fIn.read()
        except Exception: continue
        sCode += "\n".join(s for s in sText.splitlines() if not s.lstrip().startswith("//")) + "\n"
    # THE CODE THAT RUNS (3 December 2026): a branch a constant turns off is left out, as is an item made invisible,
    # so the walk expects only what the menu shows; menuCode is shared with check.py's release gate.
    menuCode = importMenuCode()
    if menuCode: sCode = menuCode.liveCode(sCode)
    else: logLine("menu audit: the kit's menuCode.py was not found, so dead branches and hidden items are read too")
    def letterOfCaption(sCaption):
        oMatch = re.search(r"&([^&])", sCaption)
        return oMatch.group(1).upper() if oMatch else ""
    def plain(sCaption): return sCaption.replace("&", "").replace("...", "").strip()
    setHidden = set(re.findall(r"\b(\w+)\.Visible\s*=\s*false\s*;", sCode))
    lMenus = []
    lTops = re.findall(r'(mi[A-Za-z]+)\s*=\s*addMenu\("([^"]*)"\)', sCode)
    if lTops:
        # DbDo: addMenu for each menu, addItem(parent, ...) for each item, parent.DropDownItems.Add(sub) for a submenu,
        # all in the order the code runs them.
        dSub = dict(re.findall(r'ToolStripMenuItem\s+(mi[A-Za-z]+)\s*=\s*new\s+\w*MenuItem\("([^"]*)"\)', sCode))
        dChildren = {}
        oScan = re.compile(r'(?:(\w+)\s*=\s*)?addItem\((mi[A-Za-z]+),\s*"([^"]*)",\s*"[^"]*",\s*([^,]+?),|(mi[A-Za-z]+)\.DropDownItems\.Add\((mi[A-Za-z]+)\)')
        for oMatch in oScan.finditer(sCode):
            if oMatch.group(2):
                sVar, sParent, sCaption, sKeys = oMatch.group(1), oMatch.group(2), oMatch.group(3), oMatch.group(4)
                if sVar and sVar in setHidden: continue
                if menuCode and menuCode.hidden(sCode[oMatch.end():oMatch.end() + 400]): continue
                dChildren.setdefault(sParent, []).append({"name": plain(sCaption), "access": letterOfCaption(sCaption),
                    "key": menuCode.friendlyKeys(sKeys) if menuCode else sKeys.replace("Keys.", "").replace(" | ", "+").replace("|", "+").strip(),
                    "enabled": True, "items": [], "var": sVar or ""})
            elif oMatch.group(5) and oMatch.group(6) in dSub:
                sSub = oMatch.group(6)
                dChildren.setdefault(oMatch.group(5), []).append({"name": plain(dSub[sSub]), "access": letterOfCaption(dSub[sSub]),
                    "key": "", "enabled": True, "items": [], "var": sSub})
        for dList in dChildren.values():
            for dItem in dList:
                if dItem["var"] in dChildren and not dItem["items"]: dItem["items"] = dChildren[dItem["var"]]
        for sVar, sCaption in lTops:
            lMenus.append({"name": plain(sCaption), "access": letterOfCaption(sCaption), "items": dChildren.get(sVar, [])})
        return lMenus
    # EdSharp and FileDir: each item assigned to a variable, then each menu's items listed in order with AddRange.
    dItems = {}
    for sVar, sCaption, sRest in re.findall(r'(\w+)\s*=\s*(?:CreateMenuItem|menu_Helper|CreateMenu)\("([^"]*)"(.*?)\)\s*;', sCode):
        oKey = re.match(r',\s*"([^"]*)"', sRest)
        dItems[sVar] = {"name": plain(sCaption), "access": letterOfCaption(sCaption), "key": oKey.group(1) if oKey else "", "enabled": True, "items": []}
    for sVar, sCaption in re.findall(r'(\w+)\s*=\s*new\s+\w*MenuItem\("([^"]*)"', sCode):
        dItems.setdefault(sVar, {"name": plain(sCaption), "access": letterOfCaption(sCaption), "key": "", "enabled": True, "items": []})
    dLists = {}
    for sParent, sList in re.findall(r'(\w+)\.DropDownItems\.AddRange\(new ToolStrip(?:Menu)?Item\[\]\s*\{([^}]*)\}', sCode, re.S):
        dLists[sParent] = [s for s in re.findall(r"\w+", sList) if s in dItems and s not in setHidden]
    def build(sVar, iDepth):
        dItem = dict(dItems[sVar])
        if iDepth < 2 and sVar in dLists: dItem["items"] = [build(s, iDepth + 1) for s in dLists[sVar]]
        return dItem
    oTops = re.search(r'\w+\.Items\.AddRange\(new ToolStrip(?:Menu)?Item\[\]\s*\{([^}]*)\}', sCode, re.S)
    if not oTops: return []
    for sTop in re.findall(r"\w+", oTops.group(1)):
        if sTop in dItems:
            dMenu = build(sTop, 0)
            lMenus.append({"name": dMenu["name"], "access": dMenu["access"], "items": dMenu["items"]})
    return lMenus


def openMenuItems(sPid, setSeen):
    """The items of the menu that has just opened: a visible window of the app's process not in setSeen. Each item is
    {name, access, key, enabled, sub}, sub True when it opens a submenu."""
    from pywinauto import Desktop
    for iTry in range(6):
        time.sleep(0.4)
        for oWin in Desktop(backend="uia").windows(process=sPid):
            if oWin.handle in setSeen: continue
            try: lKids = oWin.descendants(control_type="MenuItem")
            except Exception: lKids = []
            if lKids:
                setSeen.add(oWin.handle)
                return [{"name": o.window_text().strip(), "access": letterOf(uiaKeyOf(o, "AccessKey")), "key": uiaKeyOf(o, "AcceleratorKey"),
                         "enabled": o.is_enabled(), "sub": hasSubmenu(o), "items": []} for o in lKids]
    return []

def readMenus(sApp):
    """The app's menus, read by opening each with the keyboard (10 November 2026): Windows Forms menus did not open
    for UI Automation's expand, so each menu is opened as a person opens it -- F10, Right Arrow to it, Down Arrow --
    and read from the window that appears; a submenu is opened with Right Arrow and read the same way."""
    try:
        from pywinauto.application import Application
        from pywinauto.keyboard import send_keys
        lWindows = windowsOf(sApp + ".exe")
        hWnd = lWindows[0][0]
        oApp = Application(backend="uia").connect(handle=hWnd)
        sPid = oApp.process
        oWin = oApp.window(handle=hWnd)
        lBars = []
        for oChild in oWin.children():
            try:
                if oChild.element_info.control_type in ("MenuBar", "ToolBar") and oChild.children(control_type="MenuItem"): lBars.append(oChild)
            except Exception: pass
        if not lBars: logLine("menu reader: no menu bar among the window's children"); return []
        oBar = max(lBars, key=lambda o: len(o.children(control_type="MenuItem")))
        lMenus = [{"name": o.window_text().strip(), "access": letterOf(uiaKeyOf(o, "AccessKey")), "items": []} for o in oBar.children(control_type="MenuItem")]
        for iMenu, dMenu in enumerate(lMenus):
            oWin.set_focus(); time.sleep(0.3)
            setSeen = set(o.handle for o in __import__("pywinauto").Desktop(backend="uia").windows(process=sPid))
            send_keys("{F10}" + "{RIGHT}" * iMenu + "{DOWN}")
            dMenu["items"] = openMenuItems(sPid, setSeen)
            iAt = 0
            for iItem, dItem in enumerate(dMenu["items"]):
                if not dItem["sub"]: continue
                send_keys("{DOWN}" * (iItem - iAt)); iAt = iItem
                send_keys("{RIGHT}")
                dItem["items"] = [dict(d, sub=False) for d in openMenuItems(sPid, setSeen)]
                send_keys("{ESC}"); time.sleep(0.2)
                if not dItem["items"]: dItem["sub"] = False
            send_keys("{ESC}{ESC}{ESC}"); time.sleep(0.3)
            logLine("menu reader: %s, %d items" % (dMenu["name"], len(dMenu["items"])))
        return lMenus
    except Exception:
        logLine("menu reader: the menus could not be read: " + traceback.format_exc()); return []

def checkMenus(lMenus):
    """Homer's menu rules, checked on what was read: each line a finding; [] when every rule holds. The same rules
    check.py's release gate applies (10 November 2026): no letter shared in one menu; a letter starts a word of the
    name and is the key's letter, Shift or not; no letter on a function, arrow or symbol key; a key's letter starts a
    word. An item with no letter is not a finding: a function key's item, or one whose key letter another item has,
    takes none."""
    lFindings = []
    def words(sName): return re.findall(r"[A-Za-z][A-Za-z0-9']*", sName)
    def mainKey(sKey):
        lParts = [s for s in re.split(r"[+ ]", sKey.split(" or ")[0].strip()) if s]
        lMain = [s for s in lParts if s not in ("Alt", "Control", "Shift", "Ctrl")]
        return lMain[-1] if lMain else ""
    def exempt(sLetter, sName):
        return (sLetter == "X" and re.search(r"ex", sName, re.I)) or (sLetter == "V" and re.search(r"voke", sName, re.I)) \
            or (sLetter == "Z" and re.search(r"toggle|status", sName, re.I)) \
            or (sLetter in "XCVZY" and re.search(r"cut|copy|paste|undo|redo|repeat", sName, re.I))
    def checkLevel(sWhere, lItems):
        dByLetter = {}
        for d in lItems:
            sName = d["name"]; sLetter = d.get("access", ""); sMain = mainKey(d.get("key", ""))
            bLetterKey = len(sMain) == 1 and sMain.isalpha()
            bSymbolKey = sMain not in ("", "None") and not (len(sMain) == 1 and sMain.isalnum()) and not re.match(r"^D\d$", sMain)
            lInitials = [w[0].upper() for w in words(sName)]
            if sLetter:
                dByLetter.setdefault(sLetter, []).append(sName)
                if sLetter not in lInitials and not exempt(sLetter, sName):
                    lFindings.append("%s: %s has access letter %s, which starts none of its words" % (sWhere, sName, sLetter))
                if bLetterKey and sMain.upper() != sLetter and not exempt(sMain.upper(), sName):
                    lFindings.append("%s: %s has access letter %s but key %s" % (sWhere, sName, sLetter, d["key"]))
                if bSymbolKey:
                    lFindings.append("%s: %s has access letter %s, but its key %s is not a letter" % (sWhere, sName, sLetter, d["key"]))
            if d.get("items"): checkLevel(sWhere + " > " + sName, d["items"])
        for sLetter, lNames in sorted(dByLetter.items()):
            if len(lNames) > 1: lFindings.append("%s: access letter %s is shared by %s" % (sWhere, sLetter, "; ".join(lNames)))
        # NAMES TOO (3 December 2026): two words at least, and no name twice in one menu.
        oMenuCode = importMenuCode()
        if sWhere != "menu bar" and oMenuCode: lFindings.extend(oMenuCode.nameFindings(sWhere, lItems))
    checkLevel("menu bar", [{"name": d["name"], "access": d["access"], "key": "", "items": []} for d in lMenus])
    for dMenu in lMenus: checkLevel(dMenu["name"], dMenu["items"])
    return lFindings

def menuWalkSteps(lMenus, iAlternate):
    """The walk's lines for what was read: each item heard by name, submenus entered and left.
    EACH MENU OPENED AFRESH (kit 1.451.1, 11 December 2026). The walk went Escape, Right Arrow from one menu to the next,
    but after Escape the menu bar stays in its open mode, so Right Arrow opened the next menu with its first item already
    chosen, and the walk's first Down Arrow skipped to the second: DbDo's menu walk of 11 December heard every item of
    every menu after File one step early, 84 of 223 lines NOT HEARD, though each item was there. Each menu is now opened
    as the menu reader opens it, from outside the bar: Escape twice, F10, Right Arrow to the menu, Down Arrow.
    SHIFT+F1 IN A MENU (kit 1.451.1). On each menu's first item the walk presses Shift+F1, which MenuSpeech.watchHelp
    answers with the item's full description, and after the menu bar the same in the Context Menu (Shift+F10). The walk
    cannot know each description, so these steps expect nothing: the report shows what was heard and what the app said."""
    lLines = []
    def step(sKey, sSay, sHear="", iWait=2):
        lLines.extend(["[step]", "Say=" + sSay, "Key=" + sKey, "Wait=" + str(iWait)] + (["Hear=" + sHear] if sHear else []) + [""])
    for iMenu, dMenu in enumerate(lMenus):
        step("F10", "F10, the menu bar.", lMenus[0]["name"] if iMenu == 0 else "", 3)
        for iRight in range(1, iMenu + 1): step("Right", "The " + lMenus[iRight]["name"] + " menu's name.", lMenus[iRight]["name"] if iRight == iMenu else "")
        for iItem, dItem in enumerate(dMenu["items"]):
            step("Down", "%s menu, %s." % (dMenu["name"], dItem["name"]), dItem["name"], 3 if iItem == 0 else 2)
            if iItem == 0: step("Shift+F1", "Shift+F1 on %s: its full description." % dItem["name"], "", 4)
            if dItem["items"]:
                for iSub, dSub in enumerate(dItem["items"]):
                    step("Right" if iSub == 0 else "Down", "%s submenu, %s." % (dItem["name"], dSub["name"]), dSub["name"])
                step("Left", "Back to %s." % dItem["name"], dItem["name"])
        step("Escape", "The " + dMenu["name"] + " menu closed.", dMenu["name"])
        step("Escape", "Leaving the menu bar.")
    step("Shift+F10", "Shift+F10, the Context Menu.", "", 4)
    step("Down", "Context Menu, its second command.")
    step("Shift+F1", "Shift+F1 in the Context Menu: the command's full description.", "", 4)
    step("Escape", "The Context Menu closed.")
    step("Alt+F10", "Alt+F10, the Alternate Menu.", "Alternate Menu", 4)
    for iItem in range(2, max(2, iAlternate) + 1): step("Down", "Alternate Menu, command %d." % iItem)
    step("End", "Alternate Menu, the last command.")
    step("Home", "Alternate Menu, the first command.")
    step("Escape", "The Alternate Menu closed.")
    return lLines


def ensurePackages():
    """Installs, for this user only, the packages the run needs, when they are missing. Returns True when all import."""
    # SOUNDCARD FIRST (3 November 2026). pywinauto starts COM in multithreaded mode as it loads; soundcard then
    # starts COM itself, is told "already started" (S_FALSE, 1) and treats that success as an error -- "Error
    # 0x100000001" on all three of the first runs. Loaded first, soundcard starts COM, and pywinauto and comtypes
    # accept the apartment they find.
    dNeeded = {"soundcard": "soundcard", "numpy": "numpy", "pywinauto": "pywinauto", "comtypes": "comtypes"}
    lMissing = []
    for sModule, sPackage in dNeeded.items():
        try:
            __import__(sModule)
        except ImportError:
            lMissing.append(sPackage)
    if lMissing:
        sayLine("Installing " + ", ".join(lMissing) + " for this user. This happens once.")
        iCode = subprocess.call([sys.executable, "-m", "pip", "install", "--user", "--quiet"] + lMissing)
        logLine("pip install " + " ".join(lMissing) + " exit " + str(iCode))
    try:
        import soundcard, numpy, pywinauto, comtypes
        return True
    except ImportError as exceptionError:
        sayLine("A package could not be installed: " + str(exceptionError) + ". The log has pip's answer.")
        return False


def ensureWhisper():
    """faster-whisper, installed when missing; None when it cannot be."""
    try:
        from faster_whisper import WhisperModel
        return WhisperModel
    except ImportError:
        pass
    sayLine("Installing faster-whisper, the local speech recognizer. This happens once.")
    iCode = subprocess.call([sys.executable, "-m", "pip", "install", "--user", "--quiet", "faster-whisper"])
    logLine("pip install faster-whisper exit " + str(iCode))
    try:
        from faster_whisper import WhisperModel
        return WhisperModel
    except ImportError as exceptionError:
        logLine("faster-whisper still does not import: " + str(exceptionError))
        return None


def findWhisperCpp():
    """HomerScribe's whisper.cpp, when it is installed: (program, model) or ("", ""). The fallback when
    faster-whisper cannot be installed, which happens on a Python too new for its engine."""
    lRoots = [os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "HomerScribe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "HomerScribe")]
    sExe, sModel = "", ""
    for sRoot in lRoots:
        for sDir, _lDirs, lFiles in os.walk(sRoot):
            for sFile in lFiles:
                sLower = sFile.lower()
                if not sExe and sLower in ("whisper-cli.exe", "main.exe", "whisper.exe"): sExe = os.path.join(sDir, sFile)
                if sLower.startswith("ggml-") and sLower.endswith(".bin"):
                    if not sModel or ".en" in sLower: sModel = os.path.join(sDir, sFile)
    logLine("whisper.cpp: program " + (sExe or "not found") + ", model " + (sModel or "not found"))
    return (sExe, sModel) if sExe and sModel else ("", "")


def transcribeCpp(sExe, sModel, sWave):
    """Writes a recording down with whisper.cpp."""
    sOut = os.path.splitext(sWave)[0]
    lCommand = [sExe, "-m", sModel, "-f", sWave, "-l", "en", "-nt", "-otxt", "-of", sOut]
    oRun = subprocess.run(lCommand, capture_output=True, text=True, timeout=300)
    logLine("whisper.cpp exit " + str(oRun.returncode) + " for " + os.path.basename(sWave))
    if os.path.isfile(sOut + ".txt"):
        with open(sOut + ".txt", "r", encoding="utf-8", errors="replace") as fIn: return " ".join(fIn.read().split())
    return ""


# ---- the walk ----

def walkOpen(sPath):
    """The file a walk needs open first: its [about] section's Open= line, environment variables expanded, or ""."""
    bAbout = False
    try:
        with open(sPath, "r", encoding="utf-8-sig") as fWalk:
            for sRaw in fWalk:
                sLine = sRaw.strip()
                if sLine.startswith("["): bAbout = sLine.lower() == "[about]"; continue
                if bAbout and "=" in sLine:
                    sName, sValue = [s.strip() for s in sLine.split("=", 1)]
                    if sName.lower() == "open" and sValue:
                        # In a sandbox, %LOCALAPPDATA% in a walk is the sandbox's, as it is for the app.
                        if os.environ.get("HomerLocalAppData", ""): sValue = re.sub(r"%LOCALAPPDATA%", lambda o: os.environ["HomerLocalAppData"], sValue, flags=re.I)
                        return os.path.expandvars(sValue)
    except OSError as oError:
        logLine("walk not read for Open=: " + str(oError))
    return ""


def readWalk(sPath, bAll=False):
    """The walk's steps: a list of dictionaries with sKey, sType, iWait, sSay and lHear. A walk keeps only the steps
    that press or type something; a tutorial (bAll) keeps its narration too."""
    lSteps, dStep = [], None
    with open(sPath, "r", encoding="utf-8-sig") as fWalk:
        for sRaw in fWalk:
            sLine = sRaw.strip()
            if sLine.startswith(";") or not sLine: continue
            if sLine.lower() == "[step]":
                dStep = {"sKey": "", "sType": "", "bKeys": False, "iWait": 0, "iPress": 1, "sSay": "", "lHear": [], "lWindow": [], "lFocus": [], "nPause": 0.0, "lStopIf": [], "lBefore": []}
                lSteps.append(dStep)
                continue
            if sLine.startswith("["):
                dStep = None
                continue
            if dStep is None or "=" not in sLine: continue
            sName, sValue = [s.strip() for s in sLine.split("=", 1)]
            sName = sName.lower()
            if sName == "key": dStep["sKey"] = sValue
            elif sName == "type": dStep["sType"] = sValue
            elif sName == "typekeys": dStep["sType"], dStep["bKeys"] = sValue, True
            elif sName == "say": dStep["sSay"] = sValue
            elif sName == "hear" and sValue: dStep["lHear"].append(sValue)
            # WHAT WINDOWS SHOWS, BESIDE WHAT WAS HEARD (17 November 2026, for runMacro): Window= is text the title of
            # the window in front must hold after the step, Focus= text the focused control's name, role or value
            # must hold, and Pause= seconds to wait before the key, for a macro's Wait line.
            elif sName == "window" and sValue: dStep["lWindow"].append(sValue)
            elif sName == "focus" and sValue: dStep["lFocus"].append(sValue)
            elif sName == "stopif" and sValue: dStep.setdefault("lStopIf", []).append(sValue)
            # KEYS THE NARRATION PRESSES FIRST (kit 1.463.0, 13 December 2026). DbDo's Tutorial 5 says "Escape. What to
            # read next is a saved script. Alt plus V", but its step pressed only Alt+V, so the Inspect Record dialog
            # stayed open, Alt+V beeped, and 12 of 19 expected lines went unheard; eleven steps across DbDo's tutorials
            # narrate an Escape they never press. Before= names keys pressed, in order and a moment apart, before the
            # step's Type and Key, so the narration stays whole: "Before=Escape", "Before=Down Arrow".
            elif sName == "before" and sValue: dStep.setdefault("lBefore", []).extend(s.strip() for s in sValue.split(",") if s.strip())
            elif sName == "pause":
                try: dStep["nPause"] = max(0.0, min(600.0, float(sValue)))
                except ValueError: logLine("Pause is not a number of seconds: " + sValue)
            elif sName == "press":
                # PRESS=2 (9 November 2026): the key pressed twice in quick succession, as a person double-presses a
                # Homer key to have its second meaning -- spell a value, or show a summary in a window.
                try: dStep["iPress"] = max(1, min(2, int(sValue)))
                except ValueError: logLine("Press is not 1 or 2: " + sValue)
            elif sName == "wait":
                try: dStep["iWait"] = int(sValue)
                except ValueError: logLine("Wait is not a whole number: " + sValue)
    return lSteps if bAll else [d for d in lSteps if d["sKey"] or d["sType"]]


# ---- A TUTORIAL PERFORMED LIVE (5 November 2026) ----------------------------------------------------------------------
# --tutorial reads a tutorial's [step] sections, narration and all. Before each key, the host's Say line is spoken by a
# Windows voice into a file -- never aloud, so it cannot spill into the recording of the screen reader -- then the key
# is pressed and the real reader recorded, as in any walk. A step with no key but a Hear line, where the tutorial has a
# second voice play the screen reader reading, gets a second Windows voice. Every piece is 16 kHz, 16-bit mono, the
# recording's own format, so they join end to end: <walk>-live.wav, and an .mp3 beside it when ffmpeg can be found.
def speechFrames(sText, iVoice):
    """sText spoken by the iVoice'th enabled Windows voice (the first when there are fewer), as 16-bit samples."""
    import numpy, tempfile
    sPath = os.path.join(tempfile.gettempdir(), "recordWalk-say.wav")
    sScript = ("Add-Type -AssemblyName System.Speech; $o = New-Object System.Speech.Synthesis.SpeechSynthesizer; "
               "$l = @($o.GetInstalledVoices() | Where-Object { $_.Enabled }); if ($l.Count -gt %d) { $o.SelectVoice($l[%d].VoiceInfo.Name) }; "
               "$f = New-Object System.Speech.AudioFormat.SpeechAudioFormatInfo(%d, [System.Speech.AudioFormat.AudioBitsPerSample]::Sixteen, "
               "[System.Speech.AudioFormat.AudioChannel]::Mono); $o.SetOutputToWaveFile($env:RW_WAV, $f); $o.Speak($env:RW_TEXT); $o.Dispose()") % (iVoice, iVoice, iSampleRate)
    oRun = subprocess.run(["powershell", "-NoProfile", "-Command", sScript], env=dict(os.environ, RW_WAV=sPath, RW_TEXT=sText),
                          capture_output=True, text=True, timeout=120)
    if oRun.returncode != 0: logLine("voice exit " + str(oRun.returncode) + ": " + (oRun.stderr or "").strip()[:500])
    with wave.open(sPath, "rb") as oWave:
        return numpy.frombuffer(oWave.readframes(oWave.getnframes()), dtype=numpy.int16)


def launchKey(sProject, sApp):
    """The app's own launch hotkey, from #define HotKey in its installer script, as a set of lower-case key names."""
    sIss = os.path.join(sProject, sApp + "_setup.iss")
    try:
        with open(sIss, encoding="utf-8-sig", errors="replace") as fIn:
            oMatch = re.search(r'^#define\s+HotKey\s+"([^"]+)"', fIn.read(), re.M)
        return keySet(oMatch.group(1)) if oMatch else set()
    except Exception:
        return set()


def keySet(sKey):
    dSame = {"ctrl": "control", "ctl": "control"}
    return set(dSame.get(s.strip().lower(), s.strip().lower()) for s in (sKey or "").split("+") if s.strip())


def framesToInt16(aFrames):
    import numpy
    aMono = aFrames.mean(axis=1) if aFrames.ndim > 1 else aFrames
    return (numpy.clip(aMono, -1.0, 1.0) * 32767).astype(numpy.int16)


# ---- FILMING A WALK (kit 1.456.0, 12 December 2026) ----------------------------------------------------------------
# Jamal: "I would want sighted friends, partners, assistants, or general technologists to see the screen reader in
# action. Can you prepare and produce such an mp4 as a tutorial?" A blind listener needs only the sound, which the live
# walk already makes; a sighted viewer wants to watch the app answer each key. So --video records the app's window with
# ffmpeg's screen grabber while the walk runs, and lays every sound on one clock beside it: the host's line where it was
# spoken, and each step's recording of the real screen reader from the moment its key went. Three choices, each for the
# viewer:
#   - The host's lines take real time. Without the film they are joined in afterwards; with it the walk waits while each
#     is said, so the screen holds still under the narration rather than racing ahead of it.
#   - The picture is the app's window, the region it covers on screen, so a dialog it opens is seen and the rest of the
#     desktop is not; the mouse pointer is left out, since nothing here uses it.
#   - Captions name each key in brackets and give what was said, the screen reader's words as the recognizer wrote them
#     down after the run (or the walk's own Hear lines when no recognizer is loaded), in a caption track in the .mp4 and
#     an .srt beside it for YouTube. Transcribing after the run, not between steps, keeps the film free of dead pauses.
dVideo = {"bOn": False, "oProc": None, "nZero": None, "sScreen": "", "lSound": [], "lCaptions": [], "tRegion": None, "lRects": [], "sApp": ""}


def noteFilmRects():
    """THE FILM IS FRAMED ON WHAT THE STEPS USED (kit 1.460.0, 13 December 2026). DbDo's films were of its whole main
    window, 1920 by 1040, with the table window a small box in the middle and the rest gray. At each filmed step the
    rectangles that matter are noted -- the active window inside the main one (an MDI child) and every other visible
    window of the app, such as a dialog or a menu -- and writeFilm crops the film to all of them together."""
    try:
        from ctypes import wintypes
        lWindows = windowsOf(dVideo["sApp"] + ".exe")
        if not lWindows: return
        hMain, hClient = lWindows[0][0], 0
        # The main window is the one with an MDI client inside, when there is one. WINFORMS NAMES ITS CLASS
        # "WindowsForms10.MDICLIENT.app.0.<n>" (kit 1.461.0, 13 December 2026): looking for "MDIClient" alone found
        # none in DbDo, so every rectangle was the whole window and the first framed film was kept whole.
        for hWindow, _iPid, _sTitle in lWindows:
            hFound = mdiClientOf(hWindow)
            if hFound: hMain, hClient = hWindow, hFound; break
        lHandles = [h for h, _iPid, _sTitle in lWindows if h != hMain]
        if hClient:
            hChild = ctypes.windll.user32.SendMessageW(hClient, 0x0229, 0, 0)   # WM_MDIGETACTIVE
            if hChild: lHandles.append(hChild)
        if not lHandles: lHandles = [hMain]
        for hWindow in lHandles:
            oRect = wintypes.RECT()
            if ctypes.windll.user32.GetWindowRect(hWindow, ctypes.byref(oRect)) and oRect.right > oRect.left and oRect.bottom > oRect.top:
                dVideo["lRects"].append((oRect.left, oRect.top, oRect.right, oRect.bottom))
    except Exception:
        logLine("film framing: the windows could not be read: " + traceback.format_exc()[-300:])


def mdiClientOf(hWindow):
    """The MDI client window inside hWindow, by a class name containing MDICLIENT in any case, or 0."""
    from ctypes import wintypes
    lFound = []
    fnProc = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def onChild(hChild, lParam):
        oClass = ctypes.create_unicode_buffer(256)
        ctypes.windll.user32.GetClassNameW(hChild, oClass, 256)
        if "mdiclient" in oClass.value.lower():
            lFound.append(hChild); return False
        return True
    ctypes.windll.user32.EnumChildWindows(hWindow, fnProc(onChild), 0)
    return lFound[0] if lFound else 0


def filmCrop():
    """The ffmpeg filter that crops the film to the rectangles noted, padded and widened to 16 by 9, or "" to keep the
    whole region: when nothing was noted, or the rectangles already fill most of it."""
    if not dVideo["lRects"] or not dVideo["tRegion"]: return ""
    iLeft, iTop, iWidth, iHeight = dVideo["tRegion"]
    iPad = 24
    iX1 = max(0, min(r[0] for r in dVideo["lRects"]) - iLeft - iPad); iY1 = max(0, min(r[1] for r in dVideo["lRects"]) - iTop - iPad)
    iX2 = min(iWidth, max(r[2] for r in dVideo["lRects"]) - iLeft + iPad); iY2 = min(iHeight, max(r[3] for r in dVideo["lRects"]) - iTop + iPad)
    if iX2 - iX1 < 100 or iY2 - iY1 < 100: return ""
    # Widened (or heightened) about its center to 16 by 9, within the region.
    iW, iH = iX2 - iX1, iY2 - iY1
    if iW * 9 < iH * 16: iW = min(iWidth, (iH * 16 + 8) // 9)
    else: iH = min(iHeight, (iW * 9 + 15) // 16)
    # Never closer than 960 by 540, so a lone small dialog keeps some of the window around it and is not blown up.
    if iW < 960: iW, iH = min(iWidth, 960), min(iHeight, 540)
    iCx, iCy = (iX1 + iX2) // 2, (iY1 + iY2) // 2
    iX = min(max(0, iCx - iW // 2), iWidth - iW); iY = min(max(0, iCy - iH // 2), iHeight - iH)
    iW, iH = iW // 2 * 2, iH // 2 * 2
    if iW * iH > 0.7 * iWidth * iHeight:
        logLine("film framing: the windows used fill %d%% of the region, so the film is kept whole" % (100 * iW * iH // (iWidth * iHeight)))
        return ""
    # A small crop is enlarged to at least 720 lines, so text stays readable on a large screen.
    sScale = ",scale=-2:720:flags=lanczos" if iH < 720 else ""
    logLine("film framing: %d rectangles noted; cropped to %dx%d at %d,%d of %dx%d%s" % (len(dVideo["lRects"]), iW, iH, iX, iY, iWidth, iHeight, ", enlarged to 720 lines" if sScale else ""))
    return "crop=%d:%d:%d:%d%s" % (iW, iH, iX, iY, sScale)


def findFfmpeg():
    """ffmpeg, the shared Homer component: on the PATH, else in the kit's exec folder; "" when neither."""
    sFfmpeg = shutil.which("ffmpeg") or ""
    for sKit in (os.environ.get("homerDev", ""), r"C:\HomerDev"):
        if not sFfmpeg and sKit and os.path.isfile(os.path.join(sKit, "exec", "ffmpeg.exe")): sFfmpeg = os.path.join(sKit, "exec", "ffmpeg.exe")
    return sFfmpeg


def startFilming(sApp, sPath):
    """Records the region of the app's main window to sPath at 15 frames a second. True once frames are coming."""
    import threading
    from ctypes import wintypes
    sFfmpeg = findFfmpeg()
    if not sFfmpeg:
        logLine("no ffmpeg, so no film")
        return False
    lWindows = windowsOf(sApp + ".exe")
    if not lWindows:
        logLine("no window of " + sApp + " to film")
        return False
    oRect = wintypes.RECT()
    ctypes.windll.user32.GetWindowRect(lWindows[0][0], ctypes.byref(oRect))
    iScreenWidth, iScreenHeight = ctypes.windll.user32.GetSystemMetrics(0), ctypes.windll.user32.GetSystemMetrics(1)
    iLeft, iTop = max(0, oRect.left), max(0, oRect.top)
    iRight, iBottom = min(iScreenWidth, oRect.right), min(iScreenHeight, oRect.bottom)
    # H.264 wants even sides; a window smaller than a phone screen is filmed as the whole screen instead.
    iWidth, iHeight = (iRight - iLeft) // 2 * 2, (iBottom - iTop) // 2 * 2
    if iWidth < 640 or iHeight < 360: iLeft, iTop, iWidth, iHeight = 0, 0, iScreenWidth // 2 * 2, iScreenHeight // 2 * 2
    lCommand = [sFfmpeg, "-y", "-loglevel", "error", "-nostats", "-progress", "pipe:1", "-f", "gdigrab", "-framerate", "15",
                "-draw_mouse", "0", "-offset_x", str(iLeft), "-offset_y", str(iTop), "-video_size", "%dx%d" % (iWidth, iHeight),
                "-i", "desktop", "-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-pix_fmt", "yuv420p", sPath]
    logLine("filming: " + " ".join(lCommand))
    oProc = subprocess.Popen(lCommand, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    # WHEN THE FILM'S FIRST FRAME WAS (its zero on the walk's clock): ffmpeg reports how much it has filmed, out_time,
    # every half second; the moment a report is read less what it says is an upper bound on the start, and the
    # smallest of them is the closest. Each sound is placed against it, so picture and speech line up.
    def readProgress():
        for sLine in oProc.stdout:
            if sLine.startswith("out_time_us="):
                try: iMicro = int(sLine.split("=", 1)[1])
                except ValueError: continue
                if iMicro <= 0: continue
                nZero = time.monotonic() - iMicro / 1000000.0
                if dVideo["nZero"] is None or nZero < dVideo["nZero"]: dVideo["nZero"] = nZero
    threading.Thread(target=readProgress, daemon=True).start()
    nUntil = time.monotonic() + 10
    while dVideo["nZero"] is None and time.monotonic() < nUntil and oProc.poll() is None: time.sleep(0.1)
    if dVideo["nZero"] is None:
        logLine("the film did not start: " + ((oProc.stderr.read() if oProc.poll() is not None else "") or "no frames within 10 s")[:500])
        try: oProc.kill()
        except Exception: pass
        return False
    time.sleep(1.0)   # a second of the window before the first word, and time for the start to settle
    dVideo.update({"bOn": True, "oProc": oProc, "sScreen": sPath, "tRegion": (iLeft, iTop, iWidth, iHeight), "sApp": sApp})
    noteFilmRects()
    logLine("filming %dx%d at %d,%d" % (iWidth, iHeight, iLeft, iTop))
    return True


def stopFilming():
    """Ends the recording cleanly, so the file is complete. True when ffmpeg finished well."""
    oProc = dVideo["oProc"]
    if oProc is None: return False
    time.sleep(1.5)   # the last answer heard, and a moment more of the window
    try:
        oProc.stdin.write("q\n")
        oProc.stdin.flush()
        oProc.wait(timeout=60)
    except Exception:
        logLine("ffmpeg did not stop when asked: " + traceback.format_exc())
        try: oProc.kill()
        except Exception: pass
    logLine("filming ended, exit " + str(oProc.returncode))
    return oProc.returncode == 0


def filmSound(aSamples, nAt, sCaption):
    """A piece of sound placed on the film's clock at nAt, with its caption."""
    if not dVideo["bOn"] or aSamples is None or not len(aSamples): return False
    nDuration = len(aSamples) / float(iSampleRate)
    dVideo["lSound"].append((nAt, aSamples))
    dVideo["lCaptions"].append([nAt, nAt + nDuration, sCaption])
    return True


def filmWords(oModel, sCppExe, sCppModel, sWaves):
    """What the reader said at each filmed step, written down after the run: {step: words}; each step's caption gets them."""
    dHeard = {}
    lFilmSteps = dVideo.get("lSteps", [])
    if lFilmSteps and (oModel is not None or sCppExe):
        sayLine("Writing down what the screen reader said, for the captions and the report: " + str(len(lFilmSteps)) + (" step." if len(lFilmSteps) == 1 else " steps."))
    for (iCaption, sKeyCaption, aFrames, iStep) in lFilmSteps:
        sHeardNow = ""
        try:
            aMono = (aFrames.mean(axis=1) if aFrames.ndim > 1 else aFrames).astype("float32")
            if oModel is not None:
                lSegments, _oInfo = oModel.transcribe(forRecognizer(aMono), language="en", vad_filter=True, beam_size=5,
                                                      condition_on_previous_text=False, initial_prompt=sRecognizerHint)
                sHeardNow = " ".join(o.text.strip() for o in lSegments).strip()
            elif sCppExe:
                sTemp = writeWave(os.path.join(sWaves, "caption%03d.wav" % iCaption), aFrames)
                sHeardNow = transcribeCpp(sCppExe, sCppModel, sTemp)
            sHeardNow = withoutStockPhrases(sHeardNow)
        except Exception:
            logLine("caption not written down for " + sKeyCaption + ": " + traceback.format_exc())
        logLine("step %d heard, written down after the film: %s" % (iStep, sHeardNow))
        dHeard[iStep] = sHeardNow
        if sHeardNow: dVideo["lCaptions"][iCaption][2] = sKeyCaption + " " + sHeardNow
    return dHeard


def scoreFilmed(lsReport, dHeard, sApp):
    """Fills the report lines held back during a filmed walk; returns (matched, checked, app heard, app spoke)."""
    iMatched = iChecked = iAppHeard = iAppSpoke = 0
    for (sKind, iStep, sWant, lOnes, sSaid, iLine) in dVideo.get("lScore", []):
        sHeard = dHeard.get(iStep, "")
        if sKind == "heard":
            lsReport[iLine] = "- **Heard:** " + (sHeard or "(nothing written down)") + (" -- OTHER SOUND was playing before the key, so this may not be the reader" if sWant else "")
        elif sKind == "hear":
            nShare = max(hearMatch(sOne, sHeard) for sOne in lOnes) if lOnes else 0.0
            nSaid = max(hearMatch(sOne, sSaid) for sOne in lOnes) if lOnes else 0.0
            bHeard = nShare >= nMatchNeeded
            iChecked += 1; iMatched += 1 if bHeard else 0
            lsReport[iLine] = ("- **Expected:** " + sWant + " -- " + ("heard" if bHeard else "NOT HEARD")
                               + " (" + str(int(nShare * 100)) + "% of its words)"
                               + ("" if bHeard else ("; " + sApp + "'s log has it, so the reader or the recognizer missed it" if nSaid >= nMatchNeeded else "; not in " + sApp + "'s log either")))
        else:
            nAppShare = hearMatch(sWant, sHeard)
            iAppSpoke += 1; iAppHeard += 1 if nAppShare >= 0.5 else 0
            lsReport[iLine] = "- **" + sApp + "'s words heard:** " + str(int(nAppShare * 100)) + "% of \"" + sWant + "\""
    logLine("filmed walk scored after the film: %d of %d expected lines heard; %d of %d of the app's own" % (iMatched, iChecked, iAppHeard, iAppSpoke))
    return iMatched, iChecked, iAppHeard, iAppSpoke


def hostSay(lLive, sText, iVoice):
    """A line of the walk spoken in voice iVoice: joined into the live recording, and in a film said in real time."""
    aSamples = speechFrames(sText, iVoice)
    lLive.append(aSamples)
    if dVideo["bOn"]:
        nAt = time.monotonic()
        filmSound(aSamples, nAt, sText)
        time.sleep(len(aSamples) / float(iSampleRate) + 0.4)
    return True


def srtTime(nSeconds):
    nSeconds = max(0.0, nSeconds)
    iMilli = int(round(nSeconds * 1000))
    return "%02d:%02d:%02d,%03d" % (iMilli // 3600000, iMilli // 60000 % 60, iMilli // 1000 % 60, iMilli % 1000)


def writeFilm(sWaves, sWalk):
    """The film, its sound and its captions joined as <walk>-live.mp4, with <walk>-live.srt beside it. Its path, or ""."""
    import numpy
    nZero = dVideo["nZero"]
    if nZero is None or not dVideo["sScreen"] or not os.path.isfile(dVideo["sScreen"]): return ""
    sBase = os.path.join(sWaves, os.path.splitext(os.path.basename(sWalk))[0] + "-live")
    nEnd = max([nAt - nZero + len(a) / float(iSampleRate) for (nAt, a) in dVideo["lSound"]] + [1.0])
    aTrack = numpy.zeros(int(iSampleRate * (nEnd + 1)), dtype=numpy.int32)
    for (nAt, aSamples) in dVideo["lSound"]:
        iFrom = max(0, int((nAt - nZero) * iSampleRate))
        aPart = aSamples[:max(0, len(aTrack) - iFrom)].astype(numpy.int32)
        aTrack[iFrom:iFrom + len(aPart)] += aPart
    sSound = sBase + "-sound.wav"
    with wave.open(sSound, "wb") as oWave:
        oWave.setnchannels(1); oWave.setsampwidth(2); oWave.setframerate(iSampleRate)
        oWave.writeframes(numpy.clip(aTrack, -32768, 32767).astype(numpy.int16).tobytes())
    # Captions in order, each ending where the next begins when they would overlap, so a player shows one at a time.
    lCaptions = sorted(dVideo["lCaptions"], key=lambda l: l[0])
    for i in range(len(lCaptions) - 1): lCaptions[i][1] = min(lCaptions[i][1] + 0.5, lCaptions[i + 1][0])
    lsSrt = []
    for i, (nFrom, nTo, sText) in enumerate([l for l in lCaptions if l[2].strip()], 1):
        lsSrt += [str(i), srtTime(nFrom - nZero) + " --> " + srtTime(max(nTo, nFrom + 1.0) - nZero), sText.strip(), ""]
    with open(sBase + ".srt", "w", encoding="utf-8") as fOut: fOut.write("\n".join(lsSrt))
    sFfmpeg = findFfmpeg()
    lCommand = [sFfmpeg, "-y", "-loglevel", "error", "-i", dVideo["sScreen"], "-i", sSound, "-i", sBase + ".srt",
                "-map", "0:v", "-map", "1:a", "-map", "2:s", "-c:v", "copy", "-c:a", "aac", "-b:a", "128k", "-c:s", "mov_text",
                "-metadata:s:s:0", "language=eng", "-movflags", "+faststart", sBase + ".mp4"]
    sCrop = ""
    try: sCrop = filmCrop()
    except Exception: logLine("film framing could not be worked out, so the film is kept whole: " + traceback.format_exc()[-300:])
    if sCrop:
        iAt = lCommand.index("copy")
        lCommand[iAt - 1:iAt + 1] = ["-vf", sCrop, "-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-pix_fmt", "yuv420p"]
    oRun = subprocess.run(lCommand, capture_output=True, text=True, timeout=1800)
    logLine("film joined, ffmpeg exit " + str(oRun.returncode) + " " + (oRun.stderr or "").strip()[:500])
    if oRun.returncode != 0 and sCrop:
        lCommand = [sFfmpeg, "-y", "-loglevel", "error", "-i", dVideo["sScreen"], "-i", sSound, "-i", sBase + ".srt",
                    "-map", "0:v", "-map", "1:a", "-map", "2:s", "-c:v", "copy", "-c:a", "aac", "-b:a", "128k", "-c:s", "mov_text",
                    "-metadata:s:s:0", "language=eng", "-movflags", "+faststart", sBase + ".mp4"]
        oRun = subprocess.run(lCommand, capture_output=True, text=True, timeout=1800)
        logLine("film joined whole after the cropped join failed, ffmpeg exit " + str(oRun.returncode) + " " + (oRun.stderr or "").strip()[:500])
    if oRun.returncode != 0: return ""
    for sPart in (sSound, dVideo["sScreen"]):
        try: os.remove(sPart)
        except Exception: pass
    return sBase + ".mp4"


def writeLive(sWaves, sWalk, lPieces):
    """The pieces joined, with a short pause between, as <walk>-live.wav; an .mp3 beside it when ffmpeg is found."""
    import numpy
    aGap = numpy.zeros(int(iSampleRate * 0.4), dtype=numpy.int16)
    lJoined = []
    for aPiece in lPieces: lJoined += [aPiece, aGap]
    sBase = os.path.join(sWaves, os.path.splitext(os.path.basename(sWalk))[0] + "-live")
    with wave.open(sBase + ".wav", "wb") as oWave:
        oWave.setnchannels(1); oWave.setsampwidth(2); oWave.setframerate(iSampleRate)
        oWave.writeframes(numpy.concatenate(lJoined).tobytes() if lJoined else b"")
    sFfmpeg = shutil.which("ffmpeg") or ""
    for sKit in (os.environ.get("homerDev", ""), r"C:\HomerDev"):
        if not sFfmpeg and sKit and os.path.isfile(os.path.join(sKit, "exec", "ffmpeg.exe")): sFfmpeg = os.path.join(sKit, "exec", "ffmpeg.exe")
    if sFfmpeg:
        oRun = subprocess.run([sFfmpeg, "-y", "-loglevel", "error", "-i", sBase + ".wav", "-codec:a", "libmp3lame", "-q:a", "4", sBase + ".mp3"], capture_output=True, text=True, timeout=600)
        logLine("ffmpeg exit " + str(oRun.returncode) + " " + (oRun.stderr or "").strip()[:500])
        if oRun.returncode == 0: return sBase + ".mp3"
    return sBase + ".wav"


dNamedKeys = {"enter": "{ENTER}", "escape": "{ESC}", "esc": "{ESC}", "tab": "{TAB}", "space": "{SPACE}",
              "backspace": "{BACKSPACE}", "delete": "{DELETE}", "insert": "{INSERT}", "home": "{HOME}", "end": "{END}",
              "page up": "{PGUP}", "page down": "{PGDN}", "up arrow": "{UP}", "down arrow": "{DOWN}",
              "left arrow": "{LEFT}", "right arrow": "{RIGHT}", "up": "{UP}", "down": "{DOWN}", "left": "{LEFT}",
              "right": "{RIGHT}", "apps": "{APPS}", "applications": "{APPS}",
              # HOMER'S OWN KEY NAMES (17 November 2026): a walk or macro written in the suite's names -- UpArrow,
              # PageDown, NumPadStar -- was typed as text, since only "up arrow" and "page down" were known.
              "uparrow": "{UP}", "downarrow": "{DOWN}", "leftarrow": "{LEFT}", "rightarrow": "{RIGHT}",
              "pageup": "{PGUP}", "pagedown": "{PGDN}", "numpadstar": "{VK_MULTIPLY}", "numpadslash": "{VK_DIVIDE}",
              "numpadplus": "{VK_ADD}", "numpaddash": "{VK_SUBTRACT}", "numpaddelete": "{VK_DECIMAL}",
              "numpad0": "{VK_NUMPAD0}", "numpad1": "{VK_NUMPAD1}", "numpad2": "{VK_NUMPAD2}", "numpad3": "{VK_NUMPAD3}",
              "numpad4": "{VK_NUMPAD4}", "numpad5": "{VK_NUMPAD5}", "numpad6": "{VK_NUMPAD6}", "numpad7": "{VK_NUMPAD7}",
              "numpad8": "{VK_NUMPAD8}", "numpad9": "{VK_NUMPAD9}"}
# The punctuation keys by Homer's names (help\KeyNames.md), as the character the key types unshifted.
dCharKeys = {"apostrophe": "'", "backslash": "\\", "comma": ",", "dash": "-", "equals": "=", "graveaccent": "`",
             "leftbracket": "[", "period": ".", "rightbracket": "]", "semicolon": ";", "slash": "/"}
dModifiers = {"control": "^", "ctrl": "^", "alt": "%", "shift": "+"}


def keysFor(sKey, iPress=1):
    """A walk's key name, such as Alt+Shift+F1 or Down Arrow, in pywinauto's send_keys syntax.
    Insert, the JAWS key, is held down around the rest, as JAWS needs it. iPress=2 presses the main key twice with the
    modifiers held down throughout, as a person double-presses a key.
    A DOUBLE PRESS KEEPS ITS MODIFIERS DOWN (28 November 2026). testSay's run of 28 November let go of every modifier
    between the two presses and pressed them again, so Alt+Control+Shift+Up Arrow's two presses came 0.62 seconds
    apart, past Windows' double-click time of 0.5 seconds, and DbDo rightly counted two first presses: Say Column
    Header, Row, Row Header, Cell Coordinates, Database and Yield Marked never reached their second meaning. A person
    holds the modifiers and taps the key twice; so does the walk now, about 0.16 seconds apart."""
    lParts = [s.strip() for s in sKey.split("+") if s.strip()]
    if not lParts: return ""
    sPrefix, bInsert = "", False
    for sPart in lParts[:-1]:
        sLower = sPart.lower()
        if sLower in dModifiers: sPrefix += dModifiers[sLower]
        elif sLower in ("insert", "jaws", "jawskey", "nvda"): bInsert = True
        else: logLine("unknown modifier in key " + repr(sKey) + ": " + sPart)
    sLast = lParts[-1]
    sLower = sLast.lower()
    if sLower in dNamedKeys: sMain = dNamedKeys[sLower]
    elif sLower in dCharKeys: sMain = escapeText(dCharKeys[sLower])
    elif re.match(r"^f([1-9]|1[0-2])$", sLower): sMain = "{" + sLower.upper() + "}"
    elif len(sLast) == 1: sMain = escapeText(sLast.lower())
    else: sMain = escapeText(sLast)
    # EXPLICIT DOWN AND UP (kit 1.315.0, 28 November 2026). send_keys' grouping, %^+({RIGHT}{RIGHT}), held the modifiers
    # for the first key only: DbDo's log of the 19:46 push walk shows Alt+Control+Shift+RightArrow, then a bare
    # RightArrow that moved a column, and a bare NumPad5 that moved a record. Each modifier is now pressed down before
    # the two taps and let up after them, so both taps carry it.
    if iPress >= 2:
        dVirtual = {"+": "VK_SHIFT", "^": "VK_CONTROL", "%": "VK_MENU", "#": "VK_LWIN"}
        lHeld = [dVirtual[c] for c in sPrefix if c in dVirtual]
        sKeys = "".join("{" + s + " down}" for s in lHeld) + sMain + sMain + "".join("{" + s + " up}" for s in reversed(lHeld))
    else: sKeys = sPrefix + sMain if len(sMain) == 1 or sMain.startswith("{") else sPrefix + "(" + sMain + ")"
    if bInsert: sKeys = "{INSERT down}" + sKeys + "{INSERT up}"
    return sKeys


def escapeText(sText):
    """Text typed letter by letter: send_keys' own characters wrapped in braces."""
    return "".join("{" + c + "}" if c in "+^%~(){}[]" else c for c in sText)


# ---- the app and its window ----

def exeNameOf(iPid):
    """The file name of the program a process runs, or "" when it cannot be read (from uiCheck)."""
    from ctypes import wintypes
    hProcess = ctypes.windll.kernel32.OpenProcess(0x1000, False, iPid)
    if not hProcess: return ""
    try:
        oBuffer = ctypes.create_unicode_buffer(1024)
        iSize = wintypes.DWORD(1024)
        if ctypes.windll.kernel32.QueryFullProcessImageNameW(hProcess, 0, oBuffer, ctypes.byref(iSize)):
            return os.path.basename(oBuffer.value)
        return ""
    finally:
        ctypes.windll.kernel32.CloseHandle(hProcess)


def exePathOf(iPid):
    """The full path of the program a process runs, or "" when it cannot be read."""
    from ctypes import wintypes
    hProcess = ctypes.windll.kernel32.OpenProcess(0x1000, False, iPid)
    if not hProcess: return ""
    try:
        oBuffer = ctypes.create_unicode_buffer(1024)
        iSize = wintypes.DWORD(1024)
        if ctypes.windll.kernel32.QueryFullProcessImageNameW(hProcess, 0, oBuffer, ctypes.byref(iSize)):
            return oBuffer.value
        return ""
    finally:
        ctypes.windll.kernel32.CloseHandle(hProcess)


def appIdentity(sExe):
    """WHICH BUILD WAS WALKED (5 November 2026): twice a walk's misses could only be explained by guessing that an older
    build had run, from the wording heard. The report now says, under its title, the program's path, its file version
    and when that file was built, so a run is matched to its build without guessing."""
    try:
        lWindows = windowsOf(sExe)
        if not lWindows: return "The app's program could not be identified: no window of " + sExe + " was found."
        sPath = exePathOf(lWindows[0][1])
        if not sPath: return "The app's program could not be identified: its path could not be read."
        sVersion = ""
        try:
            oRun = subprocess.run(["powershell", "-NoProfile", "-Command", "(Get-Item -LiteralPath '" + sPath.replace("'", "''") + "').VersionInfo.FileVersion"],
                                  capture_output=True, text=True, timeout=30)
            sVersion = (oRun.stdout or "").strip()
        except Exception: pass
        sBuilt = datetime.datetime.fromtimestamp(os.path.getmtime(sPath)).strftime("%d %B %Y at %H:%M")
        return "The app: " + sPath + (", version " + sVersion if sVersion else "") + ", built " + sBuilt + "."
    except Exception as oError:
        return "The app's program could not be identified: " + str(oError)


def foregroundExe():
    """The program whose window is in front, and that window's title."""
    from ctypes import wintypes
    hWnd = ctypes.windll.user32.GetForegroundWindow()
    iPid = wintypes.DWORD()
    ctypes.windll.user32.GetWindowThreadProcessId(hWnd, ctypes.byref(iPid))
    iLength = ctypes.windll.user32.GetWindowTextLengthW(hWnd)
    oTitle = ctypes.create_unicode_buffer(iLength + 1)
    ctypes.windll.user32.GetWindowTextW(hWnd, oTitle, iLength + 1)
    return exeNameOf(iPid.value), oTitle.value


def windowsOf(sExe):
    """Visible top-level windows with a title, of any process running sExe: [(handle, pid, title)] (from uiCheck)."""
    from ctypes import wintypes
    lFound = []
    fnProc = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
    def onWindow(hWnd, lParam):
        if not ctypes.windll.user32.IsWindowVisible(hWnd): return True
        iLength = ctypes.windll.user32.GetWindowTextLengthW(hWnd)
        if iLength == 0: return True
        oTitle = ctypes.create_unicode_buffer(iLength + 1)
        ctypes.windll.user32.GetWindowTextW(hWnd, oTitle, iLength + 1)
        iPid = wintypes.DWORD()
        ctypes.windll.user32.GetWindowThreadProcessId(hWnd, ctypes.byref(iPid))
        if exeNameOf(iPid.value).lower() == sExe.lower(): lFound.append((hWnd, iPid.value, oTitle.value))
        return True
    ctypes.windll.user32.EnumWindows(fnProc(onWindow), 0)
    return lFound


def appExePath(sApp):
    """Where the app's executable is: --exe first, then the installed copies, then the project's exec folder."""
    sExe = sApp + ".exe"
    lPlaces = ([sStartExe] if sStartExe else []) + [os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), sApp, "exec", sExe),
               os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), sApp, sExe),
               os.path.join(sProject, "exec", sExe)]
    return next((s for s in lPlaces if os.path.isfile(s)), "")


def writeEarlyResults(sPath, sApp, sReason):
    """For --results: a walk that pressed nothing says why, so a script reading it does not guess."""
    if not sPath: return
    try:
        with open(sPath, "w", encoding="utf-8") as fOut:
            json.dump({"app": sApp, "steps": [], "notPlayed": sReason, "stamp": sStamp}, fOut, indent=1)
        logLine("results written (not played: %s): %s" % (sReason, sPath))
    except Exception:
        logLine("results not written: " + traceback.format_exc())


def bringForward(sApp):
    """The app's main window in front: started first when it is not running. True when it is in front."""
    sExe = sApp + ".exe"
    if not windowsOf(sExe):
        # --exe FIRST (17 November 2026): a live test in tidy tests the build just made, not the installed copy.
        lPlaces = ([sStartExe] if sStartExe else []) + [os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), sApp, "exec", sExe),
                   os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), sApp, sExe),
                   os.path.join(sProject, "exec", sExe)]
        sFound = next((s for s in lPlaces if os.path.isfile(s)), "")
        if not sFound:
            sayLine(sApp + " is not running, and " + sExe + " was not found to start it.")
            return False
        sayLine("Starting " + sApp + ".")
        logLine("starting " + sFound)
        subprocess.Popen([sFound], cwd=os.path.dirname(sFound))
        nUntil = time.time() + 30
        while not windowsOf(sExe) and time.time() < nUntil: time.sleep(0.5)
    lWindows = windowsOf(sExe)
    if not lWindows:
        sayLine(sApp + " has no window to bring forward.")
        return False
    hWnd = lWindows[0][0]
    from pywinauto.application import Application
    try:
        Application(backend="uia").connect(handle=hWnd).window(handle=hWnd).set_focus()
    except Exception as exceptionError:
        logLine("set_focus failed: " + str(exceptionError))
    time.sleep(1.0)
    sExeNow, sTitle = foregroundExe()
    logLine("in front: " + sExeNow + " " + repr(sTitle))
    return sExeNow.lower() == sExe.lower()


def closeApp(sApp):
    """Closes the app as Alt+F4 would, so its closing says the run is over (3 November 2026). Each window is asked
    to close; nothing is forced, and an app still open after ten seconds is left so and logged."""
    sExe = sApp + ".exe"
    for hWnd, iPid, sTitle in windowsOf(sExe):
        ctypes.windll.user32.PostMessageW(hWnd, 0x0010, 0, 0)  # WM_CLOSE
        logLine("asked to close: " + repr(sTitle))
    nUntil = time.time() + 10
    while windowsOf(sExe) and time.time() < nUntil: time.sleep(0.5)
    bClosed = not windowsOf(sExe)
    logLine(sApp + (" closed" if bClosed else " still open after ten seconds; left so"))
    return bClosed


# ---- AXE.WINDOWS, THE ENGINE OF ACCESSIBILITY INSIGHTS FOR WINDOWS ------------------------------------------------
# --axe scans the app after each step. Since 5 November 2026 the fetching and scanning live in the kit's axeScan.py,
# shared with the check every push runs, so the rules and the advice are one; it sits beside this script in the kit
# and in every app whose build copies the kit's scripts.
def getAxeCli():
    import axeScan
    axeScan.useLog(logLine)
    return axeScan.getAxeCli()


def axeScan(sCli, iPid, sFolder, sScanId):
    import axeScan as oAxe
    oAxe.useLog(logLine)
    return oAxe.axeScan(sCli, iPid, sFolder, sScanId)


def readerNow():
    """Which screen reader is running, as a sentence for the report (kit 1.426.0). JAWS and NVDA behave differently,
    so a walk is run under both before a release (from Community-Access's desktop testing skill), and each report
    must say which one it heard."""
    dReaders = {"jfw.exe": "JAWS", "narrator.exe": "Narrator", "nvda.exe": "NVDA"}
    try:
        sTasks = subprocess.run(["tasklist", "/fo", "csv", "/nh"], capture_output=True, text=True, timeout=20).stdout.lower()
    except Exception as exceptionError:
        logLine("tasklist failed: " + str(exceptionError))
        return "The screen reader running could not be told."
    lsFound = [sName for sExe, sName in sorted(dReaders.items(), key=lambda t: t[1]) if '"' + sExe + '"' in sTasks]
    logLine("screen readers running: " + (", ".join(lsFound) or "none"))
    if not lsFound: return "No screen reader was running, so nothing a reader says could be heard."
    return "Screen reader running: " + " and ".join(lsFound) + "."


def focusNow():
    """What UI Automation says has keyboard focus: name, kind, help text and automation id."""
    try:
        from pywinauto.uia_defines import IUIA
        oElement = IUIA().iuia.GetFocusedElement()
        lParts = []
        for sLabel, sProperty in (("name", "CurrentName"), ("kind", "CurrentLocalizedControlType"),
                                  ("help", "CurrentHelpText"), ("id", "CurrentAutomationId")):
            try:
                sValue = getattr(oElement, sProperty) or ""
            except Exception:
                sValue = ""
            if sValue: lParts.append(sLabel + ": " + str(sValue).strip())
        return "; ".join(lParts) or "(nothing has focus)"
    except Exception as exceptionError:
        return "(UI Automation did not answer: " + str(exceptionError) + ")"


def dialogTextNow():
    """The words of a standard Windows dialog in front -- a message box, or an error the Open dialog raises -- or ""
    when the window in front is not one.

    WHY (5 December 2026). The first JobTrail walk typed a path into DbDo's Open Database dialog and pressed Enter, and
    a message box came up with its OK button focused. The report said only "Focus: OK", the recording caught a garbled
    reading, and so what Windows had objected to could not be known: every step after it went to that box. A dialog's
    own text is in its Static children, which Windows reads back without UI Automation, so it is written down here."""
    try:
        import ctypes
        from ctypes import wintypes
        oUser = ctypes.windll.user32
        hWnd = oUser.GetForegroundWindow()
        if not hWnd: return ""
        aClass = ctypes.create_unicode_buffer(256)
        oUser.GetClassNameW(hWnd, aClass, 256)
        if aClass.value != "#32770": return ""
        lTexts = []
        fnEnum = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)
        def visit(hChild, lParam):
            aChildClass = ctypes.create_unicode_buffer(64)
            oUser.GetClassNameW(hChild, aChildClass, 64)
            if aChildClass.value.lower() in ("static", "directuihwnd") and oUser.IsWindowVisible(hChild):
                iLength = oUser.GetWindowTextLengthW(hChild)
                if iLength > 0:
                    aText = ctypes.create_unicode_buffer(iLength + 1)
                    oUser.GetWindowTextW(hChild, aText, iLength + 1)
                    if aText.value.strip(): lTexts.append(" ".join(aText.value.split()))
            return True
        oUser.EnumChildWindows(hWnd, fnEnum(visit), 0)
        return " | ".join(lTexts)
    except Exception as exceptionError:
        return "(the dialog's text could not be read: " + str(exceptionError) + ")"


def setFocusedText(sText):
    """Puts sText into the focused edit box whole: through UI Automation's Value pattern when the box offers it and is
    not read-only, else with WM_SETTEXT for a Win32 or Windows Forms edit box; the caret is left at the end, as after
    typing. Answers how it was done ("through UI Automation" or "with WM_SETTEXT"), or "" when no edit box has focus
    or neither way worked, so the caller presses the keys instead."""
    iEditType, iValuePattern = 50004, 10002   # UIA_EditControlTypeId, UIA_ValuePatternId
    try:
        from pywinauto.uia_defines import IUIA
        oUia = IUIA()
        oElement = oUia.iuia.GetFocusedElement()
        if oElement is not None and oElement.CurrentControlType == iEditType:
            oPattern = oElement.GetCurrentPattern(iValuePattern)
            if oPattern:
                oValue = oPattern.QueryInterface(oUia.UIA_dll.IUIAutomationValuePattern)
                if not oValue.CurrentIsReadOnly:
                    oValue.SetValue(sText)
                    try:
                        import ctypes
                        hFocus = focusedHandle()
                        if hFocus: ctypes.windll.user32.SendMessageW(hFocus, 0x00B1, len(sText), len(sText))   # EM_SETSEL
                    except Exception:
                        pass
                    return "through UI Automation"
    except Exception as exceptionError:
        logLine("  UI Automation could not set the text (" + str(exceptionError) + "); WM_SETTEXT is tried")
    try:
        import ctypes
        from ctypes import wintypes
        hFocus = focusedHandle()
        if not hFocus: return ""
        aClass = ctypes.create_unicode_buffer(64)
        ctypes.windll.user32.GetClassNameW(hFocus, aClass, 64)
        # A LIST BOX CHOOSES BY NAME (kit 1.462.0, 13 December 2026). DbDo's tutorials say "I choose JobTrail and press
        # Enter", but a list box has no box to type into, so Enter took the first template: AmericanPlaces, once the
        # library's databases were listed. In a list box, Type= selects the first item that begins with the text, as
        # LB_SELECTSTRING does, and tells the list's owner, as a click would.
        if "listbox" in aClass.value.lower(): return selectInListBox(hFocus, sText)
        if "edit" not in aClass.value.lower(): return ""
        oUser = ctypes.windll.user32
        oUser.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        oUser.SendMessageW.restype = ctypes.c_ssize_t
        if oUser.GetWindowLongW(hFocus, -16) & 0x0800: return ""   # ES_READONLY
        aNew = ctypes.create_unicode_buffer(sText)
        oUser.SendMessageW(hFocus, 0x000C, 0, ctypes.cast(aNew, ctypes.c_void_p).value)   # WM_SETTEXT
        oUser.SendMessageW(hFocus, 0x00B1, len(sText), len(sText))
        return "with WM_SETTEXT"
    except Exception as exceptionError:
        logLine("  WM_SETTEXT could not set the text: " + str(exceptionError))
        return ""


def selectInListBox(hList, sText):
    """Selects the first item of a list box that begins with sText, case aside; answers how, or "" when none does."""
    import ctypes
    from ctypes import wintypes
    oUser = ctypes.windll.user32
    oUser.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    oUser.SendMessageW.restype = ctypes.c_ssize_t
    aText = ctypes.create_unicode_buffer(sText)
    iFound = oUser.SendMessageW(hList, 0x018C, wintypes.WPARAM(-1 & 0xFFFFFFFFFFFFFFFF).value, ctypes.cast(aText, ctypes.c_void_p).value)   # LB_SELECTSTRING
    if iFound < 0:
        logLine("  no item of the list begins with " + repr(sText))
        return ""
    iId = oUser.GetDlgCtrlID(hList)
    oUser.SendMessageW(oUser.GetParent(hList), 0x0111, (1 << 16) | (iId & 0xFFFF), hList)   # WM_COMMAND, LBN_SELCHANGE
    logLine("  item %d of the list chosen for %r" % (iFound, sText))
    return "by choosing the list's item"


def focusedHandle():
    """The window handle with the keyboard focus, in whichever program is in front, or 0."""
    import ctypes
    from ctypes import wintypes
    class GuiThreadInfo(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD), ("hwndActive", wintypes.HWND),
                    ("hwndFocus", wintypes.HWND), ("hwndCapture", wintypes.HWND), ("hwndMenuOwner", wintypes.HWND),
                    ("hwndMoveSize", wintypes.HWND), ("hwndCaret", wintypes.HWND), ("rcCaret", wintypes.RECT)]
    oInfo = GuiThreadInfo()
    oInfo.cbSize = ctypes.sizeof(GuiThreadInfo)
    if not ctypes.windll.user32.GetGUIThreadInfo(0, ctypes.byref(oInfo)): return 0
    return oInfo.hwndFocus or 0


def checkTypedText(sTyped):
    """After a Type= step, the text of the focused edit box, read back through Windows, and set right when a letter
    was lost. Returns a note for the log and report, or "" when the box holds what was typed or no edit box has focus.

    WHY (5 December 2026). The JobTrail walk typed "JobTrail.db" into the File name box of the Windows Open dialog
    three runs running, and each time Windows answered that "obTrail.db" did not exist. The J was lost, not because it
    was a J, but because it was the first letter after the dialog changed folders (or, with a full path, the first
    letter after a backslash): the box's autocomplete list opens at that moment and swallows the letter. A person
    hears the box read back and retypes; the walk now does the same, by asking the box for its text and, when it does
    not end with what was typed, putting the typed text in with WM_SETTEXT, the way Windows' own automation does.
    Text typed where there is no edit box, such as DbDo's grid search, is left alone."""
    try:
        import ctypes
        from ctypes import wintypes
        class GuiThreadInfo(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("flags", wintypes.DWORD), ("hwndActive", wintypes.HWND),
                        ("hwndFocus", wintypes.HWND), ("hwndCapture", wintypes.HWND), ("hwndMenuOwner", wintypes.HWND),
                        ("hwndMoveSize", wintypes.HWND), ("hwndCaret", wintypes.HWND), ("rcCaret", wintypes.RECT)]
        iGetText, iGetTextLength, iSetText = 0x000D, 0x000E, 0x000C
        oUser = ctypes.windll.user32
        oInfo = GuiThreadInfo()
        oInfo.cbSize = ctypes.sizeof(GuiThreadInfo)
        if not oUser.GetGUIThreadInfo(0, ctypes.byref(oInfo)) or not oInfo.hwndFocus: return ""
        hFocus = oInfo.hwndFocus
        aClass = ctypes.create_unicode_buffer(64)
        oUser.GetClassNameW(hFocus, aClass, 64)
        if "edit" not in aClass.value.lower(): return ""
        oUser.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        oUser.SendMessageW.restype = ctypes.c_ssize_t
        iLength = oUser.SendMessageW(hFocus, iGetTextLength, 0, 0)
        aText = ctypes.create_unicode_buffer(iLength + 2)
        oUser.SendMessageW(hFocus, iGetText, iLength + 1, ctypes.cast(aText, ctypes.c_void_p).value)
        sHeld = aText.value
        if sHeld.endswith(sTyped): return ""
        aNew = ctypes.create_unicode_buffer(sTyped)
        oUser.SendMessageW(hFocus, iSetText, 0, ctypes.cast(aNew, ctypes.c_void_p).value)
        oUser.SendMessageW(hFocus, 0x00B1, len(sTyped), len(sTyped))   # EM_SETSEL: caret at the end, as after typing
        return "the " + aClass.value + " box held " + repr(sHeld) + " after typing " + repr(sTyped) + "; the typed text was put in whole"
    except Exception as exceptionError:
        return "(the typed text could not be checked: " + str(exceptionError) + ")"


# ---- the app's own speech ----

def appLocalAppData():
    """Where the app keeps its per-user tree: the sandbox when this walk has one, else %LOCALAPPDATA%."""
    return os.environ.get("HomerLocalAppData", "") or os.environ.get("LOCALAPPDATA", "")


# A SANDBOX FOR THE APP (kit 1.462.0, 13 December 2026). The build films tutorials, plays live tests and explores
# commands; each started the app on the person's own per-user tree, and Tutorial 4's Control+Shift+O and Enter added a
# record to their own AmericanPlaces. With --sandbox FOLDER, the app this walk starts is told, by the HomerLocalAppData
# environment variable that the kit's Paths honors, to keep its per-user tree there instead. The sandbox is kept between
# runs, so the app copies its templates in once; after each run everything but its data and logs is removed (settings,
# recent files, carried files), and each data file the run changed is put back from the project's templates, or
# removed when no template has it. So every run starts alike, and nothing of the person's is touched.
def startSandbox(sSandbox, sApp):
    os.makedirs(os.path.join(sSandbox, sApp), exist_ok=True)
    os.environ["HomerLocalAppData"] = sSandbox
    dSandbox.update({"sPath": sSandbox, "sApp": sApp, "nStart": time.time()})
    logLine("sandbox: %s stands for %%LOCALAPPDATA%% in the %s this walk starts" % (sSandbox, sApp))


def refreshSandbox():
    """Puts the sandbox back as a run found it; logged, never raises."""
    import shutil
    sSandbox, sApp, nStart = dSandbox.get("sPath", ""), dSandbox.get("sApp", ""), dSandbox.get("nStart", 0)
    if not sSandbox: return
    sUser = os.path.join(sSandbox, sApp)
    try:
        for sName in os.listdir(sUser):
            if sName.lower() in ("data", "logs"): continue
            sPath = os.path.join(sUser, sName)
            try:
                if os.path.isdir(sPath): shutil.rmtree(sPath)
                else: os.remove(sPath)
                logLine("sandbox: removed %s" % sName)
            except OSError as oError:
                logLine("sandbox: %s not removed: %s" % (sName, oError))
        sData = os.path.join(sUser, "data")
        sTemplates = os.path.join(sProject, "templates")
        for sRoot, lsDirs, lsFiles in os.walk(sData):
            for sFile in lsFiles:
                sPath = os.path.join(sRoot, sFile)
                if sFile.lower() == ".seeded" or os.path.getmtime(sPath) < nStart - 2: continue
                sRelative = os.path.relpath(sPath, sData)
                sOriginal = os.path.join(sTemplates, sRelative)
                try:
                    if os.path.isfile(sOriginal):
                        shutil.copy2(sOriginal, sPath)
                        logLine("sandbox: %s changed in the run; put back from templates" % sRelative)
                    else:
                        os.remove(sPath)
                        logLine("sandbox: %s changed in the run and no template has it; removed" % sRelative)
                except OSError as oError:
                    logLine("sandbox: %s could not be put back: %s" % (sRelative, oError))
    except Exception:
        logLine("sandbox could not be refreshed: " + traceback.format_exc())


dSandbox = {}


def speechLogFiles(sApp):
    """The app's speech log files, where Say writes what the app said, newest last.

    THE SESSION LOG TOO (9 November 2026). A Homer app writes what it says as "say:" lines in its session log,
    <App>-<date>-<time>.log, kept in %LOCALAPPDATA%\\<App>\\logs and in the project's own logs folder; only a file named
    for speech was looked for, so every step of DbDo's walks reported "nothing in its speech log" though DbDo had
    spoken. Session logs of the last two days are read now, for their say: lines only."""
    lFiles = []
    nRecent = time.time() - 2 * 86400
    sAppLocal = appLocalAppData()
    for sFolder in (os.path.join(sAppLocal, sApp, "logs"), os.path.join(sProject, "logs")):
        lFiles += glob.glob(os.path.join(sFolder, "*peech*"))
        lFiles += [s for s in glob.glob(os.path.join(sFolder, sApp + "-2*.log"))
                   if re.match(re.escape(sApp) + r"-\d{8}-\d{6}\.log$", os.path.basename(s), re.I) and os.path.getmtime(s) >= nRecent]
    return sorted(set(lFiles), key=os.path.getmtime)


def appLogTail(sApp, iLines=25):
    """The last lines of the app's newest session log, to say why it closed; "" when there is none."""
    lsLogs = [s for s in speechLogFiles(sApp) if "peech" not in os.path.basename(s)]
    if not lsLogs: return ""
    try:
        with open(lsLogs[-1], "rb") as fIn:
            lsText = fIn.read().decode("utf-8-sig", "replace").splitlines()
        return lsLogs[-1] + ":\n" + "\n".join("    " + sLine for sLine in lsText[-iLines:])
    except OSError as exceptionError:
        return "its log could not be read: " + str(exceptionError)


def speechSizes(sApp):
    return {s: os.path.getsize(s) for s in speechLogFiles(sApp)}


def speechSince(sApp, dBefore):
    """What the app's speech logs gained since dBefore."""
    lNew = []
    for sPath in speechLogFiles(sApp):
        iFrom = dBefore.get(sPath, 0)
        try:
            with open(sPath, "rb") as fIn:
                fIn.seek(iFrom)
                sText = fIn.read().decode("utf-8", "replace")
            if "peech" not in os.path.basename(sPath):
                # a session log: only what the app said, from its say: lines
                # PARTS OF A READING COUNT (28 November 2026): the kit logs each part of a long reading as "say (reading): ".
                sText = " | ".join(oMatch.group(1).strip() for oMatch in re.finditer(r"\bsay(?: \(reading\))?: (.*)", sText, re.I))
            lNew.append(sText.strip())
        except OSError as exceptionError:
            logLine("speech log unreadable: " + sPath + ": " + str(exceptionError))
    return " | ".join(s for s in lNew if s)


# ---- sound ----

def loopbackMicrophone(sWanted):
    """A speaker as a recording source, so the recording is what the computer plays: the screen reader. The default
    speakers, or the first whose name holds sWanted (--speaker). Every output device is named in the log, since
    JAWS may speak through one that is not the default."""
    import soundcard
    lSpeakers = soundcard.all_speakers()
    oDefault = soundcard.default_speaker()
    for oOne in lSpeakers: logLine("sound output: " + oOne.name + (" (the default)" if oOne.name == oDefault.name else ""))
    oSpeaker = oDefault
    if sWanted:
        lMatch = [o for o in lSpeakers if sWanted.lower() in o.name.lower()]
        if lMatch: oSpeaker = lMatch[0]
        else: sayLine("No sound output's name holds " + sWanted + "; recording the default, " + oDefault.name + ".")
    sayLine("Recording what plays on " + oSpeaker.name + ".")
    return soundcard.get_microphone(id=str(oSpeaker.name), include_loopback=True)


def writeWave(sPath, aFrames):
    """Writes recorded frames as 16-bit mono at the recording rate."""
    import numpy
    aMono = aFrames.mean(axis=1) if aFrames.ndim > 1 else aFrames
    aInt = (numpy.clip(aMono, -1.0, 1.0) * 32767).astype(numpy.int16)
    with wave.open(sPath, "wb") as oWave:
        oWave.setnchannels(1); oWave.setsampwidth(2); oWave.setframerate(iSampleRate)
        oWave.writeframes(aInt.tobytes())
    return sPath


def wordsOf(sText):
    # SYMBOLS AS WORDS (HomerDev 1.322.0, 29 November 2026): the recognizer writes what a reader says as "0 percent" as
    # "0%", so a walk expecting "percent" heard nothing of it. A symbol a reader speaks as a word is read as that word.
    sText = (sText or "").replace("%", " percent ")  # not "+": a key name such as Control+F1 is heard without "plus"
    # NUMBERS AS DIGITS (kit 1.414.0, 7 December 2026): the recognizer writes a small number now as a digit, now as a
    # word -- the JobTrail walk heard "three rows" for "3 rows" and "one to four" for "Record 1 of 4" -- so a number
    # word counts as its digits on both sides.
    return [dNumberWords.get(s, s) for s in re.findall(r"[a-z0-9]+", sText.lower())]


dNumberWords = {s: str(i) for i, s in enumerate("zero one two three four five six seven eight nine ten eleven twelve thirteen "
                                                 "fourteen fifteen sixteen seventeen eighteen nineteen twenty".split())}
# SOUNDALIKES (kit 1.416.0, 7 December 2026): at JAWS's rate the recognizer wrote "free rows" for "3 rows". Each is read as
# its number on both sides, so a walk whose own line has "for" still matches what is heard.
dNumberWords.update({"won": "1", "too": "2", "free": "3", "for": "4", "fore": "4"})


def hearMatch(sExpected, sHeard):
    """How much of an expected line was heard: the share of its words that were heard, each matched to a heard word
    spelled nearly alike. THE RECOGNIZER MISHEARS FAST SPEECH (3 November 2026): at Jamal's JAWS rate it wrote
    "show now" for "shown now", "looks" for "look's" and "rhymes" for "prime's", so exact, in-order matching scored
    3 and 4 lines of 10 on runs where JAWS said every line. A word now counts when a heard word is at least 75%
    alike, and order no longer matters within a step."""
    lWant, lGot = wordsOf(sExpected), wordsOf(sHeard)
    # "X OF Y" HEARD AS ONE NUMBER (kit 1.419.0, 7 December 2026): the JobTrail walk's reader said "Record 1 of 4" and
    # the recognizer wrote "record 104", as it writes "one oh four"; the step scored 25% though DbDo's log had the line.
    # A heard three-digit number with 0 in the middle also counts as its first digit, "of" and its last.
    for sGot in list(lGot):
        if len(sGot) == 3 and sGot.isdigit() and sGot[1] == "0": lGot += [sGot[0], "of", sGot[2]]
    if not lWant: return 1.0
    iFound = 0
    for sWant in lWant:
        if sWant in lGot or any(difflib.SequenceMatcher(None, sWant, sGot).ratio() >= 0.75 for sGot in lGot): iFound += 1
    return iFound / float(len(lWant))


# THE RECOGNIZER'S STOCK PHRASES (28 November 2026). On a short burst of fast speech, the recognizer, trained on
# videos, writes what videos end with: the 15:50 menu walk "heard" "See you next time", "Thanks for watching" and
# "subscribe to my channel" where JAWS said menu items. Such a phrase is dropped, so it is not taken for the reader.
lStockPhrases = [r"see you (in the )?next (time|video)", r"thanks? (you )?for watching", r"subscribe to (my|the|our) channel",
                 r"like,? comment,? and subscribe", r"and that'?s all for today", r"see you (all )?soon", r"bye[- ]bye"]


# READY FOR THE RECOGNIZER (kit 1.315.0, 28 November 2026). The reader speaks fast -- the 20:29 tutorial walk caught
# "Menu bar, File menu" in 0.75 seconds -- and the recognizer, trained on ordinary talk, wrote "I'll see you next time"
# for it, "Toilet 1, Peter's Micron" for "Control F1, Key Describer On", and "our field of order" for "filter and order".
# Three things help it without telling it what to expect: a second of silence before and after, since it is weakest on
# a clip that starts or ends at once; the speech slowed to three quarters of its speed (it is heard lower too, which it
# minds less than speed); and a hint naming the kind of words a screen reader says -- the same hint at every step, never
# a step's own expected words, so it cannot hear what was not said. nSlowDown 1.0 turns the slowing off.
nSlowDown = 1.33
sRecognizerHint = ("A screen reader speaking a Windows program: menu bar, File menu, submenu, list box, list item, dialog, "
                   "button, edit, check box, Control, Alt, Shift, Escape, F1, F10, Key Describer, filter, order, record, "
                   "column, header, cell, row, of, percent.")


def forRecognizer(aMono):
    """The step's 16 kHz mono samples, padded with a second of silence each side and slowed by nSlowDown."""
    import numpy
    aSamples = numpy.asarray(aMono, dtype=numpy.float32)
    if aSamples.size and nSlowDown and abs(nSlowDown - 1.0) > 0.01:
        iLength = int(aSamples.size * nSlowDown)
        aSamples = numpy.interp(numpy.linspace(0, aSamples.size - 1, iLength), numpy.arange(aSamples.size), aSamples).astype(numpy.float32)
    aSilence = numpy.zeros(iSampleRate, dtype=numpy.float32)
    return numpy.concatenate([aSilence, aSamples, aSilence])


def isSpelled(sLine):
    """A spelled line, as a second press says it: three or more one-character words, "space" among them."""
    lWords = (sLine or "").split()
    return len(lWords) >= 3 and all(len(s) == 1 or s == "space" for s in lWords)


def withoutStockPhrases(sHeard):
    sOut = sHeard or ""
    for sPattern in lStockPhrases: sOut = re.sub(r"[^.!?]*\b" + sPattern + r"\b[^.!?]*[.!?]?", " ", sOut, flags=re.I)
    sOut = re.sub(r"\s+", " ", sOut).strip()
    if sOut != (sHeard or "").strip(): logLine("  recognizer's stock phrase dropped from: " + (sHeard or ""))
    return sOut


# ---- the run ----

def readMenusToFile(sApp, sPath):
    """--read-menus: the menus of sApp's window, written to sPath as JSON, in this process alone, with its own log."""
    global sLogPath
    sLogPath = os.path.splitext(sPath)[0] + ".log"
    logLine("menu reader started for %s; Python %s; %s" % (sApp, sys.version.split()[0], platform.platform()))
    lMenus = readMenus(sApp)
    with open(sPath, "w", encoding="utf-8") as fOut: json.dump(lMenus, fOut)
    print("%d menus" % len(lMenus))
    return 0 if lMenus else 1


def main():
    if len(sys.argv) == 4 and sys.argv[1] == "--read-menus":
        return readMenusToFile(sys.argv[2], sys.argv[3])
    global sLogPath
    oParser = argparse.ArgumentParser(description="Drive a Homer app through a walk and record what is said.")
    oParser.add_argument("which", nargs="?", default="", help="a tutorial's number, performed live, or a walk's path")
    oParser.add_argument("--walk", default=os.path.join(sProject, "scripts", "walks", "pilot.inix"))  # the app's own walks
    oParser.add_argument("--app", default=os.path.basename(sProject))
    oParser.add_argument("--steps", type=int, default=0)
    oParser.add_argument("--wait", type=int, default=iDefaultWait)
    oParser.add_argument("--model", default=sDefaultModel)
    oParser.add_argument("--no-transcribe", action="store_true")
    oParser.add_argument("--speaker", default="")
    oParser.add_argument("--keep", action="store_true")
    oParser.add_argument("--exe", default="")              # the program to start when the app is not running (runMacro: the project's own build)
    oParser.add_argument("--axe", action="store_true")      # kept for old command lines; scans are on by default
    oParser.add_argument("--no-axe", action="store_true")
    oParser.add_argument("--tutorial", action="store_true")
    oParser.add_argument("--video", action="store_true")     # perform the tutorial live and film it, as <walk>-live.mp4
    oParser.add_argument("--menus", type=int, default=7)     # with "menus": how many top-level menus to walk
    oParser.add_argument("--items", type=int, default=25)    # with "menus": how many items to walk in each menu and the Alternate Menu
    # --results PATH (3 December 2026): each step's outcome as JSON, for a script that learns from it -- the kit's
    # exploreUi, which tries commands not tried before and keeps what each did. The report stays the reader's copy.
    oParser.add_argument("--results", default="")
    oParser.add_argument("--sandbox", default="")         # a folder that stands for %LOCALAPPDATA% in the app this walk starts
    oArgs = oParser.parse_args([s.lower() if s.startswith("--") else s for s in sys.argv[1:]])

    global sStartExe
    sStartExe = oArgs.exe
    sLogs = os.path.join(sProject, "logs"); os.makedirs(sLogs, exist_ok=True)
    sLogPath = os.path.join(sLogs, oArgs.app + "-recordWalk-" + sStamp + ".log")
    sReportPath = os.path.join(sLogs, oArgs.app + "-recordWalk-" + sStamp + ".md")
    if oArgs.sandbox: startSandbox(oArgs.sandbox, oArgs.app)
    sWaves = os.path.join(sProject, "results", "recordWalk-" + sStamp); os.makedirs(sWaves, exist_ok=True)
    logLine("recordWalk started: " + os.path.abspath(__file__))
    logLine("Python " + sys.version.replace("\n", " ") + " at " + sys.executable + "; " + platform.platform())
    logLine("working folder " + os.getcwd() + "; command line " + " ".join(sys.argv))
    logLine("settings: app " + oArgs.app + ", walk " + oArgs.walk + ", steps " + str(oArgs.steps) + ", wait " + str(oArgs.wait)
            + ", model " + oArgs.model + ", transcribe " + str(not oArgs.no_transcribe))

    # recordWalk 1 PERFORMS TUTORIAL 1 LIVE (5 November 2026, evening): "recordWalk" alone walks the pilot, and the
    # menu tour needed --tutorial --walk 1, which no one remembers. A number given first is a tutorial, performed live.
    # recordWalk menus WALKS THE MENUS AND THE ALTERNATE MENU (9 November 2026). No walk is written by hand: one is made
    # here, in logs. F10 opens the menu bar and Down Arrow the first menu; Down Arrow then visits each item, and Right
    # Arrow the next menu, for --menus menus of --items items each (a menu shorter than that wraps round, which the
    # report shows as repeats). Escape twice leaves the menus. Alt+F10 opens the Alternate Menu, Down Arrow visits its
    # first --items commands, Home and End reach its ends, and Escape closes it. Each item is one step, heard and logged.
    if oArgs.which.strip().lower() == "menus":
        sMenuWalk = os.path.join(sLogs, oArgs.app + "-menus-" + sStamp + ".inix")
        lLines = ["; written by recordWalk menus, " + sStamp, ""]
        # FROM THE CODE FIRST (10 November 2026): the app's own source, beside this script, says each menu's items in
        # order -- the same reading the release gate checks. UI Automation is tried only when the code gives none.
        lMenus = menuTreeFromCode(sProject)
        if lMenus and any(d["items"] for d in lMenus):
            logLine("menus read from the code in " + sProject + ": " + ", ".join("%s (%d)" % (d["name"], len(d["items"])) for d in lMenus))
            sayLine("Read " + oArgs.app + "'s menus from its code.")
        else:
            lMenus = []
        # IN A PROCESS OF ITS OWN (10 November 2026). Reading the menus through UI Automation, in this process, came
        # before the recording, and the walk of 10 November stopped at "Starting in 5 seconds": pywinauto and soundcard
        # share COM badly, as ensurePackages notes. A separate process reads the menus into a file, with 90 seconds to
        # do it, and this one never touches UI Automation before it records.
        # THE PACKAGES FIRST (10 November 2026): bringForward loads pywinauto, and soundcard must start COM before it,
        # or the recording fails with "Error 0x100000001", as the walk of 10 November did at 8:32.
        if not lMenus and ensurePackages() and bringForward(oArgs.app):
            sayLine("Reading " + oArgs.app + "'s menus.")
            sMenuFile = os.path.join(sLogs, oArgs.app + "-menuRead-" + sStamp + ".json")
            lReader = [sys.executable, os.path.abspath(__file__), "--read-menus", oArgs.app, sMenuFile]
            try:
                oDone = subprocess.run(lReader, timeout=90, capture_output=True, text=True)
                logLine("menu reader exit %d: %s" % (oDone.returncode, (oDone.stdout + oDone.stderr).strip()[:2000]))
                if os.path.isfile(sMenuFile):
                    with open(sMenuFile, encoding="utf-8") as fIn: lMenus = json.load(fIn)
            except subprocess.TimeoutExpired:
                logLine("menu reader: still reading after 90 seconds, so stopped")
                sayLine("Reading the menus took too long.")
            bringForward(oArgs.app)
        if lMenus and not any(d["items"] for d in lMenus):
            logLine("menu audit: %d menus but no items read, so the fixed walk is used" % len(lMenus))
            lMenus = []
        if lMenus:
            lFindings = checkMenus(lMenus)
            iItems = sum(len(d["items"]) + sum(len(s["items"]) for s in d["items"]) for d in lMenus)
            lsMenuAudit.extend(["## Menu audit", "",
                "%d menus, %d items, submenus included; %d finding%s against Homer's menu rules." % (len(lMenus), iItems, len(lFindings), "" if len(lFindings) == 1 else "s"), ""]
                + ["- " + s for s in lFindings] + [""]
                # WHAT JAWS SAYS (3 December 2026): in a menu JAWS reads an item's name, its key, then its access
                # letter -- "Save, Control+S, S". For an item with no access letter it says the item's first letter
                # anyway, a guess from Windows' first-letter rule: "Save As, Control+Shift+S, S". That letter does not
                # choose the item (S chooses Save, the item that has it); the list below shows the real letters.
                + ["JAWS says each item's name, key and access letter. For an item listed below with no letter, it says the item's first letter anyway; that letter does not choose the item.", ""]
                + ["### The menus as read", ""])
            for dMenu in lMenus:
                lsMenuAudit.append("- **%s** (Alt+%s)" % (dMenu["name"], dMenu["access"] or "?"))
                for dItem in dMenu["items"]:
                    lsMenuAudit.append("    - %s, letter %s, key %s%s" % (dItem["name"], dItem["access"] or "none", dItem["key"] or "none", "" if dItem["enabled"] else ", unavailable now"))
                    for dSub in dItem["items"]:
                        lsMenuAudit.append("        - %s, letter %s, key %s" % (dSub["name"], dSub["access"] or "none", dSub["key"] or "none"))
            lsMenuAudit.append("")
            sayLine("%d menus read, %d items; %d finding%s against the menu rules." % (len(lMenus), iItems, len(lFindings), "" if len(lFindings) == 1 else "s"))
            lLines += menuWalkSteps(lMenus, oArgs.items)
            with open(sMenuWalk, "w", encoding="utf-8-sig", newline="\r\n") as fWalk:
                fWalk.write("\n".join(lLines))
            logLine("menu walk written from the menus as read: %s" % sMenuWalk)
            oArgs.which = sMenuWalk
        else:
            sayLine("The menus could not be read, so the walk presses the keys a fixed number of times instead.")
            def menuStep(sKey, sSay, iWait=2):
                lLines.extend(["[step]", "Say=" + sSay, "Key=" + sKey, "Wait=" + str(iWait), ""])
            menuStep("F10", "F10, the menu bar.", 3)
            for iMenu in range(1, max(1, oArgs.menus) + 1):
                menuStep("Down", "Menu %d, opened." % iMenu, 3)
                for iItem in range(2, max(2, oArgs.items) + 1):
                    menuStep("Down", "Menu %d, item %d." % (iMenu, iItem))
                if iMenu < oArgs.menus:
                    menuStep("Escape", "Menu %d, closed." % iMenu)
                    menuStep("Right", "The next menu's name.")
            menuStep("Escape", "Leaving the menu.")
            menuStep("Escape", "Leaving the menu bar.")
            menuStep("Alt+F10", "Alt+F10, the Alternate Menu.", 4)
            for iItem in range(2, max(2, oArgs.items) + 1):
                menuStep("Down", "Alternate Menu, command %d." % iItem)
            menuStep("End", "Alternate Menu, the last command.")
            menuStep("Home", "Alternate Menu, the first command.")
            menuStep("Escape", "The Alternate Menu closed.")
            with open(sMenuWalk, "w", encoding="utf-8-sig", newline="\r\n") as fWalk:
                fWalk.write("\n".join(lLines))
            logLine("menu walk written: %s, %d menus of %d items" % (sMenuWalk, oArgs.menus, oArgs.items))
            oArgs.which = sMenuWalk
    if oArgs.which:
        oArgs.walk = oArgs.which
        if oArgs.which.strip().isdigit(): oArgs.tutorial = True
    # A FILM IS A TUTORIAL PERFORMED LIVE, WITHOUT SCANS: an Axe scan between steps would be minutes of a still window.
    if oArgs.video: oArgs.tutorial, oArgs.no_axe = True, True
    # A NUMBER NAMES A TUTORIAL, AND A RELATIVE PATH IS THE PROJECT'S (5 November 2026): recordWalk is usually
    # started from the scripts folder, so help\... and 1 are looked for from the project folder.
    if re.match(r"^\d+$", oArgs.walk.strip()):
        lFound = glob.glob(os.path.join(sProject, "help", "Tutorial_" + oArgs.walk.strip() + "_*.inix"))
        if lFound: oArgs.walk = lFound[0]
    if not os.path.isfile(oArgs.walk) and os.path.isfile(os.path.join(sProject, oArgs.walk)):
        oArgs.walk = os.path.join(sProject, oArgs.walk)
    if not os.path.isfile(oArgs.walk):
        sayLine("No walk at " + oArgs.walk + ".")
        return 1
    lSteps = readWalk(oArgs.walk, oArgs.tutorial)
    if oArgs.steps > 0: lSteps = lSteps[:oArgs.steps]
    sayLine("recordWalk: " + str(len(lSteps)) + (" step" if len(lSteps) == 1 else " steps") + " from " + os.path.basename(oArgs.walk) + ".")
    if not ensurePackages(): return 1
    WhisperModel = None if oArgs.no_transcribe else ensureWhisper()
    oModel = None
    if WhisperModel is not None:
        # SAID ONLY WHEN TRUE (6 November 2026): every run said the model is downloaded "the first time", though after
        # the first it loads from its cache in seconds -- and the faster-whisper component fetches it at install.
        sCache = os.path.join(os.path.expanduser("~"), ".cache", "huggingface", "hub", "models--Systran--faster-whisper-" + oArgs.model)
        if os.path.isdir(sCache): sayLine("Loading the recognizer, " + oArgs.model + ".")
        else: sayLine("Getting the recognizer, " + oArgs.model + ", once; this takes a few minutes, and later walks load it in seconds.")
        try:
            oModel = WhisperModel(oArgs.model, device="cpu", compute_type="int8")
        except Exception as exceptionError:
            sayLine("The recognizer did not load, so the steps are recorded but not written down. The log says why.")
            logLine("WhisperModel failed: " + traceback.format_exc())
    sCppExe, sCppModel = ("", "")
    if oModel is None and not oArgs.no_transcribe:
        sCppExe, sCppModel = findWhisperCpp()
        if sCppExe: sayLine("Using HomerScribe's whisper.cpp to write the speech down.")
        else: sayLine("No recognizer could be loaded, so the steps are recorded but not written down.")
    try:
        oMicrophone = loopbackMicrophone(oArgs.speaker)
    except Exception:
        sayLine("The computer's sound could not be recorded. The log says why.")
        logLine("loopback failed: " + traceback.format_exc())
        return 1

    sayLine("Starting in 5 seconds. Keep your hands off the keyboard. To stop, switch to another window.")
    time.sleep(5)
    if not bringForward(oArgs.app):
        sayLine(oArgs.app + " could not be brought to the front, so nothing was pressed.")
        # SAID TO A SCRIPT AS WELL (3 December 2026): exploreUi read a missing results file as "not played" and flagged
        # HomerView's commands for a look, when HomerView.exe has no window of its own to press keys in.
        writeEarlyResults(oArgs.results, oArgs.app, "no window" if not windowsOf(oArgs.app + ".exe") else "not in front")
        return 1
    # THE WALK'S OWN FILE (28 November 2026). Tutorial 1 is about RadioTrail, but DbDo was open on Talking Book Topics,
    # so its countries and genres were never heard. A walk's [about] Open= line names the file it needs; the app is
    # started with it, and a running Homer app opens what a second launch hands it.
    sOpen = walkOpen(oArgs.walk)
    if sOpen:
        if os.path.exists(sOpen):
            sExePath = appExePath(oArgs.app)
            if sExePath:
                logLine("opening the walk's file: " + sExePath + " " + sOpen)
                subprocess.Popen([sExePath, sOpen], cwd=os.path.dirname(sExePath))
                time.sleep(4)
                bringForward(oArgs.app)
            else:
                logLine("the walk's file not opened: no " + oArgs.app + ".exe found")
        else:
            sayLine("The walk asks for " + sOpen + ", which is not there, so it runs on what is open.")
            logLine("Open= file missing: " + sOpen)

    from pywinauto.keyboard import send_keys
    iMatched, iChecked, iNoisySteps = 0, 0, 0
    iAppSpoke, iAppHeard, bLastCutOff = 0, 0, False
    sLastFocus, bLastAskedWindow, lsUnasked = "", False, []
    lsRetyped = []
    lsClosed = []
    lsReport.extend(["# recordWalk: " + oArgs.app + ", " + os.path.basename(oArgs.walk), "",
                     "Recorded " + datetime.datetime.now().strftime("%d %B %Y at %H:%M") + ". Each step: the key pressed, what the walk expected, "
                     "what was heard, what UI Automation says has focus, and what " + oArgs.app + " itself said.", ""])
    sIdentity = appIdentity(oArgs.app + ".exe") + " " + readerNow()
    lsReport.extend([sIdentity, ""])
    logLine(sIdentity)
    sAxeCli, iAxeErrors, iAxeRoutine = "", 0, 0
    # EACH WINDOW SCANNED ONCE, BY DEFAULT, AND SAID (5 November 2026, night): the kit's axeWindow scans one window by
    # its handle and speaks every 10 seconds, so a scan never sounds like a hang; --no-axe leaves the scans out.
    if not oArgs.no_axe:
        try:
            sAxeCli = getAxeCli()
            sayLine("Each step is also scanned with Axe.Windows, the engine of Accessibility Insights.")
        except Exception:
            logLine("AxeWindowsCLI not available: " + traceback.format_exc())
            sayLine("AxeWindowsCLI could not be got, so no scans; the log says why.")
    lLive = []
    # WHAT A SCRIPT CAN READ BACK (3 December 2026): one dictionary per step, and where the walk stopped, if it did.
    lStepResults, dStopped = [], {}
    sMainTitle = foregroundExe()[1]
    bAxeStopped = False
    setScanned, lAxeFindings = set(), []
    setLaunch = launchKey(sProject, oArgs.app)
    logLine("launch key: " + ("+".join(sorted(setLaunch)) if setLaunch else "none found"))
    if oArgs.video:
        if startFilming(oArgs.app, os.path.join(sWaves, "screen.mp4")):
            sayLine("Filming " + oArgs.app + "'s window. Keep other windows and notifications away from it until the walk ends.")
        else:
            sayLine("The window could not be filmed, so the walk is recorded as sound only; the log says why.")
    # The browsers and editors an app may open a page or file in, and their windows before the walk: one of them in
    # front later, new or with a new title, is what a step opened (kit 1.465.0; see the step loop).
    setOpenedBy = {"brave.exe", "chrome.exe", "edsharp.exe", "firefox.exe", "msedge.exe", "notepad.exe", "opera.exe"}
    dTitlesBefore = {}
    for sOpener in setOpenedBy if os.name == "nt" else []:
        for hWnd, iPid, sTitle in windowsOf(sOpener): dTitlesBefore[int(hWnd or 0)] = sTitle
    for iIndex, dStep in enumerate(lSteps, 1):
        sExeNow, sTitleNow = foregroundExe()
        hFront = int(ctypes.windll.user32.GetForegroundWindow() or 0) if os.name == "nt" else 0
        sTitleBefore = dTitlesBefore.get(hFront, None)
        # ITS OWN CONSOLE IS NOT A REASON TO STOP (10 November 2026). testSay's run of 9 November stopped at step 97 of
        # 106 because the command prompt running testSay had come to the front. When the window in front is a console
        # -- the one running this walk -- the app is brought back once and the walk goes on; any other window stops it,
        # as before, so keys never go where they were not meant to.
        # THE APP CLOSING IS NEWS, NOT A RESTART TO PASS OVER (17 November 2026). DbDo's live test of 14:37 closed
        # during Say Position and again after the Alternate Menu's Escape; the walk started it again each time and the
        # report did not say so. Now the console says which step it closed during, and the log keeps the end of the
        # app's own session log, which says why.
        if iIndex > 1 and not windowsOf(oArgs.app + ".exe"):
            sayLine("%s closed during step %d (%s)." % (oArgs.app, iIndex - 1, lSteps[iIndex - 2].get("sKey") or "no key"))
            lsClosed.append(iIndex - 1)
            logLine("%s was not running before step %d; the end of its session log:\n%s" % (oArgs.app, iIndex, appLogTail(oArgs.app) or "(no session log found)"))
        if sExeNow.lower() != (oArgs.app + ".exe").lower() and sExeNow.lower() in ("cmd.exe", "conhost.exe", "windowsterminal.exe", "openconsole.exe", "python.exe", "py.exe", "powershell.exe", "pwsh.exe"):
            logLine("before step %d the console %s %r was in front; bringing %s back" % (iIndex, sExeNow, sTitleNow, oArgs.app))
            if bringForward(oArgs.app):
                time.sleep(0.5)
                sExeNow, sTitleNow = foregroundExe()
        # A PAGE OR FILE THE STEP OPENED IS NOT A REASON TO STOP (kit 1.465.0, 13 December 2026). DbDo's Tutorial 7 shows
        # an article with Browse HTML, which opens the browser, and its Wish List opens in the editor; the walk stopped
        # at the next step with the browser in front, so the rest of the tutorial was never heard. When the window in
        # front is a browser or an editor that came forward during the walk, the app is brought back -- the page or file
        # is left open, never closed, since it may be one of the person's own windows -- and the walk goes on. Keys still
        # go only to the app: anything else in front stops the walk, as before.
        elif iIndex > 1 and sExeNow.lower() != (oArgs.app + ".exe").lower() and sExeNow.lower() in setOpenedBy and sTitleNow != sTitleBefore:
            logLine("before step %d %s %r came to the front, opened by step %d; bringing %s back" % (iIndex, sExeNow, sTitleNow, iIndex - 1, oArgs.app))
            if bringForward(oArgs.app):
                time.sleep(0.5)
                sExeNow, sTitleNow = foregroundExe()
        if sExeNow.lower() != (oArgs.app + ".exe").lower():
            sayLine("Stopped before step " + str(iIndex) + ": " + (sTitleNow or sExeNow or "another window") + " is in front.")
            logLine("stopped: foreground " + sExeNow + " " + repr(sTitleNow))
            dStopped = {"step": iIndex, "exe": sExeNow, "title": sTitleNow, "appRunning": bool(windowsOf(oArgs.app + ".exe"))}
            break
        # THE APP'S OWN LAUNCH KEY IS NOT PRESSED (5 November 2026, night). Tutorial 1 opens DbDo with Alt+Control+D, its
        # desktop hotkey; recordWalk has already started DbDo, so the key went to Windows Explorer, which took the front,
        # and the walk stopped at step 3. The narration is kept; the key, already done, is not pressed.
        if oArgs.tutorial and dStep["sKey"] and setLaunch and keySet(dStep["sKey"]) == setLaunch:
            logLine("step " + str(iIndex) + ": " + dStep["sKey"] + " is " + oArgs.app + "'s launch key, and it is open already; not pressed")
            try:
                if dStep["sSay"]: hostSay(lLive, dStep["sSay"], 0)
                if dStep["lHear"]: hostSay(lLive, " ".join(dStep["lHear"]), 1)
            except Exception:
                logLine("tutorial voice failed at step " + str(iIndex) + ": " + traceback.format_exc())
            continue
        if oArgs.tutorial:
            try:
                if dStep["sSay"]: hostSay(lLive, dStep["sSay"], 0)
                if not (dStep["sKey"] or dStep["sType"]):
                    if dStep["lHear"]: hostSay(lLive, " ".join(dStep["lHear"]), 1)
                    logLine("step " + str(iIndex) + ": narration only")
                    continue
            except Exception:
                logLine("tutorial voice failed at step " + str(iIndex) + ": " + traceback.format_exc())
                if not (dStep["sKey"] or dStep["sType"]): continue
        iWait = dStep["iWait"] or oArgs.wait
        if dStep.get("nPause"):
            logLine("step " + str(iIndex) + ": pause %.1f s first, as the walk asks" % dStep["nPause"])
            time.sleep(dStep["nPause"])
        dBefore = speechSizes(oArgs.app)
        sKeys = keysFor(dStep["sKey"]) if dStep["sKey"] else ""
        logLine("step " + str(iIndex) + ": type " + repr(dStep["sType"]) + ", key " + repr(dStep["sKey"]) + " as " + repr(sKeys) + ", listen " + str(iWait) + " s")
        # LISTEN UNTIL JAWS STOPS, NOT FOR A FIXED TIME (3 November 2026). The recordings of nine walks showed JAWS
        # still speaking when the four-second window closed -- Filter Records, every Escape back to the grid, Order
        # Records -- and the rest spilling into the next step's recording, where it was taken for that step's words.
        # So: before the key, wait for half a second of quiet (up to ten seconds); after it, record until JAWS has been
        # quiet for 0.8 seconds, at most fifteen seconds, and stop at Wait= only if nothing was said at all.
        import numpy
        iChunk = int(iSampleRate * nChunkSeconds)
        def levelOf(aChunk):
            aOne = aChunk.mean(axis=1) if aChunk.ndim > 1 else aChunk
            return float(numpy.sqrt(numpy.mean(numpy.square(aOne)))) if aOne.size else 0.0
        with oMicrophone.recorder(samplerate=iSampleRate) as oRecorder:
            nQuiet, nWaited = 0.0, 0.0
            # WITH OTHER SOUND PLAYING, QUIET NEVER COMES (17 November 2026). A talk playing beside DbDo's and FileDir's
            # live tests made each step wait ten seconds for quiet and then listen the full fifteen, nearly a minute a
            # step, and the run looked hung. Once two steps have found other sound, the walk stops waiting for quiet
            # and listens only for the step's own wait.
            # NOISY MEANS NOT QUIET, MEASURED AT EVERY STEP (28 November 2026). After two noisy steps the walk stopped
            # waiting for quiet and then called every later step noisy without listening: testSay's report said other
            # sound played at 135 of 150 steps, when only two had any -- the app's start and Say Column's own reading.
            # Now each step listens at least a second before its key, and only sound that does not stop is counted.
            nSettle = 1.0 if iNoisySteps >= 2 else nMaxSettle
            while nQuiet < nQuietBefore and nWaited < nSettle:
                nLevel = levelOf(oRecorder.record(numframes=iChunk))
                nQuiet = nQuiet + nChunkSeconds if nLevel < nSpeechLevel else 0.0
                nWaited += nChunkSeconds
            bNoisy = nQuiet < nQuietBefore
            nStepSound = time.monotonic()   # the recorder's next samples start here, on the film's clock
            # THE APP'S OWN LONG ANSWER IS NOT OTHER SOUND (28 November 2026): when the last step was still speaking at
            # the end of its listening -- Say Column reads a whole column -- the sound before this key is that answer.
            if bNoisy and bLastCutOff:
                logLine("  the last step's speech was still going; pressed anyway (not counted as other sound)")
                bNoisy = False
            # THE APP'S OWN START IS NOT OTHER SOUND (6 December 2026). Every walk of the day, ten of them, said other
            # sound played at one step, always the first, Jamal's audio paused or not: the sound before the first key is
            # the screen reader reading the window that just opened. It is logged, not counted, and not said aloud.
            elif bNoisy and iIndex == 1:
                logLine("  sound before the first key: the screen reader reading the app's opening window (not counted as other sound)")
                bNoisy = False
            elif bNoisy:
                logLine("  still sound after %d s of waiting for quiet; pressed anyway" % nMaxSettle if nSettle else "  other sound playing; pressed without waiting for quiet")
                iNoisySteps += 1
                # OTHER SOUND IS SAID ONCE (17 November 2026): DbDo's first live test recorded a talk playing elsewhere,
                # and its words were written down as what JAWS said. The console says so, once, while it still matters.
                if iNoisySteps == 1: sayLine("Other sound is playing, so what was heard may not be the screen reader. Pause it for a cleaner run.")
                if iNoisySteps == 2: sayLine("Other sound is still playing, so each step now listens only %d seconds rather than waiting for quiet." % oArgs.wait)
            # AN UNASKED QUESTION IS ANSWERED NO (kit 1.315.0, 28 November 2026). testSay's run of 28 November left a
            # "Delete the current record?" question open, focus on Yes, and its next key, Alt+Y for Say Yield, answered
            # Yes: a record was deleted from the user's own database. When the last step left focus on a Yes or No
            # button and no step asked for that window, Escape -- No in every Homer question -- goes first, and the
            # report says so, before this step's key can answer it.
            # THE APP IN FRONT AT THE MOMENT OF THE KEY (1.469.44, 19 December 2026). DbDo's Tutorial 9 run of 09:30 got
            # an Alt+F4 the walk never sent during a narration step; DbDo was still closing when step 6 was checked, so
            # its Control+Shift+O went to Firefox, which opened its Library window. The window in front is asked again
            # after the wait for quiet, just before any key, and anything but the app stops the walk there.
            sExeKey, sTitleKey = foregroundExe()
            if sExeKey.lower() != (oArgs.app + ".exe").lower() or not windowsOf(oArgs.app + ".exe"):
                sayLine("Stopped at step %d before its key: %s is in front, not %s." % (iIndex, sTitleKey or sExeKey or "another window", oArgs.app))
                logLine("stopped before the key of step %d: foreground %s %r; %s windows %d" % (iIndex, sExeKey, sTitleKey, oArgs.app, len(windowsOf(oArgs.app + ".exe"))))
                dStopped = {"step": iIndex, "exe": sExeKey, "title": sTitleKey, "appRunning": bool(windowsOf(oArgs.app + ".exe"))}
                break
            if re.search(r"name: (Yes|No); kind: button", sLastFocus or "") and not bLastAskedWindow and dStep["sKey"].lower() not in ("escape", "esc"):
                logLine("  a Yes or No question the walk did not ask for was open (" + sLastFocus + "); pressed Escape first")
                lsUnasked.append(str(iIndex))
                send_keys("{ESC}", pause=0.05, vk_packet=False)
                time.sleep(0.8)
            for sBefore in dStep.get("lBefore", []):
                sBeforeKeys = keysFor(sBefore)
                if not sBeforeKeys: continue
                send_keys(sBeforeKeys, pause=0.05, vk_packet=False)
                logLine("  first pressed " + sBefore)
                time.sleep(0.8)
            if dStep["sType"]:
                # TEXT IS PUT IN, NOT TYPED, WHERE AN EDIT BOX HAS FOCUS (5 December 2026, Jamal: "investigate all ways
                # that pywinauto or other available APIs might be used, e.g., setting the value of a textbox via an
                # API rather than typing individual characters"). Typing a letter at a time raced the Open dialog's
                # autocomplete list and lost the J of "JobTrail.db" in six plays running. Where the focused control
                # is an edit box that takes a value, the text now goes in whole through UI Automation's Value
                # pattern, which is how Windows' own automation and a screen reader set a box's text: the app gets
                # the same change notice as from typing, and no list can steal a key. Where there is no such box --
                # a list's or grid's type-ahead search -- the characters are pressed. A walk that means to test
                # keystrokes, such as an autocomplete list itself, says TypeKeys=, and its characters are pressed
                # with a longer pause after the first, when an autocomplete list opens.
                sHow = "" if dStep.get("bKeys") else setFocusedText(dStep["sType"])
                if sHow:
                    logLine("  the text was put in whole, " + sHow)
                    # HEARD, NOT JUST SET (6 December 2026, Jamal: "Control+O was still failing"). It was not: the path
                    # went in and Enter opened JobTrail. But text put in through UI Automation makes no sound, so the
                    # step that should have said the path was 8 seconds of silence, and by ear the open sounded as if
                    # it failed. Selecting the text from its end makes the screen reader say it, as JAWS and NVDA
                    # both say newly selected text; Enter then takes the whole box as before.
                    time.sleep(0.2)
                    # A list's chosen item is already said by the reader; End and Shift+Home would move away from it.
                    if sHow != "by choosing the list's item":
                        send_keys("{END}+{HOME}", pause=0.05, vk_packet=False)
                        logLine("  then selected from its end, so the reader says it")
                else:
                    sFirst, sRest = dStep["sType"][:1], dStep["sType"][1:]
                    send_keys(escapeText(sFirst), with_spaces=True, pause=0.05)
                    time.sleep(0.25)
                    if sRest: send_keys(escapeText(sRest), with_spaces=True, pause=0.08)
                    logLine("  the text was typed a key at a time")
                time.sleep(0.3)
                sTypedNote = checkTypedText(dStep["sType"])
                if sTypedNote:
                    logLine("  " + sTypedNote)
                    lsRetyped.append(str(iIndex) + " (" + sTypedNote + ")")
            # A KEY IS A KEY, NOT A CHARACTER (17 November 2026): send_keys sends a plain character with no modifier as a
            # Unicode packet, not as its key. FileDir's testSay pressed Apostrophe for Say Item Name, JAWS's pass-through
            # script retyped the packet as Semicolon, and FileDir marked the item instead. Keys go as virtual keys;
            # only Type= text goes as characters.
            if sKeys and dStep.get("iPress", 1) >= 2:
                send_keys(keysFor(dStep["sKey"], 2), pause=0.08, vk_packet=False)   # well inside Windows' double-click time
            elif sKeys: send_keys(sKeys, pause=0.05, vk_packet=False)
            lChunks, nQuiet, nSpoken, nElapsed, bSpoke = [], 0.0, 0.0, 0.0, False
            while True:
                aChunk = oRecorder.record(numframes=iChunk)
                lChunks.append(aChunk)
                nElapsed += nChunkSeconds
                if levelOf(aChunk) >= nSpeechLevel: bSpoke, nQuiet, nSpoken = True, 0.0, nSpoken + nChunkSeconds
                else: nQuiet += nChunkSeconds
                if bSpoke and nQuiet >= nQuietAfter: break
                if not bSpoke and nElapsed >= iWait: break
                if nElapsed >= nMaxListen: break
                if iNoisySteps >= 2 and nElapsed >= iWait: break
            aFrames = numpy.concatenate(lChunks)
            bCutOff = bSpoke and nQuiet < nQuietAfter
            bLastCutOff = bCutOff
        logLine("  listened %.2f s; speech %.2f s%s" % (nElapsed, nSpoken, "; STILL SPEAKING at the limit" if bCutOff else ""))
        sWave = writeWave(os.path.join(sWaves, "step%02d.wav" % iIndex), aFrames)
        if oArgs.tutorial: lLive.append(framesToInt16(aFrames))
        if dVideo["bOn"]:
            sKeyCaption = "[" + "".join(s + ", " for s in dStep.get("lBefore", [])) + ((dStep["sType"] + ", ") if dStep["sType"] else "") + (dStep["sKey"] or "") + "]"
            filmSound(framesToInt16(aFrames), nStepSound, sKeyCaption + " " + " ".join(dStep["lHear"]))
            dVideo.setdefault("lSteps", []).append((len(dVideo["lCaptions"]) - 1, sKeyCaption, aFrames, iIndex))
            noteFilmRects()
        # HOW LOUD THE STEP WAS (3 November 2026): a recording of the wrong device is silence, which looks like
        # a reader that said nothing. The peak says which: below about 0.01 nothing was played there.
        aMono = (aFrames.mean(axis=1) if aFrames.ndim > 1 else aFrames).astype(numpy.float32)
        nPeak = float(numpy.abs(aMono).max()) if aMono.size else 0.0
        logLine("  loudness peak %.3f" % nPeak)
        sFocus = focusNow()
        sLastFocus, bLastAskedWindow = sFocus, bool(dStep.get("lWindow"))
        sApp = speechSince(oArgs.app, dBefore)
        sAxe = ""
        # ONE WINDOW AT A TIME, EACH ONCE (5 November 2026, evening). The kit's axeWindow scans the window in front by its
        # handle, through the Axe.Windows library -- a dialog without the record list behind it -- and speaks as it
        # goes: at the start, every 10 seconds, and at the end, between this step's recording and the next. Each window
        # is scanned the first time it is in front; the main window, which may hold a long list, takes longest, and
        # says so. When the library cannot be loaded, the walk says so once and goes on unscanned.
        if sAxeCli and not bAxeStopped:
            try:
                lWindows = windowsOf(oArgs.app + ".exe")
                if lWindows:
                    import axeWindow
                    axeWindow.useLog(logLine)
                    iPid = lWindows[0][1]
                    hWnd = axeWindow.frontWindowOf(iPid)
                    sTitle = axeWindow.windowTitle(hWnd) if hWnd else ""
                    # DIALOGS ONLY (6 November 2026). The 8:56 walk spent seven minutes on DbDo's main window, record
                    # list and all; every push already scans an app's main window, so a walk scans the windows it
                    # opens -- the ones another window owns -- and passes the main window by.
                    if hWnd and not ctypes.windll.user32.GetWindow(hWnd, 4):
                        sAxe = (sTitle or "the main window") + ": the main window, scanned by every push, so not here"
                        hWnd = 0
                    if hWnd and sTitle in setScanned:
                        sAxe = sTitle + " was scanned at an earlier step"
                    elif hWnd:
                        setScanned.add(sTitle)
                        dScan = axeWindow.scanWindow(iPid, hWnd, os.path.join(sWaves, "axe"), "step%02d" % iIndex)
                        if dScan["sProblem"]:
                            sAxe = "no scan of " + (sTitle or "the window") + ": " + dScan["sProblem"]
                            if "could not be loaded" in dScan["sProblem"]:
                                bAxeStopped = True
                                sayLine("Axe.Windows could not be loaded, so the rest of the walk is not scanned; the log says why.")
                        else:
                            iAxeErrors += dScan["iErrors"]
                            lAxeFindings.extend(dScan["lFindings"])
                            # WHAT NEEDS A CHANGE COMES FIRST (kit 1.466.0, 13 December 2026): DbDo's Database Overview
                            # read "38 errors", 36 of them list items lacking ScrollItem and 2 text boxes lacking the Text
                            # pattern -- how Windows Forms reports its own controls, which axeScan's advice already says
                            # need no change. The step now says how many are those, and lists the others first.
                            try:
                                import axeScan as oAxeAdvice
                                fNoChange = oAxeAdvice.needsNoChange
                            except Exception:
                                fNoChange = lambda s: False
                            lRoutine = [s for s in dScan["lFindings"] if fNoChange(s)]
                            lOther = [s for s in dScan["lFindings"] if not fNoChange(s)]
                            iAxeRoutine += len(lRoutine)
                            lShown = lOther[:3] if lOther else lRoutine[:3]
                            iLeft = len(lOther) - len(lShown) if lOther else len(lRoutine) - len(lShown)
                            sAxe = (str(dScan["iErrors"]) + (" error" if dScan["iErrors"] == 1 else " errors") + " in " + (sTitle or "the window")
                                    + (", " + str(len(lRoutine)) + " of them how Windows Forms reports its own controls, nothing to change in the app"
                                       if lRoutine else "")
                                    + (": " + "; ".join(lShown) + (" and more" if iLeft > 0 else "") if lShown else ""))
            except Exception:
                logLine("axe scan failed for step " + str(iIndex) + ": " + traceback.format_exc())
                sAxe = "the scan could not run; the log says why"
        sHeard = ""
        if dVideo["bOn"]: pass   # written down after the run, for the captions, so the film has no pauses
        elif oModel is not None:
            try:
                # THE SOUND ITSELF, NOT THE FILE (3 November 2026): given a file, faster-whisper opens it with PyAV,
                # and the PyAV pip installs is newer than it expects ("unexpected keyword argument
                # 'metadata_errors'"). Given the samples, 16 kHz mono floats, it needs no decoder at all.
                lSegments, _oInfo = oModel.transcribe(forRecognizer(aMono), language="en", vad_filter=True, beam_size=5,
                                                      condition_on_previous_text=False, initial_prompt=sRecognizerHint)
                sHeard = " ".join(o.text.strip() for o in lSegments).strip()
            except Exception:
                logLine("transcription failed for step " + str(iIndex) + ": " + traceback.format_exc())
                sHeard = "(not written down: the recognizer failed; the log says why)"
        elif sCppExe and not dVideo["bOn"]:
            try:
                sHeard = transcribeCpp(sCppExe, sCppModel, sWave)
            except Exception:
                logLine("whisper.cpp failed for step " + str(iIndex) + ": " + traceback.format_exc())
        sHeard = withoutStockPhrases(sHeard)
        logLine("  heard: " + sHeard)
        logLine("  focus: " + sFocus)
        logLine("  app said: " + sApp)
        lsReport.append("## Step " + str(iIndex) + ": " + "".join(s + ", then " for s in dStep.get("lBefore", [])) + (("type " + dStep["sType"] + ", then ") if dStep["sType"] else "") + (dStep["sKey"] or ""))
        lsReport.append("")
        if dStep["sSay"]: lsReport.append("- **Walk says:** " + dStep["sSay"])
        # EITHER OF TWO THINGS MAY BE RIGHT (17 November 2026). Say Position in a blank EdSharp document says "Top! |
        # Blank", and in an empty FileDir folder "No items.", so "column" and "percent" were not heard, though the app
        # spoke correctly. An expectation may now list alternatives split by a bar, "column | blank"; the best one counts.
        for sWant in dStep["lHear"]:
            # HEARD MEANS HEARD (28 November 2026): an expectation was matched against what was heard AND what the app
            # logged, so a line the reader never spoke passed on the app's word alone. Now "heard" is the recording's;
            # the app's log is reported beside it, so the two witnesses can disagree where they do.
            lOnes = [sOne.strip() for sOne in sWant.split("|") if sOne.strip()]
            # A FILMED WALK IS SCORED AFTER THE FILM (kit 1.457.0, 13 December 2026). The speech is written down after
            # the run, so the film has no pauses; DbDo's first filmed walks reported "0 of 21 expected lines heard" over
            # loud, clear recordings, since each step was scored before anything was written down. The line is held
            # here and scored once the film's words are in (scoreFilmed).
            if dVideo["bOn"]:
                dVideo.setdefault("lScore", []).append(("hear", iIndex, sWant, lOnes, sApp, len(lsReport)))
                lsReport.append("")
                continue
            # Restored 13 December 2026: the 1.458.0 edit dropped this line, so every unfilmed walk with a Hear line stopped
            # on a NameError at its first scored step and left the app open with its dialog in front.
            nShare = max(hearMatch(sOne, sHeard) for sOne in lOnes) if lOnes else 0.0
            nSaid = max(hearMatch(sOne, sApp) for sOne in lOnes) if lOnes else 0.0
            bHeard = nShare >= nMatchNeeded
            iChecked += 1; iMatched += 1 if bHeard else 0
            lsReport.append("- **Expected:** " + sWant + " -- " + ("heard" if bHeard else "NOT HEARD") + " (" + str(int(nShare * 100)) + "% of its words)"
                            + ("" if bHeard else ("; " + oArgs.app + "'s log has it, so the reader or the recognizer missed it" if nSaid >= nMatchNeeded else "; not in " + oArgs.app + "'s log either")))
        # THE APP'S OWN WORDS, WHEN THE WALK NAMES NONE (28 November 2026): testSay's walks carry no Hear lines, so its
        # report said "0 of 0 expected lines heard" over 150 steps. Where the app logged speech for a step, its first
        # words -- the say-word and the start of the answer, not a spelled line -- are looked for in what was heard.
        if not dStep["lHear"] and sApp:
            lAppLines = [s.strip() for s in sApp.split("|") if s.strip() and not isSpelled(s)]
            sAppWant = " ".join(lAppLines[:2])[:120]
            if sAppWant and dVideo["bOn"]:
                dVideo.setdefault("lScore", []).append(("app", iIndex, sAppWant, [], sApp, len(lsReport)))
                lsReport.append("")
            elif sAppWant:
                nAppShare = hearMatch(sAppWant, sHeard)
                iAppSpoke += 1; iAppHeard += 1 if nAppShare >= 0.5 else 0
                lsReport.append("- **" + oArgs.app + "'s words heard:** " + str(int(nAppShare * 100)) + "% of \"" + sAppWant + "\"")
        bWindowMissed = False
        # THE WINDOW AND THE FOCUS (17 November 2026): checked after the listening, when the step has settled; a window
        # that is slow to open is given up to five more seconds.
        for sWant in dStep.get("lWindow", []):
            nUntil = time.time() + 5
            sTitleAfter = foregroundExe()[1]
            while sWant.lower() not in sTitleAfter.lower() and time.time() < nUntil:
                time.sleep(0.25); sTitleAfter = foregroundExe()[1]
            bShown = sWant.lower() in sTitleAfter.lower()
            if not bShown: bWindowMissed = True
            iChecked += 1; iMatched += 1 if bShown else 0
            logLine("  window wanted %r, in front %r: %s" % (sWant, sTitleAfter, "yes" if bShown else "NO"))
            lsReport.append("- **Window expected:** " + sWant + " -- " + ("shown" if bShown else "NOT SHOWN; in front: " + (sTitleAfter or "no title")))
        for sWant in dStep.get("lFocus", []):
            bFocused = sWant.lower() in sFocus.lower()
            iChecked += 1; iMatched += 1 if bFocused else 0
            logLine("  focus wanted %r: %s" % (sWant, "yes" if bFocused else "NO"))
            lsReport.append("- **Focus expected:** " + sWant + " -- " + ("there" if bFocused else "NOT THERE"))
        if dVideo["bOn"]:
            dVideo.setdefault("lScore", []).append(("heard", iIndex, bNoisy, [], "", len(lsReport)))
            lsReport.append("")
        else:
            lsReport.append("- **Heard:** " + (sHeard or "(nothing written down)") + (" -- OTHER SOUND was playing before the key, so this may not be the reader" if bNoisy else ""))
        lsReport.append("- **Focus:** " + sFocus)
        sDialog = dialogTextNow()
        if sDialog:
            logLine("  dialog in front says: " + sDialog)
            lsReport.append("- **Dialog says:** " + sDialog)
        lsReport.append("- **" + oArgs.app + " said:** " + (sApp or "(nothing in its speech log)"))
        if sAxeCli: lsReport.append("- **Axe.Windows:** " + (sAxe or "(no scan)"))
        lsReport.append("- **Recording:** " + os.path.relpath(sWave, sProject) + ", %.1f s of speech in %.1f s, loudness peak %.3f%s%s" % (nSpoken, nElapsed, nPeak,
                        " -- SILENT: nothing played on the recorded output; try --speaker" if nPeak < 0.01 else "",
                        " -- STILL SPEAKING at %d s, so the end is missing" % nMaxListen if bCutOff else ""))
        lsReport.append("")
        try:
            sExeAfter, sTitleAfterStep = foregroundExe()
        except Exception:
            sExeAfter, sTitleAfterStep = "", ""
        lStepResults.append({"step": iIndex, "key": dStep["sKey"], "type": dStep["sType"], "say": dStep["sSay"], "heard": sHeard,
                             "appSaid": sApp, "focus": sFocus, "exeAfter": sExeAfter, "titleAfter": sTitleAfterStep,
                             "mainTitle": sMainTitle, "peak": round(nPeak, 3), "speechSeconds": round(nSpoken, 2),
                             "cutOff": bCutOff, "noisy": bool(bNoisy), "unaskedBefore": str(iIndex) in lsUnasked, "axe": sAxe})
        logLine("step " + str(iIndex) + " recorded")
        # A WRONG TURN STOPS THE WALK (5 December 2026). When a step expected a window, another came up instead, and that
        # one is a Windows dialog with words of its own -- a message box -- the steps after it were written for the
        # expected window. The JobTrail walk's later twelve steps all went to a "file does not exist" box, and their
        # reports said nothing useful. The walk stops here; the report keeps the dialog's words, which say what went wrong.
        # STOP IF THE APP SAYS SO (5 December 2026). runMacro reaches a command with no key through the Alternate Menu,
        # filtering it to the command's name. When the command is not there -- DbDo lists only what can run now, so Next
        # Table or View is absent with one table open -- DbDo says "0 matches", and the next Enter ran Test Integrity,
        # which happened to be selected. A step's StopIf= text, heard in the app's words after it, ends the walk there.
        sStopWord = next((sStop for sStop in dStep.get("lStopIf", []) if sStop.lower() in (sApp or "").lower()), "")
        if sStopWord:
            sayLine("Stopped after step " + str(iIndex) + ": " + oArgs.app + " said " + sApp[:160])
            logLine("stopped: the app said " + repr(sStopWord) + " after the step: " + sApp)
            dStopped = {"step": iIndex + 1, "exe": sExeAfter, "title": sTitleAfterStep, "appRunning": bool(windowsOf(oArgs.app + ".exe")),
                        "dialog": oArgs.app + " said: " + sApp}
            send_keys("{ESC}", pause=0.05, vk_packet=False)
            break
        if bWindowMissed and sDialog:
            sayLine("Stopped after step " + str(iIndex) + ": a dialog says " + sDialog[:160])
            logLine("stopped: an expected window did not open, and a dialog is in front: " + sDialog)
            dStopped = {"step": iIndex + 1, "exe": sExeAfter, "title": sTitleAfterStep, "appRunning": bool(windowsOf(oArgs.app + ".exe")),
                        "dialog": sDialog}
            send_keys("{ESC}", pause=0.05, vk_packet=False)
            break
    if dVideo["bOn"]:
        try:
            stopFilming()
            dFilmHeard = filmWords(oModel, sCppExe, sCppModel, sWaves)
            iFilmMatched, iFilmChecked, iFilmAppHeard, iFilmAppSpoke = scoreFilmed(lsReport, dFilmHeard, oArgs.app)
            iMatched += iFilmMatched; iChecked += iFilmChecked; iAppHeard += iFilmAppHeard; iAppSpoke += iFilmAppSpoke
        except Exception:
            logLine("the film's words could not be written down or scored: " + traceback.format_exc())
    if lsClosed: lsReport.insert(3, "**%s closed during step%s %s.** The run's log keeps the end of %s's own log each time, which says why." % (oArgs.app, "" if len(lsClosed) == 1 else "s", ", ".join(str(i) for i in lsClosed), oArgs.app))
    if dStopped: lsReport.insert(3, "**The walk stopped before step %d:** %s\n" % (dStopped.get("step", 0), ("a dialog said: " + dStopped["dialog"]) if dStopped.get("dialog") else ((dStopped.get("title") or dStopped.get("exe") or "another window") + " was in front")))
    if lsRetyped: lsReport.insert(3, "**Typed text was lost and put in whole at step%s %s.** Windows dropped a letter as it was typed, most often to an autocomplete list.\n" % ("" if len(lsRetyped) == 1 else "s", "; ".join(lsRetyped)))
    if lsUnasked: lsReport.insert(3, "**A Yes or No question the walk did not ask for was open before step%s %s, and Escape answered it No.** Something earlier pressed a key that asks; read the step before each.\n" % ("" if len(lsUnasked) == 1 else "s", ", ".join(lsUnasked)))
    if iAppSpoke: lsReport.insert(3, "**At %d of the %d step%s where %s spoke and the walk named nothing to hear, its words were heard.** A miss there is the reader or the recognizer; the app's log shows the app spoke.\n" % (iAppHeard, iAppSpoke, "" if iAppSpoke == 1 else "s", oArgs.app))
    lsReport.insert(3, "**" + str(iMatched) + " of " + str(iChecked) + " expected lines heard.**" + (" Other sound was playing at %d of the steps, so what was heard there may not be the reader; the app's own log is the surer witness." % iNoisySteps if iNoisySteps else ""))
    lsReport.insert(4, "")
    sAxeRoutine = (", " + str(iAxeRoutine) + " of them how Windows Forms reports its own controls, nothing to change in the app") if iAxeRoutine else ""
    if sAxeCli: lsReport.insert(5, "**Axe.Windows: " + str(iAxeErrors) + (" error" if iAxeErrors == 1 else " errors") + " across the steps" + sAxeRoutine + "; each .a11ytest file opens in Accessibility Insights for Windows.**\n")
    if lsMenuAudit: lsReport[5:5] = lsMenuAudit
    with open(sReportPath, "w", encoding="utf-8") as fOut: fOut.write("\n".join(lsReport) + "\n")
    if sAxeCli: sayLine("Axe.Windows: " + str(iAxeErrors) + (" error" if iAxeErrors == 1 else " errors") + " across the steps" + sAxeRoutine + "; the report lists them by step.")
    if oArgs.tutorial and lLive:
        try:
            sLive = writeLive(sWaves, oArgs.walk, lLive)
            sayLine("The tutorial, performed live, is " + os.path.relpath(sLive, sProject) + ".")
        except Exception:
            logLine("live recording not written: " + traceback.format_exc())
            sayLine("The live recording could not be written; the log says why.")
    if dVideo["bOn"]:
        try:
            sFilm = writeFilm(sWaves, oArgs.walk)
            if sFilm: sayLine("The film is " + os.path.relpath(sFilm, sProject) + ", with its captions beside it as an .srt file.")
            else: sayLine("The film could not be joined; the log says why.")
        except Exception:
            logLine("film not written: " + traceback.format_exc())
            sayLine("The film could not be written; the log says why.")
    if not oArgs.keep:
        bClosed = closeApp(oArgs.app)
        if not bClosed: sayLine(oArgs.app + " did not close by itself, so it is still open.")
    sayLine("recordWalk is done. " + str(iMatched) + " of " + str(iChecked) + " expected lines heard"
            + ("; %d of %d spoken steps heard" % (iAppHeard, iAppSpoke) if iAppSpoke else "") + ". The report is " + sReportPath + ".")
    sayLine("Upload the report, the log and the results\\recordWalk-" + sStamp + " folder.")
    iCode = 0 if iMatched == iChecked else 1
    if oArgs.results:
        try:
            with open(oArgs.results, "w", encoding="utf-8") as fOut:
                json.dump({"app": oArgs.app, "walk": oArgs.walk, "stamp": sStamp, "identity": sIdentity, "report": sReportPath,
                           "log": sLogPath, "steps": lStepResults, "stopped": dStopped, "closedDuring": lsClosed,
                           "unasked": lsUnasked, "retyped": lsRetyped, "matched": iMatched, "checked": iChecked,
                           "stillOpen": bool(windowsOf(oArgs.app + ".exe"))}, fOut, indent=1)
            logLine("results written: " + oArgs.results)
        except Exception:
            logLine("results not written: " + traceback.format_exc())
    # TUTORIAL 1 LIVE WHEN IT IS DUE (5 November 2026, night): a plain recordWalk also performs Tutorial 1 -- the menus
    # through the real screen reader -- when its live recording is missing, or older than the tutorial or the program,
    # so no argument has to be remembered; it runs as a second pass, with the app started afresh.
    if not oArgs.which and not oArgs.tutorial and os.path.basename(oArgs.walk).lower() == "pilot.inix":
        lTutorial = glob.glob(os.path.join(sProject, "help", "Tutorial_1_*.inix"))
        if lTutorial:
            lLive = glob.glob(os.path.join(sProject, "results", "recordWalk-*", os.path.splitext(os.path.basename(lTutorial[0]))[0] + "-live.*"))
            nLive = max([os.path.getmtime(s) for s in lLive] or [0])
            sExe = os.path.join(sProject, "exec", oArgs.app + ".exe")
            nNewest = max(os.path.getmtime(lTutorial[0]), os.path.getmtime(sExe) if os.path.isfile(sExe) else 0)
            if nLive < nNewest:
                sayLine("Now Tutorial 1, performed live: the menus through the screen reader. Keep your hands off the keyboard.")
                lCommand = [sys.executable, os.path.abspath(__file__), "1"] + (["--no-axe"] if oArgs.no_axe else [])
                logLine("tutorial pass: " + " ".join(lCommand))
                iCode = max(iCode, subprocess.call(lCommand, cwd=os.getcwd()))
            else:
                logLine("Tutorial 1's live recording is current: " + max(lLive, key=os.path.getmtime))
    return iCode


def mainThenRefresh():
    try: return main()
    finally:
        if dSandbox: refreshSandbox()


if __name__ == "__main__":
    try:
        sys.exit(mainThenRefresh())
    except KeyboardInterrupt:
        sayLine("Stopped.")
        sys.exit(1)
    except Exception:
        sayLine("recordWalk stopped on an error; the log has it.")
        logLine("ERROR: " + traceback.format_exc())
        sys.exit(1)
