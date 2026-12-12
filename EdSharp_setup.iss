; EdSharp_setup.iss -- Inno Setup script for the AnyCPU EdSharp baseline (x64 and ARM64).
;
; Compile with ISCC.exe (Inno Setup 6.3+ required for x64compatible and for the
; per-user fallback described below). Run Build.cmd first so EdSharp.exe,
; EdSharp.dll, and nvdaControllerClient.dll exist. Produces EdSharp_setup.exe
; in C:\EdSharp.
;
; Robustness revisions in this version:
; 1. AppId added so upgrades and uninstall entries stay tied to one identity
;    even if AppName ever changes.
; 2. PrivilegesRequiredOverridesAllowed=commandline. The interactive install
;    is unchanged -- no extra screen, standard elevation, default destination
;    C:\Program Files\EdSharp with the usual directory page for the rare user
;    who wants another folder. The directive only enables the /ALLUSERS and
;    /CURRENTUSER command-line switches as a documented escape hatch for an
;    account that cannot elevate (for example a standard account on a machine
;    where UAC has been disabled, so no elevation prompt can ever appear).
;    With /CURRENTUSER the app lands in {localappdata}\Programs\EdSharp via
;    {autopf}, the App Paths key is written under HKCU via the HKA root, and
;    the admin-only ngen steps are skipped by the isAdminNgen check.
; 3. Full VersionInfo block so the file properties identify the publisher and
;    product. This does not bypass SmartScreen, but it removes the anonymous
;    look that makes antivirus heuristics and cautious users more suspicious.
; 4. SignTool hook (commented) ready for Authenticode signing, which is the
;    real cure for the SmartScreen "Windows protected your PC" block on
;    downloaded copies. See the notes at the end of this header.
; 5. pandoc is fetched, not packaged, following the HomerView pattern. It is
;    roughly 200 megabytes, GitHub warns about it on every push, and not every
;    user converts documents. installPandoc.cmd and installPandoc.ps1 are
;    installed into {app}; a Finish-page checkbox (hidden when pandoc is
;    already in place) runs them elevated so they can write pandoc.exe into
;    {app}\configs\convert; and the same scripts can be run by hand later. Remember to
;    also take pandoc.exe out of the Git repository:
;      git rm --cached Convert/pandoc.exe
;    and add it to .gitignore, or the push warning will continue regardless of
;    what this installer does.
;
; SmartScreen note: an unsigned installer downloaded from the web carries the
; Mark of the Web and will be interposed by Microsoft Defender SmartScreen on
; first launch. No .iss directive can suppress that. Remedies, best first:
; sign the installer (SignPath Foundation is free for open-source projects;
; Azure Artifact Signing, formerly Trusted Signing, is Microsoft's low-cost
; service); publish to winget; or tell users to unblock the file before
; running it (file Properties dialog, Unblock checkbox on the General page, or
; in PowerShell: unblock-file EdSharp_setup.exe).

#define MyAppVersion Trim(FileRead(FileOpen("version.txt")))
; The version comes from version.txt, which the build steps. Nothing
; here states a number, so the installer cannot disagree with the
; program or with the release tag.

[Setup]
AppId={{9F4E2C7A-1B5D-4E8A-B6C3-2D7F0A9E5481}
; A REINSTALL KEEPS ITS FOLDER (10 October 2026): the Homer installer pattern reuses the folder of an earlier
; install and skips the folder page, so pressing Enter updates EdSharp where it is.
UsePreviousAppDir=yes
DisableDirPage=auto
AppName=EdSharp
AppVersion={#MyAppVersion}
AppVerName=EdSharp {#MyAppVersion}
VersionInfoVersion={#MyAppVersion}
VersionInfoCompany=NonvisualDevelopment.org
VersionInfoProductName=EdSharp
VersionInfoDescription=EdSharp Setup
VersionInfoCopyright=Copyright 2006-2026 by Jamal Mazrui
SetupIconFile=EdSharp.ico
UninstallDisplayIcon={app}\EdSharp.exe
AppPublisher=NonvisualDevelopment.org
AppPublisherURL=https://github.com/JamalMazrui/EdSharp
AppCopyright=Copyright 2006-2026 by Jamal Mazrui
DefaultDirName={autopf}\EdSharp
DefaultGroupName=EdSharp
; x64compatible matches both x64 and ARM64 (Inno Setup 6.3+), so the AnyCPU
; EdSharp.exe installs and runs natively on both.  MinVersion 10.0 matches the
; .NET Framework 4.8 / Windows 10+ requirement.
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
Compression=lzma2/max
SolidCompression=yes
OutputBaseFilename=EdSharp_setup
; THE INSTALLER IS EdSharp_setup.exe (24 November 2026), spelled as every Homer
; installer is, <App>_setup.exe, so the kit's links and updater find it by name.
; THE INSTALLER IS WRITTEN TO THE TOP OF THE PROJECT, as in every Homer app:
; scripts\release looks for it there, and LocalFiles.txt names it, so tidy
; leaves it in place and git never takes it. Written into exec until
; 26 September 2026, when the release stopped with "EdSharp_Setup.exe not
; found". The name keeps its capital S: it is the asset every installed
; EdSharp's F11 has downloaded, and a GitHub download address is
; case-sensitive.
OutputDir=.
SourceDir=C:\EdSharp
; Standard all-users install: elevation via UAC, no extra screens, default
; destination C:\Program Files\EdSharp.  The commandline value adds no UI; it
; only enables the /ALLUSERS and /CURRENTUSER switches, so documentation can
; tell a user whose account cannot elevate to run:
;   EdSharp_setup.exe /CURRENTUSER
PrivilegesRequired=admin
PrivilegesRequiredOverridesAllowed=commandline
; The [Dirs] section below intentionally creates per-user data folders under
; {localappdata} even in an elevated install; EdSharp also recreates them at
; run time for each user, so a mismatch is self-healing.  Silence the compiler
; warning about user areas in an admin install.
UsedUserAreasWarning=no
ChangesAssociations=yes
ChangesEnvironment=yes
DisableProgramGroupPage=yes
DisableStartupPrompt=yes
Uninstallable=yes
SetupLogging=yes
; Authenticode signing hook.  After configuring a signing tool in the Inno
; Setup IDE (Tools menu, Configure Sign Tools) or via ISCC /S, uncomment:
; SignTool=edsharpsign
; SignedUninstaller=yes

[Files]
; Built artifacts (present after Build.cmd).
Source: "exec\EdSharp.exe";        DestDir: "{app}"; Flags: ignoreversion
; Runtime configuration for EdSharp.exe -- carries the startup tuning (disables
; Authenticode publisher-evidence/CRL checks, enables concurrent GC).  It must
; sit next to EdSharp.exe, and ignoreversion ensures it is always refreshed so
; it stays in sync with the executable.
Source: "EdSharp.exe.config"; DestDir: "{app}"; Flags: ignoreversion
; The three libraries the build fetches and links. NOT optional: without
; them the installed EdSharp.exe dies at startup with an assembly-load
; failure before any window appears -- perfect silence. They live beside
; the exe in the development folder, which is why running from C:\EdSharp
; never showed the problem.
Source: "exec\ReverseMarkdown.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "exec\HtmlAgilityPack.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "exec\Markdig.dll";        DestDir: "{app}"; Flags: ignoreversion
; What Markdig needs on .NET Framework -- System.Memory and its own dependencies -- fetched by the build from each
; package's .nuspec (11 October 2026); without them Markdown to HTML failed to load System.Memory.
Source: "exec\System.*.dll";       DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; PdfPig for the kit's PdfReader, and the one companion not named System (22 October 2026).
Source: "exec\UglyToad.PdfPig*.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "exec\Microsoft.Bcl.HashCode.dll"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "exec\nvdaControllerClient.dll"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; Source and build inputs (shipped so users can recompile, EdSharp-style).
Source: "EdSharp.cs";         DestDir: "{app}"; Flags: ignoreversion
Source: "Lbc.cs";             DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "Say.cs";             DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "Inix.cs";            DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "KeyMap.cs";          DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "Web.cs";             DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "EdSharp.ico";        DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; The runtime evaluator: EdSharp.dll is JScript .NET, compiled from
; EdSharp.js by the build, loaded by reflection at run time. It is NOT a
; C# support library -- those sources compile into EdSharp.exe itself.
Source: "exec\EdSharp.dll";        DestDir: "{app}"; Flags: ignoreversion
; The kit's conversion routes, read by Conversion beside the program (kit 1.76.0).
Source: "exec\conversions.inix";   DestDir: "{app}"; Flags: ignoreversion
Source: "EdSharp.js";         DestDir: "{app}"; Flags: ignoreversion
Source: "EdSharp.manifest";   DestDir: "{app}"; Flags: ignoreversion
Source: "build.cmd";   DestDir: "{app}"; Flags: ignoreversion
Source: "FetchConvertTools.ps1";   DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "FetchUde.ps1";            DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "ModernizePandocConfig.ps1"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "configs\Tools.inix";              DestDir: "{app}\configs"; Flags: ignoreversion skipifsourcedoesntexist
; pandoc fetch scripts, installed so the Finish-page checkbox below can run
; them and so a user can run installPandoc.cmd by hand at any later time.
Source: "scripts\installPandoc.cmd";  DestDir: "{app}\scripts"; Flags: ignoreversion
; sqlean: SQLite with the sqlean extension set (decision of 24 August 2026).
; TWO files, both needed for full functionality. sqlean.exe is the sqlean
; SHELL -- the SQLite command line with the extensions baked in -- from the
; nalgeon/sqlite builds project, which is frozen upstream. sqlean.dll is the
; single-file extension BUNDLE from nalgeon/sqlean, still actively released;
; it loads into any SQLite host (DbDo does exactly that), and the frozen
; shell can .load it to pick up extensions newer than its baked-in set.
; Build refreshes the DLL from the sqlean releases; the EXE ships as
; the copy kept in the source folder. skipifsourcedoesntexist protects a
; fresh clone that has not fetched them yet.
Source: "scripts\installGitHub.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installPdfTools.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installTranslateModel.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installCodeModel.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "summarizeSetup.cmd"; DestDir: "{app}"; Flags: ignoreversion
Source: "summarizeSetup.ps1"; DestDir: "{app}"; Flags: ignoreversion
Source: "dropLatexJawsKeys.cmd"; DestDir: "{app}"; Flags: ignoreversion
Source: "dropLatexJawsKeys.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "scripts\installNode.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
; THE COMMON HALF OF EVERY INSTALL SCRIPT. Each install<Component>.cmd calls
; this first, for its log in %LOCALAPPDATA%\EdSharp\logs and its quiet flag.
; Without it every script stops on its first line. Refreshed from the kit by
; every build, so this is always the kit's current edition.
Source: "scripts\installCommon.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installPython.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installOllama.cmd"; DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "exec\sqlean.exe";  DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "exec\sqlean.dll";  DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "scripts\installPandoc.ps1";  DestDir: "{app}\scripts"; Flags: ignoreversion
; JAWS script installer, the HomerView way: the installer's job, not the
; editor's. Run by the Finish page as the ORIGINAL user; can be run by hand
; after a JAWS upgrade.
; In scripts, beside the JAWS files it installs from scripts\jaws -- where the
; finish page runs it. Until 27 September 2026 these two went to the top of
; the program folder, the finish page ran scripts\installJawsScripts.cmd,
; which was not there, and the JAWS scripts were never installed.
Source: "scripts\installJawsScripts.cmd";  DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "scripts\installJawsScripts.ps1";  DestDir: "{app}\scripts"; Flags: ignoreversion
Source: "EdSharp_setup.iss";  DestDir: "{app}"; Flags: ignoreversion
Source: "exec\Tektosyne.dll";      DestDir: "{app}"; Flags: ignoreversion
Source: "exec\Ude.dll";            DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; JAWS settings family (compiled into each installed JAWS version by the
; Code section).
; The JAWS files alone, from scripts\jaws. "Scripts\*" took the whole scripts
; folder -- install scripts, kit tools, and scripts\jaws itself again -- into
; scripts\jaws.
Source: "scripts\jaws\*"; Excludes: "*.jsb";   DestDir: "{app}\scripts\jaws"; Flags: ignoreversion skipifsourcedoesntexist
; NVDA add-on (installed on the Finish page via [Run]).
Source: "exec\EdSharp.nvda-addon"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; Configuration: do not clobber a user's existing settings on upgrade.
; EdSharpDefaults.inix, the shipped defaults, replaced at every install (10 November 2026); they were EdSharp.ini.
Source: "configs\EdSharpDefaults.inix"; DestDir: "{app}\configs"; Flags: ignoreversion
; Hotkeys.inix, replaced at every install (10 November 2026): it is the program's own list of keys and descriptions.
Source: "configs\Hotkeys.inix";       DestDir: "{app}\configs"; Flags: ignoreversion
; Documentation.
Source: "help\EdSharp.md";         DestDir: "{app}\help"; Flags: ignoreversion
Source: "help\EdSharp.htm";        DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Tutorials.md";       DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReadMe.md";            DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReadMe.htm";           DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\FAQ.md";               DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\FAQ.htm";              DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Developer.md";       DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Developer.htm";      DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Hotkeys.md";           DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Hotkeys.htm";          DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Announce.md";          DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Announce.htm";         DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\History.md";           DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\History.htm";          DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Tutorials.htm";      DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
; The spoken tutorials' audio, playlist and feed, made by the build before this is compiled (8 October 2026).
Source: "help\TutorialFeed.xml"; DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\tutorials\*.mp3"; DestDir: "{app}\help\tutorials"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\tutorials\Tutorials.m3u"; DestDir: "{app}\help\tutorials"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\tutorials\*.sha256"; DestDir: "{app}\help\tutorials"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Tutorial_*.inix"; DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Announce.md";        DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\Announce.htm";       DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "License.md";         DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "License.htm";        DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "templates\Transform_Example.inix"; DestDir: "{app}\templates"; Flags: ignoreversion skipifsourcedoesntexist
Source: "configs\EdSharp.inix"; DestDir: "{app}\configs"; Flags: ignoreversion skipifsourcedoesntexist
; Shift+F1's sentences (10 November 2026), replaced at every install like the program.
Source: "configs\Hints.inix"; DestDir: "{app}\configs"; Flags: ignoreversion
Source: "help\history.txt";        DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
Source: "help\lgpl.txt";           DestDir: "{app}\help"; Flags: ignoreversion skipifsourcedoesntexist
; Data trees.  pandoc.exe is excluded from Convert even if a copy is sitting
; there at compile time: the Run section below fetches it on the user's
; machine instead, so the installer stays small enough for GitHub.
Source: "templates\scripts\*"; DestDir: "{app}\templates\scripts"; Flags: recursesubdirs ignoreversion skipifsourcedoesntexist; Excludes: ".git,.venv,__pycache__,*.pyc,venv"
Source: "configs\convert\*";  DestDir: "{app}\configs\convert";  Excludes: "pandoc.exe,*.sln,*.vcproj,*.vcxproj,*.vcxproj.filters,*.suo,*.user,*.c,*.asm,*.cs,*.obj,*.zip,temp.htm,temp.txt,.git,.venv,__pycache__,*.pyc,venv"; Flags: recursesubdirs ignoreversion skipifsourcedoesntexist
Source: "templates\samples\*"; DestDir: "{app}\templates\samples"; Flags: recursesubdirs ignoreversion skipifsourcedoesntexist; Excludes: ".git,.venv,__pycache__,*.pyc,venv"
; New from Template's Markdown templates for Word, PowerPoint and Excel (12 December 2026). A person's own go in
; %LOCALAPPDATA%\EdSharp\templates\office, which the installer never touches.
Source: "templates\office\*.md"; DestDir: "{app}\templates\office"; Flags: ignoreversion skipifsourcedoesntexist
; The spelling dictionary: two plain files the spell checker reads.
Source: "data\dictionaries\*"; DestDir: "{app}\data\dictionaries"; Flags: ignoreversion skipifsourcedoesntexist
Source: "exec\WeCantSpell.Hunspell.dll"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Dirs]
Name: "{localappdata}\EdSharp";
Name: "{localappdata}\EdSharp\Temp";

[InstallDelete]
; scripts\jaws is refilled from scratch each time (29 September 2026): an
; installer of 26 September copied the whole scripts folder into it, and the
; stray files stayed through every install after.
Type: filesandordirs; Name: "{app}\scripts\jaws"
; templates\snippets is templates\scripts (10 November 2026). The program folder holds only what the installer
; ships -- your own files live under %LOCALAPPDATA%\EdSharp -- so the old folder goes when the new one comes.
Type: filesandordirs; Name: "{app}\templates\snippets"
; Hotkeys.ini is Hotkeys.inix (10 November 2026).
Type: files; Name: "{app}\configs\Hotkeys.ini"
; The shipped files EdSharp now finds in configs (10 November 2026): an older copy beside the program would be
; read in their place. Your own settings are in %LOCALAPPDATA%\EdSharp and are not touched.
Type: files; Name: "{app}\configs\EdSharp.ini"
Type: files; Name: "{app}\EdSharp.ini"
Type: files; Name: "{app}\EdSharp.inix"
Type: files; Name: "{app}\Hotkeys.ini"
Type: files; Name: "{app}\Hotkeys.inix"
; The loose handshake file older versions left in C:\temp; the logs
; folder is its home now.
Type: files; Name: "C:\temp\EdSharp_jaws.result"
; The converters the Homer kit replaced (19 October 2026), removed from an earlier installation.
Type: files; Name: "{app}\configs\convert\any2htm.cmd"
; Homer Markdown is .md only (12 December 2026); the kit makes inix tables in any .md file.
Type: files; Name: "{app}\configs\convert\mdx2docx.cmd"
Type: files; Name: "{app}\configs\convert\mdx2htm.cmd"
Type: files; Name: "{app}\configs\convert\any2md.cmd"
Type: files; Name: "{app}\configs\convert\any2txt.cmd"
Type: files; Name: "{app}\configs\convert\doc2txt.bat"
Type: files; Name: "{app}\configs\convert\doc2txt.cmd"
Type: files; Name: "{app}\configs\convert\pdf2md.cmd"
Type: files; Name: "{app}\configs\convert\pdfRich.py"
Type: files; Name: "{app}\configs\convert\sheet2md.cmd"
Type: filesandordirs; Name: "{app}\configs\convert\2htm"
Type: filesandordirs; Name: "{app}\configs\convert\OfficeConvert"
; Clear out any pre-existing EdSharp desktop shortcut before the [Icons] section
; recreates the single hot-key shortcut below.  This matters because EdSharp --
; unlike DbDo, which is a brand-new app -- has a legacy installer that placed an
; Alt+Ctrl+E shortcut on the USER's desktop pointing at the old exe, and an
; earlier 5.0 install placed a hot-key-less shortcut on the COMMON desktop.
; Removing both leaves the {autodesktop} shortcut below as the sole owner of
; Alt+Ctrl+E.  (InstallDelete runs before [Icons], so the recreate still wins.
; In a per-user install the common-desktop deletion may fail for lack of
; rights; InstallDelete ignores such failures, so this is harmless.)
Type: files; Name: "{userdesktop}\EdSharp.lnk"
Type: files; Name: "{commondesktop}\EdSharp.lnk"

[Icons]
Name: "{group}\Launch EdSharp";   Filename: "{app}\EdSharp.exe"; WorkingDir: "{app}"
Name: "{group}\EdSharp Manual";   Filename: "{app}\help\EdSharp.htm"
Name: "{group}\EdSharp Tutorials"; Filename: "{app}\help\Tutorials.htm"
Name: "{group}\EdSharp Announcement"; Filename: "{app}\help\Announce.htm"
Name: "{group}\Uninstall EdSharp"; Filename: "{uninstallexe}"
; Single hot-key shortcut, following the DbDo model: the one shortcut that owns
; Alt+Ctrl+E is created with {autodesktop} (the user desktop for a per-user
; install, the common desktop for an all-users install) and HotKey.  No Start
; Menu item carries a hot key, so Alt+Ctrl+E has exactly one owner.  EdSharp is
; single-instance: OnStartupNextInstance brings the running copy to the
; foreground, so a plain relaunch activates rather than starting a second copy
; (no -activate parameter is needed, unlike DbDo's dual GUI/CLI shortcut).
Name: "{autodesktop}\EdSharp"; Filename: "{app}\EdSharp.exe"; WorkingDir: "{app}"; IconFilename: "{app}\EdSharp.ico"; HotKey: Alt+Ctrl+E; Comment: "Launch or activate EdSharp (Alt+Control+E)"

[Run]
; The same step again for a silent installation, which skips every
; postinstall entry: without this twin, /SILENT would copy the files, report
; success, and install no JAWS scripts at all.
Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bQuiet -pathResultFile ""{localappdata}\EdSharp\logs\EdSharp_jaws.result"""; WorkingDir: "{app}"; Flags: runhidden runasoriginaluser waituntilterminated; Check: jawsAndSilent
; pandoc is CENTRAL to EdSharp (decision of 24 August 2026), so it is no
; longer an optional checkbox: whenever {app}\configs\convert\Pandoc\pandoc.exe is
; absent, the fetch runs automatically, in silent installs too. Elevated on
; purpose -- no runasoriginaluser -- because the destination is under
; Program Files. The script writes its detailed log into the consolidated
; setup log in the user's local application data, EdSharp\logs.
Filename: "{app}\scripts\installPandoc.cmd"; WorkingDir: "{app}"; Flags: runhidden waituntilterminated; Check: needPandoc

; ---- THE FINISH PAGE'S COMPONENTS (29 September 2026; HomerDev FinishPage.md) --
; Three groups, Install, Update, Reinstall; within each, alphabetical by the
; component's name, ignoring case, with the JAWS scripts and the NVDA add-on
; among the others and worded Install, Update or Reinstall by what is on the
; computer (installJawsScripts.cmd -sState). Launch and the guide come last.

; ---- 1. Install -------------------------------------------------------------
Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installPdfTools.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descDocTools}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and docToolsNeedInstall

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installGitHub.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descGitHub}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and gitNeedsInstall

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bQuiet -pathResultFile ""{localappdata}\EdSharp\logs\EdSharp_jaws.result"""; WorkingDir: "{app}"; \
  Description: "{code:labelJaws}"; \
  Flags: postinstall runasoriginaluser waituntilterminated; Check: homerFinishRuns and isInstallJaws

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installNode.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descNode}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and nodeNeedsInstall

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bNvda -bQuiet"; WorkingDir: "{app}"; \
  Description: "{code:labelNvda}"; \
  Flags: postinstall runhidden runasoriginaluser waituntilterminated; Check: homerFinishRuns and isInstallNvda

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installOllama.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descOllama}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and ollamaNeedsInstall

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installPython.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descPython}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and pythonNeedsInstall

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installCodeModel.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descCodeModel}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and codeModelNeedsInstall

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installTranslateModel.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descTranslateModel}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and translateModelNeedsInstall

; ---- 2. Update --------------------------------------------------------------
Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installGitHub.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descGitHub}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and gitNeedsUpdate

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bQuiet -pathResultFile ""{localappdata}\EdSharp\logs\EdSharp_jaws.result"""; WorkingDir: "{app}"; \
  Description: "{code:labelJaws}"; \
  Flags: postinstall runasoriginaluser waituntilterminated; Check: homerFinishRuns and isUpdateJaws

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installNode.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descNode}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and nodeNeedsUpdate

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bNvda -bQuiet"; WorkingDir: "{app}"; \
  Description: "{code:labelNvda}"; \
  Flags: postinstall runhidden runasoriginaluser waituntilterminated; Check: homerFinishRuns and isUpdateNvda

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installOllama.cmd"""" noPause update";  \
  WorkingDir: "{app}"; \
  Description: "{code:descOllama}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and ollamaNeedsUpdate

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installPython.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descPython}"; \
  Flags: postinstall runascurrentuser; Check: homerFinishRuns and pythonNeedsUpdate

; ---- 3. Reinstall, unmarked -------------------------------------------------
Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installPdfTools.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descDocTools}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and docToolsAreCurrent

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installGitHub.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descGitHub}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and gitIsCurrent

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bQuiet -pathResultFile ""{localappdata}\EdSharp\logs\EdSharp_jaws.result"""; WorkingDir: "{app}"; \
  Description: "{code:labelJaws}"; \
  Flags: postinstall runasoriginaluser waituntilterminated unchecked; Check: homerFinishRuns and isReinstallJaws

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installNode.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descNode}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and nodeIsCurrent

Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bNvda -bQuiet"; WorkingDir: "{app}"; \
  Description: "{code:labelNvda}"; \
  Flags: postinstall runhidden runasoriginaluser waituntilterminated unchecked; Check: homerFinishRuns and isReinstallNvda

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installOllama.cmd"""" noPause reinstall";  \
  WorkingDir: "{app}"; \
  Description: "{code:descOllama}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and ollamaIsCurrent

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installPython.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descPython}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and pythonIsCurrent

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installCodeModel.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descCodeModel}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and codeModelIsCurrent

Filename: "{cmd}"; \
  Parameters: "/c """"{app}\scripts\installTranslateModel.cmd"""" noPause";  \
  WorkingDir: "{app}"; \
  Description: "{code:descTranslateModel}"; \
  Flags: postinstall runascurrentuser unchecked; Check: homerFinishRuns and translateModelIsCurrent


; ---- After the components: what to do now ----
; LAUNCH IS MARKED, AS IN EVERY HOMER INSTALLER (29 September 2026): Enter on
; the finish page starts the app (help\FinishPage.md). It was unmarked here,
; so pressing Enter installed EdSharp and never opened it. The entry only
; leaves a marker; EdSharp starts when the Results box is closed, so the box
; is not hidden behind the editor, and it starts as the ordinary user, not
; the elevated installer, so its settings go to the right profile.
Filename: "{cmd}"; \
  Parameters: "/c md ""{localappdata}\EdSharp\logs"" 2>nul & echo launch > ""{localappdata}\EdSharp\logs\EdSharp_launch.flag"""; \
  Description: "Launch EdSharp (desktop hotkey Alt+Control+E)"; \
  Flags: postinstall runhidden runasoriginaluser; Check: homerLaunchWanted

Filename: "{app}\help\EdSharp.htm"; \
  Description: "Open the user guide (F1 in EdSharp)"; \
  Flags: postinstall shellexec nowait runasoriginaluser unchecked; Check: homerFinishRuns

; The results summary is NOT listed here. It is not an option -- it always
; runs, and it must run last of all -- so it is started from code at the
; ssDone step, once every entry above has finished. See CurStepChanged.

Filename: "{code:ngenExe}"; Parameters: "uninstall EdSharp /nologo /silent"; Flags: runhidden; Check: isAdminNgen
Filename: "{code:ngenExe}"; Parameters: "install ""{app}\EdSharp.exe"" /AppBase:""{app}"" /nologo /silent"; Flags: runhidden; Check: isAdminNgen

[UninstallRun]
; Take the JAWS scripts back out: ours to remove, since we put them there.
; The log goes to the temporary folder, because the EdSharp logs folder does
; not survive the uninstall. No runasoriginaluser here: that is a [Run] flag
; and [UninstallRun] rejects it.
Filename: "{app}\scripts\installJawsScripts.cmd"; Parameters: "-bUninstall -pathLogFile ""{%TEMP}\EdSharpUninstall.log"""; WorkingDir: "{app}"; Flags: runhidden waituntilterminated skipifdoesntexist; RunOnceId: "RemoveJawsScripts"
Filename: "{code:ngenExe}"; Parameters: "uninstall EdSharp /nologo /silent"; Flags: runhidden; Check: isAdminNgen; RunOnceId: "NgenUninstall"

[UninstallDelete]
Type: files; Name: "{app}\EdSharp.exe"
Type: files; Name: "{app}\EdSharp.dll"
Type: files; Name: "{app}\Build.log"
; pandoc.exe was placed by installPandoc, not by this installer, so Inno does
; not know to remove it; named here so an uninstall leaves no 200 MB orphan.
Type: files; Name: "{app}\configs\convert\Pandoc\pandoc.exe"

[Registry]
; HKA maps to HKLM in an elevated (all-users) install and to HKCU in a
; per-user install.  App Paths is honored from either hive, so "edsharp" keeps
; working from the Run dialog in both modes.
Root: HKA; Subkey: "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EdSharp.exe"; ValueType: string; ValueName: ""; ValueData: "{app}\EdSharp.exe"; Flags: uninsdeletekey

[Code]
// THE KIT'S COMPONENTS AND SCREEN READER FUNCTIONS (10 October 2026). EdSharp had its own copy of each; the
// screen reader boxes are now worded and marked by HomerComponents.iss, which asks EdSharp's installJawsScripts.cmd
// the kit's question. The kit comes from the build as /DHomerDev=; compiled by hand, C:\HomerDev.
#define HomerReaderScript "installJawsScripts.cmd"
#ifndef HomerDev
  #define HomerDev "C:\HomerDev"
#endif
#include HomerDev + "\Templates\HomerComponents.iss"

// ---- Live Finish-page labels ----------------------------------------------
// Each optional-install checkbox asks winget about its package when the
// Finish page builds: not installed reads "Install ...", installed with
// an update available reads "Update <tool> from <old> to <new>", and
// installed and current says so. Results are cached so winget runs once
// per package, and any probe failure falls back to the plain install
// label, so an offline machine still gets a working page.

var
  gDescCache: array[0..3] of string;

{ Append one line to the consolidated setup log, straight away. Buffering
  would be tidier, but a log that is still in memory when something goes
  wrong is a log nobody can read: the value of these lines is precisely
  that they survive whatever happens next. }
{ Hand what is known at this point to the summary that runs last, so one
  Results box can report everything: these findings and the outcome of
  every finish-page checkbox. }
procedure saveResultsForSummary(sLogDir: string; sText: string);
var
  lsLines: TArrayOfString;
  sRest, sLine: string;
  iAt, iCount: integer;
begin
  try
    sRest := sText;
    iCount := 0;
    SetArrayLength(lsLines, 0);
    while sRest <> '' do
    begin
      iAt := Pos(Chr(13), sRest);
      if iAt = 0 then
      begin
        sLine := sRest;
        sRest := '';
      end
      else
      begin
        sLine := Copy(sRest, 1, iAt - 1);
        sRest := Copy(sRest, iAt + 1, Length(sRest));
        if (sRest <> '') and (sRest[1] = Chr(10)) then
          sRest := Copy(sRest, 2, Length(sRest));
      end;
      iCount := iCount + 1;
      SetArrayLength(lsLines, iCount);
      lsLines[iCount - 1] := sLine;
    end;
    SaveStringsToFile(sLogDir + '\\EdSharp_setup_results.txt', lsLines, False);
  except
  end;
end;

// ONE LOG PER RUN (19 October 2026, help\Logging.md): this run's lines go to a file dated once per run,
// <App>-<task>-<yyyymmdd-hhmmss>.log, rather than to one <App>_setup.log that every install appended to.
var
  gsLogStamp: String;

function logStamp(): String;
begin
  if gsLogStamp = '' then gsLogStamp := GetDateTimeString('yyyymmdd-hhnnss', #0, #0);
  Result := gsLogStamp;
end;

procedure logLine(sLogDir: string; sText: string);
var
  lsLine: TArrayOfString;
begin
  try
    SetArrayLength(lsLine, 1);
    lsLine[0] := sText;
    SaveStringsToFile(sLogDir + '\EdSharp-setupSteps-' + logStamp() + '.log', lsLine, True);
  except
  end;
end;

function probeLines(sCommand: string; var lsLines: TArrayOfString): boolean;
var
  sCaptureFile, sLogDir: string;
  iResult, i: integer;
begin
  // The capture goes to the EdSharp logs folder like everything else this
  // installer writes -- nothing loose in a temporary directory. It is a
  // scratch file rather than a record, so it is deleted as soon as its
  // lines are in memory; what MATTERS from it, the command and what winget
  // answered, is appended to the consolidated log first, so a crash between
  // here and the finish page still leaves the evidence on disk.
  sLogDir := ExpandConstant('{localappdata}\EdSharp\logs');
  ForceDirectories(sLogDir);
  sCaptureFile := sLogDir + '\EdSharp_probe.tmp';
  // The probes run 64-bit like everything else here: the installer itself is
  // marked x64, so {cmd} is the 64-bit shell and winget reports the machine's
  // real 64-bit packages rather than a WOW64 view.
  result := Exec(ExpandConstant('{cmd}'), '/c ' + sCommand + ' > "' + sCaptureFile + '" 2>&1', '', SW_HIDE, ewWaitUntilTerminated, iResult);
  if result then
    result := LoadStringsFromFile(sCaptureFile, lsLines);
  logLine(sLogDir, '[probe] ' + sCommand);
  if result then
    for i := 0 to GetArrayLength(lsLines) - 1 do
      if Trim(lsLines[i]) <> '' then
        logLine(sLogDir, '[probe]   ' + lsLines[i])
  else
    logLine(sLogDir, '[probe]   the command could not be run');
  if FileExists(sCaptureFile) then
    DeleteFile(sCaptureFile);
end;

{ The exit code of a command, with its output discarded. Some questions
  are answered by success or failure rather than by what was printed. }
{ The exit code of a program run directly, with no command interpreter
  in the way. Going through cmd meant quoting a program path and an
  argument inside one string, and cmd's rule for stripping those quotes
  defeated two attempts at it -- which is why the document tools kept
  being offered as an install however often they were installed. Exec
  takes the program and its arguments separately, so there is no quoting
  rule left to get wrong. }
function probeExitCode(sExe: string; sArguments: string): integer;
var
  iResult: integer;
begin
  result := 1;
  if Exec(sExe, sArguments, '', SW_HIDE, ewWaitUntilTerminated, iResult) then
    result := iResult;
end;

{ Ollama's model list, read once. Three labels ask about it, and each
  reading costs a second or more. }
var
  gModelList: string;
  gModelListKnown: boolean;

function ollamaModelList(): string;
var
  lsLines: TArrayOfString;
  i: integer;
begin
  if gModelListKnown then
  begin
    result := gModelList;
    exit;
  end;
  gModelListKnown := True;
  gModelList := '';
  // Asked over Ollama's web interface rather than by running its command
  // line client, which starts the server in a console of its own when it
  // is not already running -- a window on screen during setup that looks
  // like a fault. This opens nothing.
  if probeLines('powershell -NoProfile -Command "try { (Invoke-RestMethod -Uri http://localhost:11434/api/tags -TimeoutSec 10).models.name -join '' '' } catch { '''' }"', lsLines) then
    for i := 0 to GetArrayLength(lsLines) - 1 do
      gModelList := gModelList + lsLines[i] + Chr(10);
  result := gModelList;
end;

function wingetInfo(sId: string; var sInstalled, sAvailable: string): boolean;
// True when winget lists the package as installed; fills the installed
// version and, when an update exists, the available version. Columns
// are located by the header line, since names can contain spaces.
var
  lsLines: TArrayOfString;
  i, iVer, iAvail, iSrc: integer;
  sLine: string;
begin
  result := false;
  sInstalled := '';
  sAvailable := '';
  iVer := 0;
  iAvail := 0;
  iSrc := 0;
  if not probeLines('winget list --id ' + sId + ' --exact --disable-interactivity', lsLines) then
    exit;
  for i := 0 to GetArrayLength(lsLines) - 1 do
  begin
    sLine := lsLines[i];
    if (iVer = 0) and (Pos('Name', sLine) > 0) and (Pos('Version', sLine) > 0) then
    begin
      iVer := Pos('Version', sLine);
      iAvail := Pos('Available', sLine);
      iSrc := Pos('Source', sLine);
      continue;
    end;
    if (iVer > 0) and (Pos(sId, sLine) > 0) then
    begin
      result := true;
      if iAvail > 0 then
      begin
        sInstalled := Trim(Copy(sLine, iVer, iAvail - iVer));
        if iSrc > iAvail then
          sAvailable := Trim(Copy(sLine, iAvail, iSrc - iAvail))
        else
          sAvailable := Trim(Copy(sLine, iAvail, 200));
      end
      else if iSrc > iVer then
        sInstalled := Trim(Copy(sLine, iVer, iSrc - iVer))
      else
        sInstalled := Trim(Copy(sLine, iVer, 200));
      exit;
    end;
  end;
end;

function exeVersion(sExe: string): string;
// The tool's own version line, for installs winget does not know about
// (an MSI put on the machine outside winget, or under another id).
var
  lsLines: TArrayOfString;
  i: integer;
begin
  result := '';
  if not probeLines(sExe + ' --version', lsLines) then
    exit;
  for i := 0 to GetArrayLength(lsLines) - 1 do
    if Trim(lsLines[i]) <> '' then
    begin
      result := Trim(lsLines[i]);
      exit;
    end;
end;

function wingetLatest(sId: string): string;
// The newest version winget offers for a package, installed or not,
// so the Install label can carry a number parallel to the Update one.
var
  lsLines: TArrayOfString;
  i: integer;
  sLine: string;
begin
  result := '';
  if not probeLines('winget show --id ' + sId + ' --exact --disable-interactivity', lsLines) then
    exit;
  for i := 0 to GetArrayLength(lsLines) - 1 do
  begin
    sLine := Trim(lsLines[i]);
    if Pos('Version:', sLine) = 1 then
    begin
      result := Trim(Copy(sLine, 9, 100));
      exit;
    end;
  end;
end;

function devToolDesc(iIndex: integer; sIdList, sExe, sTool, sInstallLabel: string): string;
// sIdList holds one or more winget ids separated by semicolons -- Node
// installed from the plain download registers as OpenJS.NodeJS while
// the LTS winget package is OpenJS.NodeJS.LTS, so both are tried. When
// no id matches but the executable answers, the label reports the
// version the tool itself gives, without update information.
var
  sInstalled, sAvailable, sId, sRest, sVersion, sFirstId: string;
  iSplit: integer;
begin
  if gDescCache[iIndex] <> '' then
  begin
    result := gDescCache[iIndex];
    exit;
  end;
  result := '';
  sFirstId := sIdList;
  if Pos(';', sFirstId) > 0 then
    sFirstId := Copy(sFirstId, 1, Pos(';', sFirstId) - 1);
  sRest := sIdList;
  while (result = '') and (sRest <> '') do
  begin
    iSplit := Pos(';', sRest);
    if iSplit > 0 then
    begin
      sId := Copy(sRest, 1, iSplit - 1);
      sRest := Copy(sRest, iSplit + 1, 500);
    end
    else
    begin
      sId := sRest;
      sRest := '';
    end;
    if wingetInfo(sId, sInstalled, sAvailable) then
    begin
      if sAvailable <> '' then
        result := 'Update ' + sTool + ' from ' + sInstalled + ' to ' + sAvailable
      else if sInstalled <> '' then
        result := 'Reinstall ' + sTool + ' ' + sInstalled;
    end;
  end;
  if result = '' then
  begin
    sVersion := exeVersion(sExe);
    if sVersion <> '' then
      result := 'Reinstall ' + sTool + ' ' + sVersion
    else
    begin
      // All three labels start with the action the checkbox performs and
      // carry version numbers in parallel: "Install <tool> <latest>",
      // "Update <tool> from <old> to <new>", and "Reinstall <tool>
      // <version>". When winget cannot say which
      // version is current (offline), the plain label still works.
      sVersion := wingetLatest(sFirstId);
      if sVersion <> '' then
        result := 'Install ' + sTool + ' ' + sVersion
      else
        result := sInstallLabel;
    end;
  end;
  gDescCache[iIndex] := result;
end;

{ Which of the three things a box would do: 0 install, 1 update, 2
  reinstall. Computed from the same probes the labels use, cached so
  winget is asked once, and consulted by the Check functions that decide
  which of a tool's three entries is shown. }
var
  gStateCache: array[0..4] of integer;
  gStateKnown: array[0..4] of boolean;

function devToolState(iIndex: integer; sIdList, sExe: string): integer;
var
  sInstalled, sAvailable, sId, sRest: string;
  iSplit: integer;
begin
  if gStateKnown[iIndex] then
  begin
    result := gStateCache[iIndex];
    exit;
  end;
  result := 0;
  sRest := sIdList;
  while sRest <> '' do
  begin
    iSplit := Pos(';', sRest);
    if iSplit > 0 then
    begin
      sId := Copy(sRest, 1, iSplit - 1);
      sRest := Copy(sRest, iSplit + 1, 500);
    end
    else
    begin
      sId := sRest;
      sRest := '';
    end;
    if wingetInfo(sId, sInstalled, sAvailable) then
    begin
      if sAvailable <> '' then result := 1
      else result := 2;
      break;
    end;
  end;
  // Installed outside winget's knowledge still counts as installed: the
  // person should be offered a reinstall, not a second copy.
  if (result = 0) and (exeVersion(sExe) <> '') then result := 2;
  gStateCache[iIndex] := result;
  gStateKnown[iIndex] := True;
end;

{ A real Python to ask questions of. The name alone is unreliable: it may
  be the Microsoft Store stub, and a computer often carries more than one
  Python -- this developer's has 3.14 in C:\Python314 and 3.13 under the
  profile. The common locations are tried newest first, and the plain name
  last. }
{ The same search, returning the bare path for Exec, which needs the
  program and its arguments apart rather than one quoted string. }
function pythonPathForProbe(): string;
var
  lsCandidates: TArrayOfString;
  i: integer;
begin
  SetArrayLength(lsCandidates, 6);
  lsCandidates[0] := 'C:\Python314\python.exe';
  lsCandidates[1] := 'C:\Python313\python.exe';
  lsCandidates[2] := ExpandConstant('{commonpf}\Python314\python.exe');
  lsCandidates[3] := ExpandConstant('{commonpf}\Python313\python.exe');
  lsCandidates[4] := ExpandConstant('{localappdata}\Programs\Python\Python314\python.exe');
  lsCandidates[5] := ExpandConstant('{localappdata}\Programs\Python\Python313\python.exe');
  for i := 0 to GetArrayLength(lsCandidates) - 1 do
    if FileExists(lsCandidates[i]) then
    begin
      result := lsCandidates[i];
      exit;
    end;
  result := 'python.exe';
end;

function pythonExeForProbe(): string;
var
  lsCandidates: TArrayOfString;
  i: integer;
begin
  SetArrayLength(lsCandidates, 6);
  lsCandidates[0] := 'C:\Python314\python.exe';
  lsCandidates[1] := 'C:\Python313\python.exe';
  lsCandidates[2] := ExpandConstant('{commonpf}\Python314\python.exe');
  lsCandidates[3] := ExpandConstant('{commonpf}\Python313\python.exe');
  lsCandidates[4] := ExpandConstant('{localappdata}\Programs\Python\Python314\python.exe');
  lsCandidates[5] := ExpandConstant('{localappdata}\Programs\Python\Python313\python.exe');
  for i := 0 to GetArrayLength(lsCandidates) - 1 do
    if FileExists(lsCandidates[i]) then
    begin
      result := '"' + lsCandidates[i] + '"';
      exit;
    end;
  result := 'python';
end;

function gitNeedsInstall(): boolean;
begin
  result := devToolState(0, 'Git.Git', 'git') = 0;
end;

function gitNeedsUpdate(): boolean;
begin
  result := devToolState(0, 'Git.Git', 'git') = 1;
end;

function gitIsCurrent(): boolean;
begin
  result := devToolState(0, 'Git.Git', 'git') = 2;
end;

function nodeNeedsInstall(): boolean;
begin
  result := devToolState(1, 'OpenJS.NodeJS.LTS;OpenJS.NodeJS', 'node') = 0;
end;

function nodeNeedsUpdate(): boolean;
begin
  result := devToolState(1, 'OpenJS.NodeJS.LTS;OpenJS.NodeJS', 'node') = 1;
end;

function nodeIsCurrent(): boolean;
begin
  result := devToolState(1, 'OpenJS.NodeJS.LTS;OpenJS.NodeJS', 'node') = 2;
end;

function pythonNeedsInstall(): boolean;
begin
  result := devToolState(2, 'Python.Python.3.14;Python.Python.3.13;Python.Python.3.12', 'python') = 0;
end;

function pythonNeedsUpdate(): boolean;
begin
  result := devToolState(2, 'Python.Python.3.14;Python.Python.3.13;Python.Python.3.12', 'python') = 1;
end;

function pythonIsCurrent(): boolean;
begin
  result := devToolState(2, 'Python.Python.3.14;Python.Python.3.13;Python.Python.3.12', 'python') = 2;
end;

function ollamaNeedsInstall(): boolean;
begin
  result := devToolState(3, 'Ollama.Ollama', 'ollama') = 0;
end;

function ollamaNeedsUpdate(): boolean;
begin
  result := devToolState(3, 'Ollama.Ollama', 'ollama') = 1;
end;

function ollamaIsCurrent(): boolean;
begin
  result := devToolState(3, 'Ollama.Ollama', 'ollama') = 2;
end;

{ The document tools are Python packages rather than winget packages, so
  they are either there or not; pip keeps them current when asked. }
function docToolsPresent(): boolean;
begin
  if gStateKnown[4] then
  begin
    result := (gStateCache[4] = 2);
    exit;
  end;
  // By exit code, not by output: a successful import prints nothing, and
  // an empty capture file made the old test decide the package was
  // missing -- which is why these tools kept being offered as an install
  // however often they were installed.
  result := probeExitCode(pythonPathForProbe(), '-c "import pymupdf4llm"') = 0;
  if result then gStateCache[4] := 2 else gStateCache[4] := 0;
  gStateKnown[4] := True;
end;

function docToolsNeedInstall(): boolean;
begin
  result := not docToolsPresent();
end;

function docToolsAreCurrent(): boolean;
begin
  result := docToolsPresent();
end;

function descDocTools(sParam: string): string;
begin
  if docToolsPresent() then
    result := 'Reinstall document tools (PDF conversion and thesaurus)'
  else
    result := 'Install document tools (PDF conversion and thesaurus, about 55 MB, needs Python)';
end;

function descGitHub(sParam: string): string;
begin
  result := devToolDesc(0, 'Git.Git', 'git', 'Git', 'Install Git and GitHub CLI (version control)');
end;

function descNode(sParam: string): string;
begin
  result := devToolDesc(1, 'OpenJS.NodeJS.LTS;OpenJS.NodeJS', 'node', 'Node.js', 'Install Node.js LTS (runs tools such as Mermaid export)');
end;

function descPython(sParam: string): string;
begin
  result := devToolDesc(2, 'Python.Python.3.14;Python.Python.3.13;Python.Python.3.12', 'python', 'Python', 'Install Python (runs the compiler and helper scripts)');
end;

{ The translation model is an Ollama model rather than a winget package,
  so its label says what it costs and whether it is already there. }
{ The two extra models are Ollama models rather than winget packages, so
  "installed" means their name appears in Ollama's own list. Without
  these, both were offered as an install however often they were
  installed -- the same fault the document tools had. }
function translateModelIsCurrent(): boolean;
begin
  result := Pos('qwen2.5:7b', ollamaModelList()) > 0;
end;

function translateModelNeedsInstall(): boolean;
begin
  result := not translateModelIsCurrent();
end;

function codeModelIsCurrent(): boolean;
begin
  result := Pos('qwen2.5-coder', ollamaModelList()) > 0;
end;

function codeModelNeedsInstall(): boolean;
begin
  result := not codeModelIsCurrent();
end;

function descTranslateModel(sParam: string): string;
begin
  // Name the model. "A stronger model" tells nobody what they are getting
  // or what to look for in Ollama afterwards.
  if Pos('qwen2.5:7b', ollamaModelList()) > 0 then
    result := 'Reinstall qwen2.5:7b (translates text)'
  else
    result := 'Install qwen2.5:7b (translates text, about 4.7 GB, needs Ollama)';
end;

{ The coding model, like the translation one, is an Ollama model rather
  than a winget package. }
function descCodeModel(sParam: string): string;
begin
  if Pos('qwen2.5-coder', ollamaModelList()) > 0 then
    result := 'Reinstall qwen2.5-coder:7b (answers questions about code)'
  else
    result := 'Install qwen2.5-coder:7b (answers questions about code, about 4.7 GB, needs Ollama)';
end;

function descOllama(sParam: string): string;
var
  sUserCopy: string;
begin
  // Ollama installs per user; when it is absent from PATH, its own exe
  // in the profile still answers for a version.
  sUserCopy := ExpandConstant('{localappdata}\Programs\Ollama\ollama.exe');
  if FileExists(sUserCopy) then
    result := devToolDesc(3, 'Ollama.Ollama', '"' + sUserCopy + '"', 'Ollama', 'Install Ollama and llama3.2 (chat with AI, about 2 GB)')
  else
    result := devToolDesc(3, 'Ollama.Ollama', 'ollama', 'Ollama', 'Install Ollama and llama3.2 (chat with AI, about 2 GB)');
end;

function ngenExe(sParam: string): string;
begin
  // ngen ships with the 64-bit .NET Framework runtime; on an ARM64 system the
  // Framework64 path is the ARM64 framework.  isAdminNgen guards a missing
  // file and a non-elevated install.
  result := ExpandConstant('{win}\Microsoft.NET\Framework64\v4.0.30319\ngen.exe');
end;

function isAdminNgen(): boolean;
begin
  result := IsAdminInstallMode and FileExists(ExpandConstant('{code:ngenExe}'));
end;

function needPandoc(): boolean;
var
  iResult: Integer;
begin
  // Pandoc is a SHARED component: it lives machine-wide, in its own folder,
  // and EdSharp finds it on the PATH. The box is offered only when no
  // pandoc answers anywhere -- not on the PATH, and not in the places an
  // installer puts it. A beta tester who already had Pandoc through
  // Chocolatey was given a second copy inside EdSharp's folder because
  // this used to look only there; that is what the PATH probe ends.
  result := True;
  if FileExists(ExpandConstant('{pf}\Pandoc\pandoc.exe')) then result := False;
  if FileExists(ExpandConstant('{localappdata}\Pandoc\pandoc.exe')) then result := False;
  if FileExists(ExpandConstant('{commonappdata}\chocolatey\bin\pandoc.exe')) then result := False;
  if result then
    if Exec(ExpandConstant('{cmd}'), '/c where pandoc >nul 2>&1', '', SW_HIDE, ewWaitUntilTerminated, iResult) then
      if iResult = 0 then result := False;
end;

{ ---------------------------------------------------------------------------
  Whether JAWS is here at all, checked the HomerView way: the machine-wide
  program folder first, because an elevated installer resolves the user
  application data constant to the ELEVATING account, whose profile may hold
  no JAWS settings even when JAWS is in daily use.  A tester once lost an
  evening to exactly that.
  --------------------------------------------------------------------------- }
function haveJaws(): boolean;
var
  sPath: string;
  findRec: TFindRec;
begin
  result := False;
  if DirExists(ExpandConstant('{commonpf}\Freedom Scientific\JAWS'))
     or DirExists(ExpandConstant('{commonpf32}\Freedom Scientific\JAWS')) then
  begin
    result := True;
    Exit;
  end;
  sPath := ExpandConstant('{userappdata}\Freedom Scientific\JAWS');
  if not DirExists(sPath) then
    Exit;
  if FindFirst(sPath + '\*', findRec) then
  begin
    try
      repeat
        if (findRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
          if (findRec.Name <> '.') and (findRec.Name <> '..') then
            if DirExists(sPath + '\' + findRec.Name + '\Settings') then
            begin
              result := True;
              Exit;
            end;
      until not FindNext(findRec);
    finally
      FindClose(findRec);
    end;
  end;
end;

// Both conditions in one identifier, because a Check clause names one of our
// functions rather than taking an expression.
//  NOT IN A /DEFAULT RUN (4 December 2026): there the finish page's own JAWS box runs, as Enter would run it
//  (homerFinishRuns), so this twin steps aside rather than install the scripts twice.
function jawsAndSilent(): boolean;
begin
  result := haveJaws and WizardSilent and not homerDefaults();
end;

{ The JAWS outcome, read from the result file the script writes -- because
  the script runs as the ORIGINAL user while this installer is elevated, so
  neither can see the other's profile; probing folders from here reports the
  wrong account's state. First line is the exit code; second is the user's
  log folder, where the setup log is placed too. Returns the exit code, or
  -1 when the file is absent, which means the step never ran. }
function jawsResult(var sLogFolder: string): integer;
var
  lResult: TArrayOfString;
  sFile: string;
begin
  result := -1;
  sLogFolder := '';
  // The logs folder first, where the file now belongs; then the shared
  // public folder used when the installer and the script run as different
  // accounts; then the loose C:\temp path older versions used, which is
  // deleted once read so nothing is left lying about.
  sFile := ExpandConstant('{localappdata}\EdSharp\logs\EdSharp_jaws.result');
  if not FileExists(sFile) then
    sFile := ExpandConstant('{commonappdata}\EdSharp\logs\EdSharp_jaws.result');
  if not FileExists(sFile) then
    sFile := 'C:\temp\EdSharp_jaws.result';
  if LoadStringsFromFile(sFile, lResult) then
  begin
    if GetArrayLength(lResult) > 0 then
      result := StrToIntDef(Trim(lResult[0]), 1);
    if GetArrayLength(lResult) > 1 then
      sLogFolder := Trim(lResult[1]);
  end;
  if FileExists('C:\temp\EdSharp_jaws.result') then
    DeleteFile('C:\temp\EdSharp_jaws.result');
end;

function nvdaIsRunning(): boolean;
var
  iResult: integer;
begin
  result := False;
  if Exec(ExpandConstant('{cmd}'),
          '/c tasklist /fi "imagename eq nvda.exe" | find /i "nvda.exe"',
          '', SW_HIDE, ewWaitUntilTerminated, iResult) then
    result := (iResult = 0);
end;

{ THE NVDA ADD-ON IS INSTALLED WITHOUT STARTING NVDA (29 September 2026).
  installJawsScripts.cmd -bNvda unpacks it into NVDA's addons folder under
  its own name, where NVDA loads it at its next start -- the same place NVDA's
  own installer leaves it -- so no second screen reader starts talking over
  JAWS. Its setup log names every step. }
function addonIsInstalled(): boolean;
var
  sAddons: string;
begin
  // NVDA copies an add-on in as <name>.pendingInstall until it restarts, so
  // both spellings count as installed.
  sAddons := ExpandConstant('{userappdata}\nvda\addons\');
  result := DirExists(sAddons + 'EdSharp')
         or DirExists(sAddons + 'EdSharp.pendingInstall');
end;

{ ---------------------------------------------------------------------------
  WHAT THE INSTALLER ACTUALLY DID -- one message box at the very end, read
  properly by a screen reader, following the HomerView model.  Every line is
  an OBSERVED FACT, not a checkbox that was marked: a marked box says what was
  ASKED FOR; the folder on disk says what HAPPENED, and those differ often
  enough to matter -- most of all for the NVDA add-on, which silently does
  nothing when NVDA is not running.  No console window anywhere waits on a
  key press; everything worth reading is here or in the logs.

  The Inno Setup log itself is copied into the EdSharp logs folder under the
  user's local application data, beside installPandoc's logs, so every record
  of the installation lives in one place.
  --------------------------------------------------------------------------- }
var
  gbInstalled: boolean;

{ Inno's own record goes to this run's EdSharp-setup-<stamp>.log under a dated
  banner, beside the pandoc and JAWS sections the scripts already appended --
  one file to read, one file to send. }
procedure appendSetupLog(sFolder: string);
var
  lBanner, lSetupLines: TArrayOfString;
  sSnapshot: string;
begin
  // Inno still holds its log open for WRITING while this runs, and the
  // line-reading function is refused a file someone is writing. The raw
  // file copy shares happily with the writer -- the earlier version proved
  // that on this very file -- so the log is snapshotted first and the
  // snapshot is read. The last line or two of the session are not in it,
  // which is the price of reading a log before it closes.
  sSnapshot := ExpandConstant('{tmp}\innoLogSnapshot.txt');
  if not CopyFile(ExpandConstant('{log}'), sSnapshot, False) then
    Exit;
  if not LoadStringsFromFile(sSnapshot, lSetupLines) then
    Exit;
  SetArrayLength(lBanner, 2);
  lBanner[0] := '';
  lBanner[1] := '==== EdSharp installer (Inno Setup)  ' + GetDateTimeString('yyyy/mm/dd hh:nn:ss', '-', ':') + ' ====';
  SaveStringsToFile(AddBackslash(sFolder) + 'EdSharp-setup-' + logStamp() + '.log', lBanner, True);
  SaveStringsToFile(AddBackslash(sFolder) + 'EdSharp-setup-' + logStamp() + '.log', lSetupLines, True);
end;

{ THE RESULTS BOX REPORTS WHAT WAS MARKED (29 September 2026), as every
  Homer installer's does: where EdSharp is and where the logs are, then one
  line for each box marked on the finish page, and nothing else. The captions
  are written down when Finish is pressed -- before any of those steps run --
  for summarizeSetup, which reports only on them. }
var
  gsTicked: string;

{ The JAWS scripts' and NVDA add-on's boxes are the kit's (10 October 2026): see the include above. }


function NextButtonClick(iCurPageID: Integer): Boolean;
var
  i: Integer;
  lsLines: TArrayOfString;
begin
  Result := True;
  if iCurPageID <> wpFinished then Exit;
  gsTicked := '';
  SetArrayLength(lsLines, 0);
  for i := 0 to WizardForm.RunList.Items.Count - 1 do
    if WizardForm.RunList.Checked[i] then
    begin
      gsTicked := gsTicked + WizardForm.RunList.ItemCaption[i] + #10;
      SetArrayLength(lsLines, GetArrayLength(lsLines) + 1);
      lsLines[GetArrayLength(lsLines) - 1] := WizardForm.RunList.ItemCaption[i];
    end;
  ForceDirectories(ExpandConstant('{localappdata}\EdSharp\logs'));
  SaveStringsToFile(ExpandConstant('{localappdata}\EdSharp\logs\EdSharp_ticked.txt'), lsLines, False);
end;

function wasTicked(sWord: string): Boolean;
begin
  Result := Pos(Lowercase(sWord), Lowercase(gsTicked)) > 0;
end;

{ The single Results box: always shown, always last. Inno reaches ssDone
  after the finish page's entries have run, which is the only moment at
  which the disposition of every checkbox is actually known. The script
  is hidden and shows one message box; setup does not wait for it, so
  closing the box is the last thing that happens. }
procedure showResultsSummary();
var
  iResult: integer;
  sFlag: string;
  oWait: TExecWait;
begin
  sFlag := ExpandConstant('{localappdata}\EdSharp\logs\EdSharp_launch.flag');
  //  When the Launch box was marked, setup waits for the Results box to be
  //  closed and then starts EdSharp as the ordinary user; otherwise the box
  //  is shown without waiting, as before.
  try
    if FileExists(sFlag) then
    begin
      Exec(ExpandConstant('{cmd}'), '/c ""' + ExpandConstant('{app}\summarizeSetup.cmd') + '""', ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, iResult);
      DeleteFile(sFlag);
      ExecAsOriginalUser(ExpandConstant('{app}\EdSharp.exe'), '', ExpandConstant('{app}'), SW_SHOW, ewNoWait, iResult);
    end
    else
    begin
      { WAITING FOR THE BOX IN A SILENT RUN (4 December 2026): the Homer Suite installer runs this setup with /silent /default
        /nolaunch and starts the app itself, as the person, once this setup ends -- so a silent run waits for its Results
        box to be closed, or the app would start under the box. With screens, setup still does not wait. }
      if WizardSilent then oWait := ewWaitUntilTerminated else oWait := ewNoWait;
      Exec(ExpandConstant('{cmd}'), '/c ""' + ExpandConstant('{app}\summarizeSetup.cmd') + '""', ExpandConstant('{app}'), SW_HIDE, oWait, iResult);
    end;
  except
  end;
end;

{ Ask every question the finish page will ask, while the progress bar is
  still on screen and can say what is happening. Each winget or ollama
  query takes a second or two, and there are nine of them; asked when the
  finish page is being built, they add up to a silent wait with nothing
  to read. Asked here, the answers are cached, the page appears at once,
  and no extra screen is added -- the existing status line does the
  talking. }
procedure warmComponentProbes();
var
  sInstalled, sAvailable: string;
begin
  try
    WizardForm.StatusLabel.Caption := 'Checking which components are installed ...';
    WizardForm.ProgressGauge.Style := npbstMarquee;
    WizardForm.Refresh();
    homerSay('Checking which components are installed', True);

    // IN LOWERCASE ALPHABETICAL ORDER (22 November 2026, Jamal's ruling), a leading "the" set aside, the screen
    // readers among the rest: how far the names have got through the alphabet says how far the checking has got.
    // The kit's homerProbeAll, called after this, finds nothing left to ask and says nothing.
    WizardForm.StatusLabel.Caption := 'Checking the AI models ...';
    homerSay('Checking the AI models', False);
    ollamaModelList();
    WizardForm.StatusLabel.Caption := 'Checking the document tools ...';
    homerSay('Checking the document tools', False);
    docToolsPresent();
    WizardForm.StatusLabel.Caption := 'Checking Git ...';
    homerSay('Checking Git', False);
    devToolState(0, 'Git.Git', 'git');
    WizardForm.StatusLabel.Caption := 'Checking the JAWS scripts ...';
    WizardForm.Refresh();
    homerReaderState('jaws');
    WizardForm.StatusLabel.Caption := 'Checking Node.js ...';
    homerSay('Checking Node.js', False);
    devToolState(1, 'OpenJS.NodeJS.LTS;OpenJS.NodeJS', 'node');
    WizardForm.StatusLabel.Caption := 'Checking the NVDA add-on ...';
    WizardForm.Refresh();
    homerReaderState('nvda');
    WizardForm.StatusLabel.Caption := 'Checking Ollama ...';
    homerSay('Checking Ollama', False);
    devToolState(3, 'Ollama.Ollama', 'ollama');
    WizardForm.StatusLabel.Caption := 'Checking Python ...';
    homerSay('Checking Python', False);
    devToolState(2, 'Python.Python.3.14;Python.Python.3.13;Python.Python.3.12', 'python');
    // The labels themselves, so the page has nothing left to compute.
    descGitHub(''); descNode(''); descPython(''); descOllama('');
    descDocTools(''); descTranslateModel(''); descCodeModel('');

    WizardForm.ProgressGauge.Style := npbstNormal;
    WizardForm.StatusLabel.Caption := '';
  except
  end;
end;

procedure CurStepChanged(iCurStep: TSetupStep);
begin
  // DeinitializeSetup runs whenever Setup exits, INCLUDING WHEN THE USER
  // CANCELS.  Announcing success to somebody who has just backed out would be
  // a plain lie, so the summary is shown only if the files were copied.
  if iCurStep = ssPostInstall then
  begin
    gbInstalled := True;
    warmComponentProbes();
    //  THE SCREEN READERS TOO (22 November 2026): warmComponentProbes asks EdSharp's own components; the kit's
    //  homerProbeAll asks the JAWS and NVDA state, so every box's verb is known before the finish page appears.
    homerProbeAll(True);
  end;
end;

function InitializeSetup(): Boolean;
{ /DEFAULT IS ENTER ON EVERY SCREEN (kit 1.377.0, 4 December 2026): setup /default starts itself again silently
   (homerStartForDefaults), and that run takes every default box, shows the Results box and then starts the program,
   as the Homer Suite installer's /silent /default does for each app. }
begin
  Result := True;
  if homerStartForDefaults() then Result := False;
end;

procedure DeinitializeSetup();
var
  iJaws: integer;
  sBreak, sJawsLogDir, sLogDir, sMessage: string;
begin
  // Nothing to report if nothing was installed, and nobody to read it in a
  // silent installation, where a message box would wait forever for a click
  // that a script cannot give.
  //  A SILENT /DEFAULT RUN SHOWS ITS RESULTS (4 December 2026, kit 1.377.0): homerResultsShown is true with screens,
  //  and in a /silent /default run, which a person is watching; the launch that follows the box comes with it.
  if (not gbInstalled) or not homerResultsShown() then
    Exit;

  sBreak := Chr(13) + Chr(10);
  sLogDir := ExpandConstant('{localappdata}\EdSharp\logs');
  ForceDirectories(sLogDir);
  // Inno's record is APPENDED to the consolidated log, not copied over it:
  // the pandoc and JAWS sections are already inside, each under its banner.
  // The JAWS script runs as the original user, whose log folder this
  // elevated installer cannot resolve -- the result file names it, so the
  // record is appended there too, and that is the file the box names.
  iJaws := jawsResult(sJawsLogDir);
  appendSetupLog(sLogDir);
  if (sJawsLogDir <> '') and DirExists(sJawsLogDir) then
  begin
    if CompareText(sJawsLogDir, sLogDir) <> 0 then
      appendSetupLog(sJawsLogDir);
    sLogDir := sJawsLogDir;
  end;

  // Where it is, then one line for each marked screen reader box; the other
  // marked boxes are reported by summarizeSetup, which runs after them.
  sMessage := 'EdSharp {#MyAppVersion} is installed in ' + ExpandConstant('{app}') + '.' + sBreak + sBreak;

  if wasTicked('JAWS') then
  begin
    if iJaws = 0 then
      sMessage := sMessage + '  JAWS scripts: installed and compiled.' + sBreak
    else if iJaws = 2 then
      sMessage := sMessage + '  JAWS scripts: NOT installed -- they did not compile, so nothing was left behind. The log has the compiler''s words.' + sBreak
    else if iJaws > 0 then
      sMessage := sMessage + '  JAWS scripts: FAILED. The log says why.' + sBreak
    else
      sMessage := sMessage + '  JAWS scripts: NOT installed (the step did not run).' + sBreak;
  end;

  if wasTicked('NVDA') then
  begin
    if not addonIsInstalled() then
      sMessage := sMessage + '  NVDA add-on: NOT installed. The log says why.' + sBreak
    else if nvdaIsRunning() then
      sMessage := sMessage + '  NVDA add-on: installed. Restart NVDA to use it.' + sBreak
    else
      sMessage := sMessage + '  NVDA add-on: installed. NVDA loads it when it next starts.' + sBreak;
  end;

saveResultsForSummary(sLogDir, sMessage);
  // ... and the summary itself, which reads that file, reports every
  // optional install, and shows the one Results box. This is the last
  // thing setup does, so by now the finish page's entries have all run
  // and their outcome is a fact rather than a guess.
  showResultsSummary();
end;
