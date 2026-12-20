# EdSharp History



## 20 December 2026 -- a search says No match

- **Every forward and reverse find says "No match" when nothing is found,** as every Homer program does, in place of "Not found!": Forward Find, Reverse Find, the regular expression finds, Search for Topic, and F3 and Shift+F3 after them.
- **The jump in EdSharp's lists and record windows no longer goes round.** Control+J and F3 look below the cursor and Shift+F3 above it, and a new jump starts below the cursor rather than at the top. Finding nothing leaves the cursor where it was and says "No match".


## 19 December 2026 -- separators said by name

- **Moving onto a unit separator or a record separator says its name,** as moving onto a form feed says FormFeed. DbDo and the other Homer apps put the unit separator between values and a form feed between records when a copy keeps values with several lines whole, so such a copy pasted here has one record to a section, Control+PageDown moves from record to record, and the invisible separator between values is no longer silent.

## 13 December 2026 -- Markdown is the native format

- **A new Write menu, Alt+W, types Markdown for you.** Bold Text is Control+B and Italic Text is Control+I. Heading Level 1 to 6 is Control+1 to Control+6, and pressing the same key again makes a plain paragraph. Bulleted List is Control+Dash and Numbered List is Control+Period. Insert Link is Control+K, Insert Image Control+Shift+I and Internal Link Control+Shift+K. Make Endnote is Alt+Shift+M and Cite Source Alt+Shift+C. Each command says what it did.
- **Quote Lines, Unquote Lines and Table of Contents moved to the Write menu.** In Markdown, Control+Q makes the relaxed block quote, a greater-than sign before each paragraph. Table of Contents, Control+Shift+T, renamed from Text Contents, lists the headings as links and refreshes itself; a document without headings gets the older contents of its sections.
- **New files are saved as Markdown.** Save As offers .md first, unless the text is plainly a web page, JSON or another format. If you never changed it, the old rich text default is removed from your settings once; set ExtensionDefault in Edit Settings to keep another.
- **Internal Link lists each heading with its level in parentheses,** such as "Fiction (heading 2)", the line pattern every Homer list now follows.
- **Pandoc and GitHub Markdown both.** Everything the Write menu types reads the same in both. Internal Link and Table of Contents name headings as Pandoc does, matching every file EdSharp converts; set MarkdownFlavor to GitHub for a README read on GitHub. Cite Source says when GitHub will show a citation as typed.
- **Copy Rich Text copies Markdown as formatted text,** with real headings, bold and links, for pasting into an email.
- **Preview and export find pictures and citations.** Relative image paths work, and cited sources get a reference list.
- **Keys moved:** Save Bookmark is Alt+Shift+B; Next Indent and Previous Indent are Control+RightBracket and Control+LeftBracket; Format Code has no key but stays on its menus.
- **Retired:** the rich text formatting commands Justify Text, Set Style, Set Baseline, Set Selection Font, the next and previous alignment, style, baseline and font commands, and Say Styles. EdSharp still opens and saves .rtf files with their formatting.

## 12 December 2026, afternoon -- encodings kept, and picking settings

- **A file is saved in the encoding it was opened with,** byte order mark or not, unless YieldEncoding says otherwise. A file with a byte order mark used to be saved in whatever encoding YieldEncoding named instead.
- **YieldEncoding=utf8b and YieldEncoding=utf8n choose how files are saved:** UTF-8 with a byte order mark, or without one. Each file is still read by its own bytes, so a Western European file no longer loses its accented letters when one of these is set. utf16 and utf16be work the same way. A code page, such as ansi or 1252, still decides both reading and saving.
- **utf8n no longer changes line breaks.** It used to turn them into line feeds; now line breaks always follow the file.
- **EdSharp detects encodings again.** The free Ude library, which names a file's encoding from its bytes, had stopped being built in, so every file that was not UTF-8 was taken to be Western European. The build now fetches it, so a Cyrillic, Greek or Japanese file without a byte order mark opens correctly and is saved as it came in.
- **UTF-16 without a byte order mark opens correctly,** recognized by its zero bytes, rather than as UTF-8 with a gap between every letter.
- **Control+F2 picks a value in Edit Settings.** In YieldEncoding, ExtensionDefault, Mailer, SpellChecker, Thesaurus and the yes-or-no settings, Control+F2, F4 or Alt+DownArrow opens a list of the choices, each with what it means. Needs HomerDev 1.456.0.
- **Transform Files reads and saves each file the same way,** and Status, Alt+Z twice, says the encoding a save will write when it differs from the one the file was opened with.

## 12 December 2026, morning -- antonyms and anagrams

- **Look Up Synonyms adds antonyms.** After the synonyms come the words of opposite meaning, each read as "opposite of" the word with its sense, the antonyms Jamal's TermIt once got from Microsoft Word.
- **Find Anagrams is new,** on the Misc menu and the Context Menu (Shift+F10). It lists every word spelled with exactly the letters of the word at the cursor, or of letters you type, from the same free WordNet word list, and inserts or copies the one you pick. It replaces TermIt's anagram finder, which needed Word.

## 12 December 2026 -- Office files from templates

- **New from Template, on the File menu, starts a Word document, PowerPoint presentation or Excel workbook.** Pick Document, Presentation or Workbook, choose where to save, and a Markdown file opens that already shows what that format can hold. Press Control+Shift+X, and Export Format opens on the right format, so Enter makes the Office file. Your own templates go in %LOCALAPPDATA%\EdSharp\templates\office, which the Folder button opens. It has no key yet.
- **Export Format offers Word, PowerPoint, Excel and the other formats the Homer kit makes.** Since 19 October, when entries the kit serves left the settings, a Markdown file reached docx, pptx and xlsx only through Other.
- **A Markdown workbook keeps every table and its numbers.** Through the kit, each table becomes its own sheet named by the heading above it, plain numbers are numbers, and formulas work when the file says `formulas: yes`.
- **Markdown is .md only.** The .mdx conversions are retired: the kit makes inix tables in any .md file. Needs HomerDev 1.453.0.

## 11 December 2026, afternoon -- Shift+F1 in menus

- **Shift+F1 on a menu item says its description.** Open any menu, or the Context Menu with Shift+F10, arrow to a command, and press Shift+F1: you hear what it does in full, the summary and then the longer description where there is one, as the Alternate Menu shows them. On a submenu it says how many items it holds. It works through the menu's own keyboard events, a supported part of Windows Forms, with nothing reaching below it.

## 10 December 2026, night -- Shift+F1 on an item of a list

- **Walk 9, the Conclusion, now shows the help keys instead of only naming them.** With the Key Describer on, F1, Alt+Shift+F1, Control+Shift+F1, Alt+F1, Shift+F1, Control+Slash, Alt+F12 and Shift+F10 each say what they do without doing it; the commands with no key are on the Help menu and in Alt+F10.
- **Shift+F1 says what the item you are on is,** in EdSharp's pick lists. In Recent Files, List Favorites, Go to Folder and Go to Special Folder, a file's size or a folder's contents, and when it changed. In Export and Import, what a format makes and the tools tried in order; in Pick Compiler, the command it runs; in the Windows Context Menu, what an action does; and in the Send To Menu, where it sends the file. EdSharp needs HomerDev 1.441.0 to build.

## 7 December 2026, morning -- The version answer at start

- **The version answer at start is "F11 to elevate" or "Latest version".** A few seconds after the window opens, it says "F11 to elevate" when a newer release is on the web, and "Latest version" when this one is the newest; offline, nothing.

## 7 December 2026 -- Back and forward through windows, and Run at Cursor everywhere

- **Alt+LeftArrow and Alt+RightArrow go back and forward through the windows you visited**, as in a web browser and in DbDo and FileDir. Go Back and Go Forward are on the File menu, beside Next Window.
- **Next Chunk and Previous Chunk are retired.** They were never used. The chunk at the cursor stays: Select Chunk, Say Chunk, Find at Cursor and Run at Cursor still use it.
- **Run at Cursor is the suite's.** Shift+F5 works as before here, and now also in a text box of any dialog in any Homer program.
- **EdSharp says when a newer version is out.** At start it checks the web without a sound; when a newer release is there, it says "Press F11 to elevate version."

## 4 December 2026, late morning -- One UAC question for the whole suite

- **Installed by the Homer Suite installer, EdSharp's setup no longer asks UAC itself.** The suite answers UAC once and runs each app's setup as administrator. EdSharp's setup then waits for you to close its Results box, and the suite starts EdSharp as you.
- Needs HomerDev 1.378.0.

## 4 December 2026 -- /default installs the optional tools too

- **`setup /default` now takes every default, as Enter on every screen does:** the optional tools and models marked on the finish page are installed or updated, the Results box is shown, and EdSharp starts when you close it. Until now a silent install skipped every optional component, so the Homer Suite installer installed EdSharp alone, with none of its tools.
- **Installed by the Homer Suite installer, it shows its Results box and then starts,** as pressing Enter on every screen would. The suite runs each app's setup with `/silent /default`, and a run like that now shows the box, since a person is watching it. Only `/verysilent` still keeps the box to the setup log.
- Needs HomerDev 1.377.0.

## 3 December 2026, night -- Shift+F10 offers every command without a key

- **Shift+F10, or the Applications key, opens the Homer Context Menu:** every command that has no key, each with a letter to press, such as P for Print. The rest are grouped as on the menu bar (Format, Help), each group under its usual letter. Pause on an item to hear its description. DbDo and FileDir do the same.
- **Windows Context Menu is what Shift+F10 used to open:** the actions Windows offers for the current file, with Open With. It is Shift+F10 then W, and on the Help menu.
- Needs HomerDev 1.376.0.

## 3 December 2026, later -- A quieter build log

- **The build no longer warns about two libraries that need nothing.** nvdaControllerClient.dll and sqlean.dll are Windows libraries, not .NET ones, so they need no binding redirect; the log says so plainly instead of logging a warning each build. It also counts the redirects it actually wrote, not another list.

## 3 December 2026 -- Menus that say what they do

- **Pause on a menu item and EdSharp says its description,** after your screen reader reads the item: the same words the status bar, Control+F1 and the Alternate Menu give. Arrowing on without a pause keeps it quiet, and choosing the item or closing the menu stops it. DbDo and FileDir do the same.
- **Your screen reader hears each item's real access letter.** Each menu item used to give the reader a name of its own, caption and key together, which hid the letter, so JAWS said the item's first letter instead. The key is still read after the name.
- **About and Edit Settings lose their three dots,** since they only show a window; by Microsoft's rule, dots mean the command will ask you something first.
- **Every command's name has at least two words,** so it says what it does: Align Lines, Cascade Windows, Compile Code, Convert to PyBrace, Convert to PyDent, Indent Lines, Justify Text, Look Up Synonyms (once Thesaurus), Mail File, Outdent Lines, Quote Lines, Reselect Text, Run File, Say Topic, Set Baseline, Set Style, Unquote Lines and Unwrap Lines. The keys are unchanged, and the old names still find them in the Alternate Menu.
- **This needs HomerDev 1.369.0.**

## 2 December 2026 -- Waits spoken at the Homer pace

- **Chat with AI and translation say the time so far at the same pace as every Homer app:** every 5 seconds for the first half minute, then every 10 seconds, then every 30 seconds after two minutes. It was every 15 seconds. Past a minute the time is said as minutes and seconds.
- **Every double press uses one time limit,** the one every Homer app now shares. It follows the Windows double-click speed in Mouse settings, and NVDA's "Multiple key press timeout" when you have set one.
- **This needs HomerDev 1.362.0.**

## 28 November 2026 -- A file is saved as it was opened

- **EdSharp keeps a file's encoding and line breaks.** A file with no byte order mark was saved as UTF-8 with one, so an ASCII file gained three bytes at its start, and a Western European file could lose its accented letters (GitHub issue 7). Now plain ASCII and UTF-8 without a mark are saved the same way they came in, other files in the Windows region's encoding, and line-feed line breaks stay line feeds. Status, Alt+Z twice, says whether there is a byte order mark and which line breaks the file uses. The YieldEncoding option and Yield Encoding, Alt+Shift+Y, still choose an encoding outright.

## 26 November 2026, afternoon -- The Homer pattern

- **The search syntax is now called the Homer pattern,** the parallel of a regex pattern, and it gains near: `"guide dog"~5` finds the words with at most five between them. It works wherever EdSharp takes a Homer pattern -- Search for Topic, File Find and the pick lists -- with the kit's 1.294.0.

## 25 November 2026, night -- A database goes to DbDo

- **Opening a database or workbook offers DbDo first.** A .db, .xlsx, .xls, .dbf or Access file opened here would become flat text, losing its tables and fields, so EdSharp asks: Open in DbDo, which Enter takes, or Text here, which converts it as Open Other Format does. CSV and TSV are text and open here without asking. With DbDo not installed, nothing is asked.

## 25 November 2026, late afternoon -- F3 repeats Jump to Line and Go to Percent

- **F3 and Shift+F3 repeat Jump to Line or Go to Percent** when one of them came after the last search, and either key does it again the same way.
- **Jump to Line Again (Alt+J) and Go to Percent Again (Alt+G) are retired,** and those keys are free.
- **After Compile, F3 goes back to the error's place.** The guide always said the repeat would; the place was being saved where nothing read it.
- **In a list dialog, F3 finds the next match,** and Alt+J no longer does, as in every Homer list.

## 25 November 2026 -- Menu review: window layouts and Burn to CD retired

- **Arrange Icons, Cascade, Tile Horizontal and Tile Vertical are retired.** They arrange windows on the screen, which a screen reader user does not see, and every window opens maximized; they also held four F11 keys, the family for the version. Next Window, Previous Window and Current Windows stay on the File menu.
- **Burn to CD is retired,** and Alt+Shift+B is free. Copying files to a writable disc is rare work now, and File Explorer does it.
- A retired command keeps its code, so it can come back, but has no key and is on no menu, so the Alternate Menu does not list it either.

## 24 November 2026, late night -- JAWS+A on laptops stays Say All

- **JAWS+A answers only in JAWS's desktop layout.** In the laptop layout, JAWS+A is Say All, and EdSharp's key map had taken it there too. The address key now sits in the key map's desktop section, checked against JAWS 2026's own key map.
- **JAWS's key for where the cursor is was Alt+Delete all along,** which EdSharp's key map already hands to EdSharp's Say Position. JAWS+Number Pad Delete is JAWS's Route Virtual to PC and is left to JAWS. The guide is corrected.

## 24 November 2026, night -- JAWS+A and JAWS+Number Pad Delete

- **JAWS+A says the address** in a document, as Alt+A does, with the page as well as the line and column. DbDo and FileDir answer JAWS+A with their own address.
- **JAWS+Number Pad Delete says the position,** as Alt+Delete does: the line, the column and the percent. It sent Alt+A before. DbDo and FileDir answer the key with their own position, so it means the same thing across the suite.
- In dialogs and boxes, both keys do what JAWS always does.

## 24 November 2026, late night -- Merge File on Control+Shift+M

- **Merge File moves to Control+Shift+M,** where DbDo's Merge Data now is too. Merging changes the document, and a command that changes data takes Control. Alt+Shift+M is free.
- **The installer is EdSharp_setup.exe,** spelled as every Homer installer is. The download link in the ReadMe already used that spelling, and so do the kit's links and updater. The build removes the old EdSharp_Setup.exe first, so the new spelling sticks, and Elevate Version on F11 now asks for the new name.
- **This needs HomerDev 1.289.1,** which carries the Conversion.cs that Paste as Markdown uses. The build stopped on a kit without it.

## 24 November 2026 -- Paste as Markdown

- **Control+Shift+V pastes as Markdown.** Copy from a web page or a Word document, press Control+Shift+V, and the headings, lists, links, emphasis and tables arrive as clean Markdown instead of bare words. The clipboard's web format is used first, then its rich text, and Pandoc writes the Markdown, without the extra markup web pages carry. If the clipboard holds only plain text, it is pasted as Control+V would, and EdSharp says so. It is the partner of Copy Rich Text on Control+Shift+C, and the same stronger paste as FileDir's Paste Move.
- **Paste File is now Merge File, on Alt+Shift+M.** It still inserts another file at the cursor. Alt+Shift+M and the word "merge" match DbDo's Merge Data, which brings another file's contents into the one open. The Alternate Menu still finds it by its old name.
- **This needs HomerDev 1.288.0.**

## 22 November 2026 -- JAWS keeps its keys

- **JAWS keeps four keys EdSharp never used:** Control+Shift+F11 (the system tray), Shift+NumPad5 (say the control's hotkey), and Alt+Shift+UpArrow and DownArrow (mouse up and down). The JAWS key map had handed them to EdSharp. Nothing changes in EdSharp, and its own mouse scripts still run on those arrows.
- **The ReadMe and the install scripts say "mark" a box,** never "tick", so the release check passes.
- **This needs HomerDev 1.273.0.**

## 22 November 2026 -- Marked, not ticked

- **The installer checks in alphabetical order** and says each name as it goes: the AI models, the document tools, Git, the JAWS scripts, Node.js, the NVDA add-on, Ollama, Python.
- **The installer script's own comments say mark, not tick,** so the release check passes.

- **The guides say "mark" a box on the installer's last page,** as every Homer guide does, never "tick".
- **The installer asks about the screen reader support before its last page,** with everything else, so each box's Install, Update or Reinstall is decided before the page appears.

## 21 November 2026 -- The Space bar

- **Web Client Utilities is listed on its real key,** JAWS+Control+Space, a JAWS script. The key list named Alt+Shift+Space, which EdSharp never bound. Alt+Shift+Space and Control+Shift+Space stay free in the suite.

## 21 November 2026 -- Key groups

- **View Script is Edit Script,** DbDo's name for it, on the same key, Alt+Shift+V. The Alternate Menu finds it by either name.
- **Close All but Current Window** says the suite's sentence and is checked with the suite's other shared commands.

## 21 November 2026 -- One Mail, and Control for changes

- **Mail, Control+M, does what Mail Body and Mail Attachment did:** the text goes in the body, and the file is attached when it is saved on disk. Control+Shift+M is free.
- **Insert Time is Control+Semicolon,** as Control+Semicolon inserts the date in Excel. It was Alt+Shift+Semicolon. A key that changes the text takes Control.
- **Text Contents is Control+Shift+T and Text Combine is Alt+Shift+T,** swapped: Text Contents changes the document, and Text Combine makes a new window.
- **No Window menu.** Next and Previous Window join Current Windows on the File menu, and Arrange Icons, Cascade and the two Tile commands come just before Exit EdSharp. No key changed.
- **This needs HomerDev 1.269.0.**

## 17 November 2026 -- Clearer Say Status and Say Selected

- **Say Status says its parts apart:** "Modified, Wrap" rather than "ModifiedWrap", which a modified document ran together.
- **Say Selected, Say Chunk and Read All say "No text" when there is none,** on either press. The second press spelled "N o space t e x t !", and the suite's messages carry no exclamation mark.

## 17 November 2026 -- Export on Control+Shift+X, and testSay

- **Export Format is Control+Shift+X,** as Export Data in DbDo and Export Type in FileDir, beside Control+Shift+E, R and Y for Extract, Replace and Yield with Regex. It was Alt+Shift+X.
- **Say Time is gone.** Insert+F12 says the time in every program, under JAWS and NVDA alike, so Alt+Semicolon only repeated it.
- **testSay comes to EdSharp,** with runMacro and recordWalk from the kit: run scripts\testSay with no argument and every Say command is pressed once, twice and described, and what JAWS said is written down beside what EdSharp meant to say.

## 17 November 2026 -- Descriptions in the suite's words

- **Six command descriptions begin with their verb and say "the current"**, as the rest of the suite's do: Align, Go to Environment, Outdent, Quote, Topic and Unquote.
- **Alt+Apostrophe's line in the JAWS key map spells TypeCurrentScriptKey as the script is defined.**
- EdSharp now needs HomerDev 1.246.0.

## 17 November 2026 -- Keys spelled one way

- **The key file spells keys as the rest of the suite does:** JAWS, not JAWSKey; Backspace, not BackSpace; RightBracket, not ]; and Semicolon, not Semi-colon. help\Hotkeys.md was written again from it. No key changed.
- EdSharp now needs HomerDev 1.244.0.

## 17 November 2026 -- Say Position and Show in FileDir

- **Say Position, Alt+Delete,** says the line, the column and the percent, on the key DbDo, FileDir and HomerView use for it. It counts lines in the text itself, so with word wrap on a long paragraph is one line, as Jump to Line means it. Say Address, Alt+A, stays as it was, pages and all. The JAWS key map hands Alt+Delete on to EdSharp; tidy writes it.
- **Show in FileDir, Control+Shift+Backslash,** opens FileDir with the current file selected, as the same key does in DbDo. The Backslash keys now make a family: Explorer with Alt, a command prompt with Control, FileDir with Control+Shift.
- EdSharp now needs HomerDev 1.243.0.

## 15 November 2026 -- Hotkeys made from the key file

- **help\Hotkeys.md is now written from configs\Hotkeys.inix at every build,** by the kit's makeHotkeys, so it always says what EdSharp does: by command name, by key and by first modifier. It had been written by hand and had fallen behind.
- EdSharp now needs HomerDev 1.241.0.

## 15 November 2026 -- What EdSharp binds, shown truly

- **Set on Favorite List is gone from Hotkeys.** It was an old name on Control+L, which Set Favorite holds; the first comparison of what EdSharp binds with what it shows found it.
- The build uses C:\HomerDev when the installed kit has the same version.

## 15 November 2026 -- EdSharp says which keys it binds

- **EdSharp.exe /exportkeys <file>** writes every command and key EdSharp declares, without opening a window, and ends. The kit's check runs it at every push and compares the file with configs\\Hotkeys.inix, so a key the menus or the Key Describer name is a key that runs. For now a difference is a warning, listed in the check's log.
- EdSharp now needs HomerDev 1.238.0.

## 15 November 2026 -- One Edit Settings

- **Edit Settings** (Alt+Shift+E) is the one entry to EdSharp's settings. Beside OK it has a **Settings file** button, which opens your EdSharp.inix, and a button named for the current compiler, which opens that compiler's file. Edit Settings File (Alt+Shift+F2) is retired, and the JAWS key maps no longer pass Alt+Shift+F2. The guide and Hotkeys say so.
- EdSharp now needs HomerDev 1.237.0.

## 15 November 2026 -- Sections move with Control+F6

- **Next Section** is Control+F6 and **Previous Section** is Control+Shift+F6, as in the other Homer apps. Control+PageDown and Control+PageUp no longer move by section, and the JAWS key maps no longer pass them through. The menus, Hotkeys, the guide and the tutorials say so.
- The guide's key for Search for Topic is corrected to Alt+F6, and Search Next to F3.

## 10 November 2026 -- Every message, always

- **Extra Speech Toggle and Extra Speech Log are gone, and their keys are free.** EdSharp always speaks its messages, each chosen and short. A message it does not speak, because EdSharp is not in front, is written to the session log with the reason, which replaces Speech.log. The JAWS keys that changed the voice -- rate, volume, punctuation and indentation, on the accent key -- are freed too; JAWS's own keys set its voice.

## 10 November 2026 -- Homer Suite

- **Shared commands match DbDo and FileDir word for word.** Go to Folder is Choose Folder, since it picks from the current, recent and favorite folders, not FileDir's Go to Folder. The Help menu lists each document EdSharp ships: Frequently Asked Questions, Tutorials Transcript, Announcement, Developer Guide and License join it.

## 10 November 2026 -- One wording across Homer

- **Commands the Homer apps share are described alike in each,** such as About, Where Am I and the clipboard commands. Reverse Find with Regex says it searches backward; it had said forward. A Say command mentions its second press only when that press does something else, as Say Styles and Say Status do.

## 10 November 2026 -- Named menu bars

- **The menu bar is named for EdSharp,** as Axe.Windows asked.
- **Defaults you never chose follow the shipped ones again.** Moving your settings in October copied every value your old EdSharp.ini held, defaults and all, so a later change to a shipped default never reached you. Once, values in your settings that equal today's shipped ones are removed; nothing changes now, and future defaults flow through. Only settings that came from an old EdSharp.ini are touched.

## 10 November 2026 -- Access letters only where the key is a letter

- **Menu items on function keys have no access letter:** Close Window, Exit EdSharp and About. Save As has none either, since its key's letter, S, is Save's. Exit EdSharp had marked two letters in its caption.

## 10 November 2026 -- What you see is what you hear

- **The Say menu says Say.** Its items read Say Address, Say Path, Say Status and so on, as their keys' descriptions and DbDo's Say menu do; they had read Address, Path, Status. Save Clipboard, Append Clipboard and Clear Clipboard have descriptions for the Key Describer now, the same as FileDir's.

## 10 November 2026 -- Settings in .inix, found where they are

- **EdSharp's shipped files are found again.** Since they moved into configs, EdSharp had looked for them beside EdSharp.exe: the shipped settings layer (EdSharp.inix), the defaults and the key file. So an installed EdSharp used what was built into it, or an older copy left beside the program. It now looks in configs first, and the installer removes the old copies beside the program. The rewritten command descriptions are heard now, from the key file.
- **Every EdSharp settings file is .inix.** The key file is Hotkeys.inix and the defaults are EdSharpDefaults.inix, both replaced at every install. Each compiler setting's file is Name.inix: the first time EdSharp opens one, your old Name.ini is copied there, accented letters and all, and the old file is left where it was. Your own settings were already in your EdSharp.inix.

## 10 November 2026 -- One list for picking

- **EdSharp's list of strings is the kit's HomerList,** shared with FileDir; EdSharp's own copy is gone. The two had the same methods; only the casing of seventeen names differed.
- **A prompt naming a password hides what you type,** and cancelling a prompt is said, as in FileDir: both use the kit's one input now.
- **Fields to fill in come from the kit too:** every prompt for text, with its history of what you typed before, which stays where it was. Scripts that call Dialog.Input or MultiInput work as before.
- **Questions and messages use the kit's dialogs too,** shared with FileDir. A question's default answer is now the one EdSharp asks for; it had always been the first. Scripts that call Dialog.Show, Pick or Choose work as before.
- **Picking from a list uses the kit's dialog,** shared with FileDir. A list narrowed with Control+F now gives back the item you chose; it had given back whatever item first stood in that row. The old snippets folder is removed from the program folder at install, now that templates\\scripts replaces it.

## 10 November 2026 -- Script, the one word

- **Script, not snippet.** Save Script (Alt+S), Invoke Script (Alt+V) and View Script (Alt+Shift+V) on the Misc menu, the Script choice among folders, and every guide and tutorial say script, as DbDo does. The folder is templates\\scripts: your own files in the old snippets folder move there the first time EdSharp looks, and the old folder goes once it is empty. In a compiler setting, %Script% opens the console, and %Snippet% still does. Visual Studio's .snippet files keep their name, which is their format's.

## 10 November 2026 -- Classes named for what they are

- **EdSharp's document window and main window are named DocumentWindow and EdSharpFrame,** not MdiChild and MdiFrame, the names of different kit classes. Util keeps its name, since snippets call it.

## 10 November 2026 -- Shift+F1 in the main window

- **Shift+F1 in a document** says what it is: the document's text, where you read and type. EdSharp has a hints file of its own now.

## 9 November 2026 -- One short sentence per command

- **Descriptions rewritten** as single short sentences, in the same words across Homer: no asides in parentheses, no other keys named. The describer had taken a second key, such as JAWSKey+Shift+DownArrow for Say Selected, as the start of the description. Every key on a line now stays with the keys.

## 9 November 2026 -- The kit's check script

- **scripts\\check.py is the kit's current copy,** which uses the kit's accessibility scanner first and logs which one ran.

## 9 November 2026 -- The Alternate Menu, the same in every Homer app

- **Alt+F10 shows every command in one list,** in menu order, with Menu order, Name order and Key order buttons to sort it. In the list, Control+F filters and Control+Shift+F clears the filter; Control+J and Control+Shift+J jump to a line holding what you type; F3 and Shift+F3 go to the next and previous match.

## 9 November 2026 -- Three help keys, and Control+P plays

- **The NVDA add-on is offered as Update only when it changed.** Its version, stamped by every build, made each release read as Update; the installer now compares the add-on's files.
- **Control+Slash is Where Am I,** in the main window and every dialog, in place of Alt+Shift+Slash. Pressed once, it reads everything; Control stops the speech. Pressed twice, it shows the same in a window you can review, followed by every command and key.
- **Shift+F1 reads everything at once too:** the control's sentence, its whole description and its keys; pressed twice, the same in a window. Neither key has a third press now.
- **JAWS+H lists this app's keys,** through its JAWS scripts: JAWS's Hot Key Help opens the Where Am I window.
- **Hotkey Summary stays on the Help menu,** without a key.
- **Print is on the Misc menu, without a key.** Control+P plays media in Homer apps that play it, as in Windows Media Player.

## 8 November 2026 -- HTML Format works again

- **HTML Format converts Markdown again.** A library it uses asked for a newer System.Runtime.CompilerServices.Unsafe than the one EdSharp ships, and Windows refused to load it. EdSharp now tells Windows to use the copy it ships for every version.

## 8 November 2026 -- Control+Slash lists the keys

- **Control+Slash shows Hotkey Summary,** as well as Alt+Shift+H, the key Google Docs, Slack and ChatGPT use to list their shortcuts.
- **Next Style and Previous Style move to Alt+Period and Alt+Comma;** they had Control+Slash and Control+Shift+Slash.

## 7 November 2026 -- The same help keys as every Homer app

- **Shift+F1 says what the control with focus does,** as it does in every dialog.
- **Alt+Shift+Slash, Where Am I,** says the document, the cursor's position and whether it is modified.
- **Control+Shift+F1 opens the History of Changes.** The Hotkeys document stays on the Help menu, since Alt+Shift+H lists every key. Alt+Slash, Say Styles, pressed twice opens the Style dialog, which had Alt+Shift+Slash.

## 7 November 2026 -- Exploring keys is safe

- **F9 and Shift+F9 are described in the Key Describer,** instead of starting Say All or moving the cursor.
- **One Key Describer for every Homer app.** EdSharp now uses the kit's, so every key is described the same way as in DbDo and FileDir: the command's name, the key, then one sentence of what it does, each heard separately.
- **The key is said once.** A command's description no longer carries its key in front, so the describer does not say the key twice.

## 6 November 2026 -- Shift+F1 and Alt+Shift+Slash in every EdSharp dialog

- **Every EdSharp dialog answers Shift+F1 and Alt+Shift+Slash.** Its input and choice dialogs were already Lbc dialogs; ListForm, PreviewForm, Open Folder and Pick and Input were plain forms, and are built on the kit's LbcForm now. Windows' own file, folder and font pickers are beyond any app's reach.

## 5 November 2026 -- Messages and buttons the Homer way

- **Every message box is the kit's LbcMessage,** 17 of them, so each reads like the rest of Homer's dialogs and follows its keys.
- **The spelling check's buttons say what they act on:** Replace Word, Skip Word and Add to Dictionary, with the same letters as before.

## 2 November 2026 -- Say Yield, pressed twice, gives a writer's counts

- **Press Alt+Y twice for more.** Say Yield still says characters, words and lines for all the text or the selection. Pressed again, it adds paragraphs, sentences, reading time, the reading grade and how many sentences run past 30 words -- the counts Quill's Document Statistics gives, and the measures the Homer documents are held to, by the same rules as the books' build. Needs kit 1.99.0.

## 1 November 2026 -- One compiler warning fewer

- An unused variable in the key handler is gone, so the build no longer warns about it.

## 1 November 2026 -- Section Break types the break again

- **Control+Enter inserts the section break, not an error message.** The SectionBreak setting was turned into text by a script engine, which answers a fault with the words "ERROR: Unterminated string constant" -- and EdSharp typed those words into the document. Escapes such as \n and \f are now read directly, so the setting can never become an error message; the same goes for Find and every other place that reads escapes.

## 31 October 2026 -- One search syntax

- **Search for Topic takes the Homer search syntax** -- a word anywhere in the heading, `*` and `?`, `&` all, `|` any, `!` not, quotes for exact text -- where your words went into a regular expression, so C++ broke it.
- **Shift+F3 after Search for Topic finds the previous topic,** where it looked for the last Find text.
- **File Find's Contains and Filter take the syntax,** and pick lists filter and jump with it. Their Jump now has F3 and Shift+F3, and finds capital letters, which it never did.
- **Find in a document stays exact,** because in a document && or * must be found as typed.

## 30 October 2026, later -- the first tutorial under five minutes

- **The User Interface tutorial is shorter.** It ran 5 minutes 3 seconds, over the five minutes the tutorials promise. Three explanations are trimmed, about 30 words, which should bring it under five minutes; the build measures it (found by ChatGPT's audit of the logs).

## 30 October 2026 -- every conversion the kit can do

- **Import and export use every conversion the Homer kit can make.** EdSharp asked only whether the kit had a direct way between two formats, so one it makes through an in-between format fell to EdSharp's older commands. It now asks whether the kit can convert by any way (from an audit by another AI).

## 30 October 2026 -- fixes from an audit by another AI

- **A failed export puts your earlier file back.** Only a conversion that reported failure restored the file set aside; one that stopped with an error, such as a locked or full disk, left it under a recovery name and the target missing. Now an error restores it too.
- **Each tutorial explanation is spoken.** Five steps had a second explanation after the screen reader's lines, which was never spoken or written into the transcript. Each now has a step of its own.

## 25 October 2026 -- the newest kit, and extCheck's rules

- **The build uses the newest Homer kit it finds,** and logs each one: your HomerDev variable and C:\HomerDev. The variable named an older installed kit in Program Files (1.77.6), which a build took first.
- **Files it makes are judged by extCheck's rules,** from the kit's Quality.cs, now compiled in (HomerDev 1.92.5). A route table the build puts in exec is no longer removed by tidy, so conversions use the kit's current ways.

## 19 October 2026 -- The old converters retire

- **Your settings live in EdSharp.inix alone.** The first start copies your EdSharp.ini into your EdSharp.inix, in your EdSharp data folder, a value at a time and never over a value already there, and keeps the old file as EdSharp.ini.migrated; the log says how many values moved. From then on every setting is read from and written to the .inix, over the shipped defaults. Edit Settings File opens it, and an edit you save takes effect at once. Reset Configuration clears it, so the defaults show through. To go back, rename EdSharp.ini.migrated to EdSharp.ini. Favorites, Recent, the hotkey list and each compiler's own file are unchanged.
- **The window commands are the Homer suite's own:** Next Window, Previous Window, Say Windows Open and Close All but Current Window run the same code as every Homer app with windows inside. Close All but Current now says how many windows closed and how many were kept open for unsaved work, and Say Windows Open follows the suite's one, two or three presses.
- **PDFs are read with the Homer kit's own PDF reader,** as in every Homer app, keeping a tagged PDF's structure and reading an untagged one by its layout. The build fetches PdfPig by itself; where PdfPig and Markdig need the same library, the newer one is kept, and EdSharp.exe.config redirects every signed library to the version installed. It needs HomerDev 1.88.2 or later.
- **The guide describes opening other formats as EdSharp does it:** through the Homer kit first, with your own converter in the settings file used only for a format the kit does not cover. It no longer says a PDF converter is configured by default.
- **The guide's keys are the program's keys.** Its Hotkey Summary was a copy of an older key list, which still gave the bookmark commands Control+K, Control+Shift+K and Alt+K and gave the block commands keys they no longer have; it now points to the Hotkeys document, which is made from the program each build, and to the four ways to find a key inside EdSharp. Export Format is Alt+Shift+X, as the guide now says.
- **Recordings and speech, as in every Homer app:** a recording converts to a transcript, and a document to spoken audio, through the Homer kit. The build needs HomerDev 1.87.5 or later.
- **Web pages in the Homer page form,** as every Homer app makes them: one heading for the title, the page's parts marked for a screen reader, and pictures carried inside the page. The build needs HomerDev 1.87.1 or later.
- **Setup writes one log per run,** dated, as every Homer log is, instead of one ever-growing EdSharp_setup.log: EdSharp-setup-<date>.log for the installer's record, and one for each script it runs.
- **EdSharp's private converters are retired,** now that the Homer kit's conversions do their work: any2htm, any2md, any2txt, doc2txt, pdf2md, sheet2md, the Office converters and EdSharp's own copy of 2htm. The build moves them into notes\retired\convert, never deleting them, and the installer removes them from an earlier installation.
- **The Import and Export settings keep only what the kit does not do,** such as MediaWiki, LaTeX and MDX; 63 entries the kit serves were removed, since none could be reached.
- **The build needs HomerDev 1.79.1 or later,** for the kit's routes from old PowerPoint and Excel files.

## 19 October 2026 -- Key Describer, and command names said by the suite's rule

- **Control+F1 turns Key Describer off again,** a fault from the rename to Key Describer Toggle: the check that lets it through still looked for its old name. It now finds the command itself.
- **A command's name is said by the suite's rule,** as in DbDo and FileDir: not for a Say command, a dialog, whose title says it, or a move the screen reader announces. Commands whose handlers speak for themselves stay quiet, as before.

## 19 October 2026 -- The last key decisions

- **Hotkeys (Control+Shift+F1)** opens the Hotkeys page in your web browser, as in every Homer app. **Play Tutorials** moves to Alt+F12, beside the log and the AI chat in the F12 family.
- **Extra Speech Toggle is Alt+Shift+Z,** Z for toggles, as in DbDo and FileDir. **Reverse Items is Alt+Shift+R,** joining the other item commands on Alt+Shift with their first letter. **Rename is Shift+F2,** in the F2 family for renaming; plain F2 stays Special Character.
- **Go to Special Folder is Control+Shift+G,** as in FileDir. Control+Shift+0 is taken by Windows on many computers with more than one keyboard language. **Go to Environment** moves to Control+Shift+F12, beside Chat about Document.
- **Say Styles (Alt+Slash) also says the font and color,** so Say Font is no longer needed; its key, Alt+Dash, opens a document window's system menu in Windows.
- **Toggle Indentation is JAWS+Shift+GraveAccent** in EdSharp's JAWS scripts, beside Toggle Punctuation, instead of a Windows key.
- **Every choice can be taken back on its own.** The reasons and the old keys are in the HomerDev kit's KeyDecisions page.

## 19 October 2026 -- Suite names and keys

- **Commands now have the names they carry in every Homer app.** Prior becomes Previous throughout, such as Previous Paragraph and Previous Section; the regular expression commands say Regex, such as Forward Find with Regex; Forward and Reverse Find Again are Search Next and Search Previous. Configuration Options is Edit Settings, Manual Options is Edit Settings File, Set Bookmark is Save Bookmark, Go to Bookmark is List Bookmarks, Explorer Folder is Open in Explorer, Command Prompt is Open Command Prompt, Key Describer is Key Describer Toggle, and Tutorials is Play Tutorials.
- **Some keys moved, so the same key means the same thing in every Homer app:**
  - Edit Settings is Alt+Shift+E, as in DbDo, and Edit Settings File is Alt+Shift+F2.
  - Export Format is Alt+Shift+X, X for export.
  - Extra Speech Log is Alt+Shift+F12, beside Copy Log on Control+F12.
  - Search for Topic is Alt+F6.
  - Tile Vertical is Shift+F11, since Control+Shift+F11 belongs to JAWS.
  - Next Section and Previous Section also answer Control+F6 and Control+Shift+F6.
- **Search Next, F3, repeats Search for Topic** when that was your last search, so Search for Topic Again is gone.
- **New, as in the other apps:** Save Clipboard (Control+Apostrophe), Append Clipboard (Control+Shift+Apostrophe), Clear Clipboard (Alt+Shift+Apostrophe), and ReadMe (Alt+Shift+F1).
- **The key you hear is the key the command has.** A Hotkeys.ini kept from an earlier install could name an old key; the key now always comes from the command itself.

## 19 October 2026 -- Files convert through the Homer kit

- **Open Other Format, Text Convert and Export use the kit's shared conversions,** the same code as FileDir and the other Homer apps. Text comes straight out of Word, OpenDocument, Excel and PowerPoint files, Pandoc handles the markup formats, and a PDF keeps its headings, lists and tables through the kit's PDF route, as before. Microsoft Office is the last resort, with one Alert box when it is missing.
- **Your Import and Export commands still work** for targets the kit does not cover, such as MediaWiki, LaTeX and braille.
- **Export's .doc choice goes through the kit.** It still needs Microsoft Word, the only program that writes a 1997 Word file. A document of a type the kit does not know, such as a .cs file, is exported as plain text.
- **Export to Word 2003 XML is retired.** The format was replaced by .docx in 2007, which EdSharp exports through Pandoc.
- **The old Word text readers are gone,** with their code for PowerPoint and Excel, which nothing used.
- **The build needs HomerDev 1.76.0 or later.**

## 19 October 2026 -- The suite's shared commands and the kit's log

- **Four commands now run the same code as every Homer app,** the kit's SuiteCommands:
  - **Say Clipboard** (Alt+Apostrophe) says the text, or how many files are copied and their names. One press speaks, a quick second press spells, and a third shows the answer in a window you can review and copy.
  - **Say Time** (Alt+SemiColon) says the time, then the date.
  - **History of Changes** (Shift+F1) opens this history as a web page, as in the other apps, instead of a text file in an EdSharp window.
  - **Copy Log** (Control+F12) puts the log on the clipboard as a file and as its path, as before.
- **The session log is written by the kit.** It is now named EdSharp-yyyyMMdd-HHmmss.log, as every Homer app's log is. It opens with the full environment, including whether JAWS and NVDA are running. EdSharp's own lines about the outside commands it runs still go into it.
- **EdSharp needs HomerDev 1.74.0 or later to build.**

## 19 October 2026 -- EdSharp on the Homer framework's key router

- **Every key goes through the Homer suite's one router.** Each command EdSharp declares is now also a command in the kit's KeyMap, and EdSharp hands its keys to KeyMap.route, as every app on the Homer framework does. The document is marked as EdSharp's editor, so its own keys -- Shift+Space, Control+C and the rest -- still work while it has focus, and an unbound key still types. A quick second press of a key is counted the same way in every Homer app, and the kit's checks see EdSharp's keys like the others'.
- **Menus are quicker to open.** Each menu item's status-line handler used to scan every item of every menu each time it was drawn. An item now looks only at itself.
- **Bookmarks are on the B keys, as in DbDo:**
  - Control+B sets a bookmark;
  - Alt+B goes to it;
  - Control+Shift+B clears it.
  
  K was a letter from the middle of "bookmark", which the Homer key rule does not allow.
- **Block movement is gone.** Next Block, Prior Block and Say Block, which nothing used, left the menus and the tutorials. Next Indent and Prior Indent (Control+I and Control+Shift+I) move by indentation as before.

## 14 October 2026 -- a save that kept the file but not its backup says so

- **When Save succeeds but the .bak cannot be kept, EdSharp says so,** in its messages and its log, rather than nothing; and the staged copy is kept when it may be the only complete copy of what was typed. This follows a change to the kit's safe replacement (from a second audit by another AI).

## 14 October 2026 -- every write of your files accounted for

- **Writing a file is whole or not at all, wherever EdSharp writes your text.** Save was made safe earlier, but other paths still wrote straight over a file: the four text-writing utilities that many commands use, and export in another encoding or line-break style. They now write beside the file and swap it in, through the kit, with the same text and encoding as before, so the bytes written are unchanged (from an audit by another AI).
- **Export through a converter no longer loses the file it replaces.** The earlier file at the export path was deleted before the converter ran, so a conversion that failed lost it. It is now set aside, put back if no output comes, and removed only once the new file is there.
- **The developer guide lists every place EdSharp writes, moves or deletes a file,** sorted into those that replace your file through the kit, the one that sets the old file aside, your own deliberate actions, and EdSharp's own files that hold nothing you wrote.
## 14 October 2026 -- the user guide in plainer words

- **EdSharp.md reads at grade 9.0, down from 10.3,** within the ninth-grade target. About ninety of its densest paragraphs were rewritten, with every key, setting name, size and file type kept; reference blocks, code and lists of file types were left as they were. Two paragraphs that had run together on the page are separated, and two typos are fixed.
- **One out-of-date passage is corrected:** a paragraph still listed Boo, Java, Perl, PHP, PowerBASIC and Ruby among the compilers EdSharp has settings for; it now gives the current set, as the Compilers section already did.
- **Passages that may be out of date, kept as written for the author to decide:** a PowerBASIC batch file, though PowerBASIC left the compiler list; EdSharp.ini, Delphi.ini and a Roaming data folder, where other passages say EdSharp.inix; Keep Unique Items given as Alt+Shift+U in one place and Alt+Shift+K in the command list; Web Download taking its address from Internet Explorer; and the build fetching liblouis, though braille back-translation and its converter tools were retired in August.
## 14 October 2026 -- contents lists, and plainer guides

- **Every help page has a contents list.** The build ran Pandoc without --toc, so a long guide had no list of its sections. Pages are now built with one, and a page that lacks one is built again once to gain it.

## 14 October 2026 -- the announcement in plainer words

- **Announce.md now reads at grade 8.4, down from 9.8,** inside the ninth-grade target for documents shared publicly. Long sentences were split and dense phrases put plainly; every fact, key and link is kept, and first-person passages keep their author's own words. The section about the companion tools reads the same in each announcement that carries it, with the tools' hotkeys in alphabetical order.

## 14 October 2026 -- the newest Pandoc for the help pages

- **History.htm and the other pages are made by the newest Pandoc, not the first on the PATH,** which was Pandoc 2.19 in C:\bin while Pandoc 3.12.1 was installed in Program Files. The build asks the kit's newest.ps1, as the other apps' builds now do, running it as a process of its own so its answer can be read; the log names every copy found and its version (from an audit by another AI).

## 14 October 2026 -- the build checks its program where it is made

- **No more ABSENT for files that are there.** The build's closing report looked for EdSharp.exe and its libraries in the project folder, while they are built into exec, so every build said they were ABSENT. Each is now looked for where it is made, the installer in the project folder, and a program or library that is truly missing stops the build instead of being noted (from an audit by another AI). The NVDA controller DLL stays optional.

## 14 October 2026 -- saves that never truncate the file

- **A save writes a complete copy first, then swaps it in.** Text and RTF were written straight over the file, so a failed or interrupted save could leave it half written. The bytes saved are unchanged: the same encoding and line breaks (from an audit by another AI).
- **The old .bak is kept until the new one exists.** It was deleted before the new backup was made.

## 11 October 2026 -- Markdown to HTML works again

- **What Markdig needs is fetched, shipped and redirected.** Markdown to HTML stopped with "Could not load file or assembly 'System.Memory, Version=4.0.5.0'": Markdig 1.3.2 targets .NET Standard 2.0 and needs System.Memory, which needs System.Buffers, System.Runtime.CompilerServices.Unsafe and System.Numerics.Vectors, and the build fetched Markdig alone. The build now reads each package's own .nuspec for the lib target it chose, fetches what that names, and what those name in turn, records them in the package's .fetched note so a later build knows them without fetching, copies them into exec, and writes binding redirects for them into EdSharp.exe.config from the shipped DLLs; the installer ships exec\\System.*.dll. A .fetched note from before records no dependencies, so its package is fetched once more to learn them.
- **The error is logged.** It was shown in a box but not written to EdSharp's log, which therefore could not say what went wrong; the full exception is logged now.

## 11 October 2026 -- from an audit and a report

- **Launch after setup works on a first install.** The installer's Launch box writes a marker file into %LOCALAPPDATA%\\<App>\\logs, but on a first install that folder did not exist yet -- it was made later, when setup kept its log -- so the marker could not be written, and the program did not start after setup. The marker line now makes the folder first. Found by an audit of bookFido by another AI, and fixed in every Homer installer.

## 9 October 2026 -- from the build and release logs

- **The walks' reader speaks concrete words.** The Overview gently reminds of three reader keys, Insert plus Up Arrow, Insert plus Tab and Insert plus T, each with what EdSharp's editor would say, and that Caps Lock serves in place of Insert where set up; the Do Math walk's reader says the expressions typed ("1250 times 12 plus 300") in place of "(each character echoed as it is typed)".

- **A reinstall keeps its folder, and the screen reader boxes are the kit's.** EdSharp's installer did not remember an earlier install's folder, so every reinstall asked for one; it now reuses it and skips that page, as every Homer installer does. It also had its own copy of the kit's screen reader code; it now includes HomerComponents.iss, whose functions word and tick the JAWS and NVDA boxes by asking installJawsScripts.cmd the kit's question, "state jaws <file>", which that script now answers.

- **One level-one heading on every help page (9 October 2026).** build.ps1 converts the documents after the build's encoding pass, so their pages kept two level-one headings, the front matter's title and the document's own; the build now runs the pass again after build.ps1, and the kit's fixEncoding leaves each page with one.

- **Two fixes from an outside audit (9 October 2026).** A .cmd or .bat file now saves without a byte order mark, which cmd can misread; and Replace now treats a $ in the replacement as the character typed, where $1 or $0 had been taken as regular-expression substitution. The audit's other findings are triaged in notes.

- **The spelling dictionary ships again (9 October 2026).** The build fetched the dictionaries into a top-level Dictionaries folder, while EdSharp reads, and the installer ships, data\\dictionaries; so the installer found no dictionary to ship. The build now fetches them into data\\dictionaries and moves any already in the old folder there. The old top-level Snippets folder is retired into notes\\retired, like Convert and Samples; the installer ships templates\\snippets. Both were found by the kit's layout check once it stopped crashing.

- **Every help page has a title.** History.md has no front matter, so its page was built with no title and Pandoc warned on every build. A document with no title now takes one from EdSharp and its file name, such as EdSharp History.
- **The subtitle appears once.** Announce.md repeated its subtitle as a heading under the title, so the page said it twice, once as a heading that skipped a level.

## Unreleased -- 9 October 2026

- **Two old folders retired.** The top-level Convert and Samples folders were left from the layout before configs\convert and templates\samples; EdSharp reads neither, and all but one of their nine files were already kept, word for word, where it does read. The build now moves them into notes\retired, file by file, logging each, and deletes nothing.

## 8 October 2026 -- the pattern of ten, delivered and corrected

The conversion to ten spoken walks, made on 7 October, had not reached GitHub, where the twelve older walks remained; it is delivered again, and the build retires the twelve and their audio on its own. Checked against the current Homer practices, the walks were also corrected:

- **Walk 1, User Interface, rewritten to show, then tell.** One step had been a three-minute speech; now each idea is named and then shown, with its key and what the screen reader says: the window, Say Address and Say Status, the status line, dialogs, remembered answers, selection, help, the Key Describer and the Alternate Menu.
- **A command that does not exist, removed.** Walks 1 and 5 taught "Convert File Format, Control plus Shift plus V"; Control plus Shift plus V is Paste File, and EdSharp has no such command. Converting files on disk is Text Convert, Control plus T, which converts each file named in the document, one to a line, to a text file beside it; Text Combine, Control plus Shift plus T, puts them in one window.
- **Walk 8, Do Math, shows what it promised.** Powers, roots and rounding with Control plus Equals, and mathematics written the LaTeX way in Markdown, turned into a web page whose formula the screen reader reads as math.
- **Shorter lines, longer walks.** Walk 0's opening is three steps, not one long one, and walk 4 has more on moving through a long document.
- **The installer** ships the walk scripts and the audio's fingerprints as well.
- **Kit tools** updated from HomerDev 1.64.0.

## 8 October 2026 -- tutorials in the pattern of ten

The tutorials follow the Homer pattern of ten. The interface and key-pattern walks are now one, 1 User Interface, its narration folded into the reader's demonstrations; the five task walks are 3 to 7; 8 Do Math is new, Control plus Equals on the line or a selection, and math that reads aloud; and 9 Conclusion joins the conclusion, the glossary and more information. The installer now ships the tutorials' audio, playlist and feed, which it had left out.

A human-readable record of fixes and enhancements, newest first. Each entry
says what changed and why, so a future reader -- or a future maintainer --
can judge the decision, not just observe it.

## 6 October 2026 -- the walks run three to five minutes

**More substance in every part from 01 to 10.** The first spoken set measured
under two and a half minutes a walk; each was given the adjacent things its
want needs -- what each installer box is for, the result and preview windows,
a guessing exchange for the key rules, Undo and Save As and the window list,
Replace and regular expressions and File Find, batch conversion and
encodings, Say Compiler and the code-block runner, choosing the model and
asking well -- a planned misstep with its recovery where one fits, fourteen
more glossary terms, and a conclusion that keeps one thing from each walk in
two voices. Needs HomerDev 1.52.7.

## 6 October 2026 -- twelve spoken walks, in the Homer pattern

**Twelve walks replace the one.** 00 Overview and Table of Contents, 01
Install and Launch, 02 User Interface Concepts, 03 Key Patterns, five tasks --
04 Open, Edit and Save a File; 05 Find Your Way in a Long Document; 06 Convert
Between Formats; 07 Write Code; 08 Ask the AI on Your Own Computer -- then 09
Glossary, 10 Conclusion and 11 More Information. Each is built around a plain
want, each is under five minutes, and every recap and the glossary are two
voices: the host says the key or the term, the reader says the command or the
meaning. The earlier overview's real speech was kept where it fit.

**Pages made by pandoc get the Homer encoding.** The build regenerated
help\Tutorials.htm after fixEncoding had run, so it shipped without a byte
order mark and the release check refused it two days running; the page is now
given the mark and CRLF line endings as it is made. Needs HomerDev 1.52.6.

## 27 September 2026 -- setup fixes

- **Setup.** The Results box at the end of setup is titled "EdSharp Setup Results", and the finish page uses the Homer wording: the verb first, no "recommended", and "Launch EdSharp (desktop hotkey ...)". The JAWS scripts were never installed: the finish page ran scripts\installJawsScripts.cmd, which the installer had put at the top of the program folder, and "Scripts\*" copied the whole scripts folder into scripts\jaws. Both go where they belong now. The Results box said Pandoc was "not present" beside a working install, because it looked in configs\convert\Pandoc; it asks the same check as the finish page. Updating Python upgraded Python 3.13 whatever was installed, so with 3.14 it did nothing; it upgrades the release that is there. The boxes read "Install JAWS scripts" and "Install NVDA add-on (NVDA must be running)".

## 26 September 2026 -- built with HomerDev 1.43.19

- **The kit's tools carry the day's fixes.** `scripts\tidy` keeps a file where the project says it lives, so the two carried libraries stay at the top; `scripts\check` reads keys and access letters without false alarms and never waits for a key; and `scripts\release` publishes a draft -- 5.0.15 was left as one by an earlier run -- and confirms the release is GitHub's latest before calling it published.
- **The grave accent convention is now the kit's.** EdSharp's arrangement -- Alt for volume, Control for rate, Shift reversing, and the screen reader key for punctuation -- is how every Homer app with speech commands uses the key.

## 26 September 2026 -- brought up to HomerDev 1.43.10

- **The installer is written to the top of the project**, where the kit's release script looks for it. The release that day stopped with "EdSharp_Setup.exe not found" because the installer was in exec. The file keeps its name, EdSharp_Setup.exe: it is the asset every installed EdSharp downloads with F11.
- **The kit's scripts under their plain names.** The build refreshes check, push, release, tidy, unpushed, finish and installCommon into scripts and deletes the old checkHomerApp, gitPush, gitUnpushed, homerFinish, homerInstall, homerTidy and tagRelease copies. EdSharp's own install scripts and the installer use installCommon.cmd, the shared half of every install script.
- **The table conversions find inixVert.exe.** The build wrote it to Convert, the layout-before-the-kit's folder; the Import and Export tables run it from configs\convert, which is where it goes now.
- **The documents are converted again.** The build looked for pandoc in Convert\Pandoc, which the Homer layout no longer has, so no .htm had been regenerated since the move. It uses the pandoc on the PATH, as the conversions do, and now converts the documents in help as well as the ReadMe and License.
- **The two carried libraries come back.** A tidy on 26 September moved Tektosyne.dll and nvdaControllerClient.dll from the top of the project into notes, and git recorded them as deleted; kit 1.43.11 leaves them where they are. The build restores each from exec when the top copy is missing, so the next push carries them again.
- **Other people's files keep their encoding.** KeepEncoding.txt names configs\convert, data\dictionaries and templates\snippets\LaTeX, which fixEncoding and the kit's check now leave as they came -- a byte order mark on a Lua filter or a tool's config is read as part of its first line.
- **The fruit basket sample names its fields once.** It set an accessible name repeating each label, so a screen reader said "Fruit" twice; the labels now come just before their fields in tab order, which names them.
- **Tidier repository.** The copies of the kit's classes and the root tagRelease pair are removed from the top of the project; git records buildEdSharp.cmd, buildEdSharp.ps1 and EdSharp_setup.iss under their current capitals; and `.gitattributes` keeps the Homer CRLF line endings as they are, rather than converting them.

## 26 September 2026 -- moved to the Homer Development Kit

**Two reports from a beta tester, both taken.** A file opened by pressing
Enter on it in Explorer, or by Open With, did not move the remembered
folder: only the Open dialog did. The call that remembers the folder had
been commented out in the path every other kind of open goes through. It
runs there now, after the load, so the next Open starts where you are
working.

And EdSharp kept a private copy of Pandoc inside its own folder, and its
installer copied an existing Pandoc in if it found one, so a tester who had
it through Chocolatey ended up with two. That broke the Homer rule that a
shared component installs machine-wide to its own folder, where every Homer
program shares one copy and an app upgrade cannot destroy it. Every
conversion now asks for pandoc by name and takes the one on the PATH; the
installer offers Pandoc only when no pandoc answers anywhere; and the
install script installs it machine-wide with winget rather than copying it
anywhere.

**The NVDA controller client is carried by the repository.** NV Access
publishes it beside each NVDA release at an address that carries the
release number, so the address the build fetched from returned 404 for
three builds running once 2026.1.1 replaced 2026.1. The library has not
changed since NVDA 2024.1, and every word EdSharp speaks to an NVDA user
goes through it, so a fetch that fails on a fresh clone is the wrong side
of the trade. It joins Tektosyne as a named binary; the build still tries
to refresh it and says quietly when it cannot.

**The install scripts log through the kit.** Each install script carried
its own forty lines of log setup, all writing one shared EdSharp_setup.log
with no timestamp, so a second run wrote over the first. They now call the
kit's homerInstall.cmd first, which gives each run its own stamped log in
%LOCALAPPDATA%\\EdSharp\\logs and works out the quiet flag in one place.
The installer ships homerInstall.cmd beside them -- without it every script
would stop on its first line -- and passes noPause to each, since Inno runs
them with no console to read from. EdSharp's own installOllama.cmd is gone;
the kit's is refreshed into scripts by every build. Eighteen script
invocations inside the installer's Parameters strings were also still
naming the top of the folder rather than scripts, missed by the earlier
repoint; all moved.

**The finish page stays as it is, on purpose.** The kit's HomerComponents.iss
describes itself as a faithful port of what EdSharp and FileDir already had
right. EdSharp's installer is the original that file was ported from, so it
already behaves exactly as the include does. Replacing working Pascal with
its own port, with no Inno Setup on hand to compile the result, would be
risk without gain. If the kit's copy ever moves ahead, that is the time.

**The acceptance checks are rewritten** without parentheses, as one dir of
one file each. The first form failed nine out of nine on a quoting error.

**What the first build after the move found.** Six things, all of them
the migration only half done.

On the third attempt the build succeeded end to end: the program, the
JScript support assembly and the installer, all in exec. The release then
failed on its own rebuild, because homerTidy had carried Tektosyne.dll into
notes\other -- nothing named it, and the build does not fetch it, because
nothing can: it is a 2007-era library with no package and no download. It
is now named in RepoFiles.txt as the repository's one binary, the exception
the rule allows, and the build brings it home from notes if a tidy ever
carries it off again.


On the second attempt the program compiled against the kit's classes with
one warning and no errors -- the first proof that EdSharp and the kit's
newer Lbc, Say and Inix agree. The build then stopped in Inno Setup, which
was told to ship EdSharp.exe from the top of the folder when the build now
writes it to exec. The installer's binary lines were half repointed: the
ones with aligned columns had been missed, the same slip that caught the
documents a day earlier. And fixing that alone would have shipped a program
with no libraries beside it, since the fetched libraries land beside the
sources for the compiler and a program in exec cannot load from the folder
above. The build now copies every library it loads into exec after the
compile.


The build still ran EdSharp's own auditEdSharp.py, whose repoPolicy knows
nothing of the new folders, so it failed on "Tracked files are ones the
project needs" -- a check about a layout that no longer exists. The kit's
scripts\checkHomerApp does that job now, from tagRelease and by hand; the
build no longer calls the retired one. EdSharp's own invariants that the kit
does not cover, such as duplicate shortcuts and the compiler table, are
worth moving into the kit's check or into accept.inix rather than losing.

The build also still worked the version out from the release tags on the
remote and wrote it into the installer script. With version.txt saying 5.0.1
and this saying 5.0.43, two systems were minting numbers, and the second one
read the literal "{#MyAppVersion}" as a version because the installer now
computes it from version.txt. The version comes from version.txt alone.

And a failed build left no evidence: the PowerShell half logged to
BuildEdSharp.log at the top of the folder rather than into logs\, and the
build script did not capture its output. Both halves now write one stamped
log in logs\.

**EdSharp now shares one copy of the Homer classes with every other Homer
program.** It carried its own Inix, KeyMap, Lbc, Say, Web and inixVert, and
all six had drifted from the kit's. They are gone; the build compiles the
kit's, by path, out of C:\HomerDev, so a fix there reaches EdSharp on its
next build. Elevate came with them, which is what gives the Help box its
version section and F11 its update offer.

**The folder is laid out the way every Homer program is.** Sources, build
files, ReadMe and License at the top; configs, data, exec, help, logs,
scripts and templates below, each starting with a different letter so the
list can be walked by initial. Convert became configs\convert, Dictionaries
became data\dictionaries, Samples and Snippets became templates\samples and
templates\snippets, the documents moved into help, the JAWS scripts into
scripts\jaws, and the built program and installer into exec. The installed
tree mirrors it, so every path the program uses moved with it.

**The version lives in version.txt.** It was AppVersion in the installer
script, worked out from the release tags on the remote. Now the build steps
version.txt, writes Version.cs from it, the installer reads it, and
tagRelease reads it back out of what was actually built, so the program, the
installer and the tag cannot disagree.

**Nine of EdSharp's own tools were retired**, each an earlier edition of
something the kit now does: tidyRepo, repoPolicy, moveNotes, restoreMissing,
prepareAuditFixes, applyConvertPolicy, dropLatexJawsKeys, auditEdSharp and
summarizeSetup, along with the root tagRelease and the old BuildEdSharp
pair. The kit's homerTidy, checkHomerApp, gitPush, gitUnpushed, fixEncoding,
buildTutorials and tagRelease take their place, refreshed into scripts on
every build.

**Two documents were merged and one renamed.** Tutorial and Tutorials were
two documents covering the same ground and are now one; Development became
Developer, which is what the kit's check looks for. The CamelType documents
are the kit's now, so EdSharp's copies went.

**A first spoken walk** is in help\Tutorial_00_Overview.inix, which the
build speaks into an .mp3.

## 28 August 2026 -- version 5.0.40

**Three reports from a beta tester, addressed.**

*A document translated to English came back in Spanish.* The model was not
at fault. The language pair is remembered between uses and started at
English to Spanish, so the model was told to translate English into Spanish,
handed Spanish, and sensibly returned it much as it found it. The source
language now offers Detect, which is what a first use gets, and with Detect
chosen the prompt names no source at all -- naming the wrong one is worse
than naming none. A translation that comes back the same as the text that
went in now says so rather than opening a window that looks translated until
you read it.

*A replacement of a space and an x produced only the x.* A settings value on
one line is trimmed, so the space was gone before the job ran. Quoting the
value keeps it -- Replace=" x" -- and that already worked, but nothing said
so. Two things made it hard to find: \s, which is what a person reaches
for, means nothing in a replacement and is silently handed back as the
letter s by the .NET unescaper; and an older build did not yet strip the
quotation marks, so quoting appeared not to work either. No new escape was
invented for this -- a job file should stay readable as ordinary .NET
regular expressions -- and the quoting is now documented instead.

*Numbering passages that share an ending* turned out to need no new feature.
$# in a Replace value is the number of the match, counting from one, and has
been there all along without being written down anywhere.

A new Samples\\Jobs folder holds three worked jobs -- numbering passages,
turning a braille-ready file into readable text, and gathering headings to
the clipboard -- with a page explaining the format and the three things
easiest to miss.

**The language settings follow the file you are in.** The compiler was one
setting for the whole program, changed only by Pick Compiler. Everything
resting on it therefore described whatever file you last picked it for: with
C# chosen, a Python file compiled with csc, Alt+PageDown navigated by C#
declarations, comments were quoted with two slashes, indentation was four
spaces and Alt+V offered C# snippets. Five things wrong at once, and the
only cure was to remember.

A new CompilerExtensions section maps sixty file extensions to nineteen
languages, and EdSharp consults it when a document is opened or activated.
An extension nobody claims changes nothing, so a plain text file leaves the
last choice alone; Pick Compiler still overrides; and FollowDocument set to
0 turns it off.

**Twelve languages were added to the table**, chosen so that each gains
something real rather than an entry. Visual Basic .NET compiles with the
vbc.exe that sits beside csc.exe on every Windows machine. XML and JSON are
checked by the readers Windows already carries, through two small batch
files in Convert so the quoting is settled in one place rather than fought
with in a settings value. Perl, PHP and Ruby use their own syntax-only
switches. LaTeX returns to the table, having been retired six days earlier
as no longer relevant: it earns its place back because LaTeX is how
accessible mathematics is written, and Pandoc now turns that into MathML.
VBScript, HTML, Markdown, Inix, Batch and SQL have no checker worth having
and say so, but all six gained block navigation.

Fifteen of the nineteen can now report what is wrong before anything runs,
and all nineteen move by blocks that mean something in that language -- a
declaration in C#, a heading or landmark in HTML, a section in a settings
file, a label in a batch file, a sectioning command in LaTeX.

A new audit check holds the map to its sections, so an extension can never
point at a language that does not exist or be claimed by two.

**Mathematics now converts to MathML rather than MathJax.** The Markdown to
HTML conversions asked Pandoc for MathJax, which fetched a large script from
the internet every time a page opened, so the mathematics did not read at all
without a connection. They now ask for MathML, which is part of the page.

The reason to change is that the ground moved. Every major browser has drawn
MathML itself since MathML Core reached Chromium in 2023. NVDA reads it from
2025.1, and from 2026.1 it carries MathCAT, the math speech and braille
engine, built in with no add-on to fetch. JAWS reads it from its 2026
releases. Meanwhile MathJax version 4 turned off the hidden MathML that
screen readers had been relying on, preferring speech of its own. Native
MathML is smaller, works offline, and is read by the screen reader itself.

The guide's mathematics section was rewritten with it. It had been telling
readers to install MathPlayer and open the page in Internet Explorer, advice
that was sound around 2010 and has been wrong for years: MathPlayer has not
been developed since 2017 and Internet Explorer is retired.

**Lbc can build a dialog from a file, which is IniForm brought forward.**
IniForm, written in PowerBASIC between 2005 and 2015, turned a settings file
into a real Windows dialog and wrote the answers to a second file, so a
program in any language could put up an accessible form. The new
LbcInixForm class does the same from .inix, and being an ordinary Lbc dialog
it is 64-bit like the program hosting it, where the original built Windows
dialog templates by hand and could only ever be 32-bit.

The definition is .inix, so a list of items spans lines instead of being
crammed onto one separated by vertical bars, and the companion .txt file that
existed only to get round that limit is gone: an .inix value holds as many
lines as it needs. The bars still work, so every old definition still runs.
Four control types are added to the original nine -- combo, spin, heading and
separator -- and password, which was an attribute, is a type as well.

**The names come from IniForm, spelled in Camel Type.** The three passes
keep their own names -- dialogGroupControls, dialogSizeControls,
dialogPositionControls -- in their own order, the DialogBand record keeps its
fields, and the COM server's runForm, showResults and getResult are on
LbcInixForm under those names, so a caller written against IniForm needs
nothing new learnt. Only the spelling changes: lower camel case for methods
and properties, a Hungarian prefix on every variable, so i_borderPad becomes
iBorderPad and a_dlgBand becomes ldBands.

**A combo box now means what it has always meant.** The `combo` type is a box
you may type in, with a list beside it of the values already known, sorted
alphabetically with upper and lower case treated alike; the starting value
need not be one of them. The drop-down that allows only its listed values is
`droplist`. Lbc gained addComboEditBox for the first, beside the
addComboPickBox it already had for the second and addComboHistoryBox for a
list of what was typed before.

**Both layouts are kept, named in parallel.** LbcInixForm's Layout property
chooses between them, and the methods pair off: buildStack and buildBand,
runStack and runBand. Stack is Lbc's own, one control to a row, which is
what guarantees that reading order, tab order and visual order are one
order, and it stays the default. Band is IniForm's arithmetic, transcribed
whole into LbcBandLayout and checked against the layout IniForm itself
recorded for the Customer Information sample: all eighteen positions and
sizes, and the form size of 421 by 286, come out identical. Two details had
to be right for that -- the even-spacing division rounds half to even, as
PowerBASIC did when assigning to a Long, and dialog units become pixels
through base units measured from the form's own font rather than the 8 point
figures IniForm could assume. One slip is not carried forward: a band's
shared button width was written to the band but read from an array indexed
by control, so a band took its last control's width rather than its widest.
The documented intent was plain, and the intent is what is implemented.

A multi-line .inix value is read verbatim, from the start of its first line
to the end of its last, with nothing trimmed at either end at read or at
write. What to do with it afterwards belongs to the program reading it: a
range trims each item, because surrounding space there could only be an
accident of layout, while a memo trims nothing, because every space in it is
content. So a memo whose text should not be indented is written flush left,
or between fences, which also lets it hold lines that would otherwise look
like keys.

**A snippet can now describe its own dialog.** A block between [[form]] and
[[end]] is a form definition in that same format, and each answer replaces
the control's name between percent signs in the rest of the snippet. The
%Label=Value% syntax asks for text and nothing else; this gives a snippet
check boxes, lists, memos and spin controls, all obeying the same form rules
as every other EdSharp dialog. Sample definitions are in Samples\\Forms.

**The audit now checks every C# source for balanced braces.** It checked
EdSharp.cs and Inix.cs alone, which was enough until Lbc grew a class of its
own. Lbc.cs, Say.cs, KeyMap.cs and Web.cs are checked too.

**Snippet variables with more than one word in the label now work.** They
never had. The pattern that found them required the label to be a single run
of word characters, and a space is not one, so "%First participant=User%" was
invisible: no question was asked and the raw text was left in the finished
document. Of the eleven snippets that use variables, the three Mermaid ones
were affected, every variable in them but one. A label may now hold anything
except a percent sign, an equals sign or a line break.

**A value with vertical bars in it is now a list to choose from.** Writing
`flowchart %Direction=TD|LR|BT|RL%` gives a list box with TD selected instead
of a box to type into. This is the only addition to the syntax. Mustache and
Jinja braces were considered and set aside: they collide with the shell,
PowerShell and LaTeX snippets EdSharp already ships, and a template engine
would be a large dependency for a feature whose whole job is to ask a few
questions.

**Snippet dialogs follow the Homer form rules.** Every field now takes its
Alt letter from the start of a word, and no two fields in one dialog share a
letter; previously an ampersand was pushed in front of whatever the label
happened to be, so two fields starting with the same letter both answered the
same key. The rule moved into Lbc, where the button row already kept it, so
buttons and fields cannot come to different conclusions. Every field also
carries a focus tip, which is what F1 reads out.

**Snippets are saved to the Homer standard.** Save Snippet wrote plain ASCII
text as ANSI with no byte-order mark; it now writes UTF-8 with one and CRLF
endings, which is what the reader detects most reliably. Reading was already
correct, through the Ude detector. Two kinds of file take no mark: those the
command interpreter runs, and .gitignore and .gitattributes, where git reads
the mark as part of the first pattern so that line silently stops working.

**Mermaid diagrams are checked for accessibility.** Check Markdown, Alt+F9,
now looks inside a fenced mermaid block rather than skipping it, and applies
the checklist published by Princeton University Library: a diagram wants an
accessible name and a detailed description, should not set a theme in its
init block, should have its colours checked three ways if it sets any, and
should have a heading before it when a page holds several. The reason these
matter is that Mermaid does not tell assistive technology how its nodes
connect, so the description is not a caption for the picture -- for some
readers it is the picture.

The ten shipped snippets prompt for the name and the description first, so
the accessible version is the one that costs nothing extra, and seven new
ones cover class, state, entity relationship, Gantt, mindmap, timeline and XY
chart diagrams. A new Samples\\Mermaid folder holds one short example of each
alongside a page explaining the five rules. Every snippet and every example
was checked against the new rules and reports nothing.

**EdSharp is now under the MIT License.** It was released under the GNU
Lesser General Public License from 2007 through version 5.0. The MIT terms
ask less of anyone who wants to build on the code: use it, change it, ship it
in something of your own, including something you sell, as long as the
copyright notice goes with it. The full terms are in License.md, which also
names the parts of EdSharp that other people wrote and that keep their own
licenses -- the Ude encoding detector under the LGPL, the 2htm extractor in
the Convert folder, and the libraries and tools EdSharp fetches rather than
carries. Earlier releases stay under the terms they were published with.

**The working folder and the repository were separated properly.** What the
repository carries is now decided in one place, repoPolicy.py, read by both
the tidy script and the audit so they cannot disagree: a file belongs because
EdSharp_Setup.iss names it or because repoPolicy names it as a build file,
never because of what its name looks like. A pattern that admitted any
markdown or web page at the top of the folder had been quietly keeping saved
web pages, old mailing list messages and abandoned drafts in the repository
while every report said it was clean. Reference material now lives in a notes
folder that git ignores wholesale, the audit fails the build when anything
unnecessary is tracked, and a new restoreMissing script brings back any
needed file that has gone missing from the folder and the current commit
alike.

**The JAWS scripts are in the repository at last.** An ignore entry naming
the scripts folder, matched with regard to case where Windows does not, had
kept them out for years, so a fresh clone built an EdSharp that offered JAWS
users nothing. Two new audit checks guard the arrangement: the script sources
must be present to ship, and no compiled .jsb may be shipped, since a
compiled script belongs to the JAWS version that compiled it and each
installed version compiles its own.

## 26 August 2026 -- version 5.0, out of beta

The beta released earlier this year invited people to try EdSharp again after
a decade. What they reported, and what testing found, shaped everything below.
Each entry says what changed and why.

**Documents convert, and keep their shape.** Plain text, Markdown and HTML are
supported as both input and output, alongside Word, PowerPoint, spreadsheets,
rich text and web pages. PDF was rebuilt: it now goes through a free reader
that keeps headings, lists and tables, so a converted PDF can be navigated by
block rather than read as a wall. The route that depended on Microsoft Word's
PDF reflow is gone.

**Spell check and thesaurus without Microsoft Office.** F7 uses Hunspell, with
a dictionary that ships in the box, and walks the document one misspelling at
a time the way Compile walks errors -- word spoken and spelled, position in
the pass announced, suggestions in an editable box. Shift+F7 uses WordNet,
grouped by meaning. The Windows spell checking service is a fallback, and Word
remains an option; neither is needed. Along the way the Windows interfaces
were got right by asking the object which ones it supports and using whichever
it accepts, after three rounds of failures that no error message explained.

**Compilers arrive configured.** Picking a compiler now brings its compile
command, its error pattern, the output to abbreviate, its comment prefix, its
indentation and its interactive shell. Python, JavaScript through Node, C#
with the compiler inside Windows, PowerShell, JAWS script and JScript .NET
ship configured; nine unmaintained or unverifiable entries were retired, and
VBScript joined them when Microsoft began removing it from Windows. Compile
speech starts at the earliest error in the file rather than the first one
printed, with the caret placed by reading the tool's own marker.

**A console for writing snippets.** Control+Shift+G opens a prompt with the
editor window and its text box already in scope. The JScript one is the
Interactive JScript program of 2010, recovered from a damaged archive,
rewritten in Camel Type and given the editor it never had. The C# one compiles
each line with the compiler Compile uses and loads it into the running editor,
which is what lets it touch the live document.

**AI on the machine, not on a server.** F12 asks a question, sending the
document when the wording refers to it and not when it does not; Shift+F12
always sends it. A source file goes to a coding model when one is installed.
Alt+Shift+F7 translates between eighteen languages, using a better model when
one is installed. The old translation command, which called a web service
withdrawn years ago, is rebuilt on this.

**Gathering and batch work.** Append from Clipboard turns a window into a
collector for research from several sources. File Find builds a list of paths
you can edit; Transform Files applies search and replace tasks to every file
in it. Regular expressions run through find, replace and the two commands that
extract matching text into a new document.

**Tutorials by role**, opened with Control+Shift+F1: twelve of them, from
Python developer to web researcher, each naming the settings and keys that
matter for that work rather than describing the program in the abstract.

**Speech that does not repeat itself.** A screen reader already announces
window titles and the focused control; EdSharp now leaves those alone and
speaks only what it alone knows. Messages go to one voice, never two. Key
Describer was finished: every command has a description, checked automatically
against the real bindings, and Alt+F4 leaves the mode and closes the program
rather than describing itself.

**A source audit runs before every build**, checking what a compiler cannot:
duplicate keys, access key collisions, undescribed commands, illegal patterns
in the compiler table, missing conversion scripts, unbalanced braces in the C#
and PowerShell sources, interface layouts that must match what Windows
publishes, public methods exposing private types, and bare type names from
namespaces the file does not import. Each check exists because something once
broke, and each now fails in a second rather than in a tester's hands.

**The installer explains itself.** Optional pieces are checkboxes that say
what they will do and how large they are, grouped by whether they install,
update or reinstall, alphabetical within each group, with the versions probed
behind the progress bar so the page appears at once. Nothing pauses for a
keypress, and one Results box at the very end reports every item by name.

## 23 August 2026 -- audit follow-up, applied on standing authority

Jamal authorized best-judgment implementation of the remaining items from
the 22 August documentation-and-code audit, with alternatives weighed and
the reasoning recorded. Before any of this is committed, the
prepareAuditFixes script marks the last released commit as the branch
snapshotBeforeAuditFixes_20260823, so one command reverts everything:
checking out that branch (or restoring single files from it) brings back
the exact pre-change code.

What changed, and the judgment behind each piece:

- Open Other Format's duplicate picker row is gone (EdSharp.cs,
  ConvertFile2String). When a real to-text converter exists for a format,
  the bare keep-the-extension entry -- which displayed as "txt" but opened
  the file raw -- no longer appears. The alternative considered was
  relabeling the bare row as its own extension; removal won because two
  rows meaning "convert to text" and "show raw source" under one label
  was the confusion, and raw opening already belongs to the ordinary Open
  command. When no converter exists, the bare row stays, and its raw-read
  fallback is exactly what its offer means.

- A blocked converter can no longer freeze EdSharp (EdSharp.cs,
  runShell). The hidden converter process now gets two minutes, and one
  still running after that is ended, letting the existing error dialog
  show the command line. The alternative -- moving conversion to a
  background thread -- was rejected for now as a larger rewrite with new
  failure modes; a bounded wait fixes the harm with eight lines.

- The conversion tables live in EdSharp.inix alone, under the policy:
  Pandoc directly wherever Pandoc reads the format; 2htm or the
  OfficeConvert utilities where it cannot (old Word, PDF through Word's
  PDF Reflow, PowerPoint, Excel); .cmd batch files only, never .bat.
  Entries whose tools were removed from Convert (braille through
  liblouis, HTML Tidy, WinHelp and WordPerfect through GetText) are
  tombstoned -- an empty value hides them everywhere, including stale
  copies in a user's old EdSharp.ini. Excel to Markdown goes through a
  CSV made by OfficeConvert, because Pandoc has no Excel reader. New
  routes: doc, pdf, ppt, and pptx to HTML and Markdown via 2htm, and rtf
  to HTML, Markdown, and text via Pandoc's RTF reader.

- The user guide matches the program again (EdSharp.md): two commands
  that no longer exist are out of the catalog, three malformed catalog
  lines are repaired, ten commands are newly documented (Preview
  Markdown and its browser twin, the three menu-only conversion
  commands, Say Braces, Hotkey Summary, Lookup Term, Translate Language,
  and Tutorial), and the braille back-translation promise is replaced by
  the truth: braille files always open raw, their converters having been
  retired with their tools.

- The build keeps the documentation pairs fresh (BuildEdSharp.ps1). Every
  git-tracked root Markdown file regenerates its .htm through Pandoc when
  the Markdown is newer or the .htm is missing. Tracked-only is the
  judgment: personal notes living in the same folder must never sprout
  .htm files. The alternative -- a separate regeneration script -- was
  rejected because a manual step is a step someone forgets, which is how
  the shipped EdSharp.htm drifted behind EdSharp.md in the first place.

- The JAWS scripts join the repository (prepareAuditFixes runs
  git add -f Scripts). A fresh clone previously built an installer with
  no JAWS scripts at all, because the folder existed only on the
  development machine and the repository's ignore rules -- which treat
  installer wildcards as permission, not desire -- would never add it.
  The forced add was chosen over editing .gitignore because it is one
  action, leaves the protective ignore rules intact for future strays,
  and is permanent: files already tracked stay tracked.

Reverting: git checkout snapshotBeforeAuditFixes_20260823 restores the
whole pre-change state; git checkout snapshotBeforeAuditFixes_20260823 --
EdSharp.cs (or any single path) restores one file.

## Earlier in August 2026

- v5.0.20 restored a working EdSharp after the assembly-name collision
  era: the C# sources compile into one EdSharp.exe, and EdSharp.dll is
  the JScript .NET evaluator built from EdSharp.js, loaded by reflection.
  Menu items may deliberately have no hotkey; a blank key means
  menu-only. The installer gained a single consolidated setup log, a
  script-based JAWS install running as the original user, and a Results
  box reporting observed facts. Releases v5.0.11 through v5.0.19 ship
  executables that cannot start and should not be installed.
