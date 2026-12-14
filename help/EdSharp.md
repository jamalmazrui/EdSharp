# EdSharp User Guide

EdSharp\
Version 5.0 beta\
June 2026\
Copyright 2007 - 2026 by Jamal Mazrui\
MIT License\

## Contents

- [Description](#description)
- [Installation](#installation)
- [Editing](#editing)
- [Navigating](#navigating)
- [Querying](#querying)
- [Managing Files](#managing-files)
- [Invoking Scripts](#invoking-scripts)
- [Working with Structured Text](#working-with-structured-text)
- [Word Processing](#word-processing)
- [Making Office Files](#making-office-files)
- [Doing Math](#doing-math)
- [Programming](#programming)
- [Scripting Add-Ins](#scripting-add-ins)
- [Miscellaneous](#miscellaneous)
- [Hotkey Summary](#hotkey-summary)
- [Development Notes](#development-notes)

## Description
EdSharp is a full featured text editor that is friendly, powerful, and open source.  It uses a standard Windows interface for an application that supports multiple document windows.  Though intended for sighted users as well, it seeks to enhance productivity for users of the JAWS, NVDA, and Narrator screen readers by automatically verbalizing relevant information.  These speech messages supplement default speech heuristics, providing confirmation or results of commands without the need for manually interrogating the screen.  Speech is delivered to JAWS or NVDA directly through the screen reader's own interface; otherwise EdSharp raises a standard accessibility notification, which Narrator and other compatible screen readers announce.

EdSharp is written in the C# language, pronounced C Sharp. It follows the "Homer editor interface," which first grew up with an editor called TextPal.  The same interface was also built into HomerKit, a package of JAWS scripts and tools.  EdSharp 5.0 is built AnyCPU on the .NET Framework 4.8, so it runs as a native 64-bit program on both the Intel and AMD (x64) and the ARM (ARM64) editions of Windows.  The .NET Framework 4.8 comes with Windows 10 and 11, and is a free download from Microsoft for older systems.

Almost every EdSharp command may be done through a mnemonic keystroke, as well as a menu or mouse operation.  These commands begin with the standard keys available in Notepad or most Windows-based editors.  EdSharp then adds many beneficial features.  Optional scripts for some screen readers provide further fine tuning of the speech interface for those users.

## Installation

The last page of the installer offers optional parts as checkboxes. Each is marked or not according to what EdSharp itself gains from it. Python and the document tools, which give rich PDF conversion and the thesaurus, are marked: together they take about 155 megabytes, and every user benefits. Git with the GitHub command line, Node.js, and Ollama with its chat model are not marked. Each serves a real feature, but each serves some people and not others, and Ollama alone takes about three gigabytes.

The boxes are in order of what they will do: those that install something come first, then those that update something, and last anything already current, offered only for repair. Each label says whether its tool is missing, out of date or already current, with version numbers. They run after you press Finish, each in its own window that shows progress and closes when it is done. None of them ever waits for a key press. When they have all finished, one Results box reports everything: the JAWS scripts, the NVDA add-on, pandoc, and each optional install by name. It says what is installed and which version, or what to run later for anything that is not. The summary is saved as EdSharp_setup_summary.txt in the logs folder under your local application data. You can see it again at any time by running summarizeSetup.cmd from the program folder.

The installation program for EdSharp is called EdSharp_setup.exe.  When run, it asks for a program folder, the default being\
`C:\Program Files\EdSharp`
The installer also creates a program group for EdSharp on the Windows Start menu, with choices to launch EdSharp, read the documentation, or uninstall.  Other choices set or clear a link between EdSharp and files with a particular extension, such as .txt or ini.  Binary formats such as `pdf or .pptx may also be linked to EdSharp, so that they are converted to text when opened from Windows Explorer.

After installing EdSharp, the setup program shows several checkboxes.  One offers a set of JAWS scripts that fine-tune EdSharp's speech in a few ways nothing else could.  If you installed the scripts and later want JAWS to behave as usual instead, turn them off in the "Manage Application Settings" dialog, on the Options menu of JAWS.

Another checkbox sets Alt+Control+E as a key for the whole system, tied to the EdSharp shortcut on the Windows desktop.  If this key clashes with another shortcut, go to the EdSharp shortcut or the other one on the desktop and press Alt+Enter for its properties. Then change its shortcut key to something else, or leave it blank.

An additional checkbox opens this manual in the default web browser.

EdSharp may be safely installed over previous versions.  The About option from its Help menu, or Alt+F1 key, indicates the current version number and release date.  The History of Changes command, Control+Shift+F1, summarizes fixes and improvements over time.  Shift+F1 says what the control with focus does; in a pick list, such as Recent Files or List Favorites, it says what the item you are on is, such as a file's size and when it changed.

EdSharp's features fall into these kinds of activity: editing, navigating, querying, managing files, invoking scripts, working with structured text, word processing, programming, doing math, and others.

## Editing
### Selecting, Copying, and Pasting
As usual, you may press Control+C or Control+X to copy or cut selected text to the clipboard.  EdSharp tries to make an an intelligent guess when no text is selected.  In this case, the current line is assumed .  Press Alt+C or Alt+X to perform a copy or cut operation that appends rather than replaces text on the clipboard.  If the previous clipboard text did not end with a line break, EdSharp inserts one before the appended text.

An alternative way of selecting text uses F8 to mark the start of a selection.  Navigate to the end point by whatever means (arrow keys, find command, etc.) without having to hold down the Shift key.  Note that the caret should be placed one position past the last character to be selected.  Press Shift+F8 to select text from the start position.  EdSharp says the number of characters selected.  You may subsequently select between the same positions again with Control+Shift+F8, or return to the start position with Alt+Shift+F8.

As usual, Control+A selects all text.  Control+Shift+A clears any selection.  Press Control+F8 to copy all text to the clipboard with a single command.  Control+V pastes clipboard text at the cursor position.  Control+Shift+V pastes as Markdown: when you have copied from a web page or a Word document, the headings, lists, links, emphasis and tables come in as Markdown rather than as bare text.  If the clipboard holds only plain text, it is pasted as Control+V would, and EdSharp says so.  Control+Shift+M, Merge File, inserts the content of another file instead.

Press Control+Space to select a chunk of text at the cursor position.  A chunk is defined as a contiguous sequence of non-space characters.  It may be more than what the hotkey Control+Shift+RightArrow selects, since such word movement commands stop at punctuation marks.  Press Control+Space again to extend the selection to the next chunk.

The Append From Clipboard command, Alt+7 (think of append and the ampersand on that key), is like the "paste board" feature of the NoteTab editor.  When this mode is on for a document, each piece of text copied to the Windows clipboard is also pasted into that collecting document, whether it came from another program or from another document open in EdSharp. The document is then saved to disk automatically.  EdSharp beeps to confirm it.  Text copied within the collecting document itself is not appended, so copying part of that document does not copy it back into itself.  The pieces are separated by a section break, so you can move among them with Next Section (Control+F6) and Previous Section (Control+Shift+F6).  So the feature is a handy way to collect and save information from programs that have no way to append on their own.  When you are done, turn the mode off with the same command, Alt+7.

Press Control+Z to undo the last editing operation, or Control+Shift+Z to redo it.

Press Control+N to start a new document, or Control+Shift+N to initialize one with text on the clipboard.

### Replacing
Press Control+R to replace text and hear the number of matches.  Press Control+Shift+R to replace with a "regular expression" -- a complex but powerful syntax that permits almost any transformation of text.  EdSharp replaces within selected text, or all text if there is no selection.  Press Control+Shift+E to extract parts of text based on a regular expression.  The matching parts are placed in a new editing window separated by a section break sequence of characters.  EdSharp uses regular expressions of the .NET Framework, explained in [Microsoft's .NET regular expression reference](<https://learn.microsoft.com/en-us/dotnet/standard/base-types/regular-expression-language-quick-reference>).

Press Alt+Shift+P to copy the full path of the current file to the clipboard, so you can paste it into other programs' dialogs.  Use the Path List command, Control+Shift+P, to make a list of files in a new editing window.  EdSharp asks for the folder to open, and then for the extensions to include, based on the files it finds there.  The new window holds the full path of the first file, then just the file names on the lines after it, since they are all in the same folder.

### Changing Case
Press Control+U to convert the current character or selected text to upper case, or Control+Shift+U to lower case.  Alt+U converts to proper case, putting the first letter of each word in upper case and the rest in lower case.  Alt+Shift+U inverts case, converting lower case characters to upper case and vice versa.

The Yield Encoding command, Alt+Shift+Y, converts all or selected text by a particular character encoding.  If text from a file or the clipboard looks wrong in EdSharp, you can tell it to read the text by a different encoding: ASCII, Latin 1, UTF-7, UTF-8, UTF-16, UTF-32, or one of over 100 others you pick from a list.  You can also choose a conversion that puts the Unicode number of each character on a line of its own.  This helps you find characters that do not print.  The command replaces all or selected text, so copy it to a new document window first if you want to keep the original.

Use the Quote Lines command, Control+Q to add an email quote sequence (> ) at the start of the current or selected lines.  Control+Shift+Q removes this sequence, as well as any other leading space or tab characters.  

F2 prompts for a character to insert based on its numeric value in the Unicode character set.  The number should have four hex digits (base 16).  This command is useful for inputting a character that does not have a corresponding keystroke.  You can specify a decimal (base 10) number instead by preceding it with the letter d.  For example, the ellipses symbol (...) may be specified either in hex as 2026 or in decimal as d8230.

Press Control+Shift+J to join lines of all or selected text.  A sequence of any number of spaces followed by a hard line break is replaced by a single space.  However, consecutive line breaks denoting a paragraph break are not effected.  Generally, the purpose is to word wrap paragraphs that contain unnecessary line breaks, e.g., text received in an email message.

The reverse command is Hard Line Break, Control+Shift+H.  It lets you specify the maximum width of lines in all or selected text.  EdSharp prompts for the number of characters allowed before a line break, defaulting to the number currently found as the width of text.  Generally, the purpose is to format text for a display that does not automatically word wrap.

### Comparing and Sorting
Several commands help you compare and sort textual items.  The LimitItem setting in the Edit Settings dialog specifies the divider between items, which is a hard line break by default (\n) -- lines are unwrapped for this purpose.  Use the Trim Blanks command, Control+Shift+Enter, to eliminate space or tab characters at the start and end of a line in the current line or selected text.  Consecutive blank lines are also reduced to a maximum of two.

Use the Order Items command, Alt+Shift+O, to alphebetically sort lines in all or selected text.  Press Alt+Shift+R to reverse the order of all or selected lines (you may think of a reverse order from Z to A).  Use the Keep Unique Items command, Alt+Shift+K, to eliminate duplicate lines from all or selected text.  EdSharp ignores case when comparing lines in these commands.  

Press Alt+Shift+N to number lines in all or selected text.  EdSharp prompts for the starting number, defaulting to 1.  Each line is then prefixed by a consecutive number, period, and space.  Blank lines are ignored.

Two commands produce text in a new window after comparing sets of lines.  Lines above the cursor are considered the first set, and the rest are considered the second.  Use the List Different Items command, Alt+Shift+L, to get lines that are in the first set but not the second.  Use the Query Common Items command, Alt+Shift+Q, to get lines that are in both.  These commands ignore blank lines but are case sensitive.

### Deleting
As usual, Delete (without a selection) deletes a character in the forward direction, and Backspace deletes backward.  Control+Delete deletes forward by a word, and Control+Backspace deletes backward.  Control+Shift+Delete deletes from the cursor to the end of the line, and Control+Shift+Backspace deletes from the cursor to the start of the line.  Alt+Shift+Delete deletes from the cursor to the end of the document, and Alt+Shift+Backspace deletes from the cursor to the top of the document.  Alt+Backspace deletes the current line.  Control+D deletes the current hard line (past wrapping to the next hard line break).  Control+Shift+D deletes the current paragraph (past one or more blank lines).  After deleting, EdSharp reads the new character, word, or line at the cursor.

Press F7 to spell check all or selected text.  Use the Look Up Synonyms command, Shift+F7, to look up synonyms for the word at the cursor position, each with its meaning, followed by its antonyms, the words of opposite meaning.  Find Anagrams, on the Misc menu and the Context Menu (Shift+F10), lists the words spelled with exactly the letters of the word at the cursor, or of letters you type; Insert puts the one you pick at the cursor, and Copy puts it on the clipboard.  Look Up Synonyms and Find Anagrams use WordNet, a free word list that installPdfTools.cmd in the EdSharp folder installs; the Thesaurus setting can make Look Up Synonyms use Microsoft Word instead.

## Navigating
Press Home or End to go to the start or end of the line, and automatically hear the character there.  Press Alt+Home or Alt+End to go to the first or last non-blank character of the line.  Press Control+Home or Control+End to go to the top or bottom of the document, and automatically hear the line there.

As usual, Control+F finds text in a forward direction.  Control+Shift+F reverses the search.  Alt+F3 or Alt+Shift+F3 search forward or backward for either the chunk at the cursor or selected text.  Control+F3 or Control+Shift+F3 prompt for a regular expression for searching forward or backward.  F3 or Shift+F3 searches forward or backward for the last target, which may be either standard text or a regular expression.  If a search is successful, EdSharp reads the matching line automatically.

The text you type in the Find or Replace dialogs can include tokens that stand for characters that do not print.  This is the syntax used for strings in the C programming language and its relatives.  The common tokens are a backslash and a letter: \r for carriage return (ASCII 13), \n for line feed (ASCII 10), \t for tab (ASCII 9), and \f for form feed (ASCII 12).  With them you can search for text at, say, the start or end of a line (use \n for a line break in EdSharp).

The cost of this flexibility is that a backslash or a quote must have a backslash before it when you mean it literally, not as part of a token: \\ for a backslash and \" for a quote.  Doubling characters can be awkward with search terms such as a file path, so EdSharp lets you start the term with an @ character. Everything after it is then taken literally, not as possible tokens.  For example, to search for a file name in the document, you could enter\
`@c:\temp\temp.txt`
rather than\
`c:\\temp\\temp.txt`
To search for text that itself begins with the @ character, put a backslash before it. For example, `\@domain.com` follows the user name in an email address.

Press Control+G to go to a percentage point in the document, or Control+J to jump to a line number.  F3 or Shift+F3 does either one again, as it repeats a search, until another search runs.  A column number may be specified after the line number and a comma.  If no line number is specified before the comma, EdSharp jumps to the column on the current line.

Press Control+RightArrow or Control+LeftArrow to read by word -- stopping at embedded symbols.  Press Alt+DownArrow or Alt+UpArrow to read by sentence.  Press Control+DownArrow or Control+UpArrow to read by paragraph.  Press Alt+LeftArrow to go back to the window you were in before, and Alt+RightArrow to go forward again, as in a web browser and every Homer program with windows.

## Querying
Use the Address command, Alt+A, to hear the line, column, and percent position of the cursor in the document.  Say Position, Alt+Delete, says the same three things as DbDo, FileDir and HomerView do on that key, and it counts lines in the text itself: with word wrap on, a long paragraph is still one line.  Press Alt+P to hear the full path of the file on disk.  Use the Yield command, Alt+Y, to hear the number of characters, words, and lines contained in all or selected text. Press Alt+Y again to hear more: paragraphs, sentences, about how long the text takes to read, its reading grade, and how many sentences run past 30 words.  Press Alt+Z to hear whether the document has been modified from the version on disk, or press it again to check its character encoding.

With JAWS's desktop layout, JAWS+A says the Address while you are in a document, as Alt+A does; in a dialog it does what JAWS always does, and in the laptop layout JAWS+A is Say All, as always. DbDo and FileDir answer JAWS+A with their own address. JAWS's key for where the cursor is, Alt+Delete, already says EdSharp's position.

Press Alt+F8 to hear the whole document without moving the cursor.  Use the Quote Clipboard command, Alt+Apostrophe, to hear the textual content of the clipboard, or its spelling if this key is pressed again.  To hear the time, use your screen reader's own key: Insert+F12 in JAWS or NVDA; pressed twice, it gives the date.

Press Shift+Space to hear selected text.  Press Shift+Backspace to hear the chunk of text at the cursor.  Press Shift+F4 to hear the titles of open document windows.  If the same key is pressed again without moving the cursor, the text is spelled instead.

Press Control+Shift+Y for the "yield," or number of results matching a regular expression, which you specify.  This may be useful before using Control+Shift+R to replace text or Control+Shift+E to extract it.

## Managing Files
As usual, press Control+O to open a file.  Press Control+Shift+O to open a file in a format other than plain text.  A converter is invoked based on the file extension.

EdSharp converts documents with the shared conversion code of the Homer kit, the same code every Homer app uses. A table beside the program, conversions.inix, picks the way for each kind of file. Text comes straight out of Word, OpenDocument, Excel and PowerPoint files with no other program. Pandoc handles Markdown, web pages, e-books and rich text. A free PDF reader handles PDF. Microsoft Office is used only as the last resort, and an Alert box says so when it is missing. The Import section of your settings still adds targets the kit does not cover, such as MediaWiki and LaTeX, and any commands of your own.

For a format the kit does not cover, you can name a converter of your own in the Import or Export section of the settings file, through the Settings file button of Edit Settings, Alt+Shift+E. EdSharp runs it only when the kit has no way to convert that file.

To configure a converter, specify the command line for converting an extension from a source, non-text format to a target, text format.  The following variables may be used:\

- %ProgDir% = Full path of the directory containing the EdSharp.exe program
- %Source% = Full path of the source file
- %SourceDir% = Full path of the directory containing the source file
- %SourceName% = Name of the source file
- %SourceRoot% = Root name without extension of the source file
- %SourceExt% = Extension of the source file

The short path of a file or directory is used unless a variable includes a Long suffix, e.g., %ProgDirLong% or %SourceLong%.  Most utilities require long file names to be surrounded by quote marks, e.g., "%SourceLong%" syntax.  For technical reasons, if quotes are used within the command line, then a pair of quotes should also be added around it.  Variables for the Target file are like that of the source.

External converters distributed with EdSharp are stored in the Convert subfolder of the EdSharp program folder, e.g., in (default installation)\
`C:\Program Files\EdSharp\Convert`

A text format called Markdown is useful for various conversions, explained in the [Markdown article on Wikipedia](<http://en.wikipedia.org/wiki/Markdown>).

If EdSharp finds more than one converter available for a file extension, you are prompted which one to use.  If a converter entry does not contain the digit 2 and another extension, it is assumed to be .txt.

Use the Open Again command, Alt+O, to reload the current file from disk.  Press Alt+R to open a file from the list of those recently used.  Use the FileFind command, Alt+Shift+F, to pick a file from a list of those containing text and matching wildcards that you specify.  Multiple wildcard patterns are possible, separated by a vertical bar (|) character, e.g.,\
`*.txt|catalog*.htm`

### Handling Favorite Files and Bookmark Positions
Press Control+L to add the current file to the list of favorites.  Press Control+Shift+L to remove it from that list.  Press Alt+L to list favorites and open one.  If a bookmark is set, EdSharp automatically goes to it and says the percent position in the document.  Also, if the word wrap or guard setting is different than when the file was designated as a favorite, EdSharp restores that setting and says so.  This command opens a file verbatim, assuming that you had set it as a favorite to edit it literally, e.g., a .htm file you are developing.  When a file is opened from Windows Explorer or the recent files list, on the other hand, EdSharp automatically converts it to plain text if an import converter is configured for its extension.

Press Control+K to set a bookmark at the cursor position.  If the current file has a single bookmark, Alt+K goes to it.  If more than one, a list of bookmarked lines is presented, with focus on the next one ahead of the cursor position.  Thus you can sequentially visit bookmarks by pressing Alt+K and Enter.  Control+Shift+K clears a bookmark at the cursor position.  To clear all bookmarks at once, press Control+Shift+L to remove the file from the list of favorites -- since a bookmarked file is automatically considered a favorite.  If you want to keep the favorite status without any bookmarks, then press Control+L to set the file as a favorite again.  EdSharp tracks and restores the bookmark, word wrap, and guard settings of each file opened.

### Saving
As usual, press Control+S to save.  Press Control+Shift+S to Save As, giving the document a new name in EdSharp and on disk.  Press Alt+Shift+S to save a copy of the document under a different name while keeping the original name in EdSharp.  

When saving text to a file, EdSharp checks whether any character has a Unicode number greater than 255, which means that more than one byte is needed to represent it.  If so, the file is saved with a UTF-8 encoding, the most common form of Unicode for storing files on disk.  Otherwise, the default encoding of the computer is used, e.g., Latin 1.

Control+Shift+X saves a file in another format.  The built-in choices are ASCII format, which removes characters with ANSI codes above 127; Mac format, whose line break is \r; and Unix format, whose line break is \n.  It also offers .htm and .rtf, and .doc, the 1997 Word format, through the kit's shared conversions; only Microsoft Word can write a .doc file, so that choice needs Word.  You can add other converters by editing the Export section of the settings file: press Alt+Shift+E, Edit Settings, then its Settings file button.  The syntax is like that of the Import section, explained elsewhere.  The Other choice lets you pick a character encoding for the new file, from a list of over 100.

Use the Run command, F5, to run the current file as if you had typed its name in the Windows Start, Run dialog.  It is also like pressing Enter on its name in Windows Explorer, which opens it with the program linked to its extension.  For example, pressing F5 when the current document is a .htm file opens it in your web browser.

Press Shift+F5 to execute a file path, email address, or web URL at the cursor position.  If text is selected, it will be used instead -- after removing any line break characters.  You also have a chance to adjust it before execution.

Use the Mail command, Control+M, to send the current file by email: its text goes in the body, and the file is attached when it is saved on disk.  The command invokes a Windows feature similar to the "Send To" feature of Microsoft Word.

  Press Shift+F2 to rename the current file, both in EdSharp and on disk.  Press Alt+Shift+D to delete it.

Press Alt+Backslash to open Windows Explorer in the folder of the current file, or Control+Backslash to open a command prompt there.  Show in FileDir, Control+Shift+Backslash, opens FileDir with the current file selected, as the same key in DbDo shows its database; save a new file first.  Besides the current folder, which it offers first, the dialog that comes up also lets you open the EdSharp program folder, data folder or script folder.  It also lets you create a new folder.

Press Alt+0 to verify the current compiler and folder of EdSharp.  Control+0 lets you change the current folder to one containing recent or favorite files, which are put in a list.  Press Control+Shift+G to change to a special folder of Windows, e.g., My Documents.  These commands may be more efficient than navigating the standard Windows open file dialog, invoked with Control+O.

## Invoking Scripts
Press Alt+S to save all or selected text to a file that may be conveniently pasted into other documents.  You may give the file a descriptive name and an extension appropriate for its content.  It is saved in a subfolder of the EdSharp data folder.  Each programming compiler or interpreter may have its own set of scripts.  The subfolder name is the same as the current value of the Pick Compiler command, Control+Shift+F5.  If no compiler has been chosen, the "Default" subfolder is used.

Press Alt+V to pick one of the available scripts and paste it into the current document.  This command lists scripts in the Default script folder, as well as those in the folder associated with a Compiler being used.  This lets you have a set of scripts that are available regardless of the programming language in use.  

A script collection grows over the years, so each row in the list says where its script came from. A name alone means the Default folder. A name followed by a language in parentheses means that language's folder. A name followed by "shipped" means a script that came with EdSharp, not one you saved. The name still comes first in each row, so typing part of a name finds it as before. Scripts are divided by compiler on purpose, which keeps a large collection manageable. Save a script while a compiler is chosen, and it belongs to that language; save it with no compiler chosen, and it is available everywhere.

Use the Edit Script command, Alt+Shift+V, to open a script file in EdSharp to read or edit it, rather than run it. It was called View Script; DbDo uses the same name and key.  You can also manage script files with the Open in Explorer command, Alt+Backslash, which opens Windows Explorer in the folder that holds them.

EdSharp runs a script with a .js extension as JScript .NET code.  Such a file can do almost anything in EdSharp, as the section about scripting explains.  For example, the "ul from selected.js" file makes an HTML unordered list from the selected lines of text.

A Non .js script may be either literal or an interpreted type.  A literal script is pasted completely.  An interpreted type is separated into an initial header line and remaining lines as its body.  The header line contains keywords, in lower case, that control how EdSharp processes the script.  At present, two interpreted types are defined:  html and text.  The type keyword must be the first word on the header line, and thus the first word of the script file.

The first body line of an HTML script is the name of an HTML tag.  Subsequent body lines are attributes of the tag.  An optional default value can follow the attribute name, separated by an equals sign (=).  Here is an example for the anchor tag:

html phrase
a
 href=
 name=
 target=
 class=
 title=
 src=

An attribute may contain \n or other nonprinting tokens.  It may be commented out with a semicolon (;) as the first character of the line.  

The "phrase" keyword tells EdSharp that the tag may be embedded in a paragraph, rather than creating a block with line breaks before and after.  Another keyword, "empty," would tell EdSharp not to add a closing tag like </a> when pasting (e.g., for the <br> tag).  

EdSharp pastes only those attributes that have values greater then zero in length as part of the opening tag.  To include an attribute with essentially no value, enter a space character for it in the dialog.  If text is selected when pressing Alt+V, it is surrounded by the opening and closing tags, and the cursor is placed afterward.  If there is no selection, the cursor is placed between the opening and closing tags.

Over 100 HTML scripts are distributed with EdSharp:  a collection of tags and attributes to serve common needs in developing web sites.  HTML and PHP page templates are also included.  You can modify or add to these, and are encouraged to submit ones you think would be useful to others.  

New .txt and .js script files are installed when you upgrade EdSharp.  The installer does not replace scripts that have the same names, though, so clear the folder yourself if you want a fresh set.  To do so, press Control+Shift+F5 and pick the HTML Tidy compiler. Then press Alt+Backslash and choose to open the script folder in Windows Explorer.  There, press Control+A and Delete to remove all the files in the folder.

With a text script, EdSharp pastes the whole body, after making any substitutions a keyword called "form" calls for.  This lets you put variable or constant tokens in the body.  A variable has percent signs around it, and an equals sign between its name and its default value.  For example, %City=%Silver Spring% is a variable named City, with the default value Silver Spring.  EdSharp makes a dialog that asks for the value of each variable it finds in the script body.  It then replaces the variables with the values you enter.  A script can use the same variable more than once, so you are asked for it once, and the value is used in several places.  Leave out the default value after the equals sign in the later uses, as in a %City=% token.

A few tokens are always defined.  %Date% is the current date and %Time% the time. %UserName% is your Windows user name, %UserFirstName% the first part of that name, and %UserLastName% the second part, if there is one.  You can change the date and time formats in EdSharp's configuration options, using the .NET Framework's DateTime format codes, which [Microsoft's DateTimeFormatInfo reference](<https://learn.microsoft.com/en-us/dotnet/api/system.globalization.datetimeformatinfo>) explains.

If a script header contains the "caret" keyword, EdSharp looks for a double caret sequence (^^) in the body, and positions the cursor (think of blinking caret) in that location after pasting.  An example text type script is called Letter.txt, located in the Default script folder.  Its content is as follows:

```
text form caret
%Date%

Dear %Customer=%:

Thank you for your purchase of %Product=Super Widget%.  ^^

Sincerely,
%UserName%
```

EdSharp notices that this is a text type script because of the first word of the file.  It finds two other keywords on the header line:  form and caret.  It creates a dialog with two edit boxes, prompting for the Customer and Product -- defaulting to Super Widget.  It substitutes the values entered, as well as date and user name constants.  After pasting, the cursor is positioned after the first sentence.

A section of the configuration file that supports scripts is called Tokens.  Each of these user-defined tokens is an expression in Microsoft JScript .NET:  a version of JavaScript explained in [Microsoft's JScript .NET reference](<https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-studio-2010/72bd815a(v=vs.100)>).

The EdSharp configuration file has three example tokens.  The CurrentDirectory token shows a call to a static method in the .NET Framework Class Library (FCL); this one returns the current folder of the EdSharp process.  The Signature token shows how to write a literal string; this one is a signature block of several lines.  The UnorderedList token refers to a JScript file called ul.js, which comes in the HTML script folder.

When EdSharp finds that a token refers to a file in the current script folder, it interprets the content of that file as JScript.  The ul.js example creates an unordered list element in HTML after prompting for the number of items to generate in the list.  Its content is as follows:

```
[Begin Content of ul.js]
var iCount = Interaction.InputBox("Number of Items:", "Input", "0")
var sTag = "<ul>\n"
var i = 1
while (i <= iCount) {
sTag += "<li>Item" + i + "</li>\n"
i++
}
sTag += "</ul>\n"
[End Content of ul.js]
```

User-defined tokens can go in a script that has the "form" keyword in its header.  They can also be typed in a document you are editing.  You can test a token with the Evaluate Expression command, Control+Equals, which works out the current line or selected text and puts the result on the line below.  The Replace Tokens command, Control+Shift+Equals, swaps token names for their results in all or selected text.

For example, you might press Alt+Shift+E for Edit Settings, then its Settings file button, and define a signature token as follows:

```
[Tokens]
Signature=("Sincerely,\nJohn Doe\nJohn.Doe@NiftyHomePage.com\n")
```

Then type %Signature% in your document where you want that to appear, and use the Replace Tokens command to do it.  Alternatively, put %Signature% in the body of a script containing the form keyword in its header, and paste that script with Alt+V.

## Working with Structured Text
Several commands work with a structured text document consisting of a table of contents that lists topics at the beginning of the document, followed by a section for each topic in the body.  Each topic in the table of contents is a line with the same text as the heading of its corresponding section.  A divider sequence of characters -- a line of 10 dashes followed by a form feed and line break, separates each section.  The next line after such a section break is the topic heading of the next section.  For an example of this structure, examine the EdSharp.txt file in the EdSharp program folder.  The default location is\
`C:\Program Files\EdSharp\EdSharp.txt`

Press Control+F6 to go to the next section and read its heading, or Control+Shift+F6 to go to the previous one.  When the cursor is on a topic in the table of contents, press F6 to go to its corresponding section in the body.  Press Shift+F6 to go from a section in the body to its topic in the table of contents.  Press Alt+F6 to search for a topic based on text within its heading.   The search starts at the beginning of the document.  Press F3, Search Next, to find the next match.

To create a structured text document, press Control+Enter to insert a section break at the cursor position, then type the heading of the next section.  Alt+T verbally confirms the topic of the current section.  Use the Text Contents command, Alt+Shift+T, to generate and prepend a table of contents to the current document.  The first line of the document becomes the first topic in the table of contents.  Each line of text after a section break becomes another topic.

You can change the LimitItem setting so that comparisons work on sections rather than lines of text.  For example, press Alt+Shift+E for Edit Settings, then Alt+S for the SectionBreak setting.  The text starts out selected, so press Control+C to copy it.  Then press Alt+L for LimitItem, Control+V to paste, and Enter to save the settings.  Now you can sort sections alphabetically with the Order Items command (Alt+Shift+O), reverse them with the Reverse Items command (Alt+Shift+R), or remove duplicates with the Keep Unique Items command (Alt+Shift+U).

### Mermaid Diagrams

A fenced code block whose language is mermaid holds a diagram written as
plain text: flowcharts, sequence diagrams, pie charts and more. The text
of the block is itself the accessible view, since a screen reader reads it
as structured text. When you convert or preview such a document as HTML,
EdSharp includes the mermaid script, so a real web browser draws the
diagram for sighted readers. The preview window inside EdSharp uses the
older browser engine built into Windows, which cannot run current mermaid,
so there the block shows as its source text. Ten scripts that come with
EdSharp insert ready outlines: flowchart, sequence diagram, pie chart,
class diagram, state diagram, entity relationship diagram, Gantt chart,
mindmap, timeline and XY chart. Press Alt+V, pick one, and answer the
prompts.

### Variables in a Script

A script asks you for the parts that change. Write a variable as a label
and a default between percent signs:

    A[%Start step=Start%]

When the script is inserted, a dialog asks for the Start step and offers
Start as the answer. The label may be several words. The same label used
more than once is asked about once, and your answer fills every place it
appears.

When the value holds vertical bars, it is a list to choose from rather
than a default, and the field becomes a list box with the first item
selected:

    flowchart %Direction=TD|LR|BT|RL%

Every field takes its Alt letter from the start of a word in its label,
and no two fields in one dialog share a letter. Press F1 in the dialog to
hear what each field is for.

A few variables need no answer because EdSharp knows them: %Date%, %Time%,
%UserName%, %UserFirstName% and %UserLastName%. Two carets, ^^, mark where
the cursor should land after the script is inserted.

### A Script That Describes Its Own Dialog

Variables ask for text. When a script needs a yes or no, one of six
choices, a number within a range, or several lines, it can describe the
dialog instead. Open the script with a block between `[[form]]` and
`[[end]]`, written in the same format as the sample forms in the
Samples\Forms folder: one section per control.

    [[form]]
    [Heading]
    control=combo
    range=
      Note
      Warning
      Caution
    [Wrap in a box]
    control=check
    value=1
    [[end]]
    > **%Heading%**
    >
    > ^^

Each answer replaces the control's name between percent signs in the rest
of the script, so `%Heading%` above becomes whatever was chosen. The
dialog is a real Lbc dialog: a trigger letter per field, a focus tip, F1
to hear them all, Control+Enter and Escape.

Both kinds may appear in one script. The form is asked first, then the
plain variables.

That the source text is the accessible view is not a convenience; it is
the reason for the care below. Mermaid does not tell a screen reader how
its nodes connect to one another, so a finished diagram may be announced
as a heap of labels in no useful order. Five things make a diagram
usable, and Check Markdown, Alt+F9, reports the first four.

- **Give it a name.** A title in the document's front matter names every
  diagram in the file, works for every diagram type, and shows to sighted
  readers as well. An accTitle line inside the diagram also names it, but
  does not display.
- **Describe it in full.** An accDescr line should say what the diagram
  shows, written as though the picture were missing. "A flowchart" is not
  a description.
- **Do not set a theme.** A theme in an init block overrides the automatic
  dark-mode handling that GitHub and other sites apply, and the result is
  usually unreadable in dark mode.
- **Check any colours three ways.** If you set themeVariables, look at the
  result with dark mode on, with it off, and with Windows High Contrast.
  Every mermaid theme has known contrast problems.
- **Give several diagrams a heading each**, so a reader can reach the one
  they want.

The scripts already follow all of this: each prompts for the name and the
description before anything else, so the accessible version is the one
that costs nothing extra. The Samples\Mermaid folder holds a short example
of each diagram type and a page explaining the five rules.

## Writing Markdown

Markdown is EdSharp's native format. It is plain text with a few marks for structure: a pound sign starts a heading, a hyphen starts a list item, two asterisks surround bold words. A screen reader reads every mark, so you always know exactly what is on the page, and Pandoc turns the same text into a Word document, a web page, an EPUB book or a PDF. A new file is saved as .md unless its content plainly belongs to another format, such as a web page or a JSON file, or you choose another type in the Save dialog. The ExtensionDefault setting holds that choice; set it to rtf or txt to change it.

The Write menu, Alt+W, holds the commands that type the marks for you. Each one speaks what it did, so you hear the result without reading the line again.

- Bold Text, Control+B: surrounds the selection, or the word at the cursor, with two asterisks, or removes them. With nothing to mark, it types a pair and puts the cursor between them; press it again after typing to step past the closing pair.
- Italic Text, Control+I: the same with one asterisk.
- Heading Level 1 through 6, Control+1 through Control+6: makes the current line a heading of that level. Press the same key again to make it a plain paragraph.
- Bulleted List, Control+Dash: starts each selected line, or the current line, with a hyphen. Press it again to remove the bullets.
- Numbered List, Control+Period: numbers the lines 1., 2., 3. and so on, counting each indent level on its own. Press it again to remove the numbers.
- Quote Lines, Control+Q, and Unquote Lines, Control+Shift+Q: in Markdown, put a greater-than sign before the first line of each paragraph, the relaxed block quote that needs no mark on the lines that follow.
- Insert Link, Control+K: asks for the link words and the web address, offering an address already on the clipboard.
- Insert Image, Control+Shift+I: asks for a description of the picture, which a screen reader speaks in its place, and the file or address. Leave the address empty to pick a file; its path is written relative to the document.
- Internal Link, Control+Shift+K: lists the document's headings and links to the one you pick, using the identifier that heading gets: Pandoc's, or GitHub's when MarkdownFlavor is GitHub.
- Table of Contents, Control+Shift+T: adds a Table of Contents heading with a nested list of links to the headings, or refreshes the one already there. ContentsDepth sets how many levels it lists; the default is 3. A document with no headings gets the older contents built from the first line of each section.
- Make Endnote, Alt+Shift+M: asks for the note, puts its number at the cursor and the note itself at the end of the document.
- Cite Source, Alt+Shift+C: asks for a citation key, offering the keys of the bibliography named in the front matter, and an optional page. Pandoc formats the citation and adds the reference list when you preview or export; GitHub shows it as typed.

The same menu previews the document (Control+F9), checks it for problems such as a heading that skips a level (Alt+F9), and runs its code blocks (Alt+Shift+F9). Copy Rich Text, Control+Shift+C, copies Markdown as formatted text, so it pastes into an email with real headings, bold and links.

Pandoc and GitHub both read what these commands type: bold, italic, headings, both kinds of list, the relaxed quote, links, images and endnotes. They differ in one thing, how a heading is named for a link. For a heading "3.5 Ways", Pandoc makes "ways", dropping the number in front, while GitHub makes "35-ways", keeping the number and dropping the period. The MarkdownFlavor setting decides which names Internal Link and Table of Contents use. Pandoc, the default, matches every web page and Word file EdSharp makes. Choose GitHub, with Control+F2 in Edit Settings, for a README or another page people will read on GitHub. Citations are Pandoc's alone; GitHub shows them as typed.

Why these keys: Control+B and Control+I are bold and italic in nearly every word processor and Markdown editor. The digit is the heading level, as in Typora and Obsidian. Control+Dash types the bullet itself, and Control+Period ends a number such as 1. Control+K is the link key of Word, Google Docs and Outlook, so it is kept even though K is not a letter of Insert Link.

The older rich text commands, such as Justify Text, Set Style and Say Styles, were retired with this change, since rich text is no longer the native format. EdSharp still opens a .rtf file and saves it with its formatting. Save Bookmark moved to Alt+Shift+B, and Next Indent and Previous Indent moved to Control+RightBracket and Control+LeftBracket.

## Making Office Files

EdSharp makes Word documents, PowerPoint presentations and Excel workbooks from plain Markdown, with no Office needed. You write in an ordinary text window, where every word is easy to read and edit, and EdSharp builds the Office file. The Office files it makes are built for screen readers: real headings, slide titles, table headers and a document language.

### Starting from a Template

Choose New from Template on the File menu. A list names each template and what it makes:

- **Document** makes a Word document (.docx): a title block, headings, bulleted and numbered lists, tables, a quotation and a footnote.
- **Presentation** makes a PowerPoint presentation (.pptx): a title slide, section slides, slides with bullets, two columns, a table and speaker notes.
- **Workbook** makes an Excel workbook (.xlsx): each table its own sheet, numbers Excel can add up, and formulas.

Press Enter on one, and EdSharp asks where to save the new file, in your Documents folder at first. It copies the template there and opens it. Each template explains itself in a note at its top, which does not appear in the Office file. Replace its words with your own and save.

### Making the Office File

Press Control+Shift+X, Export Format. For a file made from a template, the list opens on its format, docx, pptx or xlsx, so Enter makes it. You can export any Markdown file the same way, choosing the format yourself.

### What Each Format Takes from the Markdown

- **Word:** the title, subtitle, author and date at the top become the title block. Each line starting with one number sign becomes a Heading 1, two a Heading 2, and so on. Tables keep their header row, and a line starting `Table:` under a table is its caption.
- **PowerPoint:** one number sign starts a section with a slide of its own. Two number signs start a slide, and their words are its title, so every slide has a title a screen reader can find. Text between `::: notes` and `:::` becomes the speaker notes.
- **Excel:** each table becomes a worksheet named by the heading just above it. A cell holding a plain number, such as 1200 or 4.50, becomes a number; one with a leading zero, such as a zip code, stays as you typed it. A cell starting with an equals sign, such as `=SUM(B2:B4)`, is a formula when the line `formulas: yes` is at the top of the file.

In any of them, a table can also be written as records in a fenced block marked `inix`, one section a row, which is easier to edit when cells hold a lot of text. The Document template shows one.

### Your Own Templates

The Folder button of New from Template opens your own templates folder, in %LOCALAPPDATA%\EdSharp\templates\office. Any Markdown file you put there is listed too. A file with the same name as one that comes with EdSharp is listed in its place, so you can copy a template there and change it into your own house style. Updates to EdSharp never touch that folder.

## Doing Math
You can press Control+Equals to evaluate mathematical expressions in JScript code, either on the current line or in selected text.  Control+Shift+F12 goes to another, more interactive environment, such as the interactive console of Python or iPython.  The latter is particularly useful for learning the library of the .NET Framework and testing expressions that may be incorporated in programming code, including EdSharp scripts.  It may also be used as a simple, speech-friendly calculator.

Alternatively, the GoToEnvironment setting could be configured for a computer algebra system such as [Maxima](<http://Maxima.SourceForge.net>),
or [Axiom](<http://Axiom.SourceForge.net>).

### LaTex
EdSharp includes support for the LaTeX language (pronounced La Tech).  This is a common language used for typesetting, especially for scientific publications.  About 30 sample LaTeX scripts, ending in a .tex extension, are distributed with EdSharp.  You can convert from LaTeX to RTF and vice versa.  To fully work with LaTeX, install the open source [MiKTeX](<http://www.miktex.org>) package for Windows.

With that installation, EdSharp's LaTeX compiler option lets you check and correct syntax.  You can then export to PDF or to XHTML containing embedded MathML, the standard for mathematics on the web.

### Math That Reads Aloud

Mathematics written the LaTeX way, between dollar signs, becomes real math in a web page rather than a picture of math or a row of symbols.  Convert a Markdown document to HTML with the Convert command, and Pandoc turns the mathematics into MathML.  A screen reader then reads the expression and lets you walk through it a piece at a time, instead of announcing it as one flat string.

Nothing needs to be installed for this.  Every major browser has drawn MathML itself since 2023.  NVDA reads it from version 2025.1, and from 2026.1 it carries MathCAT, the speech and braille engine for math, with no add-on to fetch.  JAWS reads it from its 2026 releases.

Older advice, including older editions of this guide, told you to install MathPlayer and open the page in Internet Explorer.  Both are gone -- MathPlayer has not been developed since 2017 and Internet Explorer is retired -- and neither is needed now.

Until 30 August 2026 EdSharp's conversion asked Pandoc for MathJax instead, which fetched a large script from the internet each time a page opened, so the mathematics did not read at all without a connection.  The conversion now asks for MathML, which is part of the page itself.

## Programming

### The Settings Follow the File

Open a Python file, and EdSharp becomes a Python editor. F5 runs it through
Python, Alt+PageDown steps from one definition to the next, a quoted line
starts with a number sign, indentation is four spaces, and Alt+V offers the
Python scripts. Open an XML file in the next window, and all five change
again.

Until August 2026 they did not. The compiler was one setting for the whole
program, changed only by the Pick Compiler command, Control+Shift+F5. With
C# chosen, a Python file compiled with the C# compiler, part navigation
looked for C# declarations, and comments were quoted with two slashes. The
only cure was to remember to change it at every switch of file.

Nineteen languages are set up: C#, Python, JavaScript, PowerShell, JAWS
Script, JScript .NET, Visual Basic .NET, VBScript, XML, JSON, HTML,
Markdown, Inix, Batch, SQL, LaTeX, Perl, PHP and Ruby. Sixty file
extensions are shared out between them.

A file whose extension no language claims changes nothing, so a plain text
document leaves the last choice in place. Pick Compiler still overrides for
the file that wants another language's treatment. To turn the whole
arrangement off, set FollowDocument to 0 in the Options section of your
settings.

To claim an extension yourself, add a line to the CompilerExtensions
section of your own EdSharp.inix, such as `pyw=Python` or `vue=HTML`.

### Checking Without Running

F5 reports what is wrong before anything runs, where the language allows
it. Seven languages use a compiler that is already on a Windows machine
or comes with the program. They are C#, Visual Basic .NET and JScript .NET,
through the .NET Framework; PowerShell, through itself; and XML and JSON,
through readers Windows already has. Six more use the checker that comes
with their language, when it is installed: Python, JavaScript through node,
Perl, PHP and Ruby through their own syntax-only switches, and LaTeX through
MiKTeX. Markdown has a command of its own instead, Check Markdown, Alt+F9.

Three have no check, and it is worth knowing why rather than wondering.
The Windows command interpreter offers none. VBScript has none that does
not also run the program, and running a script to find out whether it
parses is not a check. HTML has none worth having, because a browser
accepts almost anything.

### Moving by Blocks

Alt+PageDown goes to the next meaningful block, and Alt+PageUp to the
one before, and what counts as a block depends on the language. In C# it is
a declaration, in Python a def or class, in HTML a heading or a landmark, in
Markdown a heading, in a settings file a section, in a batch file a label,
in SQL a statement, and in LaTeX a sectioning command. All nineteen languages
have one.

Press Tab to indent the current line of text, or Shift+Tab to outdent it.  If multiple lines of text are selected, these commands are applied to all of them.  The Trim Blanks command, Control+Shift+Enter, removes all indentation and trailing spaces at once, as well as removing more than two consecutive blank lines (when multiple lines are selected).

Press Alt+I to hear how many levels the current line is indented.  Press it twice to hear the whole chain of blocks around it, outermost first. In Python, that is the class, the function and each statement the cursor is inside; in a brace language, each opening brace around it.  Alt+Shift+I turns on a mode that tells you when the indentation level changes, such as when you use the Up and Down arrow keys.  EdSharp says how many levels in or out the indentation moved, speaking straight to whichever screen reader is running: JAWS, NVDA or Narrator.  No screen reader script is needed for this.  The mode also swaps the jobs of the Enter and Shift+Enter keys.  A hyphen anywhere in the ExtraSpeech setting turns these announcements off, for anyone who prefers quiet.

When Indent Mode is off, press Shift+Enter to start a new line with the same indentation as the current one.  EdSharp finds the indentation unit of the current document by itself, from its first indented line. So a Python file indented by four spaces, a file indented by two, and a file indented with tabs all report their true levels, and all get the right unit when you press Tab.  When a document has no indentation yet, the IndentUnit setting applies. Its default is one tab per level, and you can change it with the Edit Settings command, Alt+Shift+E, or take it from a file with Infer Indent.

The tab is the default on purpose, for screen reader productivity. One key press makes a level, one character stands for it as you arrow through a line, and the number of levels is always the number of characters. Style guides written for sighted readers, such as PEP 8's four spaces, are made for how code looks on screen. EdSharp is made for the coder's own speed, and the interpreter accepts both. The NVDA screen reader's own source code uses tabs, for the same reason. When you share code with a project that requires spaces, open it, and EdSharp follows its unit by itself. Or convert as you finish, with Format Code, after setting IndentUnit to the project's style.

To go to the first character of the current line after any indentation, press Alt+Home.  To go to the last non-white space character, press Alt+End.

Use the Infer Indent command, Alt+RightBracket, to hear what indent unit the current document seems to be using.  EdSharp looks at the first line that starts with a space or tab character.  If this key is pressed again without moving the cursor, that sequence of space or tab characters is configured as EdSharp's IndentUnit setting.  This makes it easy to use the same indentation style as a file you have opened.

### Mailing a Document

Mail, Control+M, sends the open document by mail through the mail program this computer uses, and does not need Microsoft Word. The document's text goes in the body and its name in the subject. When the document is saved on disk, the file is attached too. If the mail program does not accept the message that way, EdSharp opens a plain new message with the text in the body instead. Until 21 November 2026 this was two commands, Mail Body and Mail Attachment; the Alternate Menu still finds Mail by either old name.

### Thesaurus

Press Shift+F7 on a word, or with a word selected, to see synonyms. EdSharp uses WordNet, a free lexical database, so Microsoft Word is not needed; the same installPdfTools.cmd that installs the PDF reader installs the thesaurus.

The list is grouped by meaning, which is what makes a thesaurus worth having. Each entry gives the word, its part of speech, and a short definition of the sense it belongs to. So when you look for a word for light, as in weight, you are never offered words about illumination. Pick an entry and choose Replace to put it in the document, keeping your own capitalization, or Copy to put it on the clipboard. If you prefer the Microsoft Word thesaurus and have Word, set the Thesaurus option to Word with Edit Settings, Alt+Shift+E.

### Sample Programs

Press Control+Shift+F2, Sample Programs, for a list of them, or find them in the Samples folder of the EdSharp program folder. The list is built from the folder itself. Each row gives the file's name, the folder it is in, and a short description taken from the program's own first line. Choosing Open reads a program into EdSharp, where Control+F5 compiles or runs it; a web page opens in your browser instead. Choosing Folder shows the file in Windows Explorer. The Samples folder holds the fruit basket program written three ways: in C# with Windows Forms, in standard HTML and JavaScript, and in Python with wxPython. The fruit basket is a small exercise from a mailing list project of blind programmers. It is just large enough to show how a language handles what decides whether a program is pleasant with a screen reader: labels tied to fields, a real list control, a default button, keyboard access to every action, and messages that arrive where you are.

A Web folder inside it also holds browser versions: React, Vue, and a custom element with no framework. None needs anything installed, and a small Node script serves them and opens your browser. All of them follow the same rules and are written in Camel Type. So reading one after another shows what changes between languages and frameworks, and what does not. Open any of them in EdSharp and press Control+F5. The C# one compiles with the compiler built into Windows, and the Python one runs if wxPython is installed. The folder's ReadMe explains each.

### Converting PDF Files

EdSharp turns a PDF into Markdown, HTML, a Word document or plain text, with its structure kept: headings stay headings, lists stay lists, tables stay tables, and bold and italic remain. This matters more with a screen reader than on paper, because headings and lists are how you move through a document.

The work is done by a free PDF reader that EdSharp can install for you. Mark the PDF box on the last page of the installer, or run installPdfTools.cmd in the EdSharp program folder at any time; it needs Python, which the same installer offers. Nothing here needs Microsoft Word, and nothing costs anything.

Every PDF conversion follows one path. The reader turns the PDF into rich Markdown, and EdSharp finishes from there: Markdown as it is, HTML in the binary, plain text in the binary, or a Word document with Pandoc. If the reader is missing, the conversion stops with a message telling you which script to run. If a PDF is a scan of images rather than text, no converter can help; that needs optical character recognition first.

### Spell Check

Press F7 to check spelling. EdSharp uses Hunspell, the free spelling engine behind LibreOffice and Firefox, with a dictionary that comes in the Dictionaries folder beside the program. Nothing is registered with Windows, and Microsoft Word is not needed. Words you add go in Dictionary.txt in your EdSharp settings folder, a plain list you can edit by hand. The SpellChecker setting chooses a different engine. "Windows" uses the checker built into Windows, which knows the words you taught Windows in other programs. "Word" uses the Microsoft Word dialog. If text is selected, only that text is checked; otherwise the whole document is.

The check goes through the document the way Compile goes through errors: the first misspelling in the text comes first, then the next, in the order they appear. At each stop EdSharp selects the word in the document, so you can read around it with your usual keys after the dialog closes. It also opens a small dialog that says the word and spells it, tells you how far along you are, and shows the sentence it is in. The first control is a box holding the best suggestion. Press Down and Up to go through the other suggestions, or type your own correction. Then choose a button. Replace puts the correction in and moves on; it is the default, so pressing Enter accepts the top suggestion. Skip leaves the word alone. Add to Dictionary teaches Windows the word, for every program on the computer. Cancel stops the check and leaves the rest of the document untouched. Each button has its own letter, so Alt with R, S, A or C chooses one directly. At the end EdSharp says how many words were changed, skipped and added.

Two settings shape the check. SpellLanguage names the language, "en-US" unless you change it. SpellChecker chooses the checker: "Windows" by default, or "Word" to use the Microsoft Word dialog as older versions of EdSharp did, which needs Word installed.

### Asking About Code

When the window holds a source file, F12 sends your question to a model trained on code, not the general chat model. It works the same way Compile picks a compiler by the kind of file you are editing. The installer offers qwen2.5-coder:7b as a checkbox, about five gigabytes, beside the Ollama box. Mark it, and the switch happens by itself.

It is good at anything about the file in front of you: explain this error message, what does this method do, write a function that does such and such, review this for mistakes, change this loop to the other style, or add comments. In that kind of work the whole subject fits in the question, which is where a model this size does well. It cannot reason about a program spread over many files, because it sees only what you send it, and a large file may not fit at once. A method or a class is the practical unit.

Say which framework you are targeting when it matters. Most C# written today targets .NET rather than the .NET Framework that EdSharp itself uses, so a question that does not say so may come back with code that will not compile here. The CodeModel option names a different model if you prefer one.

### Translating

Press Alt+Shift+F7 to translate the selection, or the whole document when nothing is selected. Choose the language you are translating from and the one you are translating to, and the translation opens in a new window, leaving the original untouched. Your last pair of languages is remembered.

The work is done by the same AI model on your computer that Chat with AI uses. So nothing is sent over the internet, there is no account, and there is no limit on how much you translate. Quality is good between widely written languages, such as Spanish, French, German, Portuguese and Italian. It is useful, but less reliable, for languages with less written material behind them.

A larger model translates better, at the cost of disk space and time. The installer offers qwen2.5:7b as a checkbox, about five gigabytes, beside the Ollama box. Mark it, and translation uses it by itself, while Chat with AI keeps llama3.2, the smaller and quicker model. Nothing needs setting. If you would rather use another model, name it in the TranslateModel option with Edit Settings, Alt+Shift+E.

### Chat with AI

Press F12 to talk with an AI model running on your own computer. Whatever is selected, or the whole document when nothing is, is sent with the instruction you type. You type the prompt in a box that keeps its lines: Enter starts a new line, and Control+Enter sends it. The answer opens in a plain new window, titled by EdSharp like any unnamed document. The original window is never changed, and the answer arrives as an ordinary document: read it with your usual keys, save it or convert it. This one command covers both conversation and changing text. Ask a question in an empty document, or select text and say what to do with it, such as summarize this, translate this to Spanish, or add docstrings to these functions. Everything runs on your own computer through Ollama. Your text never leaves the machine, there is no account and no charge, and one Ollama installation is shared by every program that uses it. The last page of EdSharp's installer offers Ollama and a starter chat model as a checkbox, and the OllamaModel setting picks a different model whenever you like.

### Compilers

Press Control+Shift+F5 to pick the compiler for your work. The set that comes with EdSharp covers what Windows developers really use today: C#, Python, JavaScript through Node.js, PowerShell, JAWS Script, VBScript, JScript .NET, and HTML Tidy for checking web pages, plus Default for plain editing. Each compiler is defined in EdSharp.inix by a section named Compiler followed by its name. It has one clearly named key for each setting: CompileCommand, JumpPosition, AbbreviateOutput, NavigatePart, QuotePrefix, ExtensionDefault, IndentUnit and GoToEnvironment. Picking a compiler brings all of them. So choosing Python also brings four-space indentation and Python's own prompt, and choosing JavaScript brings two spaces and Node's shell. A document that already has indentation of its own still follows its own.

Control+Shift+F12 opens that shell: Python's interpreter with your file already run, Node's read-evaluate-print shell, or PowerShell left open after running the file. Two shells are built into EdSharp, for languages Windows gives no interpreter for: a JScript console for writing scripts, and a C# console. Both open with the editor window ready as frm and its text box as rtb. So a line tried at the prompt does to your document exactly what the same line does in a script. The C# console compiles each line with the compiler named in the compiler settings and loads it into EdSharp, which is why it can reach the live document. A line ending in a semicolon is kept for the rest of the session, and anything else is printed. A language with no such shell, such as JAWS script, says so rather than starting something unrelated.

Values are kept exactly as written and may span several lines, so regular expressions are easy to read and edit. Every expression in the set was checked against the tool's real message format, so Compile, Control+F5, goes to the true line and column of the error. Two things make that easy to work with. First, noise is removed before you hear anything, so you hear the error first, not your own file path, which Python and most compilers repeat in every message. Second, when a tool reports several problems, EdSharp goes to the one earliest in the file, whatever order the tool printed them in, and starts speaking there. Fix it and press Control+F5 again, and the next problem is waiting, so you work down the file from the top. The full output, including anything skipped, is always there with Review Output.

Older compilers that no longer earn a place, such as Perl, Ruby and PowerBASIC, were retired from the list. Any of them can come back as a private section, and old-style packed entries still work for compilers that have no section.

EdSharp aims to be the friendliest and most productive editor for screen reader users who write Python. Several parts work together. The PyBrace command, Alt+Shift+LeftBracket, turns indented Python into a flat form, in which structure is spoken text rather than counted spaces. PyDent, Alt+LeftBracket, turns it back. It rebuilds clean indentation and leaves a # end comment at the close of every block, so you can hear the ends of functions, classes and loops as you read. Both directions now follow strings and brackets character by character, so dictionary literals, docstrings, f-strings and line continuations survive the round trip exactly. The Format Code command sends a .py file through the same engine to tidy its indentation.

Compile, Control+F5, runs a Python file with the python on your path even before any compiler is picked, and goes to the line number in the traceback. The installer offers the latest official Python for Windows as an optional checkbox. That is the build from python.org, not the Microsoft Store edition, which installs into a closed-off folder and behaves differently in ways that break tools. Windows also puts a stand-in named python on your path that only advertises the Store. EdSharp ignores it and looks for the real Python where it is installed, and installPython.cmd does the same. Indent Mode, block navigation and Infer Indent complete the set.

Control+RightBracket and Control+LeftBracket, Next Indent and Previous Indent, move to the next or previous change in indentation.  EdSharp skips blank or commented lines with these commands.  

For example, if the cursor is inside a loop block, then Control+RightBracket will go to the line at the closing of the loop where a lower level of indentation resumes.  In Ruby, this would be the line with the word "end".  In Python, it would be the first line of code following the loop, since the change in indentation, itself, indicates the end of the loop.  

The related query commands, Alt+B and Alt+I, help you understand code groupings without moving the cursor.  They provide additional information when pressed a second time in a row.  Alt+B says the rest of the current block, beginning at the current line.  When toggled with a second press, it says the whole block, including lines prior to the current one, if any.  Alt+I says the indentation level of the current line.  When toggled, it reads the text of the preceding line with less indentation, which is typically the statement that introduced the current block, e.g., an if, for, or while statement.  These commands are best learned by experimenting with familiar code.

The Quote and Unquote commands, Control+Q and Control+Shift+Q, add or remove comment symbols at the start of lines.  You can change the quote prefix from its default, >, to the comment mark of the language you use: ' for Visual Basic, * for Xbase, ; for AutoIt, or # for Ruby.

Curly brace characters delimit code structures in a number of languages.  Press Control+Shift+RightBracket to find the matching right brace (}) character from the current location.  Press Control+Shift+LeftBracket for the matching left brace ({) instead.  Press Alt+Shift+RightBracket to hear the number of unmatched left braces before the cursor and right braces after.  Different brace characters may be configured, e.g., angle brackets (<>) for editing HTML or XML.  If the cursor is on a brace-type character when issuing one of these commands, i.e., one of {}<>[]() , then EdSharp uses that character and its opposite when searching, regardless of the current setting.  In addition, Control+Shift+. (think of the > symbol) goes to the matching end tag of an HTML element, and Control+Shift+, goes to the start tag.

Two commands help in particular with writing Python by speech.  Python requires indentation for blocks of code inside other code, and the indentation itself, not words or punctuation, is how that structure is shown.  Indentation helps sighted programmers, and often users of large print or braille. But it is usually slow for speech users, who hear a line at a time rather than seeing the page as a whole.  The PyBrace command, Alt+Shift+LeftBracket, turns the indented structure into a form marked by opening and closing braces, like C-like languages.  The PyDent command, Alt+LeftBracket, does the reverse: it turns PyBrace back into the indented form the Python interpreter understands, using the current IndentUnit setting.

The PyBrace and PyDent forms include comments that show where a block closes, such as "# end for" on the line after a "for" block.  If text is selected, these commands replace it with the other form. Otherwise they open a new editing window, so the original file is still there.

A scripting language lets a program be run as a text file, linked by its extension to its interpreter, such as .py for Python, .au3 for AutoIt, or .rb for Ruby.  Press F5 to run the current file with its interpreter.  If the current file has a full path, EdSharp saves it first, so the latest version runs.  Otherwise EdSharp saves it to a file in a temporary folder and runs that.

The Alt+F5 command prompts for a command to run and speaks its standard output.  The path of the current file may be passed via the syntax described for EdSharp's Import and Export capability.  The command remembers its previous value, and may be adjusted each time it is run.  Use the Review Output command, Alt+Shift+F5, to open a new editing window containing the output produced by the last command.

Use the Compile command, Control+F5, for a programming language that involves compiling source code to binary form.  For example, a C# program in a .cs file may be compiled to a .exe file.  This command may also be used for interpreters that report syntax errors via the standard output or standard error streams.

These tool commands usually start with the file name of the compiler or interpreter.  Any parameters can follow.  If the command includes the token %SourceDir%, EdSharp first changes to the folder of the source file, just while the tool runs.

The first line and column number in the output, if there is one, is taken to be the place of a compile error in the source code.  EdSharp finds that place in the output with a regular expression, the JumpPosition setting.  The expression should be written so that the first number it matches is the line number, and the second number, if any, is the column number.  EdSharp goes to that place by itself.  It also remembers it, so F3 goes back there, until another search or go runs.

Another regular expression may be configured for navigating among routines in source code.  The NavigatePart setting is used by Alt+PageDown and Alt+PageUp to go to the next or previous function, method, or class definition.  The Go to Part command, Alt+Shift+G, lets you pick one of these locations from a list.

So the Compile command, Control+F5, combines debugging steps: it compiles, says the output without a message box you must close, and goes to the first error it finds in the output.  The spoken output can be shortened by a regular expression setting that names the text to remove.  The Pick Compiler command, Control+Shift+F5, sets the CompileCommand, AbbreviateOutput, JumpPosition, NavigatePart and QuotePrefix settings for a particular compiler or interpreter.  EdSharp has settings for these languages: C#, Python, JavaScript through Node.js, PowerShell, JAWS Script, VBScript, JScript .NET, and HTML Tidy for checking web pages.

The name of a tool to run should include its folder, or be on the Windows search path.  You can change the search path by editing the Path environment variable, on the Advanced tab of the System settings in Control Panel.  If the tool has a long file name in quotes, either start the command line with the @ symbol or put the whole thing in quotes.  Otherwise the Windows functions that handle .ini files lose the opening quote before the tool.

For HTML, the HTML Tidy utility is configured by default and distributed with EdSharp.  After eliminating coding errors found with Control+F5, use Control+Shift+X to export to a target file containing clean HTML.  More information is available at the [HTML Tidy project page](<http://tidy.sourceforge.net>).

For PowerBASIC, a batch file is needed, in the EdSharp program folder. It refers to the default location of PowerBASIC for Windows version 10.0.  The path to the JAWS script compiler is also written in, for the latest version.  EdSharp's own scripts help with JAWS scripting too. When focus is in EdSharp's Open or Save dialog, Control+I inserts the path to your user script folder, and Control+Shift+I the path to the All Users script folder.

Compiler settings are stored in the [Compilers] section of your settings, the EdSharp.inix file in your EdSharp data folder.  Only current compiler settings appear in the Edit Settings dialog, Alt+Shift+E.  Other settings may be edited in the file itself: the Settings file button of that dialog opens the main file, and the button named for the current compiler opens its file.  You can adjust command line parameters of configured compilers, or add others.  Installing a new version of EdSharp does not change existing compiler settings.

## Scripting Add-Ins
Almost the complete object model of the EdSharp application has been exposed to add-in code in the JScript .NET language, explained in [Microsoft's JScript .NET reference](<https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-studio-2010/72bd815a(v=vs.100)>).

JScript.NET is a version of JavaScript that can use the huge library of the .NET Framework.  In EdSharp, JScript code can be used in the Evaluate Expression command (Control+Equals), the Replace Tokens command (Control+Shift+Equals) and the Paste Script command (Alt+V).  You can also make JScript programs that run on their own, with the JScript .NET compiler (jsc.exe), which comes with the free .NET developer tools.

The Compile command, Control+F5, is the best way to debug JScript code, even code you mean to use as an add-in rather than as a program of its own.  That is because the JScript compiler gives error information you do not get when add-in code fails to run because of a syntax error.  When writing code this way, you will probably want to import one or more namespaces, to shorten .NET references. You can copy the statements at the top of the Eval.js file in the EdSharp program folder.  Comment out those import statements in the finished add-in version of the code, since EdSharp already calls them itself.

The EdSharp object model includes a hierarchy of classes corresponding to the overall application, multiple document interface (MDI) frame, MDI child windows, and RichTextBox (RTB) within each window.  Typically, a script will manipulate text in the current RTB control.  The Frame property of the App class refers to the single MDI frame.  The Child property of that frame object refers to the active MDI child.  The RTB property of that child object refers to the current editing control.

  Thus, a JScript routine might start by creating one or more object variables as follows:

```
var frame = App.Frame
var child = frame.Child
var rtb = child.RTB
```

By convention, .NET properties start with a capital letter, while fields and local variables do not.  Methods of the frame object can run menu items. For example, this statement would create a new editing window:\
`frame.menuFileNew.PerformClick()`
The methods and properties of an RTB (RichTextBox) object are explained in [Microsoft's RichTextBox members reference](<https://learn.microsoft.com/en-us/dotnet/api/system.windows.forms.richtextbox>).

EdSharp also adds some methods and properties to its own version of the RichTextBox class. One is the ReplaceRange method, which replaces the text between two points in the current document.  Other EdSharp classes give handy methods for scripts. For example, Dialog.Pick gets a choice from a list box, and Util.String2File saves a string of text to a file on disk.

These classes will be documented further as questions come in.  For now, the best way to learn them is to read the code in the sample .js script files and the main EdSharp.cs program file, which carry out what you see when you run the program.  The .cs code is in the C# language, but its syntax is like JScript, and the names of classes, methods and properties are the same.

## Miscellaneous

The developer folder holds auditEdSharp.cmd, which checks what a compiler cannot. It finds two commands claiming one shortcut, dialog buttons sharing an access key, and patterns in the compiler table that are not valid expressions. It also finds conversion entries pointing at scripts that no longer exist, unbalanced braces, and features that still rely on Microsoft Office. The build runs it automatically and stops if a check fails.

EdSharp speaks only what your screen reader cannot already tell you. JAWS, NVDA and Narrator announce window titles on their own, and the name, role and value of whatever has keyboard focus, so EdSharp stays quiet about them. What it does speak is the answer to a command, such as a count, a level, or the text a navigation command reached. Each message goes to one voice only: JAWS if it is running, otherwise NVDA, and otherwise a system notification that Narrator reads.

EdSharp writes a log for each session, named EdSharp followed by a time stamp, in the logs folder under your local application data, beside the setup log. It records the version, the environment, and every outside command EdSharp runs with its exit code. So a failed conversion or compile can be diagnosed from the log rather than guessed at. The newest thirty session logs are kept. Everything EdSharp records goes in this one folder: the setup log, the session logs, the setup summary, and the small files the installer and its helper scripts use to pass messages. Each line is written the moment it happens rather than held in memory, so a log is complete even when the thing being logged is what went wrong. Press Control+F12, Copy Log, to put the current log's path on the clipboard as both a file and text, ready to paste as a mail attachment.

Press Control+W to turn word wrap on, or Control+Shift+W to turn it off.  Use the Guard Document command, Control+F7, to make the document read-only, preventing accidental modifications.  Control+Shift+F7 drops this protection.  Wrap and guard settings are restored the next time a file is opened.

EdSharp checks whether the file in the current editing window has been modified by another program since being loaded from disk.  If so, you are prompted whether to open it again (like what Alt+O does manually).  If you answer No, version checking on the current file stops until you save or reload it.

Use the Repeat Line command, Control+Y, to make a copy of the current line directly below it.  The cursor is placed at the start of the new line.  This is useful for creating a new line of text by editing a previous line that is similar.

Press Control+Equals to work out the current line or selected text as an expression in the JScript.NET language.  This is useful for math.  For example, the following works out the total of a starting deposit of 100, growing for 10 years at 5% yearly interest, compounded:\

```
var interest = 1.15
var deposit = 100
var years = 10
Math.Pow(interest, years) * deposit
162.889462677744
```

The result, about $163, was placed on the line below the previously selected text, and the cursor was placed at the start of that line.

The Transform Files command, Alt+Equals, applies a saved job of search and replace tasks to one or more files, usually to change data or formatting in predictable ways.  The current document holds the list of files to process, one path per line, and EdSharp asks for the job file.  A job is an .inix file, with a .ini or .inix extension, with one bracketed section per task.  Each section has a Find key, the regular expression to match, and then either replaces or extracts.

A Replace key gives the replacement text. In it, \n, \t and similar escapes work, the usual .NET group references such as $1 work, and $# inserts the running count of matches.  To delete the matched text, leave the Replace key out of the section: a task with a Find but no Replace removes every match.  If you would rather state the empty replacement, write Replace="" -- two double quotes with nothing between them.  Do not write a bare Replace= with nothing after the equals sign, since that starts a value of several lines rather than an empty one.  Instead of replacing, an Extract key set to true copies each match to the clipboard without changing the file. The matches are separated by the optional Divider key, which is a form feed and a new line by default.  An optional Options key takes a list, separated by commas, of .NET regular expression options such as multiline, ignorecase or singleline.

Any single-line value may be put in double quotes, as in traditional .ini files.  The quotes mark where the value begins and ends; they are not part of it, and everything between them is kept exactly. So quoting is how you keep a space that would otherwise be trimmed: Replace=" dog" keeps the leading space, and Replace="dog " keeps the trailing one.  Quoting is optional, and an unquoted value works as before.  Because the .inix format allows values of several lines, a Find or Replace expression may span several lines.  This is the same job format the companion Regexer tool uses.  When you run a job, EdSharp offers three modes: Test counts matches only, Run applies the changes, and Verbose applies them with detail for each task.

Before invoking this command, the current editing window should contain the list of files to process, one per line.  Such a list could be typed manually or generated via the Path List command (Control+Shift+P).  If a file does not include a leading path, the prior one is assumed.  

An intervening dialog lets you test what changes would occur without actually performing them.  In either case, you can subsequently use the Review Output command, Alt+Shift+F5, to examine the change log.

Here is a sample job with three tasks -- a deletion, a replacement, and an extraction:\

```
[Trim trailing whitespace from each line]
Options=multiline
Find=[ \t]+$
Replace=

[Collapse runs of blank lines to a single blank line]
Find=\n{3,}
Replace=\n\n

[Collect every Markdown heading to the clipboard]
Options=multiline
Find=^#{1,6} .+$
Extract=true
```

The first task has an empty Replace, so it deletes each match; the second supplies replacement text; the third collects matches to the clipboard instead of changing the file.  A copy of this job ships as Transform_Example.inix in the EdSharp program folder.

Press Control+Semicolon to insert the current time and date, as Control+Semicolon inserts the date in Excel at the cursor position.  The configurable format defaults to text like the following:\
`5:43 AM Sunday, May 13, 2007`

Configuration settings let you adjust the date and time formats according to templates explained in [Microsoft's custom date and time format reference](<https://learn.microsoft.com/en-us/dotnet/standard/base-types/custom-date-and-time-format-strings>).
Specify a setting of 0 for the date or time component to be excluded.

Press Control+Shift+Semicolon to calculate and insert a date at the cursor position.  EdSharp prompts for the year, month, week, and day.  Specify the year and week as numbers, the latter being optional.  The month and day may be either numbers, words, or abbreviations.  Here are two examples.

```
Task: Calculate the date of Thanksgiving -- the 4th Thursday of November
Year: 2007
Month: November
Week: 4
Day: Thursday
Result: Thursday, November 22, 2007
```

```
Task: Calculate which day is Christmas
Year: 2007
Month: Dec
Week:
Day: 25
Result: Tuesday, December 25, 2007
```

Use the HTML Format command, Control+H, to convert the current document to HTML in a new window.  The document is treated as Markdown source and rendered to a complete HTML page by the bundled Pandoc, so Markdown headings, lists, links, tables, and emphasis become their HTML equivalents.  Plain text with no Markdown markup converts cleanly as well.

In a structured text file, the first line is assumed to be the title of the resulting web page.  Lines beginning with a web or email address are converted to links.  Typically, you would use this command after creating sections with Control+Enter and generating a table of contents with Control+Shift+T.

Use the Text Convert command, Control+T, to convert a list of files in the current editing window to text files with the same names except for .txt extensions.  Press Alt+Shift+T, Text Combine, to convert and append source files to text in a new document instead.

The Web Download command, Alt+Shift+W, lets you pick one or more files to download from a page whose address you give.  If Internet Explorer is open, EdSharp offers the address in its address bar.  Each item in the list of checkboxes shows both the link's text and the name of the file it leads to.  Press Spacebar to check or uncheck an item.  After you pick files, EdSharp asks for the folder to save them in.  If a link's address does not end in a valid file name, EdSharp makes a name from other characters in the address.  If a file with that name already exists, it adds a number to make the name unique, such as page_001.htm, page_002.htm and so on.  
  
To make moving through a long list quicker and easier, EdSharp adds these features to its dialogs that show lists.

Control+J prompts for text within an item, going to the first match if a new search, or the next match if the previous value is accepted.  F3 goes to the next match without prompting for a value, and Shift+F3 to the one before.  The item with focus when the dialog is closed -- but not canceled -- becomes the current item the next time that the same list dialog is invoked (you are notified when it is not the first item).  The Jump value of that dialog is also remembered.

Control+F sets a filter, so only matching items are shown, as a Homer pattern, described below: * matches any run of characters, ? a single one, & means all, | any, and ! not.  For example, to browse the commands about replacing in the Alternate Menu, Alt+F10, press Control+F in that list and type *replace* as the filter.  Control+Shift+F clears the filter, so all items show again.  You can also change the order of items: Alt+A for alphabetical order, Alt+Shift+A for reverse alphabetical order, Alt+D for the default order, or Alt+Shift+D for the default order reversed.

### Homer patterns

Every Homer search that is not a regex pattern reads what you type as a **Homer pattern**. A plain word is enough most of the time; the symbols are there when you need more.

- **A word** is found anywhere, whatever its case: `river` finds "Riverside".
- **`*`** stands for any run of characters, and **`?`** for any one character: `chap*`, `c?t`.
- **`&`** means all of them: `red & blue`.
- **`|`** means any of them: `red | blue`. `&` is read first, so `red & blue | green` means red and blue, or else green.
- **`!`** before a word means not: `!draft`.
- **Quotes** find exactly what is inside, symbols and all: `"C#"`, `"a & b"`.
- **Quotes and a tilde** find words near each other: `"guide dog"~5` finds guide and dog with at most five words between them, in either order.

Where a wildcard counts depends on what is searched. When the search reads a **name** -- a file name, a line of a list, one field -- a word with `*` or `?` must match the whole name, so `*.md` means a name ending in .md, and `chap*` one starting with chap. When it reads **text** -- a file's contents, a whole record -- every word may match anywhere. A word with no wildcard is found anywhere in both.

F3 repeats the last search, in the same way and over the same things, going forward; Shift+F3 repeats it going back.

EdSharp's Find, Control+F in a document, is the exception: it finds exactly the characters you type, because in a document `&&` or `*` must be found as written. File Find, Alt+Shift+F, takes the syntax in both boxes: Contains reads each file's text, and Filter reads its name. Search for Topic, Alt+F6, reads each topic heading as a name.

Multiple commands support flexible checking or unchecking in a checked listbox such as the Web Download dialog.  Press Space to toggle the checked state of the current item, Control+A to check all items, or Control+Shift+A to uncheck all.  Press Shift+DownArrow for check and Next, or Shift+UpArrow for check and Previous.  Press Shift+End for check to Bottom, or Shift+Home for check to Top.  Shift+NumPad5 checks the current item.  F8 marks the start of a checking operation, completed with Shift+F8.

Adding the Alt modifier key performs the same action except for uncheckging rather than checkging.  Thus, Alt+Shift+NumPad5 unchecks the current item, Alt+Shift+Home unchecks to the top of the list, Alt+Shift+End unchecks to the bottom, Alt+Shift+DownArrow unchecks en route to the next item, and Alt+Shift+UpArrow unchecks en route to the previous.  F8 then Alt+Shift+F8 unchecks items in that range.

Other arrow keypad actions navigate among checkged items.  Control+Home goes to the top checkged item, and Control+End goes to the bottom one.  Control+DownArrow goes to the Next , and Control+UpArrow goes to the previous.

Shift+Space tells you what items are currently checked.  Alt+A says the address of the current item in the list, e.g., 11 of 42.

Press Alt+Shift+E, Edit Settings, to adjust configuration options of EdSharp through a dialog.  Each option has a unique access key in its label, so you can jump directly to it with an Alt plus letter combination.  An option with fixed choices, such as YieldEncoding, SpellChecker or Thesaurus, or a yes-or-no option such as WordWrap, also lets you pick its value: press Control+F2, F4 or Alt+DownArrow in its field, and choose from the list.  Each choice is shown with what it means, so you need not remember the exact word.

You can choose whether EdSharp's window starts maximized, and whether a new editing window wraps its words. Both are Yes by default.  When a file is saved without an extension, .rtf is added, a default you can change.  If saving would overwrite a file, the original can be kept with .bak added; the default is No.  The OpenPrevious option decides whether the files open at the end of one session open again at the start of the next; the default is No.  Another option limits how many files the Recent Files command, Alt+R, shows; the default is 100.

The HardPageAddress option decides whether the Address command, Alt+A, gives a page number instead of a percentage of the document. The default is No.  A form feed character marks a hard page break.  It is part of what the Section Break command, Control+Enter, inserts, which you can change with the SectionBreak option of the configuration dialog.  Use the Control+PageDown and Control+PageUp commands to move by page.  Pressing Alt+A twice in a row gives the other kind of address, so you can still get a page number without changing the HardPageAddress setting.

The ViewLevels option controls whether EdSharp converts a file when it is opened from outside the editor: through Windows Explorer, the "Open with" menu, the command line, or the Recent Files command.  (The ordinary Open command, Control+O, always opens a file raw, and Open Other Format, Control+Shift+O, always converts. ViewLevels affects only opening from outside the editor.)  By default EdSharp opens files raw, with one exception. Binary and document formats whose raw bytes cannot be read are converted to text: Word (.doc, .docx), Excel (.xls, .xlsx), PowerPoint (.ppt, .pptx), PDF (.pdf), EPUB (.epub, .epub3), WordPerfect (.wpd) and WinHelp (.hlp). Rich text (.rtf) is shown as rich text.  Every text, markup, data, source-code or unrecognized format opens raw, so no text format is ever converted automatically.  Braille files (.brl, .brf) are treated as text, so they open raw and show the braille as it is stored, without translating it back.  Use ViewLevels to override any extension: a value of 0 opens that type raw, and 1 converts it.  For example, "docx:0" would open Word files raw, and "rst:1" would convert reStructuredText automatically.  (Braille back-translation was retired in August 2026 along with its converter tools, so .brl and .brf files always open raw, showing the stored braille.)  The option is a single list separated by spaces, as in ViewLevels="docx:0 rst:1".

The UseIndentModeDefault setting determines the state of indent mode when a new document window is opened.  This mode may be toggled on a per-window basis with Alt+Shift+I.  The configuration setting determines whether it is initially on or off when a file is opened (default is No).

By default, EdSharp keeps each file in the encoding it was opened with.  It reads the file's own bytes: a byte order mark (BOM) says the encoding outright; a file of plain ASCII, or of UTF-8 without a mark, is read and saved as UTF-8 without a mark, so ASCII text is saved byte for byte as it was; UTF-16 without a mark is recognized by its zero bytes; and any other file is named by an encoding detector, a free library EdSharp includes, which tells a Western European file from a Cyrillic, Greek or Japanese one.  When the detector cannot tell, EdSharp uses the default encoding of the region settings of Windows Control Panel, usually Western European.  A save writes the same encoding, with or without a mark as the file had, and the same line breaks: a file whose lines end in a line feed alone keeps them.  A new file is saved as UTF-8 with a byte order mark.  To check the encoding of the current document, press the Status command, Alt+Z, twice.

The YieldEncoding setting changes this, in one of two ways, depending on the kind of value.  A Unicode form decides how files are saved, while each file is still read by its own bytes: utf8b saves UTF-8 with a byte order mark (utf8 means the same), utf8n saves UTF-8 with no mark, and utf16 or utf16be save UTF-16.  So with YieldEncoding=utf8n, a file that had a mark is saved without one, and with utf8b, an ASCII file is saved with one.  Any other value names a code page, such as ansi, 1252 or windows-1251, by its name or its number, and EdSharp reads and saves files in it, since the bytes alone cannot tell one code page from another; a file with a byte order mark is still read and saved as the mark says.  To see the list of names, choose the Other option in the Yield Encoding command, Alt+Shift+Y, or the Export Format command, Control+Shift+X.  The setting does not apply to a file with a .rtf extension, meaning rich text format.  When the setting means a save will write a different encoding from the one the file was opened with, Alt+Z twice says both.  In Edit Settings, Control+F2 in the YieldEncoding field lists the common choices with what each does.

A separate dialog, opened with Alt+Shift+Equals, sets the font and color of text in an editing window.  The default font was chosen to suit people with low vision, and you can change it to suit yourself.  To edit the main configuration file directly, press the Settings file button in Edit Settings, Alt+Shift+E. It is EdSharp.inix, in the EdSharp data folder. That folder is inside the Windows Application Data path, usually something like\
\C:\users\UserName\appdata\roaming\EdSharp\\`

To change key assignments, edit the Keys section of the configuration file. For example, the line\
`Replace=Control+R`
could be changed to\
`Replace=Control+H`
Control+H is assigned to the HTML Format command by default, though, so EdSharp warns you of a conflict when it loads, unless that command is also reassigned or set to no key, like this:\
`HTML Format=None`

A command without a hot key may still be invoked via the regular menu system or Alternate Menu (Alt+F10).  The terms used to identify available keys are listed in [Microsoft's Keys enumeration reference](<https://learn.microsoft.com/en-us/dotnet/api/system.windows.forms.keys>).

Some configuration options belong to the current compiler rather than to EdSharp as a whole.  Favorites, bookmarks and user-defined tokens go with the compiler you picked with Control+Shift+F5. So you work with the items that matter to each coding project.  The Reset Configuration command, Alt+Shift+0, removes your own settings and restores EdSharp's defaults.  It offers three choices: reset the main settings, reset the current compiler's settings, or make settings for a new compiler.  The New choice asks for the compiler's name and command line, and for its AbbreviateOutput, NavigatePart, QuotePrefix and ExtensionDefault settings.

A compiler's configuration is stored in the EdSharp data folder, in a file with the compiler's name and a .ini extension.  For example, if you made settings for the "Delphi" compiler, EdSharp would add a Delphi entry to the Compilers section of your EdSharp.inix. It would then keep that compiler's favorites, bookmarks and user-defined tokens in Delphi.ini.  Press Alt+0 to hear the current compiler and folder.

Press F4 to switch to one of the editing windows that are open, from a list.  Press Control+F4 to close the current window, or Control+Shift+F4 to close all the others.  EdSharp has no Window menu: Next Window (Control+Tab) and Previous Window (Control+Shift+Tab) are on the File menu.

Use the Alternate Menu command, Alt+F10, to execute a command from a single, alphebetized list.

The Context Menu, Shift+F10 or the Applications key, offers every command that has no key of its own, each with a letter to press: Windows Context Menu is W, Print is P, and the rest are grouped as on the menu bar, so Shift+F10, F, then M is Markdown to Plain Text on the Format group. The same key does the same in DbDo and FileDir. In any menu, the Context Menu included, Shift+F1 on a command says its full description.

The Windows Context Menu command, Shift+F10 then W, lets you choose an action for the current file from those Windows offers for its type, as set in the registry.  It includes the OpenWith action, which sets the default program for files of this type.  The Send To Menu, Control+F10, lets you pick one of the SendTo shortcuts, put there by various programs, to use on the current file.

### Online Help
Press Control+Slash to hear where you are, and twice for a window with every EdSharp key.  Press F1 to load this documentation, or Alt+F1 to simply confirm the version.  Control+F1 toggles a Key Describer mode in which pressing a key describes its action.  If you switch to another application window, the mode is automatically turned off.

Use the Environment Variables command, Control+E, to review or change such settings of Windows.  Choose those of the current process, user, or system as a whole.  Jump quickly to a particular variable based on its initial letter, e.g., Alt+P for the PATH setting that determines where Windows searches for an executable file that is not found in the current directory.  Changes to process settings affect the current session of EdSharp, but not the next time it is run.  User settings take effect when you log in again.  System settings take affect when you restart the computer.

Use the Elevate Version command, F11, to update EdSharp to the latest version published on its [GitHub releases page](<https://github.com/JamalMazrui/EdSharp/releases/latest>).  EdSharp checks that page and, if a newer release is available, offers to download and run its installer.
### Hotkey Summary

Every EdSharp command, with its key and what it does, is in the Hotkeys document. It is made from the program itself each time EdSharp is built, so it always matches the keys you have. Four ways to reach a key from inside EdSharp:

- **Alt+F10, Alternate Menu:** every command in one alphabetical list, to run by name.
- **Control+Slash, Where Am I:** where you are; pressed twice, with every key, shown in EdSharp.
- **Control+F1, Key Describer Toggle:** then press any key to hear the command it runs, without running it.
- **Control+Shift+F1, Hotkeys:** opens the Hotkeys document.

### Development Notes
For the technically curious, I developed EdSharp with the [C# programming language](<https://learn.microsoft.com/en-us/dotnet/csharp/>).

EdSharp 5.0 targets the .NET Framework 4.8 and is compiled AnyCPU, so the same build runs as native 64-bit on x64 and ARM64 Windows.  To rebuild it from source, open a command prompt in the program folder and run `Build.cmd`.  That script finds the C# compiler, preferring the newest Roslyn `csc.exe` and otherwise the framework `csc.exe` that comes with .NET. It compiles `EdSharp.exe` and `EdSharp.dll`. Where it can, it also fetches the few files it needs: the `Ude.dll` library for detecting encodings, and current portable builds of the Convert tools (Pandoc, HTML Tidy, liblouis, Xpdf and Artistic Style).  So a fresh copy of the source needs nothing but `Build.cmd`; everything made or downloaded is produced again when needed.

To build the Windows installer, `EdSharp_setup.exe`, install [Inno Setup](<https://jrsoftware.org/isinfo.php>) and compile `EdSharp_setup.iss` with it (after a successful `Build.cmd`, so the compiled files exist).

Because the built and fetched files are reproducible, they are kept out of source control by `.gitignore`:  `EdSharp.exe`, `EdSharp.dll`, `EdSharp_setup.exe`, `Build.log`, the fetched `Ude.dll`, and the downloaded tool folders under `Convert`.  Committed binaries that are not produced by the build, such as `Tektosyne.dll`, `nvdaControllerClient.dll`, and `EdSharp.ico`, remain in the repository.  A `.gitattributes` file keeps text files in Windows (CRLF) form and marks those binaries.  This lets the whole project be pushed to GitHub with `git add -A`.

### Contributors
Thanks go to Jim Homme for contributing an improved set of HTML scripts.  He also contributed the Sounds4Stuff scheme for JAWS, which may be installed via Settings Packager.

I thank Jaffer for contributing C++ and PHP scripts.

### Third Party Utilities
PDF conversions use the open source [Xpdf](<http://www.foolabs.com/xpdf/home.html>) software.

File conversions use the Homer kit's shared conversion code, built on [Pandoc](<https://pandoc.org>) and free readers, with Microsoft Office only as the last resort.

I welcome feedback, which helps EdSharp improve over time.  When reporting a problem, the more specifics the better, including steps to reproduce it, if possible.

The latest version of EdSharp is available on its [GitHub releases page](<https://github.com/JamalMazrui/EdSharp/releases/latest>).
This may be downloaded and installed with the Elevate Version command, F11.

Jamal Mazrui
jamal at empowermentzone dot com
