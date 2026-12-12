r"""wordNet.py -- synonyms for one word, from WordNet, for EdSharp.

    python wordNet.py word

WHY WORDNET

A thesaurus is only useful when it separates MEANINGS. "Light" as the
opposite of heavy and "light" as illumination want completely different
replacements, and a flat alphabetical list of synonyms hides that.
WordNet, Princeton's freely licensed lexical database, groups words into
senses, each with its own part of speech and short definition, so the
list EdSharp shows reads as, for example:

    bright -- adjective: emitting or reflecting light readily

OUTPUT

One line per choice, ready for a list box:

    <replacement><TAB><how it reads aloud>

Special first words instead of a list:

    NOTINSTALLED   the WordNet database is not available here
    NOWORD         the database has no entry for this word

Install the database with installPdfTools.cmd in the EdSharp folder,
which installs the thesaurus alongside the PDF reader.

ANTONYMS (12 December 2026, from Jamal's TermIt, which asked Microsoft
Word): after the synonyms come the words of opposite meaning, each
read as "opposite of <word>" with its sense, so "heavy" offers "light".

ANAGRAMS (12 December 2026, from TermIt's anagram finder, which tried
every ordering of the letters against Word's spelling checker):

    python wordNet.py --anagram letters

prints every word in WordNet spelled with exactly those letters, one
per line as "<word><TAB><word>", or NOWORD when there is none. Words
are matched by their letters sorted, so twelve letters take no longer
than four, where trying every ordering would take hours.
"""

import sys


def describe(sPos):
    """The part of speech, in the words a person would use."""
    dNames = {"n": "noun", "v": "verb", "a": "adjective", "s": "adjective", "r": "adverb"}
    return dNames.get(sPos, sPos)


def loadWordNet():
    """WordNet, downloading its data the first time; None when it cannot be had."""
    try:
        from nltk.corpus import wordnet
        wordnet.synsets("test")
        return wordnet
    except Exception:
        try:
            import nltk
            nltk.download("wordnet", quiet=True)
            nltk.download("omw-1.4", quiet=True)
            from nltk.corpus import wordnet
            wordnet.synsets("test")
            return wordnet
        except Exception:
            return None


def anagrams(sLetters):
    """Every single word in WordNet made of exactly these letters, other than the letters as given."""
    sLetters = "".join(c for c in sLetters.lower() if c.isalpha())
    if not sLetters:
        print("NOWORD")
        return 0
    wordnet = loadWordNet()
    if wordnet is None:
        print("NOTINSTALLED")
        return 0
    sKey = "".join(sorted(sLetters))
    lsFound = sorted(set(s.lower() for s in wordnet.all_lemma_names() if s.isalpha() and len(s) == len(sLetters)
                         and "".join(sorted(s.lower())) == sKey and s.lower() != sLetters), key=str.lower)
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print("\n".join(s + "\t" + s for s in lsFound) if lsFound else "NOWORD")
    return 0


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    if sys.argv[1].lower() == "--anagram":
        return anagrams(sys.argv[2] if len(sys.argv) > 2 else "")
    sWord = sys.argv[1].strip().lower()
    if not sWord:
        print("NOWORD")
        return 0

    try:
        from nltk.corpus import wordnet
        wordnet.synsets("test")
    except Exception:
        # Either nltk is missing or its data has not been downloaded.
        try:
            import nltk
            nltk.download("wordnet", quiet=True)
            nltk.download("omw-1.4", quiet=True)
            from nltk.corpus import wordnet
            wordnet.synsets("test")
        except Exception:
            print("NOTINSTALLED")
            return 0

    lSenses = wordnet.synsets(sWord)
    if not lSenses:
        print("NOWORD")
        return 0

    lLines = []
    setSeen = set()
    for oSense in lSenses:
        sPos = describe(oSense.pos())
        sDefinition = oSense.definition()
        for oLemma in oSense.lemmas():
            sName = oLemma.name().replace("_", " ")
            if sName.lower() == sWord:
                continue
            sKey = (sName + "|" + sDefinition).lower()
            if sKey in setSeen:
                continue
            setSeen.add(sKey)
            lLines.append(sName + "\t" + sName + " -- " + sPos + ": " + sDefinition)

    # Antonyms after every synonym: the opposite word, read with the sense it is opposite in.
    for oSense in lSenses:
        sPos = describe(oSense.pos())
        for oLemma in oSense.lemmas():
            for oOpposite in oLemma.antonyms():
                sName = oOpposite.name().replace("_", " ")
                sKey = ("antonym|" + sName).lower()
                if sKey in setSeen:
                    continue
                setSeen.add(sKey)
                lLines.append(sName + "\t" + sName + " -- opposite of " + oLemma.name().replace("_", " ") + ", " + sPos + ": " + oOpposite.synset().definition())

    if not lLines:
        # A word can have senses but no other lemmas: report the senses
        # themselves so the definition is still available.
        for oSense in lSenses:
            lLines.append(sWord + "\t" + sWord + " -- " + describe(oSense.pos()) + ": " + oSense.definition())

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    print("\n".join(lLines))
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        print("NOTINSTALLED")
        sys.exit(0)
