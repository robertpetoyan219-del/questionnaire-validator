---
name: li-human
description: >-
  The humanizer. Takes the AI tells out of a LinkedIn post, comment, reply or
  message: em dashes, stock AI words and filler, and the hidden characters AI
  text carries (the "watermark"). Then scores it on five checks before the
  user sees it. Use on every draft from the li- skills, and whenever the user
  asks to humanize something, "make this sound less like AI", or "will this
  get flagged".
---

# /li-human: the humanizer

It's a real script in this folder. Run it, don't eyeball it.

```bash
python3 "${CLAUDE_SKILL_DIR}/humanizer.py" clean draft.txt -o post.txt   # clean it and list every change
python3 "${CLAUDE_SKILL_DIR}/humanizer.py" score post.txt                # five checks and a verdict
python3 "${CLAUDE_SKILL_DIR}/humanizer.py" score draft.txt post.txt      # before and after
```

If `${CLAUDE_SKILL_DIR}` comes up empty, the script is at
`~/.claude/skills/li-human/humanizer.py`, or find it with
`find ~/.claude . -path '*li-human/humanizer.py' 2>/dev/null | head -1`.
Keep the draft and output files in the user's folder. The word lists are in
`words.json` next to the script; if the user uses one of those words on
purpose, take it out of the file.

## What it fixes by itself

1. **Hidden characters.** Zero-width spaces and joiners, soft hyphens,
   byte-order marks, direction marks, tag characters, and odd spaces
   (non-breaking, narrow, thin). Nobody types these, they survive copy and
   paste, and no editor shows them. A joiner inside an emoji stays, so family
   and profession emoji don't break.
2. **Punctuation.** Em dashes become commas, spaced en dashes too, number
   ranges get a plain hyphen, curly quotes go straight, the one-character
   ellipsis becomes three dots, and bullet characters become hyphens.
3. **Stock words.** "Delve into" becomes "look at", "leverage" becomes "use",
   "seamless" becomes "clean", and about a hundred more. Capital letters are
   kept and links are left alone.
4. **Filler.** "In today's fast-paced world", "it's worth noting that", "let
   that sink in" and the like are cut, and the sentence is tidied up after.

## What it hands to you

Some things need judgement, so it lists them under "rewrite these yourself"
with line numbers instead of changing them:

- "Not just X, it's Y" and "This isn't X. It's Y."
- A one-line question used as a reveal: "The result?"
- Reflex closers: "Thoughts?", "Agree?"
- "Here's the thing", "Here's why", "I'm thrilled to announce"
- Sentences that end on a list of three
- More than three hashtags, stock emoji (rocket, fire, bulb, sparkles)
- Every line the same length

Rewrite each one yourself, keeping what it means. Then read every swap and cut
in its sentence: the script matches words, it doesn't read them. If "game-changer"
became "big change" and the sentence now reads oddly, fix the sentence.

## The five checks

Each is scored 0 to 100, higher is more human:

| check | what it looks at |
| --- | --- |
| **BURSTINESS** | how much sentence length varies. People mix long and short, models keep them even. |
| **SPECIFICITY** | numbers, names, days, things a reader could check, per 100 words |
| **SLOP DENSITY** | the stock words and filler from `words.json`, per 100 words |
| **FINGERPRINT** | hidden characters, em dashes, curly quotes. Any hidden character caps it at 25. |
| **VOICE** | contractions, an I, we or you in the text, and the shapes listed above |

**PASS** needs an average of 75 with no check under 60. **FLAGGED** is an
average under 55 or any check under 30. Anything else is **REVIEW**. Under 25
words it says "too short to score": go by the notes and the fixes instead.

## The order

1. `clean` the draft and read the report.
2. Rewrite the flagged lines and fix any swap that reads wrong.
3. `score` the draft against the result to show what moved.
4. Not PASS yet? Fix the weakest check it names and score again. Two rounds is
   normal. If it takes five, the draft is the problem: write a new one.
5. Show the user the cleaned text with its score, never the score alone.

## Be honest about what this is

Five checks that run on this machine, built on the signals AI detectors are
known to look at. They are not GPTZero, Originality, Copyleaks or any other
detector, they don't call one, and they can't promise what one will say.
Never tell the user a text is undetectable. Removing hidden characters is a
real, checkable fix, but it isn't a way around a cryptographic watermark, and
don't say it is.

If a post is about AI words and quotes one on purpose, the script still
swaps it: put it back and mention that SLOP DENSITY counts it.
