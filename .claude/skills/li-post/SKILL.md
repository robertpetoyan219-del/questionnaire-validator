---
name: li-post
description: >-
  Turns one idea into a LinkedIn post in the user's own voice. Offers three
  hooks from 21 hook formulas, writes the full post, runs it through the
  humanizer and hands back a block ready to paste. Use for "write a LinkedIn
  post", "post about...", "make this a LinkedIn post", "give me hooks for...".
  It never posts anything: the user pastes it.
---

# /li-post: one idea in, one post out

## 1. Whose voice

Open `~/.claude/linkedin/voice.md`.

- **It's there:** write the way it says. Its banned words stay banned and its
  off-limits topics stay off limits.
- **It isn't:** stop and ask for three posts the user wrote themselves, pasted
  as text. Fill in `voice-template.md` from this folder using those posts and
  save it as `~/.claude/linkedin/voice.md` (make the folder if needed). Tell the
  user it's saved and that every li- skill reads it. Never invent a voice.

## 2. One true thing

A post is built on one real event, number or opinion of the user's. If all
you have is a topic ("AI in sales"), ask one question and wait: what happened,
who was there, what did it cost or save?

## 3. Three hooks

Read `hooks.json` in this folder: 21 formulas, numbered. Choose three
different formulas that fit this idea and write each as a finished first line.
Say which one you'd use, in one sentence.

## 4. Write it

On the chosen hook:

- The first line works alone. On a phone the post is cut after about two
  lines, so line one has to earn the tap on "more".
- Line two pays off line one. No warming up.
- Then short paragraphs of one to three lines, a blank line between each.
- One idea per post. If a second one turns up, keep it for another post and
  say so.
- End on one thing: a question only this post could ask, or one thing to do.
  Never both, and never "Thoughts?" or "Agree?".
- 800 to 1,300 characters.
- Numbers beat adjectives. **Never make up** a number, client, result or
  quote. If one is missing, write `[your number]` and point at it.
- No links in the post body. If it needs one, give it separately and mention
  that LinkedIn tends to show posts with links to fewer people.
- Three hashtags at most, at the end, and only ones people actually follow.

## 5. Humanize

Save the draft as `draft.txt` and run the humanizer from the li-human skill:

```bash
python3 ~/.claude/skills/li-human/humanizer.py clean draft.txt -o post.txt
python3 ~/.claude/skills/li-human/humanizer.py score draft.txt post.txt
```

If the file isn't at that path (a plugin or project install), find it with
`find ~/.claude . -path '*li-human/humanizer.py' 2>/dev/null | head -1`.
Rewrite every line it lists under "rewrite these yourself", read each swap in
its sentence, and score again. Show the user only the cleaned post.

## 6. Hand it over

The post goes in one code block, exactly as it should be pasted. Under it:

```
READY TO PASTE
hook       #17 Time Anchor
length     1,084 characters
humanizer  7 fixes, score 86 PASS
```

Then say: **Nothing goes on LinkedIn until you say yes.** "Say yes and I'll
log it, or tell me what to change."

On yes, add one line to `~/.claude/linkedin/log.md`: the date, the hook number
and name, and the first line. That's all: the user posts it themselves.

## Example

`/li-post I batch my posts on Sunday nights now`

```
HOOKS
1. #17 Time Anchor   Writing a week of posts used to take me 5 hours. It now takes 20 minutes.
2. #2  The Flip      Everyone says post every day. I write once a week, on Sunday night.
3. #9  Drop In       Sunday, 9pm. Kids asleep, phone notes open, five posts to write.

I'd use 1: the two times do the work and both are yours.
```
