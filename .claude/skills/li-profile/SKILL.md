---
name: li-profile
description: >-
  Scores a LinkedIn profile out of 100 and rewrites the parts that lose the
  most points: headline, about, experience, featured, banner. Use when the user
  asks to improve or score their LinkedIn profile, wants a new headline or
  about section, or pastes their profile.
---

# /li-profile: score it, then fix what costs the most

Someone deciding whether to message the user looks at the headline and the
first lines of the about section, for a few seconds. The profile has to answer
"can this person help me?" in that time. A list of duties doesn't.

## What you need

Ask the user to paste: their headline, the about section, the current role
and the one before it, and say whether they have a banner, a featured section
and recommendations. A screenshot of the top of the profile is fine to start.
Never sign in to LinkedIn for them.

## 1. Score

Read `rubric.json` in this folder: ten parts, 100 points, with what a top score
looks like for each. Score every part honestly. Most first profiles land
between 40 and 60. Print the table and the total:

```
PROFILE SCORE  54/100

  headline         5/15   job title and company only
  about_opening    6/15   starts with "Passionate about"
  experience       8/15   duties, no numbers
  featured         0/10   empty
  ...
```

## 2. Fix, most points first

Rewrite in the order of points lost. One part at a time, because the user has
to paste each one in.

- **Headline** (up to 220 characters): who they help, what changes for those
  people, one proof point. Not just the job title. Give three options.
- **About, the opening lines**: everything after the first two or three lines
  is hidden behind "see more", so these lines carry the whole section. Name the
  reader's problem and what the user does about it.
- **About, the rest**: speak to one reader as "you": their problem, the fix,
  a number that backs it up, a next step. Under 1,500 characters.
- **Experience**: the current role gets one line of scope and two or three
  results with numbers. Older roles get one line each.
- **Featured**: the best post, one piece of proof, the way to get in touch.
- **Banner**: one line of what they do, one way to reach them.

Never make up a number, client or result. Where one is needed, write
`[your number]` and ask for it.

## 3. Hand it back

Each rewrite in its own code block, ready to paste, run through the humanizer
(li-human skill) first. Short pieces like a headline score as "too short", so
go by the humanizer's notes. Then score the profile again with the rewrites in
and show both totals. Be straight about the gap: if it reaches 88, say 88, and
say what the rest needs (recommendations, a banner, posting regularly) since a
rewrite can't create those.

```
HEADLINE REWRITTEN    54 -> 81
```

Nothing changes on LinkedIn until the user pastes it in.
