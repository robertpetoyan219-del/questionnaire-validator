---
name: li-audit
description: >-
  Looks back at the user's published LinkedIn posts and finds what actually
  worked, what didn't, and what to stop. Use when the user shares LinkedIn
  numbers or old posts and asks which ones did well, why one died, for an
  audit of their posts, or what to do more of.
---

# /li-audit: what the user's own numbers say

Every rule in this pack is a starting guess. The user's last 20 or 30 posts
are the evidence.

## What you need

Any of these:

- The analytics export from LinkedIn (a spreadsheet of posts with
  impressions, reactions, comments and reposts).
- A screenshot of each post's numbers.
- Just the posts with their reaction and comment counts, for a first look.
- Their follower count, roughly.

If `~/.claude/linkedin/log.md` exists, use it too: it records the hook behind
each post.

## What to measure

Impressions mostly track how many followers someone has, so don't rank by
them. Work these out and show the sums:

| measure | sum | it shows |
| --- | --- | --- |
| **Engagement rate** | (reactions + comments + reposts) / impressions | did the post earn the people who saw it |
| **Talk ratio** | comments / reactions | did it start a conversation or just get a nod |
| **Reach** | impressions / followers | did it travel beyond the user's own followers |
| **Saves and sends** | if the export has them | the best sign a post was worth keeping |

A post seen by 1,500 people that got 55 comments beat one seen by 20,000
that got 8.

## Find the pattern

Put the top five and bottom five side by side and look at:

1. Hook number
2. Format: text, carousel, picture, video
3. Length
4. Topic
5. Whether the user answered comments in the first hour
6. Day and time, last, and only if nothing above explains it. It rarely does.

Say each finding as a claim with its evidence and how sure you are. With 30
posts there can be a pattern. With 6 there can't, and say that instead of
inventing one. Never adjust or guess numbers the user didn't give.

## What you hand back

```
AUDIT  ·  28 posts  ·  1 September to 10 December

TOP 5 BY ENGAGEMENT RATE
  7.9%  #3  Price of a Mistake  "Not writing a contract cost me..."   2,100 imp
  ...

BOTTOM 5
  0.5%  #13 What's in My Kit    "The 9 tools I use every day"         9,800 imp
  ...

WHAT IT SAYS
1. Posts about your own mistakes: 6.0% on average, against 1.3% for the
   rest. 6 posts. Your clearest signal.
2. Tool lists get seen and ignored: lots of impressions, almost no comments.
3. Day of the week shows nothing. Stop worrying about it.

STOP  tool lists
MORE  your own mistakes, with what they cost
```

Then pass the findings to `/li-plan`, so next week is built on the user's own
results.
