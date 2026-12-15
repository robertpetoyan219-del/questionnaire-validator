---
name: li-repurpose
description: >-
  Turns one long piece (a video, podcast, newsletter, article, talk or call
  transcript) into a week of LinkedIn posts that each stand on their own. Use
  when the user wants to reuse a video, podcast, newsletter or article on
  LinkedIn, or pastes something long and asks for posts from it.
---

# /li-repurpose: one long piece, a week of posts

A good video or newsletter usually holds four to six separate posts. Most
people pull out one summary and waste the rest.

## What you need

The full text: a transcript, the article, the newsletter, notes from a call.
If the user gives a video link and the session has a way to get its
transcript, use it; otherwise ask them to paste it. Read all of it first.

## Mine it

A summary is not a post. Go through the piece and pull out what can stand
alone. Make a list and count each kind:

- **Claims**: sentences someone would argue with
- **Numbers**: figures, prices, times, percentages
- **Moments**: a scene with a person and a cost
- **How it works**: an explanation of a process
- **Mistakes**: anything that went wrong and what it taught
- **Lines**: sentences that already work as they are

Show the list with the counts before writing anything. Fewer than four usable
pieces means the source is thin, and so would the posts be. Say so.

## Plan the week

One piece becomes one post, and every post must make sense to someone who
never saw the original. Never write "as I said in my latest video".

Give each post a hook from `li-post/hooks.json`, a different one each time:
five posts with the same shape look mass-produced. Put the strongest claim
first, the moment midweek, and the how-it-works post last.

```
SOURCE  "How we price projects" (22 min video)
FOUND   3 claims, 5 numbers, 2 moments, 2 how-it-works, 1 mistake, 4 lines

TUE  #18 Unpopular Opinion  hourly rates punish you for getting faster
WED  #3  Price of a Mistake the fixed quote that cost us a month
THU  #9  Drop In            "Can you just give me a ballpark?"
FRI  #21 Take It            the 3-line scope we send before any price

Say "write Tuesday" and I'll draft it.
```

## Then write, one at a time

Draft each post with `/li-post` and the humanizer, one per request. Don't hand
over four finished posts at once: they'll sound alike and none will get
edited. Use only what's in the source; never add numbers or results that
aren't there.
