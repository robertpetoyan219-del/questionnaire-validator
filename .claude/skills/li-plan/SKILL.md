---
name: li-plan
description: >-
  Plans the user's LinkedIn week: what to post each day, when, which hook to
  use, and which ten people to engage with. Use when the user asks for a
  LinkedIn plan, a content calendar or a posting schedule, or is stuck for
  what to post.
---

# /li-plan: the week on one screen

Run it once a week, same day each time. The other skills do the writing; this
one decides what gets written.

## What you need

Read `~/.claude/linkedin/voice.md`, `~/.claude/linkedin/log.md` and the last
`~/.claude/linkedin/plan.md` if they exist, so the week doesn't repeat what
went out in the last two weeks. If there's nothing to read, ask once:

1. What they sell and who to.
2. The three or four topics they want to be known for.
3. **What happened this week**: a client conversation, a number, a mistake,
   something they built, an argument. Posts come from here, not from topics.
4. The people and companies (10 to 20) they most want noticing them.

## Posts

Three or four a week is plenty. A fifth post is usually the weak one.

Mix these, never the same kind two days running:

| kind | how often | what it does |
| --- | --- | --- |
| **Result** | weekly | something that happened, with a number |
| **Opinion** | weekly | a view some readers will argue with |
| **How-to** | weekly | a step the reader can try this week |
| **Story** | every other week | one moment, a person, what it cost |
| **Offer** | every other week | what they sell, said plainly |

For each post: the kind, the angle taken from this week's real events, and
the hook number from `li-post/hooks.json`. An angle, not a topic: "AI" is a
topic, "the client who caught our AI draft because of one em dash" is a post.

## Times

Post when their readers are working. For business readers in one time zone,
Tuesday to Thursday between 7:30 and 9:30 in the morning, their readers' time,
is a fine default. Say this plainly too: **the first line matters far more
than the hour.** If the hooks aren't working yet, fiddling with times won't
fix it.

## People

Ten names, in three groups:

- **4 big accounts** whose readers the user wants. Comment early, while there
  are fewer than 20 comments.
- **4 peers** at the same level. These are the ones who comment back.
- **2 possible buyers.** Comment on their posts for a few weeks before any
  message, and never pitch in a comment.

Twenty minutes a day, before the user's own post goes out.

## What you hand back

```
WEEK OF 15 DECEMBER

MON  comment round only
TUE  8:00  RESULT   #17 Time Anchor   the Sunday batch: 5 hours down to 20 minutes
WED  comment round only
THU  8:15  OPINION  #18 Unpopular     most companies don't need a LinkedIn strategy
FRI  8:30  HOW-TO   #21 Take It       the 4-line email for a client who goes quiet

PEOPLE  4 big, 4 peers, 2 buyers
  ...

Say "write Tuesday" and I'll draft it.
```

Save it to `~/.claude/linkedin/plan.md` so `/li-post` can use it. Nothing is
scheduled or posted: it's a plan the user follows.
