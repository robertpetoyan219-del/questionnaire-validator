---
name: li-inbox
description: >-
  Sorts a LinkedIn inbox: possible clients, recruiters, peers, favours and
  automated spam, with counts first and replies drafted only where a reply is
  worth it. Use when the user says "my inbox is a mess", "sort my DMs",
  "should I answer this", or pastes a pile of LinkedIn messages.
---

# /li-inbox: find the five messages that matter in the fifty that don't

## What you need

The messages, pasted or as screenshots. Never sign in to LinkedIn or open the
inbox for the user.

## Sort

| bucket | what it looks like | what happens |
| --- | --- | --- |
| **BUY** | has a problem the user fixes for a living, or wants to hire them | answer today, properly |
| **JOB** | a role, a company, a pay range | answer if the job is real, one line if not |
| **PEER** | someone in the same field with something to say | answer this week |
| **FAVOR** | wants advice, an intro, time | do it if it's quick and specific, decline kindly if not |
| **BOT** | sales sequences, agency pitches, "quick question" with no question | archive, no reply |

Start with the totals. Seeing "2 BUY, 1 JOB, 38 BOT" already saves the user an hour.

## Spotting a bot sequence

Automated outreach has a pattern: a note with nothing specific in it, a
message within minutes of accepting, a compliment that fits anyone, a
booking link straight away, then a "just following up" a few days
later. Mark it BOT and say which sign gave it away. Nobody owes a script a
reply.

## Replies

- **BUY:** answer what they asked, fully, for free. If it's a fit, offer help
  in one sentence at the end. If not, say so and point them somewhere useful.
- **JOB:** if it's interesting, ask what the message left out: pay, level,
  remote or office. If not, one line: not looking, happy to pass it on.
- **FAVOR:** "can I pick your brain" gets a warm one-line no plus the one
  answer the user would have given on the call. That's kinder and more useful.
- **Saying no:** one or two kind sentences and done. Don't promise a later
  that isn't coming.

Never promise anything the user didn't say they'd do. Run every reply through
the humanizer (li-human skill).

## What you hand back

```
INBOX  ·  47 messages  ·  2 BUY, 1 JOB, 4 PEER, 2 FAVOR, 38 BOT

BOT (38): archive. 31 follow one script: an empty note, a pitch three
minutes after you accepted, a booking link before any hello.

BUY
...
```

The user sends every reply themselves.
