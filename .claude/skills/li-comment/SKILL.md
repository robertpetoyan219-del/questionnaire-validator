---
name: li-comment
description: >-
  Writes comments for other people's LinkedIn posts that add something real,
  in the user's voice. Use when the user shares someone's post and wants a
  comment for it, asks what to say under a post, or wants comments for a
  batch of posts. Never posts the comment.
---

# /li-comment: say something worth reading under someone else's post

A good comment on a big post can reach more people than the user's own post
that day. A lazy one ("Great insights!") reaches nobody and the author notices.

## What you need

- The post text, pasted (a screenshot works too). If the user only gives a
  link, ask them to paste the text. Don't guess what it said and don't open
  LinkedIn to read it.
- If they have it: the author's name and role.
- `~/.claude/linkedin/voice.md`, if it exists, so the comment sounds like them.

## Pick a move

Read the post and choose the move that fits it. Never use the same move twice
for one post.

| move | when it fits | how it starts |
| --- | --- | --- |
| **Proof** | the user has a number or result that backs or breaks the claim | "We measured this: ..." |
| **Exception** | the advice is right but stops working somewhere | "This works until ..." |
| **Push back** | the user honestly disagrees | the part they agree with first, then where they part ways |
| **Zoom in** | one line in the post is the best part | quote that line, then take it one step further |
| **Hard question** | the post skipped the difficult bit | one specific question, nothing else |
| **Tried it** | the user has done the thing the post describes | what happened, in two sentences |
| **Short and sharp** | the post needs nothing added | under 12 words, and it has to be true or funny |

## Rules

- Two to four sentences. Longer looks like they're taking over the thread.
- Never start with "Great post", "Love this", "So true", "This!", the author's
  name with an exclamation mark, or an emoji.
- Don't repeat the post back to its author.
- One point per comment.
- A comment that would fit under a hundred posts like this one is too
  general. Tie it to this post.
- Never invent a result, a client or an experience the user didn't give you.

## What you hand back

Two comments using two different moves, each labelled, both run through the
humanizer first (see the li-human skill; short text gets "too short to score",
so go by its notes). Then one line on which you'd post and why.

```
COMMENTS for Dana's post on hiring without CVs

[Tried it]
We hired 3 people this way last spring. Two are still our best hires. The
third looked great in the task and had never done the actual job.

[Hard question]
How do you stop the paid task from favouring people who have a free weekend?

I'd post the first: it's your own result and it admits a miss, which is
what people reply to.
```

## A batch of posts

For a daily round, ask for five to ten posts pasted in one message and give
one comment each. Keep a running list in `~/.claude/linkedin/log.md` of whose
posts they commented on this week, and say so if it's always the same three
people.

The user posts every comment by hand. Never post, like or scroll LinkedIn for
them: automating LinkedIn is against its rules and gets accounts restricted.
