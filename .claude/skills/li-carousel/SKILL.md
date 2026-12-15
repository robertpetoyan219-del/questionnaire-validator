---
name: li-carousel
description: >-
  Makes a LinkedIn carousel (a PDF document post): the slide-by-slide copy,
  a cover that makes people swipe, the text that goes above it, and the PDF.
  Use when the user asks for a LinkedIn carousel or PDF post, or has a
  step-by-step idea that wants slides.
---

# /li-carousel: a PDF people swipe to the end

People spend longer on a carousel than on most posts, because every swipe is
time on the post. It suits an idea with steps. It doesn't suit one claim
stretched over ten slides.

## Is it a carousel?

Yes if the idea has an order: steps, a checklist, a before and after, a
countdown, a framework with parts. If it's one point, say so and send the user
to `/li-post` instead.

## The slides

Six to ten slides.

```
1      COVER    the promise in six words or fewer, big, plus one short line under it
2      WHY      why the reader should care, one sentence
3..n   STEPS    one idea per slide: a 3-7 word heading, at most 25 words under it
n+1    SUMMARY  every step in one list, so the screenshot works on its own
last   ASK      one thing to do: follow, comment a word, or save it. Just one.
```

- The cover decides whether anyone swipes. Spend the most time there.
- Number the slides ("3/8") so people can see the end coming.
- If a slide needs a paragraph, it's two slides.
- Put the user's name or handle small in a corner of every slide: screenshots
  get shared without the post.
- Never invent numbers or results to fill a slide. Use `[your number]`.

## The post text

A carousel still needs two or three lines above it. That's the hook people see
in the feed, so write it like the first lines of a `/li-post` post. Run the
slide copy and the post text through the humanizer (li-human skill).

## The PDF

Only after the user approves the copy. LinkedIn takes a PDF; use 1080 by 1350
pixels (4:5) per page.

Write one HTML file with a `<section>` per slide, each `width:1080px;
height:1350px; page-break-after:always`, no page margins, one accent colour,
and no text smaller than 28px (it's read on phones). If the project has its
own brand colours or fonts, use those. Then print it to PDF, for example:

```bash
"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" --headless --no-pdf-header-footer \
  --print-to-pdf=carousel.pdf carousel.html
```

Any HTML-to-PDF tool the user already has works too. Open the PDF and check
every page before handing it over.

## What you hand back

The slide copy as a numbered list, the post text in a code block, and the PDF
file once it's approved. The user uploads it to LinkedIn themselves.
