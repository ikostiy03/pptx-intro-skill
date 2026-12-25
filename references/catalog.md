# Netpeak layouts

Generated from `catalog.json`. The number is the slide number in the official template, so designers' "slide 45" means the same slide here.
Numbers after a slot are the characters that fit at full size; the engine shrinks a little beyond that, then reports OVERFLOW.
`images` and `chart` share the same area where a layout lists both.


## cover

| # | Use for | Slots | Notes |
|---|---|---|---|
| 6 | Dark blue gradient, centred. Default cover for talks and reports | title 77, text 108 | text: speaker\nrole |
| 7 | Blue-orange gradient, centred | title 77, text 108 | text: speaker\nrole |
| 8 | Light blue gradient, centred | title 77, text 108 | text: speaker\nrole |
| 9 | Blue-orange gradient, title with a subtitle line | title 77, text 108 | title: TITLE\nsubtitle; text: speaker\nrole |
| 10 | Light gradient, speaker photo, partner logo | title 44, text 54, images×2 | images: speaker photo, partner logo |
| 11 | Blue-orange gradient, speaker photo, partner logo | title 44, text 54, images×2 | images: speaker photo, partner logo |
| 12 | White left half, gradient right, partner logo | title 50, subtitle 47, images×1 | images: partner logo |
| 13 | Speaker cut-out (transparent PNG) on gradient | title 39, text 26, images×2 | text: name\nrole; images: cut-out, partner logo |

## cover-proposal

| # | Use for | Slots | Notes |
|---|---|---|---|
| 15 | Proposal cover: blue, client site in a laptop | title 64, text 144/144, images×2 | title: SEO FOR client.com; text: Valid till\ndate, Prepared by\nname; images: site screenshot, client logo. Badge captions and the NOTE text are ready-made; badge captions are in Ukrainian |
| 16 | Proposal cover: blue band, row of 8 badges | title 64, text 57/57, images×2 | same as 15 |
| 17 | Proposal cover: white left, gradient right with laptop | title 50, text 48, images×2 | text: date\nname; images: site screenshot, client logo. Badge captions and the NOTE text are ready-made; badge captions are in Ukrainian |
| 18 | Proposal cover: white left, blue right with laptop | title 50, text 48, images×2 | same as 17 |

## agenda

| # | Use for | Slots | Notes |
|---|---|---|---|
| 22 | Agenda, white. Numbers are added for you (up to 8) | items×8 | items: ["SECTION", ...] |
| 23 | Agenda, black | items×8 | items: ["SECTION", ...] |

## divider

| # | Use for | Slots | Notes |
|---|---|---|---|
| 19 | Blue section divider. Default | title 87 |  |
| 20 | Black divider, only for strong emphasis | title 91 |  |
| 110 | White left with title, branded photo right. Also a closing slide with a QR code | title 49, images×1 | images: QR code (optional); swap the photo with "img": {"2157": "netpeak:119"} (119-126) |

## cards

| # | Use for | Slots | Notes |
|---|---|---|---|
| 33 | 2 cards, small title left | title 43, subtitle 131, text 157, label, items×2 (title 28, body 251) |  |
| 34 | 3 wide cards: room for 2-4 lines each | title 65, text 157, label, items×3 (title 154, body 388) |  |
| 32 | 4 cards 2x2 | title 43, subtitle 131, text 157, label, items×4 (title 28, body 251) |  |
| 31 | 6 cards 2x3 | title 43, subtitle 65, text 157, label, items×6 (title 28, body 71) |  |

## columns

| # | Use for | Slots | Notes |
|---|---|---|---|
| 35 | 3 columns with arrows, much white space | title 39, subtitle 101, items×3 (title+body 616) |  |
| 36 | 6 text blocks 3x2 | title 39, subtitle 101, items×6 (title+body 227) |  |
| 37 | 12 text blocks 4x3, dense | title 39, subtitle 101, items×12 (title+body 229) |  |

## rows

| # | Use for | Slots | Notes |
|---|---|---|---|
| 46 | 2 rows: heading -> text | title 39, subtitle 101, label, items×2 (title 262, body 422) |  |
| 45 | 3 rows: heading -> text | title 39, subtitle 101, label, items×3 (title 262, body 482) |  |
| 47 | 4 rows: heading -> text. Good for steps | title 39, subtitle 101, label, items×4 (title 262, body 422) |  |

## bullets

| # | Use for | Slots | Notes |
|---|---|---|---|
| 40 | Hub: 8 points around one idea | title 119, text 141, items×8 (body 167) | text: the centre; use exactly 8 items |
| 38 | Up to 8 short points with arrows, 3 columns | title 79, text 501, items×8 (body 68) | items: ["point", ...]; text: small bold heading |
| 39 | Up to 12 short points with arrows, 2 columns | title 79, text 525, items×12 (body 100) | items: ["point", ...]; text: small bold heading |

## photo

| # | Use for | Slots | Notes |
|---|---|---|---|
| 41 | Tall photo right, text left | title 43, subtitle 56, text 157, label, images×1 |  |
| 42 | Photo centre, text left, caption right | title 43, text 1062/183, label, images×1 | text: body, small caption |
| 43 | Wide photo below, text on top | title 66, subtitle 131, text 332, label, images×1 |  |
| 44 | 4 photo cards | title 66, subtitle 131, label, items×4 (image, title 48, body 342) | item title: NAME\nsubtitle |

## chart

| # | Use for | Slots | Notes |
|---|---|---|---|
| 49 | One chart left, text right | title 27, subtitle 71, text 1346, label, button, images×1, chart |  |
| 51 | Two charts side by side | title 66, subtitle 131, text 240/240, label, images×2, chart×2 | text: caption left, caption right |
| 52 | Progress ring with a number, statement right | text 7/388/548, label, button, chart | text: 70%, statement, body; chart: {"type":"donut","value":70} |
| 53 | One chart right, text left | title 43, subtitle 70, text 1291, label, button, images×1, chart |  |
| 54 | Black, full-width chart with one conclusion | title 61, text 8, label, chart | title: the conclusion in a sentence; text: key number |

## funnel

| # | Use for | Slots | Notes |
|---|---|---|---|
| 50 | 4-stage funnel, text right | title 27, subtitle 71, text 1346, label, items×4 (title 20, body 52) | use exactly 4 items |

## timeline

| # | Use for | Slots | Notes |
|---|---|---|---|
| 55 | 4 columns on a time line, several entries each | title 199, label, items×4 (title 24, body 547) | item body: label\ntext\nlabel\ntext |
| 56 | Bar with 4 phases and notes | title 199, label, items×4 (title 224, body 10) | item title: phase (short); body: note |

## growth

| # | Use for | Slots | Notes |
|---|---|---|---|
| 61 | 3 growing circles with a result badge. Only when the numbers grow | title 39, subtitle 50, text 50, items×3 (title 169) | item title: 100 000\nusers\nDecember; text: +120%\nin 3 months |

## table

| # | Use for | Slots | Notes |
|---|---|---|---|
| 67 | One table, any size up to about 9 rows | title 39, subtitle 101, button, table | "total": true styles the last row as a total |
| 68 | Two small tables side by side | title 39, subtitle 101, text 35/35, button, table×2 | text: caption left, caption right |

## results

| # | Use for | Slots | Notes |
|---|---|---|---|
| 92 | 1 big number + chart or screenshot | title 39, subtitle 101, items×1 (title 7, body 143), images×1, chart |  |
| 93 | 2 big numbers + chart or screenshot | title 39, subtitle 101, items×2 (title 7, body 143), images×1, chart |  |

## case

| # | Use for | Slots | Notes |
|---|---|---|---|
| 94 | Case: meta row, 2 images, task and result | title 66, subtitle 131, text 265/28/70/70/933/933, label, images×2 | text: about, Year\n2026, Category\nname, Extra\nvalue, Task\ntext\npoints, Result\ntext\npoints |
| 96 | Case: 2 stacked screenshots, client logo | title 100, text 1153, label, images×3 | images: top, bottom, client logo |
| 95 | Case: 2 big numbers + chart or screenshot | title 100, text 9, label, items×2 (title 7, body 143), images×1, chart | text: client name |
| 97 | Case as a mosaic: numbers, quote, statement | title 65, text 99/143/251/359/419/287, label, items×2 (title 7, body 143) | text: statement, small title, its text, caption on the blue arrow card, quote, source |
| 98 | Same mosaic on black | title 65, text 99/143/251/359/389/287, label, items×2 (title 7, body 143) | text: statement, small title, its text, caption on the blue arrow card, quote, source |

## quote

| # | Use for | Slots | Notes |
|---|---|---|---|
| 88 | Short quote with the big star | text 279, label |  |
| 89 | Quote with author and photo | text 223/162, label, images×1 | text: quote, AUTHOR\nrole |
| 90 | Long quote, small title left | title 65, text 441/1062, label | text: quote, comment |

## team

| # | Use for | Slots | Notes |
|---|---|---|---|
| 85 | Up to 4 people with 3 facts each | title 39, items×4 (image, title+body 531) | body: role\nfact\nfact\nfact |
| 86 | Up to 4 people with a full bio | title 38, items×4 (image, title 72, body 489) | title: NAME\nrole; body: **Projects**: ... |
| 84 | Up to 4 people, large photos | title 39, subtitle 101, label, items×4 (image, title+body 177) | item: image, title = name, body = role |
| 83 | Up to 8 people, text left | title 39, text 1138, items×8 (image, title+body 60) |  |
| 82 | Up to 12 people | title 39, items×12 (image, title+body 60) |  |

## product

| # | Use for | Slots | Notes |
|---|---|---|---|
| 100 | 4 phone screens | label, images×4 | images: portrait screenshots |
| 101 | 1 phone screen, text left | title 66, subtitle 131, text 721, label, images×1 | text: category\nTITLE\ntext |
| 102 | 1 phone screen on black | title 66, subtitle 131, text 754, label, images×1 | text: category\nTITLE\ntext |
| 104 | Website in a laptop, text left | title 42, subtitle 44, text 721, label, images×1 | text: category\nTITLE\ntext |
| 105 | 2 websites in laptops | title 27, subtitle 70, text 602, label, images×2 |  |
| 103 | 3 tall images with captions | title 42, subtitle 44, text 721, label, items×3 (image, body 161) | text: category\nTITLE\ntext |

## about

| # | Use for | Slots | Notes |
|---|---|---|---|
| 70 | Netpeak in numbers with badges and awards. Ready-made facts: check them before sending | title 41 |  |
| 71 | Certificates and awards wall. Ready-made facts: check them before sending | nothing to fill |  |
| 73 | Office map. Ready-made facts: check them before sending | title 38, text 186 |  |
| 74 | Media logos, black | title 79 |  |
| 75 | Client logos | title 79 |  |
| 76 | Social responsibility, detailed. Ready-made facts: check them before sending | title 39 |  |
| 77 | Social responsibility, short. Ready-made facts: check them before sending | title 79 |  |
| 78 | Reporting dashboard | title 66, text 1490 |  |
| 79 | Client account | title 66, text 1490, button |  |
| 80 | Fractal companies. Ready-made facts: check them before sending | title 39, text 501 |  |
| 72 | Netpeak in 7 big numbers. Ready-made facts: check them before sending. With your own items: any 4 or 7 big numbers | title 20, text 206, label, items×7 (title 3, body 14) |  |

## contacts

| # | Use for | Slots | Notes |
|---|---|---|---|
| 108 | 1 contact | title 119, items×1 (image, title 96, labels, contacts) | item: image, title = Name\nrole, contacts = mail\ntelegram\nphone, labels (default Ukrainian: Пошта\nТелеграм\nТелефон) |
| 107 | 2 contacts | title 119, items×2 (image, title 96, labels, contacts) | item: image, title = Name\nrole, contacts = mail\ntelegram\nphone, labels (default Ukrainian: Пошта\nТелеграм\nТелефон) |
| 109 | 4 contacts | title 119, items×4 (image, title 96, labels, contacts) | item: image, title = Name\nrole, contacts = mail\ntelegram\nphone, labels (default Ukrainian: Пошта\nТелеграм\nТелефон) |

## closing

| # | Use for | Slots | Notes |
|---|---|---|---|
| 111 | Dark blue gradient. Default closing slide | title 77 |  |
| 112 | Blue-orange gradient | title 63 |  |
| 113 | Speaker card: photo and contacts | title 52, text 168/86, images×1 | text: NAME\nrole, mail\ntelegram\nphone |
| 114 | QR codes of Netpeak social media, Ukrainian. Ready-made facts: check them before sending | title 59 |  |
| 115 | Big QR code to more cases | title 23, images×1 |  |
| 117 | Full-screen branded photo with logo: first or last slide | nothing to fill |  |

## Photo bank

`"netpeak:118"` to `"netpeak:126"` work as an image anywhere: branded blue halftone photos (people with VR headsets 118 and 123, old computers 119-122, typewriter 124, engineer 125, cash register 126).

Slides 1-5, 14, 21, 24-30, 48, 57-60, 62-66, 69, 81, 87, 91, 99, 106 and 116 are help pages, section labels or hand-drawn infographics whose shapes do not follow the numbers. They are not in the catalogue.
