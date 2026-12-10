# Alberta Legislation XML (schema v0.1)

A converter that turns saved Alberta King's Printer pages into tagged XML.

| File | What it is |
|---|---|
| `alberta-legislation.xsd` | The schema. Loose on purpose: easy to tighten later. |
| `akp2xml.py` | Converter for **any saved Alberta King's Printer HTML page** (Acts and regulations). |
| `xml2html.py` | Turns the XML into one simple, readable HTML page (embedded stylesheet, no scripts). |
| `html/*.html` | HTML versions of the four test files. |
| `*.xml` + `*.report.txt` | Test outputs, all valid against the schema: *Health Professions Act* (large, 29 schedules), *Occupiers' Liability Act* (RSA 2000), *Opioid Damages and Health Care Costs Recovery Act* (SA 2019, unnumbered schedule), *Out-of-Country Health Services Regulation* (Alta Reg 78/2006), *Alberta Rules of Court* (Alta Reg 124/2010: rules, 135 forms, fee tables, definitions appendix). |

## Use

```
python3 akp2xml.py "Saved Page.htm" -o act.xml --report act.report.txt
xmllint --noout --schema alberta-legislation.xsd act.xml
python3 xml2html.py act.xml -o act.html          # options: --no-toc, --no-history
```

In the HTML every section and unit keeps its XML id (link to `act.html#s1_1_b`) and
carries its full citation in `data-cite`. Restyle by editing or replacing the `<style>` block;
class names are listed at the top of `xml2html.py`.
Python 3.9+ standard library only. `xmllint` (libxml2) is only needed to validate.

## Structure

```
Statute | Regulation
  Identification: Title, ShortTitle, Citation (McGill), Chapter/ConsolidatedNumber,
                  RegulationNumber, EnablingAct, ConsolidatedUpTo, CurrentToDate
  Introduction/Enacts/Text
  Body
    Part > Division > Heading (flat marker) > Section
  Schedule (same content as Body)

Section > Subsection (1) > Clause (a) > Subclause (i) > Paragraph (A) > Subparagraph (I)
  each unit: MarginalNote?, Label, Text | Repealed, child units, ContinuedText,
             Note, Table (Row/Cell), HistoricalNote, Unclassified
  attributes: id (stable, e.g. s1_1_b.1, sch3_s4_2), pinpoint (e.g. "s 1(1)(b.1)",
              "sch 3, s 4(2)"), type="definition"
Inline: DefinedTerm, XRefExternal (Act / regulation names), Emphasis
```

Full citation = `Identification/Citation` + `, ` + `@pinpoint`,
e.g. *Health Professions Act*, RSA 2000, c H-7, s 1(1)(b.1).

## How akp2xml reads the page

It uses the Word paragraph styles King's Printer leaves in its HTML
(`Section`, `Subsection`, `Clause`, `Subclause`, `Paragraph`, `Sidenote*`,
`PartTitle`, `DivisionTitle`, `Heading`, `Citation`, `schednumhead`, `schedname`,
`Title0`/`Actname`/`Consolidate` for regulations). Only the legislation itself is read
(the `htmlDocument` part of the page), not the site menus.
The table of contents is skipped because it can be rebuilt from the structure.

Also handled generally:
- Style variants (`Subsection1`, `SidenoteXSB`, `Clausedef`...) are mapped to their base style
  and counted in the report.
- Rules: if the title contains "Rules", units are cited and id'd by rule (`r 1.1`, id `r1.1`).
- Headings like `Schedule C Division 1 Tariff ...` and `APPENDIX DEFINITIONS` open a
  Schedule (an appendix is kept as a Schedule with Label "Appendix").
- Forms: a heading `Form 12 [Rule 3.25]` opens a `<Form>` (id `schA_form12`, pinpoint
  `sch A, Form 12`). Everything until the next form, Part, Division or titled schedule is
  kept as plain lines (`Unclassified`) and tables inside it; the report gives one line per form.
- Unnumbered definitions (`“Court” means ...`) get ids from the term (`app_def-court`) and their
  `(a)`, `(i)` items nest under them.

## Unexpected content (general fallback)

Nothing is dropped. Whatever the converter does not recognise is kept **in its
original position** and listed in the report:

- an unknown paragraph style -> `<Unclassified sourceClass="WeirdStyle">text</Unclassified>`
- text outside any paragraph (list items, headings, divs) -> `<Unclassified sourceTag="li">`
- an HTML table -> `<Table><Row><Cell>...` (cells keep italics and Act names)
- an image -> `<Unclassified sourceTag="img">[image: alt text]</Unclassified>`
- unnumbered continuation lines -> `<ContinuedText>`, placed by style and indent
- amendment history or a section number in the wrong style -> detected from the text

Amendment history is rewritten in McGill form, with King's Printer's original kept:
`<HistoricalNoteSubItem source="2019 c22 s6">SA 2019, c 22, s 6</HistoricalNoteSubItem>`
(`RSA 2000 cH-7 Sched. 23 s1` -> `RSA 2000, c H-7, sch 23, s 1`; `AR 78/2006 s6` ->
`Alta Reg 78/2006, s 6`; `24/2021` -> `Alta Reg 24/2021`). An item that doesn't match is
left as printed, with no `source`, and listed in the report.
Repeal notes get the same treatment: `<Repealed source="repealed 2019 c22 s6;">repealed SA 2019, c 22, s 6;</Repealed>`.

To handle something properly later, search the outputs for `Unclassified`, then add
the style to `UNIT_LEVELS` / `SKIP` / `FRONT`, or add an `h_<StyleName>` method.

## Known limits (v0.1)

- Tables typed as plain paragraphs rather than an HTML table (e.g. the HPA s 158
  fines table) come out as `Unclassified` lines; formulas come out as `ContinuedText`.
- Unlabelled continuation text ("and the proceedings ... concluded;") is placed by
  paragraph style and indent; each one is listed in the report to check.
- Cross-references ("section 56", "Part 4") are not linked yet; `XRefExternal@link`
  is reserved for that.
- RSA vs SA is inferred from the amendment-history notes (an Act first enacted
  after 2000 shows e.g. `2010 cA-19.5`; otherwise RSA 2000 is assumed and flagged if unconfirmed).
