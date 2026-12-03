# MegaBases

Copy-and-paste lab databases for *C. elegans* labs, built on the spreadsheets labs already use.
Each database comes in a **Google Sheets** version (Apps Script) and, where available, a
**Microsoft Excel** version (Office Scripts). No coding needed: you paste the files in and run a setup.

| Database | Google Sheets | Microsoft Excel |
|---|---|---|
| Strain collection | [google-apps-script/strain-collection](google-apps-script/strain-collection) | [microsoft-office-scripts/strain-collection](microsoft-office-scripts/strain-collection) |
| Ordering | [google-apps-script/ordering](google-apps-script/ordering) | not yet |
| Plasmid collection | [google-apps-script/plasmid-collection](google-apps-script/plasmid-collection) | planned |
| Oligo collection | [google-apps-script/oligo-collection](google-apps-script/oligo-collection) | planned |

## Strain collection
- New strains get the next lab number (e.g. REC1, REC2) and, by strain type, the next allele or
  transgene name (vrt1, vrtSi1, vrtEx1, vrtIs1...).
- Strains from the CGC, NBRP or other labs. Other labs' strains are named with a registered prefix
  and the next free number (OH15903, OH15904...), with checks that a new prefix isn't already taken.
- A Genotyping primers column, filled in from both forms.
- Requests: copies the strain to a Requests tab, warns if it hasn't been returned yet, links to the
  CGC / NBRP order page and WormBase, and emails chosen people.
- Google version only: CGC lookup that fills in the genotype, pop-up forms, sorting by date added,
  weekly backups to Drive, and sending strain orders to the ordering sheet.

## Ordering
Request form, emails to the people who place orders, an email back to the requester when the order
is placed or arrives, and an Analysis tab with spend per grant, the total, and how often things are ordered.
Strain orders are checked against the strain collection, oligo orders against the oligo collection.

## Plasmid collection
- Plasmids get the next lab number (e.g. pREC1, pREC2), with name, who made it, date frozen,
  description, backbone, insert, resistance, source (Addgene numbers become links) and box location.
- Plasmid map and sequencing files: paste a Drive link or upload the file from the form (it is saved
  in Drive and linked). Sequencing files can be added later; the sequencing column is the last one.
- Send a plasmid to the ordering sheet (Addgene or another lab), with an email to the people who order.

## Oligo collection
- Oligos get the next lab number (e.g. oREC1, oREC2), with length, GC % and Tm worked out
  (nearest-neighbor, same as Primer3 / Primer-BLAST).
- Columns follow the lab primer list: name, gene / target, purpose, description, sequence, length.
- Paste many at once (name + sequence per line, or rows copied from the primer list), with a warning when the same sequence, or its
  reverse complement, is already in the collection.
- Search by name, gene or any piece of sequence on either strand.
- Send new or selected oligos to the ordering sheet, with one email listing every sequence.

See the README in each folder for setup steps.
