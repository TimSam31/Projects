# Korea Tour Package Comparison

Nine group-tour brochures (seven Korea, two Japan; mostly scanned PDFs in Bahasa Indonesia) converted to Markdown and compared.

- **[korea-tour-comparison.xlsx](korea-tour-comparison.xlsx)**: styled workbook with all 9 tours: summary, price, hidden costs, days & flights, hotels, meals, terms, sightseeing (facts + opinion), assumptions

- **[comparison.md](comparison.md)**: price, number of days, hotels, meals, flights, terms, season check
- **[sightseeing-comparison.md](sightseeing-comparison.md)**: attraction matrix (facts) plus a separate subjective assessment

## Itineraries (transcribed)

| Operator | Package | Days | Departure | File |
|---|---|---|---|---|
| Aviatour | GDAY Korea Busan Cherry Blossom + Jeonju Hanok Village | 7D/5N | 04 Apr 2027 | [aviatour.md](itineraries/aviatour.md) |
| Bayu Buana | Amazing Korea Busan with Sky Capsule Train & Jinhae Cherry Blossom (WKB2) | 7D/5N | 05–07 Apr 2027 | [bayubuana.md](itineraries/bayubuana.md) |
| Obaja | Sparkling Korea Busan + Nami Island & 1D Free Time Seoul | 7D/5N | 16 Mar 2027 | [obaja.md](itineraries/obaja.md) |
| Panorama JTB | Korea Busan + Maehwa Village, Gurye Sansuyu Village & Strawberry Picking | 8D/6N | 16 Mar 2027 | [panorama.md](itineraries/panorama.md) |
| Rotama | Rotama Korea Highlights & Inspire Aurora Square by TW | 5D/3N | 11 Nov | [rotama.md](itineraries/rotama.md) |
| Wita (Leisure Holiday) | Leisure Korea, Busan, Jinhae Cherry Blossom & Lotte World by SQ | 7D/5N | 26 Mar | [wita.md](itineraries/wita.md) |
| Golden Rama | Super Sale Korea Nami Island + Eunpyong Hanok Village & Starfield Library | 7D/5N | 13 Mar 2027 | [goldenrama-korea.md](itineraries/goldenrama-korea.md) |
| Golden Rama | Super Sale **Japan** Golden Route Special Offer | 8D/6N | 17/18 Mar 2027 | [goldenrama-japan.md](itineraries/goldenrama-japan.md) |
| Golden Rama | Super Sale **Japan** Shirakawago Special Offer | 7D/4N | 23/24/30 Mar or 03 Apr 2027 | [goldenrama-japan-shirakawago.md](itineraries/goldenrama-japan-shirakawago.md) |

Transcription notes: the itinerary text is kept in its original language. Handwritten agent notes are recorded, but the agents' personal phone numbers are left out. Bayu Buana's 3rd page was too blurred to read.

To rebuild the workbook after editing its data: `python3 tools/build_workbook.py`, then recalculate (open it in Excel, or run LibreOffice) so the formula values are cached.
