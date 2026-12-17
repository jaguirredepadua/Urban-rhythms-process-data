# Urban rhythms: processing field notes

Turns a spreadsheet of field notes into one table with one row per observation. Each row has the three elements of urban rhythms: place, time and occurrence.

This repository contains code only. It contains no field data, no names and no links to the original sheet.

## What it does
1. Reads the spreadsheet, one sheet per period.
2. Splits every cell into observations (observer, time, text).
3. Counts people, splits active use from passing through, and reads gender and age group from the words used.
4. Assigns an activity category with keyword rules.
5. Adds the time block, flags unclear rows for review and adds coordinates if you provide them.

It uses rules on English text. It does not use an AI model and sends no data to any service.

## Use it
1. Open `process_observations.py` in Google Colab or run it with Python 3.
2. Set the options in the Configuration section. Your own sheet link or file, year, months, observer names and time blocks.
3. Optional. Copy `places_template.csv` to `places.csv` and fill in your places.
4. Run it. The table is saved in `outputs/`.

## Sheet layout
See the top of `process_observations.py`.

## Before you trust the numbers
Counts are people seen per observation, not unique people. Vague words get fixed estimates. Check the `review_flag` column and a sample of rows by hand.

## Authors

José Aguirre, Emma van de Beek, Pippilotta de Galan, Sofia di Scala, Kevin Verzaal and Joris Vromans. Urban Rhythms as Data case in K-buurt, Amsterdam Zuidoost. Living Lab course, MSc MADE, AMS Institute.

## Contact

José Aguirre: jose.aguirredepadua@wur.nl

## Licence

MIT License. Free to use and adapt, with credit to the authors.

