# Hockey Team Scraper

Scrapes NHL team stats from [Scrape This Site](https://www.scrapethissite.com/pages/forms/), covering 582 team seasons from 1990 to 2011 across 24 pages.

## Features

- Collects 582 team seasons with nine fields across each and every page
- Pulls the last number in the row of page numbers to define a limit for the for loop

## Built with

- Python
- Beautiful Soup
- Requests

## Running on bash

```bash
pip install -r requirements.txt
python bs4_hockey_practice.py
```

## Sample Output

```python
{'name': 'Boston Bruins', 'year': 1990, 'wins': 44, 'losses': 24, 'ot_losses': None, 'win_rate': 0.55, 'goals_for': 299, 'goals_against': 264, 'plus_minus': 35}
```

## My learning experience

In my coding sessions, the `ot_losses` field, depending on the page, had just a blank space for each row.
To catch this I used the `.isspace()` method, to catch cells that were only whitespace. I also included the case where the value there may be equal to an empty string with no space (`""`), since `.isspace()` looks for one or more spaces.

Also, it got to a point where the loop ran fine but the last page did not show. I rectified that by putting the first URL inside the loop, and starting the loop from 1 to `max_limit+1`.

## Further Plans

I am going on to learn how to use Excel in my code.
After my studies, I will put the extracted data from this program into a readable spreadsheet.

## Present Day
The program is now able to write the scraped data into an excel file from a list of dictionaries.