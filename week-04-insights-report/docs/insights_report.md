# Week 4 — Final Insights Report

- **Dataset source:** https://www.kaggle.com/datasets/shivamb/netflix-shows
- **Repository:** https://github.com/Saurabhkr8038/netflix-data-cleaning-portfolio
- **Final cleaned shape:** 6,234 rows × 18 columns

## About the Data

The Netflix Movies and TV Shows catalog is the Week 1 cleaned version of the public Kaggle dataset. The raw source contained 6,234 rows × 12 columns; the cleaned table contains 6,234 rows × 18 columns. Cleaning standardized headers and whitespace, filled blank categorical fields with Unknown, parsed dates, and added year/month, duration components, primary country, and primary genre. Exact duplicate rows removed: 0. Repeated title rows reviewed and retained: 119; repeated show_id rows reviewed: 0.

## Questions Asked

1. How does the number of titles added change by year, and which years show the largest additions?
2. How do Movie and TV Show counts compare across release years?
3. Which primary genres appear most often, and how do they vary by type?
4. Which primary countries contribute the most titles?
5. How do duration values and units differ between Movies and TV Shows?

## Key Findings

1. **The catalog is movie-led.** The cleaned catalog contains 6,234 titles: 4,265 Movies (68.4%) and 1,969 TV Shows (31.6%). Movies outnumber series by 2,296 titles. This is a catalog mix measure, not a measure of audience preference. *Visual: Week 3 Movie and TV Show Share donut chart; Dashboard preview.*
2. **Additions peaked in 2019.** The largest observed addition year is 2019, with 2,349 titles: 1,546 Movies and 803 TV Shows. The yearly series covers 13 years; 11 records have no addition year. Additions are not the same as releases. *Visual: Week 2 Pivot_Summary_1 and Week 3 Titles Added Over Time line chart.*
3. **The listed country mix is concentrated in a few markets.** United States is the most common primary country with 2,302 titles (36.9% of the catalog). The top three are United States (2,302), India (808), United Kingdom (483), together representing 57.6%. Countries marked Unknown are excluded from the ranking; the source has 476 such rows. *Visual: Week 3 Top 10 Countries by Title Count bar chart.*
4. **Primary genres differ across Movies and TV Shows.** Dramas is the largest primary genre overall with 1,077 titles (17.3%); all records in this leading group are Movies. For TV Shows, International TV Shows leads with 570 titles. Each record contributes only its first listed genre. *Visual: Week 2 Pivot_Summary_2 and Week 3 Top 10 Primary Genres chart.*
5. **TV-MA is the largest rating group.** TV-MA appears on 2,027 titles (32.5%): 1,348 Movies and 679 TV Shows. Ratings are content classifications, not audience scores or proof of viewing demand. *Visual: Week 3 Ratings by Content Type stacked bar chart.*
6. **Release dates and viewing-format durations span a broad range.** Release years range from 1925 to 2020; the average is 2013.36. 4,237 titles (68.0%) were released in 2015 or later. Recorded duration averages are 99.1 minutes per Movie and 1.78 seasons per TV Show. The dashboard's addition trend is a separate date measure. *Visual: Week 2 formula KPIs; Week 3 dashboard preview and line-chart context.*

## Recommendations

1. Use the country and genre mix as a portfolio planning baseline: review 57.6% top-three-country concentration alongside the leading Dramas and International TV Shows categories, then set quarterly acquisition targets for markets and formats the current catalog underrepresents.
2. Plan distinct Movie and series slates rather than treating the catalog as one format: Movies currently represent 68.4%, while TV Shows represent 31.6%; pair content-classification review for the TV-MA segment with audience suitability and local-market checks.
3. Before shifting production or acquisition budgets based on catalog counts, instrument title-level impressions, starts, completion, repeat viewing, and revenue by country, genre, type, and rating. Compare those outcomes with these catalog baselines in a quarterly test so supply patterns are not mistaken for demand.

## Limitations

- Missing source categories: Week 1 filled 1,969 director, 570 cast, and 476 country values with Unknown. Unknown means not supplied, not none.
- The dataset contains title metadata, not viewership, impressions, completion, revenue, profit, or audience rating scores; catalog counts cannot establish popularity, demand, or commercial performance.
- This is a static catalog snapshot. The latest parsed date_added is 2020-01-18; it does not describe current availability or later additions.
- For comparison, primary_country and primary_genre use only the first comma-separated value. Titles associated with multiple countries or genres are therefore simplified and later-listed categories are not counted in these primary-category rankings.
- The addition-year series covers 2008–2020 where known, with 11 missing dates; addition timing should not be read as release timing.
