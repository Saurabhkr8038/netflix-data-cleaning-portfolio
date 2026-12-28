# Data Cleaning Log

All counts below are computed from the checked-in source CSV at script runtime. Exact duplicate rows are removed; repeated titles and IDs are diagnosed and retained.

- Raw shape: **6,234 rows × 12 columns**
- Cleaned shape: **6,234 rows × 18 columns**
- Exact duplicate rows removed: **0**
- Duplicate-title rows reviewed, not blindly dropped: **119**
- Duplicate `show_id` rows reviewed, not blindly dropped: **0**

| Change | Column(s) | Affected rows/cells | Before count | After count | Rationale |
|---|---|---:|---:|---:|---|
| Normalize headers | `show_id, type, title, director, cast, country, date_added, release_year, rating, duration, listed_in, description` | 0 | 12 | 12 | Convert source headers to lowercase snake_case for consistent references. |
| Drop exact duplicate rows | `all columns` | 0 | 6234 | 6234 | Only remove rows identical across every source column; repeated titles and IDs are retained. |
| Review duplicate identifiers | `show_id` | 0 | 0 | 0 | Count rows participating in repeated IDs for review; do not drop based on ID alone. |
| Review duplicate titles | `title` | 119 | 119 | 119 | Count rows participating in repeated titles for review; do not drop based on title alone. |
| Trim and normalize whitespace | `title` | 5 | 5 | 0 | Strip leading/trailing whitespace, collapse repeated spaces, and treat blank cells as null. |
| Trim and normalize whitespace | `cast` | 3 | 3 | 0 | Strip leading/trailing whitespace, collapse repeated spaces, and treat blank cells as null. |
| Trim and normalize whitespace | `date_added` | 640 | 640 | 0 | Strip leading/trailing whitespace, collapse repeated spaces, and treat blank cells as null. |
| Trim and normalize whitespace | `description` | 10 | 10 | 0 | Strip leading/trailing whitespace, collapse repeated spaces, and treat blank cells as null. |
| Standardize type casing | `type` | 0 | 0 | 0 | Map recognized case and spelling variants to the canonical Movie and TV Show labels. |
| Move misplaced duration values | `rating → duration` | 0 | 0 | 0 | Move duration-shaped rating values only when duration is empty; preserve and report conflicts. |
| Preserve duration conflicts | `rating, duration` | 0 | 0 | 0 | Do not overwrite a populated duration when rating also contains a duration-shaped value. |
| Standardize rating casing | `rating` | 0 | 0 | 0 | Normalize recognized rating label casing and punctuation while preserving unrecognized labels. |
| Fill blank categorical values | `type` | 0 | 0 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `title` | 0 | 0 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `director` | 1,969 | 1969 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `cast` | 570 | 570 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `country` | 476 | 476 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `rating` | 10 | 10 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `listed_in` | 0 | 0 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Fill blank categorical values | `description` | 0 | 0 | 0 | Use the explicit Unknown category rather than leaving ambiguous categorical blanks. |
| Parse date_added | `date_added` | 0 | 11 | 11 | Format valid dates as YYYY-MM-DD and retain missing or unparseable dates as null. |
| Derive date components | `year_added, month_added` | 6,223 | 0 | 6223 | Derive numeric year and month from successfully parsed date_added values. |
| Cast release_year to integer | `release_year` | 0 | 0 | 0 | Use nullable integer dtype so valid years are integers and invalid/missing years remain explicit nulls. |
| Handle missing duration and split components | `duration, duration_value, duration_unit` | 0 | 0 | 0 | Represent missing duration as Unknown; parse numeric amount and standardized unit where possible. |
| Derive primary category | `country → primary_country` | 6,234 | 0 | 6234 | Use the first comma-delimited source value as a consistent primary analysis category. |
| Derive primary category | `listed_in → primary_genre` | 6,234 | 0 | 6234 | Use the first comma-delimited source value as a consistent primary analysis category. |

## Null check by source column

| Column | Before | After |
|---|---:|---:|
| `show_id` | 0 | 0 |
| `type` | 0 | 0 |
| `title` | 0 | 0 |
| `director` | 1,969 | 0 |
| `cast` | 570 | 0 |
| `country` | 476 | 0 |
| `date_added` | 11 | 11 |
| `release_year` | 0 | 0 |
| `rating` | 10 | 0 |
| `duration` | 0 | 0 |
| `listed_in` | 0 | 0 |
| `description` | 0 | 0 |
