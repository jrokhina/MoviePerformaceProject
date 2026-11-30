# Netflix Movie Performance Dashboard

An interactive Excel dashboard developed as a student data analytics project to explore historical movie performance and support data-driven movie production decisions.

## Table of Contents

- [Problem Statement](#problem-statement)
- [Data Source](#data-source)
- [Tools](#tools)
- [Data Cleaning and Transformation](#data-cleaning-and-transformation)
- [Dashboard](#dashboard)
- [M Code](#m-code)
- [Key Findings](#key-findings)
- [Recommendations](#recommendations)
- [Limitations](#limitations)

## Problem Statement

Netflix wants to understand what type of movie to produce next, which actors and directors to consider, and when to release it. The objective of this project is to analyze historical movie budgets and box office performance to identify:

- Top-performing actors and directors by box office revenue.
- Movies with the highest return on investment (ROI).
- Best-performing movie genres.
- Seasonal patterns in box office revenue.

This is an educational business case, not an official Netflix project.

## Data Source

The course-provided dataset, `Movies_Data_Homework.xlsx`, contains four worksheets:

| Worksheet | Description |
| --- | --- |
| Movie Data | Movie titles, release dates, budgets, box office revenue and reference IDs |
| Genres | Genre IDs and names |
| Directors | Director IDs and names |
| Actors | Actor IDs and names |

[Original movie dataset (course example)](https://github.com/user-attachments/files/23571325/Movies_Data_Homework.xlsx)

## Tools

- **Microsoft Excel** — data analysis and dashboard development.
- **Power Query (M language)** — data preparation, transformation and merging datasets.
- **PivotTables** — aggregating revenue, ranking movies and analyzing performance.
- **PivotCharts, slicers and timeline** — interactive visualizations and filtering.

## Data Cleaning and Transformation

- Imported the movie and reference datasets into Power Query.
- Enriched the movie dataset by matching genre, director and actor IDs with their corresponding names using Merge queries (Left Outer joins).
- Organized the enriched dataset and assigned appropriate data types to dates, IDs and financial fields.
- Calculated return on investment (ROI) using movie budget and box office revenue.
- Used the enriched movie data to create PivotTables and dashboard visualizations.

**ROI = (Box Office Revenue - Budget) / Budget × 100%**

## Dashboard

The dashboard includes seasonal revenue trends, genre performance, top five actors and directors by total box office revenue, top five movies by ROI, and top five primary genres by revenue. A release-date timeline and genre slicer support interactive exploration.

![Netflix Movie Performance Dashboard](dashboard.webp)

## M Code

The following illustrative M code documents the core transformation logic for this project. It is a reconstructed example, not an export of the final workbook's Applied Steps. It assumes the Movie Data, Genres, Directors and Actors queries have already been imported with headers.

```powerquery
let
    Source = #"Movie Data",
    MergedGenre = Table.NestedJoin(Source, {"Genre_First_ID"}, Genres, {"ID"}, "GenreLookup", JoinKind.LeftOuter),
    ExpandedGenre = Table.ExpandTableColumn(MergedGenre, "GenreLookup", {"Genre"}, {"Genre_First"}),
    MergedDirector = Table.NestedJoin(ExpandedGenre, {"Director_First_ID"}, Directors, {"ID"}, "DirectorLookup", JoinKind.LeftOuter),
    ExpandedDirector = Table.ExpandTableColumn(MergedDirector, "DirectorLookup", {"Director"}, {"Director"}),
    MergedActor = Table.NestedJoin(ExpandedDirector, {"Cast_First_ID"}, Actors, {"ID"}, "ActorLookup", JoinKind.LeftOuter),
    ExpandedActor = Table.ExpandTableColumn(MergedActor, "ActorLookup", {"Actor"}, {"Actor_First"}),
    ChangedType = Table.TransformColumnTypes(ExpandedActor, {{"Release Date", type date}, {"Budget ($)", type number}, {"Box Office Revenue ($)", type number}}),
    AddedROI = Table.AddColumn(ChangedType, "ROI", each
        if [#"Budget ($)"] = null or [#"Budget ($)"] = 0 then null
        else ([#"Box Office Revenue ($)"] - [#"Budget ($)"]) / [#"Budget ($)"], Percentage.Type)
in
    AddedROI
```

## Key Findings

Based on the all-period dashboard screenshot:

| Category | Leading result | Metric |
| --- | --- | ---: |
| Genre | Action | $28.06 billion total box office revenue |
| Actor | Jennifer Lawrence | $2.20 billion total box office revenue |
| Director | Chris Renaud | $2.04 billion total box office revenue |
| Movie | The Devil Inside | 10,080% displayed ROI |

- **Genre performance:** Action, Comedy, Drama, Sci-Fi and Adventure were the five highest-revenue primary genres.
- **Actor performance:** Jennifer Lawrence, Tom Cruise, Hugh Jackman, Ben Affleck and Adam Sandler led the displayed actor ranking.
- **Director performance:** Chris Renaud, Zack Snyder, Francis Lawrence, Bryan Singer and Steve Martino led the displayed director ranking.
- **ROI:** All five movies in the displayed top-ROI ranking were classified as Horror.
- **Seasonality:** June and July showed the strongest aggregate box office revenue in the monthly chart.

## Recommendations

- Consider Action for a revenue-focused production, while also evaluating Comedy, Drama, Sci-Fi and Adventure.
- Explore lower-budget Horror productions as potential high-ROI opportunities.
- Shortlist the leading actors and directors for further evaluation based on genre suitability, availability and production costs.
- Consider a summer release window, particularly June or July, while accounting for competition and audience demand.

## Limitations

The rankings reflect historical aggregate box office revenue in the course dataset, not individual causal contributions or guaranteed future performance. High total revenue may reflect a larger number of movies. Box office revenue minus production budget is a simplified ROI proxy that excludes marketing, distribution and other costs; it does not represent Netflix streaming profitability. The dashboard displays summed ROI, which should not be interpreted as portfolio ROI. Before making production decisions, I would also analyze movie counts, average revenue, budget-weighted ROI, streaming engagement and current audience preferences.

---

*Student portfolio project — Data Analytics | Excel & Power Query*
