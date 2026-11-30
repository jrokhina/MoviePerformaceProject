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

- The best-performing actors.
- The top movies based on box office metrics.
- Director performance.
- Genre trends.
- Seasonal patterns in movie performance.
- Any additional insights that can guide future production decisions.

This is an educational business case, not an official Netflix project.

## Data Source

The course-provided dataset, `Movies_Data_Raw.xlsx`, contains four worksheets:

| Worksheet | Description |
| --- | --- |
| Movie Data | Movie titles, release dates, budgets, box office revenue and reference IDs |
| Genres | Genre IDs and names |
| Directors | Director IDs and names |
| Actors | Actor IDs and names |

[Original movie dataset (course example)](https://github.com/jrokhina/MoviePerformaceProject/raw/refs/heads/main/Movies_Data_Raw.xlsx))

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

[Final Query Results with the Dashboard](https://github.com/jrokhina/MoviePerformaceProject/raw/refs/heads/main/Movie_DataSet.xlsx)

## Dashboard

The dashboard includes seasonal revenue trends, genre performance, top five actors and directors by total box office revenue, top five movies by ROI, and top five primary genres by revenue. A release-date timeline and genre slicer support interactive exploration.

![Netflix Movie Performance Dashboard](https://github.com/jrokhina/MoviePerformaceProject/blob/main/Movies_Dashboard.png)

## M Code

The following illustrative M code documents the core transformation logic for this project.

```powerquery
let
    Source = Excel.Workbook(File.Contents("C:\Users\aktri\Downloads\Movies_Data_Homework.xlsx"), null, true),
    #"Movie Data_Sheet" = Source{[Item="Movie Data",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(#"Movie Data_Sheet", [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"Movie Title", type text}, {"Release Date", type date}, {"Wikipedia URL", type text}, {"Genre_First_ID", Int64.Type}, {"Genre_Second_ID", Int64.Type}, {"Director_First_ID", Int64.Type}, {"Cast_First_ID", Int64.Type}, {"Cast_Second_ID", Int64.Type}, {"Cast_Third_ID", Int64.Type}, {"Cast_Fourth_ID", Int64.Type}, {"Cast_Fifth_ID", Int64.Type}, {"Budget ($)", Int64.Type}, {"Box Office Revenue ($)", type number}, {"Column14", type any}, {"Column15", type any}, {"Column16", type any}, {"Column17", type any}, {"Column18", type any}, {"Column19", type any}, {"Column20", type any}, {"Column21", type any}}),
    #"Merged Queries" = Table.NestedJoin(#"Changed Type", {"Genre_First_ID"}, Genres, {"ID"}, "Genres", JoinKind.LeftOuter),
    #"Expanded Genres" = Table.ExpandTableColumn(#"Merged Queries", "Genres", {"Genre"}, {"Genres.Genre"}),
    #"Renamed Columns" = Table.RenameColumns(#"Expanded Genres",{{"Genres.Genre", "First Genre"}}),
    #"Reordered Columns" = Table.ReorderColumns(#"Renamed Columns",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "First Genre", "Genre_Second_ID", "Director_First_ID", "Cast_First_ID", "Cast_Second_ID", "Cast_Third_ID", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21"}),
    #"Removed Columns" = Table.RemoveColumns(#"Reordered Columns",{"Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21"}),
    #"Merged Queries1" = Table.NestedJoin(#"Removed Columns", {"Genre_Second_ID"}, Genres, {"ID"}, "Genres", JoinKind.LeftOuter),
    #"Expanded Genres1" = Table.ExpandTableColumn(#"Merged Queries1", "Genres", {"Genre"}, {"Genres.Genre"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Expanded Genres1",{{"Genres.Genre", "Second Genre"}}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Renamed Columns1",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "First Genre", "Genre_Second_ID", "Second Genre", "Director_First_ID", "Cast_First_ID", "Cast_Second_ID", "Cast_Third_ID", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Renamed Columns2" = Table.RenameColumns(#"Reordered Columns1",{{"First Genre", "Genre_First"}, {"Second Genre", "Genre_Second"}}),
    #"Merged Queries2" = Table.NestedJoin(#"Renamed Columns2", {"Director_First_ID"}, Directors, {"ID"}, "Directors", JoinKind.LeftOuter),
    #"Expanded Directors" = Table.ExpandTableColumn(#"Merged Queries2", "Directors", {"Director"}, {"Directors.Director"}),
    #"Renamed Columns3" = Table.RenameColumns(#"Expanded Directors",{{"Directors.Director", "Director"}}),
    #"Reordered Columns2" = Table.ReorderColumns(#"Renamed Columns3",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "Cast_Second_ID", "Cast_Third_ID", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Merged Queries3" = Table.NestedJoin(#"Reordered Columns2", {"Cast_First_ID"}, Actors, {"ID"}, "Actors", JoinKind.LeftOuter),
    #"Expanded Actors" = Table.ExpandTableColumn(#"Merged Queries3", "Actors", {"Actor"}, {"Actors.Actor"}),
    #"Reordered Columns3" = Table.ReorderColumns(#"Expanded Actors",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "Actors.Actor", "Cast_Second_ID", "Cast_Third_ID", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Renamed Columns4" = Table.RenameColumns(#"Reordered Columns3",{{"Actors.Actor", "First_Actor"}}),
    #"Merged Queries4" = Table.NestedJoin(#"Renamed Columns4", {"Cast_Second_ID"}, Actors, {"ID"}, "Actors", JoinKind.LeftOuter),
    #"Expanded Actors1" = Table.ExpandTableColumn(#"Merged Queries4", "Actors", {"Actor"}, {"Actors.Actor"}),
    #"Renamed Columns5" = Table.RenameColumns(#"Expanded Actors1",{{"Actors.Actor", "Second_Actor"}}),
    #"Reordered Columns4" = Table.ReorderColumns(#"Renamed Columns5",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "First_Actor", "Cast_Second_ID", "Second_Actor", "Cast_Third_ID", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Merged Queries5" = Table.NestedJoin(#"Reordered Columns4", {"Cast_Third_ID"}, Actors, {"ID"}, "Actors", JoinKind.LeftOuter),
    #"Expanded Actors2" = Table.ExpandTableColumn(#"Merged Queries5", "Actors", {"Actor"}, {"Actors.Actor"}),
    #"Reordered Columns5" = Table.ReorderColumns(#"Expanded Actors2",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "First_Actor", "Cast_Second_ID", "Second_Actor", "Cast_Third_ID", "Actors.Actor", "Cast_Fourth_ID", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Renamed Columns6" = Table.RenameColumns(#"Reordered Columns5",{{"Actors.Actor", "Third_Actor"}}),
    #"Merged Queries6" = Table.NestedJoin(#"Renamed Columns6", {"Cast_Fourth_ID"}, Actors, {"ID"}, "Actors", JoinKind.LeftOuter),
    #"Expanded Actors3" = Table.ExpandTableColumn(#"Merged Queries6", "Actors", {"Actor"}, {"Actors.Actor"}),
    #"Renamed Columns7" = Table.RenameColumns(#"Expanded Actors3",{{"Actors.Actor", "Fourth_Actor"}}),
    #"Reordered Columns6" = Table.ReorderColumns(#"Renamed Columns7",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "First_Actor", "Cast_Second_ID", "Second_Actor", "Cast_Third_ID", "Third_Actor", "Cast_Fourth_ID", "Fourth_Actor", "Cast_Fifth_ID", "Budget ($)", "Box Office Revenue ($)"}),
    #"Merged Queries7" = Table.NestedJoin(#"Reordered Columns6", {"Cast_Fifth_ID"}, Actors, {"ID"}, "Actors", JoinKind.LeftOuter),
    #"Expanded Actors4" = Table.ExpandTableColumn(#"Merged Queries7", "Actors", {"Actor"}, {"Actors.Actor"}),
    #"Renamed Columns8" = Table.RenameColumns(#"Expanded Actors4",{{"Actors.Actor", "Fifth_Actor"}}),
    #"Reordered Columns7" = Table.ReorderColumns(#"Renamed Columns8",{"Movie Title", "Release Date", "Wikipedia URL", "Genre_First_ID", "Genre_First", "Genre_Second_ID", "Genre_Second", "Director_First_ID", "Director", "Cast_First_ID", "First_Actor", "Cast_Second_ID", "Second_Actor", "Cast_Third_ID", "Third_Actor", "Cast_Fourth_ID", "Fourth_Actor", "Cast_Fifth_ID", "Fifth_Actor", "Budget ($)", "Box Office Revenue ($)"}),
    #"Added Custom" = Table.AddColumn(#"Reordered Columns7", "ROI", each ([#"Box Office Revenue ($)"]-[#"Budget ($)"])/[#"Budget ($)"]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Added Custom",{{"ROI", Percentage.Type}})
in
    #"Changed Type1"
```

## Key Findings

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

The rankings reflect historical aggregate box office revenue in the course dataset, not individual causal contributions or guaranteed future performance. High total revenue may reflect a larger number of movies. Box office revenue minus production budget is a simplified ROI proxy that excludes marketing, distribution and other costs; it does not represent Netflix streaming profitability. Before making production decisions, I would also analyze movie counts, average revenue, budget-weighted ROI, streaming engagement and current audience preferences.
