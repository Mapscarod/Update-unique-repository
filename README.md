# Participant Status Consolidation Script

## Description
This script consolidates participant status across multiple courses using historical data. It determines the most relevant status for each participant based on priority rules and recency (year and cohort).

The results are written into a centralized sheet containing unique participant records.

## Features
- Consolidation of historical course data
- Status prioritization (e.g., Approved > Deserted > Not Selected)
- Recency-based conflict resolution (year and cohort)
- Efficient lookup using in-memory mapping
- Selective column updates in Google Sheets
