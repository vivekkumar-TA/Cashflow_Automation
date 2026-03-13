## Calculation Timeline Requirements
- **Configuration:** Calculation Timeline is controlled via start_date and end_date in the config.yaml file.
- **Start Date Logic:** The timeline begins on the Sunday of the week containing your start_date (this Sunday is included).
- **End Date Logic:** The timeline concludes on the Sunday of the week containing your end_date.
- **Finance Boundary Rule:** For the end of the timeline, only the Sunday of that week is considered; all subsequent days in that week are excluded.

- **Note:** This logic follows specific requirements from the Finance Team—proceed with caution as this may cause confusion regarding excluded days at the end of the period.