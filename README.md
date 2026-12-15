# Outlook Travel Time

An Outlook add-in scaffold for exploring travel-time planning around calendar appointments. The first increment adds a task pane to appointment read and compose surfaces in Outlook and reads the current appointment's basic details.

## Current status

This is an early scaffold. It does not request a route or travel-time estimate yet. A hosted travel-time provider and production hosting have not been selected, so no meeting details or locations are sent to an external service.

## Project structure

- `manifest.xml` — Outlook add-in manifest for appointment commands.
- `taskpane.html` — task-pane UI.
- `taskpane.css` — task-pane styling.
- `taskpane.js` — Office.js initialization and appointment-detail loading.
- `icon-*.png` — command icons.

The manifest currently points to `https://localhost:3000`. That address is for local development only; it must be changed to the selected HTTPS host before deployment. This project is not self-hosted for end users.

## Planned next decisions

1. Define the first workflow: estimate travel to an appointment, compare consecutive appointments, or both.
2. Select a hosted routing provider and confirm its coverage, traffic data, pricing, and privacy terms.
3. Select a production hosting and deployment approach.
4. Validate the manifest and test in New Outlook.

## License

MIT. See [LICENSE](LICENSE).
