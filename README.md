# Outlook Travel Time

An open-source Outlook add-in that estimates driving time to the open appointment and checks travel gaps between consecutive Outlook meetings.

## What it does

- Reads the open appointment's subject, location, start, and end using Office.js.
- Uses Google Maps JavaScript API's Route Matrix library for a traffic-aware drive estimate. A route request contains one origin and one destination, so it consumes one billable matrix element.
- On demand, reads the next 30 days of Outlook calendar event basics through Microsoft Graph, then estimates routes only between consecutive, non-all-day, non-cancelled meetings that both have locations.
- Compares each travel estimate with the available time between meetings.
- Stops this browser profile at 150 route elements per day and 5,000 per month. These local limits are safeguards for this add-in only; also set a project quota in Google Cloud for a project-wide cap.

Meeting subjects and calendar details stay in the add-in. Google receives only origin, destination, and departure time when a route is requested. No route checks happen automatically.

## Accounts and one-time setup

Google routing needs a Google account, a Google Cloud project with billing enabled, and the Maps JavaScript API and Routes API enabled. Google Maps Platform keys are visible to browser code by design; restrict the key to the production add-in website and to the Maps JavaScript API and Routes API. Never commit the key to this public repository.

For a project-wide monthly safety cap, Google recommends setting a daily quota to the free monthly cap divided by 31, rounded down. For a 5,000-element monthly ceiling, set the Routes API's daily quota for the billable matrix-element unit to 150 or less. The daily quota is a hard limit; budgets and alerts are not. Confirm the exact billable-unit quota in Cloud Console before relying on it, because Google can change its quota interface and free usage limits.

Calendar gap checking uses Microsoft Graph delegated permission `Calendars.ReadBasic` through Microsoft Entra Nested App Authentication (NAA). Register an SPA app, use the NAA redirect `brk-multihub://<add-in-origin>`, and add delegated `Calendars.ReadBasic`. The work tenant may require administrator consent. Enter the app's client ID in Settings. This client-side flow does not need a server or client secret.

The Google key and Entra client ID are saved in the add-in's browser local storage. They are not included in the repository. Google referrer restrictions and NAA must be checked from the final hosted origin and the user's Outlook client before relying on the app.

## Build

Requires Node.js and npm.

```sh
npm install
npm run build
```

The build bundles the MSAL Browser dependency from `taskpane.source.js` into `taskpane.js`. The manifest currently points to `https://localhost:3000` for local development. Before deployment, host the add-in on an HTTPS static host, update every `localhost:3000` URL in `manifest.xml`, and register that exact origin in the Entra app and Google key restrictions. This project does not require self-hosting; production hosting still needs to be selected.

## Current limitations

- Google Cloud and Microsoft Entra setup are not performed by the add-in or this repository.
- The local element counters are per Outlook browser profile and can be reset by clearing local site data. The Google Cloud quota is the project-wide enforcement mechanism.
- Calendar events without a location are not route-checked. If an event occurs between two located meetings, those meetings are not treated as consecutive.
- Traffic estimates for meetings far in the future are predictions; current traffic is most relevant near departure time.

## License

MIT. See [LICENSE](LICENSE).
