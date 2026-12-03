# Secret Santa

One shared link for everyone: each person picks their name and sees only their own match. Each name locks after its first reveal, and the organiser can see who has opened it.

- `index.html`: the page. Organiser setup is at `#admin`. Names and exclusions are kept only in the organiser's browser. Only the final pairs are sent to the backend.
- `config.js`: the Google Apps Script web app URL.
- `apps-script/Code.gs`: the backend. Paste it into a Google Sheet (Extensions > Apps Script), then deploy it as a web app (Execute as: Me, Who has access: Anyone).
