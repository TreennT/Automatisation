# Automate Teams invitations from Excel

This repository provides a Python script (`teams_inviter.py`) that reads a planning spreadsheet and
creates Microsoft Teams meetings through the Microsoft Graph API. Meetings are created with your
Microsoft 365 account after authenticating with the device code flow.

## Key features

- Reads an Excel workbook whose first row contains the headers:
  - `Topic`: meeting subject.
  - `Estimated time` (optional): any free-form note or expected duration.
  - One or more date columns (for example `09/01/2025`, `10/01/2025`, …) containing the time slot for the day (`11am - 12pm`, `14:00-15:30`, etc.).
  - `Participants`: list of e-mail addresses separated by commas, semicolons, or new lines.
- Adds a custom prefix to every meeting subject (`Prefix + Topic`).
- Creates an online Teams meeting for each detected slot and invites all attendees.
- Provides a `--dry-run` mode that prints the request bodies instead of calling Microsoft Graph.

## Requirements

1. **Python** 3.10 or newer.
2. Install the Python dependencies:
   ```bash
   python -m venv .venv
   source .venv/bin/activate  # or .venv\Scripts\activate on Windows
   pip install -r requirements.txt
   ```
3. **Azure AD application** with the delegated permission `Calendars.ReadWrite`:
   1. Sign in to the [Azure portal](https://portal.azure.com/).
   2. Register a new application (**App registrations** > **New registration**).
   3. Add the platform "Mobile and desktop applications" with the redirect URI `https://login.microsoftonline.com/common/oauth2/nativeclient`.
   4. Under **API permissions**, add the delegated permission `Microsoft Graph > Calendars.ReadWrite` and grant admin consent if required.
   5. Record the `Application (client) ID` and the `Directory (tenant) ID`; you will need them when running the script.

The device code flow prompts you to visit `https://microsoft.com/devicelogin` and enter a short code. The session is linked to your Microsoft account so the invitations are sent in your name.

## Prepare the Excel file

- The first row must contain headers.
- Date columns can be stored as text (`09/01/2025`) or as real Excel dates. The script attempts to detect them automatically.
- Cells within a date column must contain a time range (`8:00 - 9:30`, `10am-12pm`, `15:00`). When a single time is provided the default duration is one hour.
- Participants must be identified by their e-mail addresses.

Example table:

| Topic                        | Estimated time | 09/01/2025     | 10/01/2025 | Participants                  |
|-----------------------------|----------------|----------------|------------|-------------------------------|
| D365 Introduction Usergions | 11am - 12pm    | 11am - 12pm    |            | user1@contoso.com; user2@... |
| Second                      | 12pm - 1pm     |                | 12pm-1pm   | user1@contoso.com             |

## Usage

```bash
python teams_inviter.py planning.xlsx \
    --client-id "<APPLICATION_CLIENT_ID>" \
    --tenant-id "<DIRECTORY_TENANT_ID>" \
    --prefix "TP Blue Ghana" \
    --timezone "Europe/Paris"
```

Important options:

- `--prefix`: text prepended to each meeting subject.
- `--prefix-separator`: separator between the prefix and the original subject (defaults to a space).
- `--timezone`: IANA timezone used to build the events (`Europe/Paris`, `Africa/Abidjan`, …).
- `--topic-column`, `--participant-column`, `--estimated-time-column`: customise the column names if your file differs from the default headers.
- `--dry-run`: prints the Graph payloads without creating any meetings (recommended for testing).
- `--verbose`: enables detailed logging.

During the first run (and periodically afterwards) the script prints a message similar to:

```
To sign in, use a web browser to open the page https://microsoft.com/devicelogin and enter the code ABCDEF to authenticate.
```

After completing the sign-in, the script creates each meeting and logs the generated Teams link when available.

## Best practices

- Start with `--dry-run` to validate how slots are detected and how subjects are built.
- Ensure all attendees are allowed to receive invitations from your organisation.
- Keep the Excel file encoded in UTF-8 to avoid unexpected character issues.

## Troubleshooting

- **No meeting detected**: check the column headers and the date/time formatting.
- **Authentication error**: verify the `client-id`, `tenant-id`, and the permissions granted to the Azure AD application.
- **Incorrect times**: confirm that the timezone passed via `--timezone` matches the expected region and that the cells contain parseable time expressions (`08:00`, `8am`, `8h`, etc.).

## Licence

This project is provided "as is" without warranty. Adjust it to your internal needs.
