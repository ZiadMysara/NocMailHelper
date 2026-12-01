# Ticket Mail Helper

An automated, rule-based email follow-up and ticket triage assistant built in Python. It reads pending tickets and configurable routing/response rules from Excel workbooks, inspects the latest email in each ticket's conversation thread, evaluates multi-condition matching rules, resolves rule conflicts, and dispatches templated HTML replies or forwards.

## Problem Statement

Operations and support teams frequently manage high volumes of open tickets tracked in spreadsheets alongside long email threads. Manually checking each ticket's latest email, determining whether a follow-up or escalation is needed, preserving the right `To`/`CC` recipients, and applying standardized HTML templates is repetitive and error-prone.

## Solution

**Ticket Mail Helper** automates this end-to-end workflow:

1. **Backup**: Creates timestamped backups of the ticket and rule workbooks before making any changes.
2. **Ingest**: Loads pending tickets (`Status != "D"`) and multi-row rule definitions from Excel workbooks.
3. **Thread Inspection**: Searches the configured email provider for the latest message matching each ticket's `Request ID` and strips quoted reply chains to isolate the newest message body.
4. **Rule Evaluation**: Evaluates `StopRole`, `Contains` (OR), `NotContains` (AND), `From`, `To`, `CC`, and `ToOrCC` conditions.
5. **Conflict Resolution**: Deduplicates rules sharing the same signature, allows explicitly linked rules (`LinkedRole`) to co-execute, and aborts ambiguous conflicts safely.
6. **Smart Dispatching**:
   - **Forward Mode**: Sends to explicit `SendMailTo`, `SendMailCC`, and `SendMailBCC` addresses.
   - **Reply Mode (Self-Sent)**: Preserves the original `To` and `CC` lists when the shared mailbox sent the latest message.
   - **Reply Mode (Inbound)**: Replies `To` the original sender, retains non-sender `CC` recipients, and adds the shared mailbox to `CC`.
   - **Dry / Draft / Production Modes**: Supports safe dry-run logging, draft creation, or live sending.
7. **Status Tracking**: Marks actioned tickets as `"D"` with green formatting in the tickets workbook.

## Architecture

```text
tickets.xlsx + rules.xlsx
          │
          ▼
   BackupService ──► ExcelService
                         │
                         ▼
   EmailProvider (MockEmailProvider | OutlookEmailProvider)
                         │
                         ▼
   RuleEvaluator ──► ConflictResolver ──► EmailDispatcher (+ SignatureService)
                         │
                         ▼
            Dispatched Emails + Updated tickets.xlsx
```

## Project Structure

```text
.
├── app.py                        # Main application orchestrator (TicketMailHelperApp)
├── config.py                     # Environment-driven configuration with .env support
├── logger_setup.py               # File + console logging configuration
├── main.py                       # CLI entry point
├── models.py                     # Ticket, Rule, and EmailContext dataclasses
├── engine/
│   ├── dispatcher.py             # Recipient routing, HTML body assembly, and dispatch
│   ├── evaluator.py              # Multi-condition rule evaluation engine
│   └── resolver.py               # Rule conflict resolution (signature & LinkedRole)
├── services/
│   ├── backup_service.py         # Timestamped Excel workbook backups
│   ├── email_provider.py         # BaseEmailProvider, MockEmailProvider, OutlookEmailProvider
│   ├── excel_service.py          # Workbook reader/writer for tickets and rules
│   ├── outlook_service.py        # Windows Outlook COM/MAPI integration
│   └── signature_service.py      # HTML signature loader with inline CID image support
├── data/
│   ├── mock_inbox.json           # Synthetic email threads for local demo/testing
│   ├── rules.xlsx                # Synthetic rule definitions
│   └── tickets.xlsx              # Synthetic ticket queue
├── templates/
│   └── signatures/               # HTML email signature templates
├── scripts/
│   └── generate_demo_data.py     # Regenerates synthetic tickets.xlsx and rules.xlsx
├── tests/
│   └── test_engine.py            # Unit and integration tests
├── .env.example                  # Example environment configuration
├── .gitignore
├── LICENSE
└── requirements.txt
```

## Installation

1. Clone the repository and create a virtual environment:

   ```bash
   python -m venv .venv
   # Windows:
   .venv\Scripts\activate
   # macOS/Linux:
   source .venv/bin/activate
   ```

2. Install dependencies:

   ```bash
   pip install -r requirements.txt
   ```

   > **Note**: `pywin32` is only required on Windows when `EMAIL_PROVIDER=outlook`. The default `mock` provider runs cross-platform.

3. Configure environment variables:

   ```bash
   cp .env.example .env
   ```

## Configuration

| Variable | Default | Description |
| --- | --- | --- |
| `APP_MODE` | `draft` | `dry` (log only), `draft` (save draft), or `production` (send) |
| `DEBUG_MODE` | `true` | Enables verbose rule-evaluation debug logs |
| `EMAIL_PROVIDER` | `mock` | `mock` (local `mock_inbox.json`) or `outlook` (Windows Outlook COM) |
| `SENDER_EMAIL` | `support-ops@example.com` | Shared mailbox address used for reply/CC logic |
| `TICKETS_FILE` | `data/tickets.xlsx` | Path to the ticket tracking workbook |
| `RULES_FILE` | `data/rules.xlsx` | Path to the email rules workbook |
| `MOCK_INBOX_FILE` | `data/mock_inbox.json` | Path to synthetic inbox JSON for `mock` provider |
| `SIGNATURES_DIR` | `templates/signatures` | Directory containing `.htm`/`.html` signature templates |
| `OUTPUT_DIR` | `output` | Directory where `MockEmailProvider` writes `dispatched_emails.json` |
| `BACKUP_DIR` | `backups` | Directory for timestamped workbook backups |

## Usage

Run the application with the synthetic demo dataset (`EMAIL_PROVIDER=mock`, `APP_MODE=draft`):

```bash
python main.py
```

Generated drafts are written to `output/dispatched_emails.json`, and processed tickets are updated in `data/tickets.xlsx`. To regenerate the synthetic Excel workbooks at any time:

```bash
python scripts/generate_demo_data.py
```

## Testing

Run the unit and integration test suite:

```bash
python -m unittest discover -s tests -v
```

## Future Improvements

- Add an IMAP/Microsoft Graph API provider alongside `MockEmailProvider` and `OutlookEmailProvider`.
- Support YAML/JSON rule definitions as an alternative to Excel workbooks.
- Add a CLI flag parser (`--mode`, `--provider`) for one-off runs without editing `.env`.
