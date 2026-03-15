# Outlook Spam Reporter

An Outlook VBA macro that automates spam abuse reporting directly from your inbox. Works with **any account type** (IMAP, POP3, Exchange) — no plugins, no servers, no subscriptions.

## What it does

1. Select a spam email → click **Report Spam** in the Quick Access Toolbar
2. Macro reads the full transport headers
3. Looks up abuse contacts via **RDAP** (ARIN, RIPE, APNIC, LACNIC, AFRINIC, IANA)
4. Extracts registrable domain (eTLD+1 aware — handles `ac.id`, `co.uk`, `gov.au`, etc.)
5. Always includes the **TLD zone registry** abuse contact via IANA RDAP
6. Opens a pre-filled Outlook compose window with:
   - All abuse contacts in `To:`
   - Human-readable report in the body
   - **X-ARF** (`xarf-report.json`) machine-readable attachment
   - `spam-evidence.txt` with full headers + original message
7. Review and hit **Send**

## Abuse contacts resolved per email

| Target | Method |
|---|---|
| Domain registrar | RDAP → `lookup.icann.org` |
| All abuse entities in RDAP response | `ExtractAllAbuseEmails` (registrant + registrar) |
| RFC 2142 fallback | `abuse@registrable-domain` |
| TLD zone registry | IANA RDAP → `rdap.iana.org/domain/{tld}` + `abuse@nic.{tld}` |
| IP owner | RIR RDAP (ARIN → RIPE → APNIC → LACNIC → AFRINIC) |

## Requirements

- Microsoft Outlook 2016 / 2019 / 2021 / LTSC / 365 (desktop, Windows)
- Any email account type (IMAP, POP3, Exchange, Microsoft 365)
- Macros must be enabled

## Installation

### 1. Import the macro

1. Open Outlook
2. Press **Alt+F11** to open the VBA editor
3. **File → Import File** → select `SpamReporter.bas`
4. Close the VBA editor

### 2. Enable macros

**File → Options → Trust Center → Trust Center Settings → Macro Settings**
Select **"Notifications for all macros"**

### 3. Add a Quick Access Toolbar button

1. **File → Options → Quick Access Toolbar**
2. "Choose commands from:" → **Macros**
3. Select `SpamReporter.ReportSpam` → **Add >>** → OK

The **Report Spam** action is now one click away from any email.

## Usage

1. Select or open a spam email
2. Click your QAT button (or **Alt+F8 → ReportSpam → Run**)
3. Wait ~5 seconds for RDAP lookups
4. Review the compose window — edit if needed
5. **Send**

## X-ARF support

Each report includes an `xarf-report.json` attachment conforming to the
[X-ARF specification](https://github.com/abusix/xarf) (`arf+spam` schema).
Abuse desks using automated tooling (Abusix, fail2ban-compatible systems) will
parse this attachment directly without human review.

```json
{
  "SchemaName": "arf+spam",
  "SchemaVersion": 1,
  "Category": "spam",
  "Source": "103.156.120.1",
  "SourceType": "ip",
  "Domain": "example.com",
  ...
}
```

## Domain extraction logic

The macro correctly handles multi-level ccTLD structures:

| Full sender domain | Registrable domain used |
|---|---|
| `webydominio.vservers.es` | `vservers.es` |
| `poltekpelsumbar.ac.id` | `poltekpelsumbar.ac.id` (`.ac.id` = generic SLD under `.id`) |
| `mail.example.co.uk` | `example.co.uk` |
| `sub.domain.com` | `domain.com` |

Generic second-level delegations recognized under ccTLDs:
`ac` `co` `com` `edu` `gov` `mil` `net` `org` `sch` `ne` `or` `go` `gv` `lg` `gr`

## File structure

```
SpamReporter.bas   ← import this into Outlook VBA
```

## Contributing

Pull requests welcome. Common areas for improvement:

- Broader Public Suffix List coverage
- Additional RDAP endpoint fallbacks
- Abuse webform URL detection from RDAP remarks
- Multi-language report templates

## License

MIT
