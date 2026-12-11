# People & Phone Intelligence

**Hadia Abbas’s local investigation console**

Check phone metadata, research public profiles, and verify email addresses. Results stream into the browser as checks finish, and investigations with successful results can be reopened or exported to Excel.

[Windows setup](#windows-setup) · [Investigation modes](#investigation-modes) · [Integration reference](#integration-reference) · [Technical report (.docx)](docs/Hadia%20Abbas%20-%20People%20and%20Phone%20Intelligence%20Report.docx)

![Hadia Abbas’s investigation console showing an expanded offline result for an example phone number](docs/screenshots/phone-investigation.png)

*Phone mode with an expanded numbering-plan result for the fictional number used in the offline example.*

## Windows setup

Install Python 3.12 or later, extract the project ZIP, and open PowerShell in the folder that contains `app.py`.

~~~powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
if (-not (Test-Path .env)) { Copy-Item .env.example .env }
.\.venv\Scripts\python.exe app.py
~~~

The default address is [127.0.0.1:5054](http://127.0.0.1:5054). Run the last command again for later launches. To choose a different port, append `--port PORT` and open the matching address. Press **Ctrl+C** in PowerShell to stop the server.

The included `.env.example` has six blank API-key fields. Add keys for the services you plan to use to your local `.env` file, then restart the server. The built-in check and the public API adapters can run without a key, subject to provider availability. [Credential template](.env.example)

### Try an offline check

While the server runs, open a second PowerShell window and submit the request below. Explicitly selecting `check-01` limits the run to local numbering-plan metadata for a fictional phone number.

~~~powershell
$body = @{
    kind      = 'phone'
    value     = '+12025550137'
    providers = @('check-01')
} | ConvertTo-Json -Compress

$request = @{
    Uri         = 'http://127.0.0.1:5054/api/investigate'
    Method      = 'Post'
    ContentType = 'application/json'
    Body        = $body
}
(Invoke-WebRequest @request).Content
~~~

The server streams `start`, `provider`, and `done` events. The final event contains the report. To save a report to browser history, run an investigation from the console.

## Investigation modes

Open **Investigations**, select a mode, and enter a search value. On desktop, the fields and run control share a row, with results below. The form stacks on narrow screens.

| Mode | Input | Results |
| --- | --- | --- |
| Phone | A Pakistani local number or an international number with its country code | Normalized number, numbering region, line type, and carrier metadata where available |
| People | A public name or username, plus an optional organization or affiliation | Candidate public profiles and references with links |
| Email | An email address | Format, deliverability signals, and domain-level mail routing or sender policy |

### People mode

![People investigation form showing fields for a public name or username and an optional affiliation](docs/screenshots/people-investigation.png)

*Add an affiliation when it helps distinguish people with similar names.*

### Email mode

![Email investigation form showing the address input and results area](docs/screenshots/email-investigation.png)

*Email mode checks an address, and its DNS adapters use the domain for mail routing and sender policy checks.*

## Saved reports

Successful investigations are stored in the browser that ran them. In **Saved reports**, the archive shows the search value, investigation mode, save time, and available actions. Open a report to revisit its results or export it as an Excel workbook with **Executive Summary** and **Check Details** sheets.

![Saved reports archive showing the fictional offline phone check and its report actions](docs/screenshots/saved-reports.png)

*The archive contains the example phone investigation shown above.*

## Integration reference

The console includes 20 adapters. One runs locally, 13 use public APIs, and six use provider-issued keys with free access options. Service availability and usage limits depend on each provider. Check IDs match the server’s reported event identifiers.

### Phone

| Check | Integration | Access | Purpose |
| --- | --- | --- | --- |
| `check-01` | [Numbering Plan (libphonenumber)](https://github.com/google/libphonenumber) | Offline | Number validity, format, region, and original carrier metadata |
| `check-02` | [Veriphone](https://veriphone.io/docs) | Free tier with API key | Number validation, carrier, and line type where supported |
| `check-03` | [Numverify](https://numverify.com/pricing) | Free tier with API key | International number format, country, carrier, and line type |

### People

| Check | Integration | Access | Purpose |
| --- | --- | --- | --- |
| `check-04` | [Tavily](https://www.tavily.com/pricing) | Free tier with API key | Public web references and candidate profile links |
| `check-05` | [GitHub](https://docs.github.com/en/rest/users/users#get-a-user) | Public API | Public developer profile by exact username |
| `check-06` | [Bluesky](https://endpoints.bsky.app/) | Public API | Public profiles searched by handle or name |
| `check-07` | [Wikipedia](https://www.mediawiki.org/wiki/API:REST_API/Reference) | Public API | Articles and biographies from the public encyclopedia |
| `check-08` | [Wikidata](https://www.wikidata.org/wiki/Wikidata:Data_access) | Public API | Structured public records for people and related entities |
| `check-09` | [Open Library](https://openlibrary.org/dev/docs/api/authors) | Public API | Author records and references to published works |
| `check-14` | [Crossref](https://www.crossref.org/documentation/retrieve-metadata/rest-api/) | Public API | Publication metadata by author search |
| `check-15` | [OpenAlex](https://help.openalex.org/api/authentication/) | Basic public queries | Researcher records and public authorship metadata |
| `check-16` | [Europe PMC](https://europepmc.org/RestfulWebService) | Public API | Biomedical publications by author search |
| `check-17` | [Library of Congress](https://www.loc.gov/apis/additional-apis/linked-data-service/) | Public API | Names and identifiers in public authority records |
| `check-18` | [Internet Archive](https://archive.org/advancedsearch.php) | Public API | Public archive records by creator search |
| `check-19` | [iTunes Search](https://developer.apple.com/library/archive/documentation/AudioVideo/Conceptual/iTuneSearchAPI/) | Public API | Public artist entries in Apple’s catalog |

### Email

| Check | Integration | Access | Purpose |
| --- | --- | --- | --- |
| `check-10` | [Hunter](https://help.hunter.io/en/articles/1970956-hunter-api) | Free tier with API key | Deliverability signals for a supplied address |
| `check-11` | [BounceLayer](https://bouncelayer.com/docs/quickstart) | Free tier with API key | Mailbox deliverability and status signals |
| `check-12` | [Mailboxlayer](https://docs.apilayer.com/apilayer/docs/quickstart-guide-8) | Free tier with API key | Address format, DNS, and mailbox signals |
| `check-13` | [Google Public DNS](https://developers.google.com/speed/public-dns/docs/doh/json) | Public API | Domain mail exchange (MX) records |
| `check-20` | [Cloudflare DNS](https://developers.cloudflare.com/1.1.1.1/encryption/dns-over-https/make-api-requests/dns-json/) | Public API | Domain Sender Policy Framework (SPF) records |

## Data handling and interpretation

The Flask server listens on the loopback address. Configured online adapters can receive the current search input. The two DNS adapters receive only the email domain. Browser history is limited to the most recent 25 saved investigations.

Numbering-plan metadata can reflect the original carrier assignment. Corroborate public-profile candidates with their source records. Email verification provides signals about the address and domain.

## Publish to GitHub

1. Extract the project ZIP and create an empty repository.
2. Upload the extracted project contents at the repository root. Keep `frontend/`, `backend/`, and `docs/` intact so the application and README links resolve.
3. Include the blank `.env.example` template. Keep your populated `.env` file and exported reports on your computer.
4. After committing, open the README and check that its four images load from `docs/screenshots/`. [GitHub file upload guide](https://docs.github.com/en/repositories/working-with-files/managing-files/adding-a-file-to-a-repository)

## Project credit

Hadia Abbas’s edition adapts the original People & Phone Intelligence project with a revised interface and documentation. [TheWizard8k OSINT Task 2 repository](https://github.com/thewizard8k/OSINT-Task-2)
