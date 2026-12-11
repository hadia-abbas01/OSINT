"""Read-only adapters for the local intelligence workspace."""

from dataclasses import dataclass
from datetime import datetime, timezone
from os import getenv
from typing import Callable
from urllib.parse import quote, urlsplit
import re

import phonenumbers
import requests
from phonenumbers import carrier, geocoder


@dataclass(frozen=True)
class Provider:
    id: str
    name: str
    kinds: tuple
    credentials: tuple
    description: str
    lookup: Callable


class SourceError(Exception):
    def __init__(self, message, status="error"):
        super().__init__(message)
        self.status = status


def configured(provider):
    return all(getenv(name, "").strip() for name in provider.credentials)


def request_data(url, method="GET", **kwargs):
    try:
        response = requests.request(
            method, url, timeout=(4, 13), allow_redirects=False,
            headers={"User-Agent": "HadiaAbbasIntelligence/1.0", **kwargs.pop("headers", {})}, **kwargs,
        )
    except requests.Timeout:
        raise SourceError("The provider did not respond in time.") from None
    except requests.RequestException:
        raise SourceError("Could not reach the provider.") from None
    if response.status_code == 404:
        raise SourceError("No matching record was returned.", "no_data")
    if response.status_code == 429:
        raise SourceError("The provider rate limit was reached.", "rate_limited")
    if response.status_code in (401, 403):
        raise SourceError("The provider denied access. Check the API key or plan permissions.")
    if not 200 <= response.status_code < 300:
        raise SourceError(f"The provider returned HTTP {response.status_code}.")
    try:
        data = response.json()
    except ValueError:
        raise SourceError("The provider returned an unreadable response.") from None
    if not isinstance(data, dict):
        raise SourceError("The provider returned an unexpected response.")
    if data.get("success") is False or data.get("error"):
        error = data.get("error")
        code = error.get("code") if isinstance(error, dict) else None
        if code in (104, 429):
            raise SourceError("The provider quota was reached.", "rate_limited")
        raise SourceError("The provider rejected the request. Check the key, plan, and input.")
    return data


def select(data, fields):
    return {field: value for field in fields
            if isinstance((value := data.get(field)), (str, int, float, bool)) and value != ""}


def phone_local(query):
    number = phonenumbers.parse(query["value"], None)
    region = phonenumbers.region_code_for_number(number)
    kind = phonenumbers.PhoneNumberType.to_string(phonenumbers.number_type(number))
    return {
        "number": query["value"], "valid": phonenumbers.is_valid_number(number),
        "possible": phonenumbers.is_possible_number(number), "region": region or "",
        "line_type": kind.lower().replace("_", " "), "original_carrier": carrier.name_for_number(number, "en"),
        "numbering_area": geocoder.description_for_number(number, "en"),
    }


def phone_veriphone(query):
    data = request_data("https://api.veriphone.io/v3/verify",
                        params={"phone": query["value"]},
                        headers={"Authorization": "Bearer " + getenv("VERIPHONE_API_KEY")})
    return select(data, ("phone_valid", "phone_type", "phone_region", "country", "country_code",
                         "carrier", "international_number", "local_number", "e164"))


def phone_numverify(query):
    data = request_data("https://apilayer.net/api/validate", params={
        "access_key": getenv("NUMVERIFY_API_KEY"), "number": query["value"],
    })
    return select(data, ("valid", "international_format", "local_format", "country_code",
                         "country_name", "location", "carrier", "line_type"))


def email_hunter(query):
    data = request_data("https://api.hunter.io/v2/email-verifier", params={
        "api_key": getenv("HUNTER_API_KEY"), "email": query["value"],
    }).get("data")
    return select(data or {}, ("status", "result", "score", "regexp", "gibberish", "disposable",
                              "webmail", "mx_records", "smtp_server", "smtp_check", "accept_all", "block"))


def email_bouncelayer(query):
    data = request_data("https://api.bouncelayer.com/v1/verify/single", method="POST",
                        json={"email": query["value"]}, headers={"X-API-Key": getenv("BOUNCELAYER_API_KEY")})
    result = data.get("data")
    return select(result if isinstance(result, dict) else data,
                  ("status", "result", "reason", "score", "deliverable", "disposable", "catchAll", "role"))


def email_mailboxlayer(query):
    data = request_data("https://api.apilayer.net/mailboxlayer/api/check", params={
        "access_key": getenv("MAILBOXLAYER_API_KEY"), "email": query["value"],
    })
    return select(data, ("format_valid", "mx_found", "smtp_check", "catch_all", "role",
                         "disposable", "free", "score", "status"))


def email_mx(query):
    domain = query["value"].rsplit("@", 1)[1]
    data = request_data("https://dns.google/resolve", params={"name": domain, "type": "MX"})
    if data.get("Status") not in (0, 3):
        raise SourceError("The DNS resolver could not answer this query.")
    records = [row["data"] for row in data.get("Answer", []) if row.get("type") == 15 and "data" in row]
    if not records:
        raise SourceError("No explicit MX records were returned for the domain.", "no_data")
    return {"domain": domain, "mx_records": records[:8]}


def terms(query):
    return " ".join(filter(None, (query["value"], query.get("context"))))


def match(title, url, snippet=""):
    if not isinstance(url, str):
        return None
    parsed = urlsplit(url)
    if parsed.scheme != "https" or not parsed.hostname or parsed.username or parsed.password:
        return None
    return {"title": str(title or parsed.hostname)[:180], "url": url[:2000], "snippet": str(snippet or "")[:350]}


def matches(rows):
    return {"matches": [row for row in rows if row is not None][:6]}


def people_tavily(query):
    data = request_data("https://api.tavily.com/search", method="POST",
                        headers={"Authorization": "Bearer " + getenv("TAVILY_API_KEY")},
                        json={"query": terms(query), "search_depth": "basic", "max_results": 6})
    return matches(match(row.get("title"), row.get("url"), row.get("content")) for row in data.get("results", []))


def people_github(query):
    value = query["value"].lstrip("@")
    if not re.fullmatch(r"[A-Za-z0-9](?:[A-Za-z0-9-]{0,38})", value):
        raise SourceError("GitHub requires a single username.", "no_data")
    data = request_data("https://api.github.com/users/" + quote(value, safe=""))
    return matches([match(data.get("name") or data.get("login"), data.get("html_url"), data.get("bio"))])


def people_bluesky(query):
    data = request_data("https://public.api.bsky.app/xrpc/app.bsky.actor.searchActors",
                        params={"q": query["value"].lstrip("@"), "limit": 6})
    return matches(match(row.get("displayName") or row.get("handle"),
                         "https://bsky.app/profile/" + quote(row.get("handle") or "", safe=""), row.get("description"))
                   for row in data.get("actors", []) if row.get("handle"))


def people_wikipedia(query):
    data = request_data("https://en.wikipedia.org/w/rest.php/v1/search/page", params={"q": terms(query), "limit": 6})
    return matches(match(row.get("title"), "https://en.wikipedia.org/wiki/" + quote(row["key"], safe="()_"),
                         row.get("description"))
                   for row in data.get("pages", []) if row.get("key"))


def people_wikidata(query):
    data = request_data("https://www.wikidata.org/w/api.php", params={
        "action": "wbsearchentities", "search": query["value"], "language": "en", "format": "json", "limit": 6,
    })
    return matches(match(row.get("label"), "https://www.wikidata.org/wiki/" + row["id"], row.get("description"))
                   for row in data.get("search", []) if re.fullmatch(r"Q\d+", row.get("id", "")))


def people_openlibrary(query):
    data = request_data("https://openlibrary.org/search/authors.json", params={"q": query["value"], "limit": 6})
    return matches(match(row.get("name"), "https://openlibrary.org/authors/" + row["key"], row.get("top_work"))
                   for row in data.get("docs", []) if re.fullmatch(r"OL\d+A", row.get("key", "")))


def people_crossref(query):
    data = request_data("https://api.crossref.org/works", params={"query.author": query["value"], "rows": 6})
    return matches(match((row.get("title") or [row.get("DOI")])[0],
                         "https://doi.org/" + quote(row["DOI"], safe="/"), row.get("type"))
                   for row in data.get("message", {}).get("items", []) if row.get("DOI"))


def people_openalex(query):
    data = request_data("https://api.openalex.org/authors", params={"search": query["value"], "per_page": 6})
    return matches(match(row.get("display_name"), row.get("id"))
                   for row in data.get("results", []))


def people_europe_pmc(query):
    name = re.sub(r'["\\]', "", query["value"])
    data = request_data("https://www.ebi.ac.uk/europepmc/webservices/rest/search",
                        params={"query": f'AUTH:"{name}"', "format": "json", "pageSize": 6})
    return matches(match(row.get("title"), f"https://europepmc.org/article/{quote(row['source'], safe='')}/{quote(row['id'], safe='')}",
                         row.get("authorString")) for row in data.get("resultList", {}).get("result", [])
                   if isinstance(row.get("source"), str) and isinstance(row.get("id"), str))


def people_loc(query):
    data = request_data("https://id.loc.gov/authorities/names/suggest2/", params={"q": query["value"]})
    records = []
    for row in data.get("hits", []):
        url = row.get("uri", "")
        if isinstance(url, str) and url.startswith("http://id.loc.gov/"):
            url = "https://" + url.removeprefix("http://")
        records.append(match(row.get("aLabel") or row.get("suggestLabel"), url))
    return matches(records)


def people_archive(query):
    name = re.sub(r'["\\]', "", query["value"])
    data = request_data("https://archive.org/advancedsearch.php", params={
        "q": f'creator:"{name}"', "output": "json", "rows": 6,
        "fl[]": ["identifier", "title", "creator"],
    })
    return matches(match(row.get("title"), "https://archive.org/details/" + quote(row["identifier"], safe=""),
                         row.get("creator")) for row in data.get("response", {}).get("docs", [])
                   if isinstance(row.get("identifier"), str))


def people_itunes(query):
    data = request_data("https://itunes.apple.com/search", params={"term": query["value"], "entity": "musicArtist", "limit": 6, "country": "US"})
    return matches(match(row.get("artistName"), row.get("artistLinkUrl") or row.get("artistViewUrl"), row.get("primaryGenreName"))
                   for row in data.get("results", []))


def email_spf(query):
    domain = query["value"].rsplit("@", 1)[1]
    data = request_data("https://cloudflare-dns.com/dns-query", params={"name":domain,"type":"TXT"}, headers={"Accept":"application/dns-json"})
    if data.get("Status") not in (0, 3):
        raise SourceError("The DNS resolver could not complete the lookup.")
    records = [row["data"] for row in data.get("Answer", [])
               if row.get("type") == 16 and str(row.get("data", "")).lstrip('"').lower().startswith("v=spf1")]
    if not records:
        raise SourceError("The domain returned no SPF policy.", "no_data")
    return {"domain":domain, "spf_records":records[:6]}


PROVIDERS = (
    Provider("numbering-plan", "Numbering Plan", ("phone",), (), "Offline validation and original carrier", phone_local),
    Provider("veriphone", "Veriphone", ("phone",), ("VERIPHONE_API_KEY",), "International number and carrier metadata", phone_veriphone),
    Provider("numverify", "Numverify", ("phone",), ("NUMVERIFY_API_KEY",), "Number format, country and line type", phone_numverify),
    Provider("tavily", "Tavily", ("people",), ("TAVILY_API_KEY",), "Public web references", people_tavily),
    Provider("github", "GitHub", ("people",), (), "Public developer profile by exact username", people_github),
    Provider("bluesky", "Bluesky", ("people",), (), "Public profiles and handles", people_bluesky),
    Provider("wikipedia", "Wikipedia", ("people",), (), "Public articles and biographies", people_wikipedia),
    Provider("wikidata", "Wikidata", ("people",), (), "Structured public reference records", people_wikidata),
    Provider("open-library", "Open Library", ("people",), (), "Author records and published works", people_openlibrary),
    Provider("hunter", "Hunter", ("email",), ("HUNTER_API_KEY",), "Mailbox verification signals", email_hunter),
    Provider("bouncelayer", "BounceLayer", ("email",), ("BOUNCELAYER_API_KEY",), "Mailbox deliverability checks", email_bouncelayer),
    Provider("mailboxlayer", "Mailboxlayer", ("email",), ("MAILBOXLAYER_API_KEY",), "Format, DNS and mailbox signals", email_mailboxlayer),
    Provider("dns-mx", "Google Public DNS", ("email",), (), "Mail routing records for the domain only", email_mx),
    Provider("crossref", "Crossref", ("people",), (), "Public publication metadata by author", people_crossref),
    Provider("openalex", "OpenAlex", ("people",), (), "Public author and researcher records", people_openalex),
    Provider("europe-pmc", "Europe PMC", ("people",), (), "Biomedical publications by author", people_europe_pmc),
    Provider("loc-authorities", "Library of Congress", ("people",), (), "Public name authority records", people_loc),
    Provider("internet-archive", "Internet Archive", ("people",), (), "Public archive records by creator", people_archive),
    Provider("itunes-search", "iTunes Search", ("people",), (), "Public artist catalog entries", people_itunes),
    Provider("cloudflare-dns", "Cloudflare DNS", ("email",), (), "Sender policy for the domain only", email_spf),
)


def run_provider(provider, query):
    result = {"id": provider.id, "name": provider.name, "data": {}}
    try:
        if not configured(provider):
            raise SourceError("This source needs a local API key.", "not_configured")
        data = provider.lookup(query)
        if not data or ("matches" in data and not data["matches"]):
            raise SourceError("No matching records were returned.", "no_data")
        summary = f"{len(data['matches'])} public matches" if "matches" in data else "Metadata returned"
        if "valid" in data or "phone_valid" in data:
            summary = "Number format is valid" if data.get("valid", data.get("phone_valid")) else "Number is not valid for its numbering plan"
        if query["kind"] == "email" and isinstance(data.get("status"), str):
            summary = "Email verification result"
        result.update(status="ok", summary=summary, data=data)
    except SourceError as exc:
        result.update(status=exc.status, summary=str(exc))
    except Exception:
        result.update(status="error", summary="The provider response could not be processed.")
    result["retrieved_at"] = datetime.now(timezone.utc).isoformat()
    return result
