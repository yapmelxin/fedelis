import os
import re
import json
import time
import ipaddress
from difflib import SequenceMatcher
from urllib.parse import urlparse

import pandas as pd
import requests
import dns.resolver
import tldextract


print("SCRIPT STARTED")


# ============================================================
# FILE PATHS
# ============================================================

INPUT_FILE = r"C:/Users/yapmx/Downloads/sample_input.xlsx"
OUTPUT_FILE = r"C:/Users/yapmx/Downloads/output_serper.xlsx"

SCRIPT_DIRECTORY = os.path.dirname(os.path.abspath(__file__))
ENV_FILE = os.path.join(SCRIPT_DIRECTORY, ".env")

CACHE_FILE = os.path.join(
    os.path.dirname(OUTPUT_FILE),
    "company_search_cache_serper.json",
)

IP_OWNER_CACHE_FILE = os.path.join(
    os.path.dirname(OUTPUT_FILE),
    "ip_owner_cache.json",
)


# ============================================================
# SIMPLE .ENV LOADER
# No python-dotenv package is required.
# ============================================================


def load_env_file(file_path):
    """Load simple KEY=VALUE entries from a .env file."""

    if not os.path.exists(file_path):
        return

    try:
        with open(file_path, "r", encoding="utf-8-sig") as env_file:
            for raw_line in env_file:
                line = raw_line.strip()

                if not line or line.startswith("#") or "=" not in line:
                    continue

                key, value = line.split("=", 1)
                key = key.strip()
                value = value.strip()

                if (
                    len(value) >= 2
                    and value[0] == value[-1]
                    and value[0] in {"'", '"'}
                ):
                    value = value[1:-1]

                if key:
                    os.environ[key] = value

    except Exception as error:
        print(f"Warning: failed to read .env file: {error}")


load_env_file(ENV_FILE)

SERPER_API_KEY = os.getenv("SERPER_API_KEY", "").strip()


def masked_api_key(value):
    """Return a safe diagnostic representation without exposing the key."""
    if not value:
        return "<missing>"
    if len(value) <= 8:
        return "*" * len(value)
    return f"{value[:4]}...{value[-4:]} (length {len(value)})"


def serper_error_details(response):
    """Extract a useful API error message without hiding Serper's response body."""
    try:
        payload = response.json()
        return json.dumps(payload, ensure_ascii=False)[:1000]
    except Exception:
        body = (response.text or "").strip()
        return body[:1000] if body else "No response body returned."


# ============================================================
# SETTINGS
# ============================================================

SERPER_ENDPOINT = "https://google.serper.dev/search"
SERPER_COUNTRY = "my"
SERPER_LANGUAGE = "en"
SERPER_TIMEOUT_SECONDS = 20
MAX_SEARCH_RESULTS_PER_QUERY = 10
SEARCH_DELAY_SECONDS = 0.35

# One query per uncached company saves Serper credits.
# Increase to 2 only when you prefer more recall over credit usage.
MAX_SERPER_QUERIES_PER_COMPANY = 1

TRUST_EXISTING_WEBSITE_DOMAIN = False
ENABLE_HOSTING_PROVIDER_LOOKUP = True

NAME_MATCH_REVIEW_THRESHOLD = 45
NAME_MATCH_STRONG_THRESHOLD = 70


# ============================================================
# OUTPUT COLUMNS
# ============================================================

OUTPUT_COLUMNS = [
    "Company Website",
    "Company Domain",
    "Name Match Score",
    "Name Match Status",
    "MX Records",
    "MX IPs",
    "M365",
    "Google workspace",
    "Public",
    "Gateway",
    "Self Hosted",
    "Others",
    "Hosting Provider",
    "DMARC?",
    "P=None?",
]


# ============================================================
# SEARCH FILTERS
# ============================================================

BAD_DOMAINS = {
    "wikipedia.org",
    "linkedin.com",
    "facebook.com",
    "instagram.com",
    "twitter.com",
    "x.com",
    "youtube.com",
    "github.com",
    "bloomberg.com",
    "reuters.com",
    "crunchbase.com",
    "glassdoor.com",
    "rocketreach.co",
    "zoominfo.com",
    "dnb.com",
    "opencorporates.com",
    "yellowpages.my",
    "businesslist.my",
    "malaysiadata.com",
    "emis.com",
    "corporateinformation.com",
    "signalhire.com",
    "apollo.io",
    "tracxn.com",
    "pitchbook.com",
    "theorg.com",
    "indeed.com",
    "jobstreet.com",
}

BAD_URL_KEYWORDS = [
    "directory",
    "profile",
    "company-profile",
    "companies",
    "business-directory",
    "news",
    "article",
    "review",
    "jobs",
    "careers",
    "contactout",
    "rocketreach",
    "zoominfo",
    "linkedin",
]

LEGAL_SUFFIXES = [
    "sendirian berhad",
    "sdn. bhd.",
    "sdn bhd",
    "berhad",
    "bhd",
    "private limited",
    "pte ltd",
    "plc",
    "limited",
    "ltd",
    "incorporated",
    "inc",
    "llc",
    "corporation",
    "corp",
    "company",
    "co.",
    "co",
    "holdings",
    "holding",
]

GENERIC_NAME_WORDS = {
    "group",
    "international",
    "global",
    "malaysia",
    "malaysian",
    "trading",
    "enterprise",
    "enterprises",
    "services",
    "service",
    "solutions",
    "solution",
    "technology",
    "technologies",
    "systems",
    "system",
    "resources",
    "resource",
    "industries",
    "industry",
    "consulting",
    "consultancy",
    "management",
    "marketing",
    "digital",
    "business",
}


# ============================================================
# EMAIL PROVIDER PATTERNS
# ============================================================

PUBLIC_EMAIL_DOMAINS = {
    "gmail.com",
    "yahoo.com",
    "outlook.com",
    "hotmail.com",
    "live.com",
    "icloud.com",
    "aol.com",
    "proton.me",
    "protonmail.com",
}

MICROSOFT_PATTERNS = [
    "mail.protection.outlook.com",
    "protection.outlook.com",
    "outlook.com",
]

GOOGLE_PATTERNS = [
    "aspmx.l.google.com",
    "alt1.aspmx.l.google.com",
    "alt2.aspmx.l.google.com",
    "alt3.aspmx.l.google.com",
    "alt4.aspmx.l.google.com",
    "googlemail.com",
    "gmail-smtp-in.l.google.com",
    "smtp.google.com",
]

PUBLIC_MX_PATTERNS = [
    "mx1.mail.yahoo.com",
    "mx2.mail.yahoo.com",
    "yahoodns.net",
    "mail.icloud.com",
    "aol.com",
    "protonmail.ch",
    "protonmail.com",
]

GATEWAY_PATTERNS = {
    "Proofpoint": ["pphosted.com", "ppe-hosted.com", "proofpoint"],
    "Mimecast": ["mimecast"],
    "Barracuda": ["barracuda"],
    "MessageLabs": ["messagelabs"],
    "Cisco Secure Email": ["iphmx.com", "ironport"],
    "Trend Micro": ["trendmicro", "tmes", "trendmicro.com"],
    "Sophos": ["sophos"],
    "Fortinet": ["fortimail", "fortinet"],
    "SpamExperts": ["spamexperts", "antispamcloud.com"],
    "Cloudflare Area 1": ["mx.cloudflare.net", "cloudflare.net"],
}

OTHER_PROVIDER_PATTERNS = {
    "Cloudflare": ["mx.cloudflare.net", "cloudflare.net"],
    "Zoho Mail": ["zoho.com", "zohomail"],
    "GoDaddy": ["secureserver.net"],
    "Namecheap Private Email": ["privateemail.com"],
    "MailChannels": ["mailchannels.net"],
    "cPanel / Web Hosting": ["cpanel", "websitewelcome.com", "web-hosting.com"],
    "Exabytes": ["exabytes", "mailspamprotection.com"],
    "Hostinger": ["hostinger", "hostingermail.com"],
    "SiteGround": ["siteground"],
    "Fastmail": ["fastmail", "messagingengine.com"],
    "Proton Mail": ["protonmail", "proton.ch"],
    "Titan Mail": ["titan.email"],
    "Yandex": ["yandex"],
    "Amazon SES": ["amazonses", "amazonaws.com"],
    "Mailgun": ["mailgun"],
    "SendGrid": ["sendgrid"],
    "Rackspace": ["emailsrvr.com"],
    "OVH": ["ovh.net"],
    "IONOS": ["ionos", "kundenserver.de"],
    "DreamHost": ["dreamhost.com"],
    "Wix": ["wix.com"],
    "Squarespace": ["squarespace"],
    "Shopify Email": ["shopifyemail.com"],
    "Alibaba Mail": ["hichina.com", "aliyun.com"],
    "Tencent Exmail": ["exmail.qq.com"],
}

ASN_PROVIDER_ALIASES = {
    "8075": "Microsoft Corporation",
    "15169": "Google LLC",
    "714": "Apple Inc.",
    "16509": "Amazon Web Services",
    "132198": "iCore Technology Sdn Bhd",
    "136792": "Mimecast",
    "22843": "Proofpoint",
    "26211": "Proofpoint",
    "46015": "Exabytes Network Sdn Bhd",
}


# ============================================================
# DNS SETUP
# ============================================================

resolver = dns.resolver.Resolver()
resolver.nameservers = ["1.1.1.1", "8.8.8.8", "9.9.9.9"]
resolver.timeout = 3
resolver.lifetime = 5
resolver.cache = dns.resolver.Cache()

extractor = tldextract.TLDExtract(suffix_list_urls=None)


# ============================================================
# CACHE FUNCTIONS
# ============================================================


def load_json_cache(file_path):
    if not os.path.exists(file_path):
        return {}

    try:
        with open(file_path, "r", encoding="utf-8") as file:
            data = json.load(file)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_json_cache(file_path, cache):
    try:
        os.makedirs(os.path.dirname(file_path), exist_ok=True)
        with open(file_path, "w", encoding="utf-8") as file:
            json.dump(cache, file, indent=4, ensure_ascii=False)
    except Exception as error:
        print(f"Warning: failed to save cache {file_path}: {error}")


# ============================================================
# BASIC HELPERS
# ============================================================


def safe_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_domain(value):
    """Convert a URL or hostname into its registered/root domain."""

    if not value:
        return None

    value = str(value).strip().lower()

    if not value:
        return None

    if not value.startswith(("http://", "https://")):
        value = "http://" + value

    try:
        parsed = urlparse(value)
        hostname = parsed.hostname

        if not hostname:
            return None

        hostname = hostname.lower().strip().rstrip(".")

        if hostname.startswith("www."):
            hostname = hostname[4:]

        extracted = extractor(hostname)

        if extracted.domain and extracted.suffix:
            return f"{extracted.domain}.{extracted.suffix}"

        return hostname

    except Exception:
        return None


def get_domain_label(domain):
    if not domain:
        return ""

    extracted = extractor(domain)
    return extracted.domain.lower() if extracted.domain else ""


def is_bad_domain(domain):
    if not domain:
        return True

    domain = normalize_domain(domain)

    if not domain:
        return True

    return any(domain == bad or domain.endswith("." + bad) for bad in BAD_DOMAINS)


def remove_legal_suffixes(company_name):
    cleaned = safe_text(company_name).lower()

    for suffix in sorted(LEGAL_SUFFIXES, key=len, reverse=True):
        cleaned = re.sub(rf"\b{re.escape(suffix)}\b", " ", cleaned)

    cleaned = re.sub(r"[^a-z0-9\s]", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def company_tokens(company_name, remove_generic=False):
    cleaned = remove_legal_suffixes(company_name)
    tokens = [token for token in cleaned.split() if len(token) >= 2]

    if remove_generic:
        meaningful = [token for token in tokens if token not in GENERIC_NAME_WORDS]
        if meaningful:
            return meaningful

    return tokens


def company_joined_name(company_name, remove_generic=False):
    return "".join(company_tokens(company_name, remove_generic=remove_generic))


def company_acronym(company_name):
    tokens = company_tokens(company_name, remove_generic=True)
    return "".join(token[0] for token in tokens if token)


def normalize_comparison_text(value):
    return re.sub(r"[^a-z0-9]", "", safe_text(value).lower())


# ============================================================
# COMPANY NAME CROSS-CHECK
# ============================================================


def calculate_name_match(company_name, website, domain):
    """
    Compare the company name with the selected domain and website.

    Returns:
        score: integer from 0 to 100
        status: Strong Match, Possible Match, Review, or No Domain
    """

    if not domain:
        return 0, "No Domain"

    meaningful_tokens = company_tokens(company_name, remove_generic=True)
    all_tokens = company_tokens(company_name, remove_generic=False)

    compact_meaningful = "".join(meaningful_tokens)
    compact_all = "".join(all_tokens)
    acronym = company_acronym(company_name)

    domain_label = normalize_comparison_text(get_domain_label(domain))
    full_domain = normalize_comparison_text(domain)
    website_text = normalize_comparison_text(website)

    if not domain_label:
        return 0, "Review"

    scores = []

    # Exact and substring comparisons are strong signals.
    for company_compact in {compact_meaningful, compact_all}:
        if not company_compact:
            continue

        if company_compact == domain_label:
            scores.append(100)
        elif company_compact in domain_label or domain_label in company_compact:
            scores.append(90)

        scores.append(
            round(SequenceMatcher(None, company_compact, domain_label).ratio() * 100)
        )

    # Recognise domains based on company acronyms, such as ibm.com.
    if len(acronym) >= 2:
        if acronym == domain_label:
            scores.append(95)
        elif acronym in domain_label:
            scores.append(85)

    # Token coverage catches partial but reasonable matches.
    tokens_for_coverage = meaningful_tokens or all_tokens
    if tokens_for_coverage:
        matched_tokens = sum(
            1
            for token in tokens_for_coverage
            if token in domain_label or token in full_domain or token in website_text
        )
        coverage_score = round(100 * matched_tokens / len(tokens_for_coverage))
        scores.append(coverage_score)

        longest_token = max(tokens_for_coverage, key=len)
        if len(longest_token) >= 4 and longest_token in domain_label:
            scores.append(75)

    score = max(scores) if scores else 0
    score = max(0, min(100, int(score)))

    if score >= NAME_MATCH_STRONG_THRESHOLD:
        status = "Strong Match"
    elif score >= NAME_MATCH_REVIEW_THRESHOLD:
        status = "Possible Match"
    else:
        status = "Review"

    return score, status


# ============================================================
# SERPER SEARCH LAYER
# ============================================================


def score_search_result(company_name, result):
    url = result.get("href") or result.get("url") or ""

    if not url:
        return None

    domain = normalize_domain(url)

    if not domain or is_bad_domain(domain):
        return None

    title = safe_text(result.get("title", "")).lower()
    body = safe_text(result.get("body", "")).lower()
    url_lower = url.lower()

    tokens = company_tokens(company_name, remove_generic=True)
    if not tokens:
        tokens = company_tokens(company_name, remove_generic=False)

    joined_name = "".join(tokens)
    acronym = company_acronym(company_name)
    domain_label = get_domain_label(domain)

    score = 0

    if joined_name and domain_label == joined_name:
        score += 70
    elif joined_name and len(joined_name) >= 4:
        if joined_name in domain_label or domain_label in joined_name:
            score += 42
        else:
            similarity = SequenceMatcher(None, joined_name, domain_label).ratio()
            score += round(similarity * 25)

    if acronym and len(acronym) >= 2:
        if acronym == domain_label:
            score += 55
        elif acronym in domain_label:
            score += 25

    for token in tokens:
        if token in domain_label:
            score += 14
        if token in title:
            score += 6
        if token in body:
            score += 2

    if "official" in title or "official" in body:
        score += 10

    try:
        parsed = urlparse(url)
        path = parsed.path.strip("/")

        if path == "":
            score += 8
        elif len(path.split("/")) >= 3:
            score -= 5
    except Exception:
        pass

    if domain.endswith((".my", ".com.my")):
        score += 5

    for keyword in BAD_URL_KEYWORDS:
        if keyword in url_lower or keyword in title:
            score -= 30

    if url_lower.startswith("https://"):
        score += 2

    return {
        "url": url,
        "domain": domain,
        "score": score,
        "title": title,
        "body": body,
        "source": result.get("source", "organic"),
    }


def serper_search(query):
    """Call Serper and return normalised Knowledge Graph and organic results."""

    headers = {
        "X-API-KEY": SERPER_API_KEY,
        "Content-Type": "application/json",
    }

    payload = {
        "q": query,
        "gl": SERPER_COUNTRY,
        "hl": SERPER_LANGUAGE,
        "num": MAX_SEARCH_RESULTS_PER_QUERY,
        "autocorrect": False,
    }

    try:
        response = requests.post(
            SERPER_ENDPOINT,
            headers=headers,
            json=payload,
            timeout=SERPER_TIMEOUT_SECONDS,
        )

        if response.status_code != 200:
            details = serper_error_details(response)
            raise RuntimeError(
                f"Serper API returned HTTP {response.status_code}. "
                f"Response: {details}"
            )

        data = response.json()

    except requests.Timeout as error:
        print(f"Serper timeout for query '{query}': {error}")
        return []
    except requests.RequestException as error:
        print(f"Serper request failed for query '{query}': {error}")
        return []

    results = []

    knowledge_graph = data.get("knowledgeGraph")
    if isinstance(knowledge_graph, dict):
        website = knowledge_graph.get("website")
        if website:
            results.append(
                {
                    "title": knowledge_graph.get("title", ""),
                    "href": website,
                    "url": website,
                    "body": knowledge_graph.get("description", ""),
                    "source": "knowledgeGraph",
                }
            )

    for item in data.get("organic", []):
        link = item.get("link")
        if not link:
            continue

        results.append(
            {
                "title": item.get("title", ""),
                "href": link,
                "url": link,
                "body": item.get("snippet", ""),
                "source": "organic",
            }
        )

    return results


def build_company_queries(company_name):
    queries = [f'"{company_name}" official website Malaysia']

    if MAX_SERPER_QUERIES_PER_COMPANY >= 2:
        queries.append(f'"{company_name}" company Malaysia')

    return queries[:MAX_SERPER_QUERIES_PER_COMPANY]


def get_company_website(company_name, search_cache):
    company_name = safe_text(company_name)

    if not company_name:
        return None, None

    cache_key = company_name.lower()

    if cache_key in search_cache:
        cached_website = search_cache[cache_key].get("website")
        cached_domain = search_cache[cache_key].get("domain")

        if cached_domain and not is_bad_domain(cached_domain):
            print(f"Using cached website: {cached_domain}")
            return cached_website, cached_domain

    candidates = {}

    for query in build_company_queries(company_name):
        print(f"Searching Serper: {query}")

        try:
            results = serper_search(query)
        except RuntimeError:
            raise
        except Exception as error:
            print(f"Unexpected Serper error for {company_name}: {error}")
            results = []

        for result in results:
            scored = score_search_result(company_name, result)

            if not scored:
                continue

            domain = scored["domain"]

            # Knowledge Graph websites receive a small bonus.
            if scored.get("source") == "knowledgeGraph":
                scored["score"] += 18

            if domain not in candidates or scored["score"] > candidates[domain]["score"]:
                candidates[domain] = scored

        time.sleep(SEARCH_DELAY_SECONDS)

    if not candidates:
        return None, None

    ranked = sorted(candidates.values(), key=lambda item: item["score"], reverse=True)
    best = ranked[0]

    if best["score"] < 10:
        return None, None

    website = best["url"]
    domain = best["domain"]

    print(f"Selected website: {website} (score {best['score']})")

    search_cache[cache_key] = {
        "website": website,
        "domain": domain,
        "score": best["score"],
        "search_provider": "Serper",
    }
    save_json_cache(CACHE_FILE, search_cache)

    return website, domain


def guess_domain(company_name):
    joined_name = company_joined_name(company_name, remove_generic=True)

    if not joined_name:
        joined_name = company_joined_name(company_name, remove_generic=False)

    if not joined_name:
        return None

    candidate_domains = [
        joined_name + ".com.my",
        joined_name + ".my",
        joined_name + ".com",
        joined_name + ".net",
        joined_name + ".org",
    ]

    for domain in candidate_domains:
        try:
            resolver.resolve(domain, "A")
            return domain
        except Exception:
            try:
                resolver.resolve(domain, "AAAA")
                return domain
            except Exception:
                continue

    return None


# ============================================================
# MX LOOKUP AND CLASSIFICATION
# ============================================================


def get_mx_info(domain):
    if not domain:
        return []

    try:
        answers = resolver.resolve(domain, "MX")
        records = []

        for answer in sorted(answers, key=lambda item: item.preference):
            exchange = answer.exchange.to_text().lower().rstrip(".")
            if exchange:
                records.append(exchange)

        return records

    except Exception as error:
        print(f"MX lookup failed for {domain}: {error}")
        return []


def detect_from_patterns(mx_records, pattern_dict):
    detected = []

    for provider_name, patterns in pattern_dict.items():
        for mx in mx_records:
            mx_value = safe_text(mx).lower().rstrip(".")
            if any(pattern in mx_value for pattern in patterns):
                detected.append(provider_name)

    return sorted(set(detected))


def mx_matches_provider_root(mx, provider_roots):
    if not mx:
        return False

    mx_value = safe_text(mx).lower().rstrip(".")
    mx_root = normalize_domain(mx_value)

    if mx_root in provider_roots:
        return True

    return any(
        mx_value == root or mx_value.endswith("." + root)
        for root in provider_roots
    )


def is_microsoft_mx(mx):
    roots = {"outlook.com", "microsoft.com"}
    mx_value = safe_text(mx).lower()

    return mx_matches_provider_root(mx_value, roots) or any(
        pattern in mx_value for pattern in MICROSOFT_PATTERNS
    )


def is_google_mx(mx):
    roots = {"google.com", "googlemail.com"}
    mx_value = safe_text(mx).lower()

    return mx_matches_provider_root(mx_value, roots) or any(
        pattern in mx_value for pattern in GOOGLE_PATTERNS
    )


def is_public_mx(mx):
    roots = {
        "yahoo.com",
        "yahoodns.net",
        "icloud.com",
        "aol.com",
        "protonmail.com",
        "protonmail.ch",
    }
    mx_value = safe_text(mx).lower()

    return mx_matches_provider_root(mx_value, roots) or any(
        pattern in mx_value for pattern in PUBLIC_MX_PATTERNS
    )


def mx_is_under_company_domain(mx, domain):
    if not mx or not domain:
        return False

    mx_value = safe_text(mx).lower().rstrip(".")
    company_root = normalize_domain(domain)
    mx_root = normalize_domain(mx_value)

    if not company_root or not mx_root:
        return False

    return (
        mx_value == company_root
        or mx_value.endswith("." + company_root)
        or mx_root == company_root
    )


def is_self_hosted(mx_records, domain):
    """
    Self Hosted means the MX hostname belongs to the company's domain.
    The infrastructure owner is reported separately in Hosting Provider.
    """

    if not domain or not mx_records:
        return 0

    for mx in mx_records:
        if is_microsoft_mx(mx) or is_google_mx(mx) or is_public_mx(mx):
            continue

        if detect_from_patterns([mx], GATEWAY_PATTERNS):
            continue

        if detect_from_patterns([mx], OTHER_PROVIDER_PATTERNS):
            continue

        if mx_is_under_company_domain(mx, domain):
            return 1

    return 0


def detect_other_provider(mx_records, domain):
    """
    Others excludes M365, Google and public services.
    Gateways also appear here, as requested.
    """

    detected = []

    for mx in mx_records:
        mx_value = safe_text(mx).lower().rstrip(".")
        mx_root = normalize_domain(mx_value)

        if not mx_root:
            continue

        if is_microsoft_mx(mx_value) or is_google_mx(mx_value) or is_public_mx(mx_value):
            continue

        gateway_matches = detect_from_patterns([mx_value], GATEWAY_PATTERNS)
        other_matches = detect_from_patterns([mx_value], OTHER_PROVIDER_PATTERNS)

        detected.extend(gateway_matches)
        detected.extend(other_matches)

        if gateway_matches or other_matches:
            continue

        if mx_is_under_company_domain(mx_value, domain):
            detected.append(mx_value)
        else:
            detected.append(mx_root)

    return ", ".join(sorted(set(detected)))


# ============================================================
# MX IP AND HOSTING PROVIDER
# ============================================================


def resolve_mx_ips(mx_records):
    ips = []

    for mx in mx_records:
        mx_value = safe_text(mx).lower().rstrip(".")

        if not mx_value:
            continue

        for record_type in ("A", "AAAA"):
            try:
                answers = resolver.resolve(mx_value, record_type)
                ips.extend(answer.to_text() for answer in answers)
            except Exception:
                continue

    return sorted(set(ips))


def build_cymru_query(ip_value):
    try:
        ip_object = ipaddress.ip_address(ip_value)
    except ValueError:
        return None

    if ip_object.version == 4:
        reversed_ip = ".".join(reversed(str(ip_object).split(".")))
        return f"{reversed_ip}.origin.asn.cymru.com"

    exploded = ip_object.exploded.replace(":", "")
    reversed_nibbles = ".".join(reversed(exploded))
    return f"{reversed_nibbles}.origin6.asn.cymru.com"


def read_txt_answer(answer):
    txt_parts = []

    for part in answer.strings:
        if isinstance(part, bytes):
            txt_parts.append(part.decode("utf-8", errors="ignore"))
        else:
            txt_parts.append(str(part))

    return "".join(txt_parts).replace('"', "").strip()


def parse_cymru_origin_record(record):
    if not record:
        return {}

    parts = [part.strip() for part in str(record).replace('"', "").split("|")]

    if len(parts) < 5:
        return {}

    return {
        "asn": parts[0],
        "prefix": parts[1],
        "country": parts[2],
        "registry": parts[3],
        "allocated": parts[4],
    }


def parse_cymru_asn_name_record(record):
    if not record:
        return ""

    parts = [part.strip() for part in str(record).replace('"', "").split("|")]
    return parts[4] if len(parts) >= 5 else ""


def clean_provider_name(provider_name):
    if not provider_name:
        return ""

    name = re.sub(r"\s+", " ", safe_text(provider_name))
    name = re.sub(r",\s*[A-Z]{2}$", "", name).strip()
    upper_name = name.upper()

    friendly_names = [
        (("GOOGLE",), "Google LLC"),
        (("MICROSOFT", "MSN"), "Microsoft Corporation"),
        (("AMAZON", "AWS"), "Amazon Web Services"),
        (("APPLE",), "Apple Inc."),
        (("PROOFPOINT",), "Proofpoint"),
        (("MIMECAST",), "Mimecast"),
        (("ICORE",), "iCore Technology Sdn Bhd"),
        (("EXABYTES",), "Exabytes Network Sdn Bhd"),
    ]

    for keywords, friendly_name in friendly_names:
        if any(keyword in upper_name for keyword in keywords):
            return friendly_name

    return name


def lookup_asn_name(asn, ip_owner_cache):
    if not asn:
        return ""

    asn = safe_text(asn)

    if asn in ASN_PROVIDER_ALIASES:
        return ASN_PROVIDER_ALIASES[asn]

    asn_cache = ip_owner_cache.setdefault("_asn_names", {})

    if asn in asn_cache:
        return asn_cache[asn]

    try:
        answers = resolver.resolve(f"AS{asn}.asn.cymru.com", "TXT")

        for answer in answers:
            record = read_txt_answer(answer)
            provider_name = clean_provider_name(parse_cymru_asn_name_record(record))

            if provider_name:
                asn_cache[asn] = provider_name
                save_json_cache(IP_OWNER_CACHE_FILE, ip_owner_cache)
                return provider_name

    except Exception:
        pass

    return ""


def lookup_ip_owner(ip_value, ip_owner_cache):
    if not ip_value:
        return ""

    cached = ip_owner_cache.get(ip_value)

    if isinstance(cached, str) and cached and "|" not in cached:
        return cached

    query_name = build_cymru_query(ip_value)

    if not query_name:
        return ""

    try:
        answers = resolver.resolve(query_name, "TXT")

        for answer in answers:
            origin_info = parse_cymru_origin_record(read_txt_answer(answer))
            asn = origin_info.get("asn", "")

            if not asn:
                continue

            provider_name = lookup_asn_name(asn, ip_owner_cache)
            final_provider = (
                f"{provider_name} (AS{asn})" if provider_name else f"AS{asn}"
            )

            ip_owner_cache[ip_value] = final_provider
            save_json_cache(IP_OWNER_CACHE_FILE, ip_owner_cache)
            return final_provider

    except Exception:
        return ""

    return ""


def detect_hosting_provider(mx_ips, ip_owner_cache):
    if not ENABLE_HOSTING_PROVIDER_LOOKUP or not mx_ips:
        return ""

    providers = [
        lookup_ip_owner(ip_value, ip_owner_cache)
        for ip_value in mx_ips
    ]

    return ", ".join(sorted({provider for provider in providers if provider}))


# ============================================================
# MX ANALYSIS
# ============================================================


def analyze_mx(mx_records, domain, ip_owner_cache):
    result = {
        "MX IPs": "",
        "M365": 0,
        "Google workspace": 0,
        "Public": 0,
        "Gateway": "",
        "Self Hosted": 0,
        "Others": "",
        "Hosting Provider": "",
    }

    if not mx_records:
        return result

    result["M365"] = int(any(is_microsoft_mx(mx) for mx in mx_records))
    result["Google workspace"] = int(any(is_google_mx(mx) for mx in mx_records))

    result["Public"] = int(
        domain in PUBLIC_EMAIL_DOMAINS
        or any(is_public_mx(mx) for mx in mx_records)
    )

    gateways = detect_from_patterns(mx_records, GATEWAY_PATTERNS)
    result["Gateway"] = ", ".join(gateways)
    result["Self Hosted"] = is_self_hosted(mx_records, domain)
    result["Others"] = detect_other_provider(mx_records, domain)

    mx_ips = resolve_mx_ips(mx_records)
    result["MX IPs"] = ", ".join(mx_ips)
    result["Hosting Provider"] = detect_hosting_provider(mx_ips, ip_owner_cache)

    return result


# ============================================================
# DMARC
# ============================================================


def check_dmarc(domain):
    if not domain:
        return 0, 0

    try:
        answers = resolver.resolve(f"_dmarc.{domain}", "TXT")

        for answer in answers:
            record = read_txt_answer(answer).lower()
            record = record.replace('"', "").replace(" ", "")

            if "v=dmarc1" in record:
                p_none = int(bool(re.search(r"(^|;)p=none(;|$)", record)))
                return 1, p_none

    except Exception:
        pass

    return 0, 0


# ============================================================
# ROW PROCESSING
# ============================================================


def process_company(row, search_cache, ip_owner_cache):
    company_name = safe_text(row.get("Company Name", ""))

    output = {
        "Company Website": "",
        "Company Domain": "",
        "Name Match Score": 0,
        "Name Match Status": "No Domain",
        "MX Records": "",
        "MX IPs": "",
        "M365": 0,
        "Google workspace": 0,
        "Public": 0,
        "Gateway": "",
        "Self Hosted": 0,
        "Others": "",
        "Hosting Provider": "",
        "DMARC?": 0,
        "P=None?": 0,
    }

    if not company_name:
        return pd.Series(output)

    print(f"\nProcessing: {company_name}")

    website = ""
    domain = ""

    existing_website = safe_text(row.get("Company Website", ""))
    existing_domain = safe_text(row.get("Company Domain", ""))

    if TRUST_EXISTING_WEBSITE_DOMAIN and existing_domain:
        domain = normalize_domain(existing_domain)
        website = existing_website or (f"https://{domain}" if domain else "")

    elif TRUST_EXISTING_WEBSITE_DOMAIN and existing_website:
        website = existing_website
        domain = normalize_domain(existing_website)

    else:
        website, domain = get_company_website(company_name, search_cache)

    if not domain:
        domain = guess_domain(company_name)
        if domain:
            website = "https://" + domain
            print(f"Using guessed domain: {domain}")

    if not domain:
        print(f"No domain found for: {company_name}")
        return pd.Series(output)

    domain = normalize_domain(domain)

    if not domain:
        return pd.Series(output)

    name_score, name_status = calculate_name_match(company_name, website, domain)
    mx_records = get_mx_info(domain)
    mx_analysis = analyze_mx(mx_records, domain, ip_owner_cache)
    has_dmarc, p_none = check_dmarc(domain)

    output["Company Website"] = website or ""
    output["Company Domain"] = domain
    output["Name Match Score"] = name_score
    output["Name Match Status"] = name_status
    output["MX Records"] = ", ".join(mx_records)
    output["MX IPs"] = mx_analysis["MX IPs"]
    output["M365"] = mx_analysis["M365"]
    output["Google workspace"] = mx_analysis["Google workspace"]
    output["Public"] = mx_analysis["Public"]
    output["Gateway"] = mx_analysis["Gateway"]
    output["Self Hosted"] = mx_analysis["Self Hosted"]
    output["Others"] = mx_analysis["Others"]
    output["Hosting Provider"] = mx_analysis["Hosting Provider"]
    output["DMARC?"] = has_dmarc
    output["P=None?"] = p_none

    print(
        f"Domain: {domain} | Name match: {name_score} ({name_status}) | "
        f"MX count: {len(mx_records)}"
    )

    return pd.Series(output)


# ============================================================
# EXCEL FORMATTING
# ============================================================


def write_formatted_excel(df, output_file):
    try:
        import xlsxwriter  # noqa: F401
    except ImportError as error:
        raise RuntimeError(
            "xlsxwriter is required. Run: python -m pip install xlsxwriter"
        ) from error

    with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
        sheet_name = "Results"
        df.to_excel(writer, index=False, sheet_name=sheet_name)

        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        header_format = workbook.add_format(
            {
                "bold": True,
                "border": 1,
                "text_wrap": True,
                "valign": "top",
            }
        )
        green_format = workbook.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
        yellow_format = workbook.add_format({"bg_color": "#FFEB9C", "font_color": "#9C6500"})
        red_format = workbook.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
        wrap_format = workbook.add_format({"text_wrap": True, "valign": "top"})

        for column_number, column_name in enumerate(df.columns):
            worksheet.write(0, column_number, column_name, header_format)

        worksheet.freeze_panes(1, 1)
        worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)

        widths = {
            "Company Name": 34,
            "Company Website": 42,
            "Company Domain": 28,
            "Name Match Score": 16,
            "Name Match Status": 18,
            "MX Records": 55,
            "MX IPs": 40,
            "Gateway": 25,
            "Others": 32,
            "Hosting Provider": 42,
        }

        for column_number, column_name in enumerate(df.columns):
            width = widths.get(column_name, 15)
            worksheet.set_column(column_number, column_number, width, wrap_format)

        highlighted_columns = [
            column
            for column in (
                "Company Name",
                "Company Website",
                "Company Domain",
                "Name Match Score",
                "Name Match Status",
            )
            if column in df.columns
        ]

        for row_index, row in df.iterrows():
            excel_row = row_index + 1
            score = int(row.get("Name Match Score", 0) or 0)
            status = safe_text(row.get("Name Match Status", ""))

            if status == "No Domain" or score < NAME_MATCH_REVIEW_THRESHOLD:
                row_format = red_format
            elif score < NAME_MATCH_STRONG_THRESHOLD:
                row_format = yellow_format
            else:
                row_format = green_format

            for column_name in highlighted_columns:
                column_number = df.columns.get_loc(column_name)
                worksheet.write(excel_row, column_number, row[column_name], row_format)


# ============================================================
# MAIN PROGRAM
# ============================================================


def main():
    print("MAIN FUNCTION STARTED")
    print("Search provider: Serper API")
    print("Environment file:", ENV_FILE)
    print("Environment file exists:", os.path.exists(ENV_FILE))
    print("Serper API key loaded:", bool(SERPER_API_KEY))
    print("Serper API key check:", masked_api_key(SERPER_API_KEY))
    print("Checking input file:", INPUT_FILE)
    print("File exists:", os.path.exists(INPUT_FILE))

    if not SERPER_API_KEY:
        raise RuntimeError(
            "SERPER_API_KEY is not configured. Your .env file must contain exactly "
            "SERPER_API_KEY=YOUR_REAL_KEY with no extra spaces around the name."
        )

    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    search_cache = load_json_cache(CACHE_FILE)
    ip_owner_cache = load_json_cache(IP_OWNER_CACHE_FILE)

    df = pd.read_excel(INPUT_FILE)
    df.columns = df.columns.astype(str).str.strip()

    print("Excel loaded successfully")
    print("Columns found:", df.columns.tolist())

    if "Company Name" not in df.columns:
        raise ValueError("Excel file must contain a column named 'Company Name'.")

    for column in OUTPUT_COLUMNS:
        if column not in df.columns:
            df[column] = ""

    total_rows = len(df)
    print(f"Companies to process: {total_rows}")

    results = []

    for row_number, (_, row) in enumerate(df.iterrows(), start=1):
        print(f"Progress: {row_number}/{total_rows}")
        results.append(process_company(row, search_cache, ip_owner_cache))

    result_df = pd.DataFrame(results, index=df.index)
    df[OUTPUT_COLUMNS] = result_df[OUTPUT_COLUMNS]

    final_columns = ["Company Name"] + OUTPUT_COLUMNS
    other_columns = [column for column in df.columns if column not in final_columns]
    df = df[final_columns + other_columns]

    try:
        write_formatted_excel(df, OUTPUT_FILE)
    except PermissionError as error:
        raise PermissionError(
            f"Cannot write to {OUTPUT_FILE}. Close the Excel file if it is open, "
            "then run the program again."
        ) from error

    print("\nDONE")
    print(f"Output saved to: {OUTPUT_FILE}")
    print(f"Search cache saved to: {CACHE_FILE}")
    print(f"IP owner cache saved to: {IP_OWNER_CACHE_FILE}")


if __name__ == "__main__":
    main()
