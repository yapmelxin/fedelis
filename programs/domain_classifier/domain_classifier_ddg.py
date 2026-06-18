import os
import re
import json
import time
import ipaddress
from difflib import SequenceMatcher

import pandas as pd
import dns.resolver
import tldextract

from urllib.parse import urlparse
from ddgs import DDGS


print("SCRIPT STARTED")


# =========================
# FILE PATHS
# =========================

INPUT_FILE = r"C:/Users/yapmx/Downloads/sample_input.xlsx"
OUTPUT_FILE = r"C:/Users/yapmx/Downloads/output_dgg.xlsx"

CACHE_FILE = os.path.join(
    os.path.dirname(OUTPUT_FILE),
    "company_search_cache_ddg.json"
)

IP_OWNER_CACHE_FILE = os.path.join(
    os.path.dirname(OUTPUT_FILE),
    "ip_owner_cache.json"
)


# =========================
# SETTINGS
# =========================

SEARCH_DELAY_SECONDS = 0.8
MAX_SEARCH_RESULTS_PER_QUERY = 10
MIN_SEARCH_SCORE = 12

# DuckDuckGo configuration. DDGS is free and does not require an API key,
# but it can occasionally rate-limit or return different results. The cache
# keeps confirmed results stable across later runs.
DDG_SEARCH_RETRIES = 2
DDG_RETRY_DELAY_SECONDS = 2.0
DDG_QUERY_SUFFIX = "Malaysia"

# Up to three search queries may be attempted for each uncached company.
# Set this to 1 to make processing faster and reduce the chance of rate limits.
MAX_DDG_QUERIES_PER_COMPANY = 3

TRUST_EXISTING_WEBSITE_DOMAIN = False
ENABLE_HOSTING_PROVIDER_LOOKUP = True

# Company-name/domain cross-check settings. A low score means the selected
# website/domain may belong to a different company and should be reviewed.
NAME_MATCH_REVIEW_THRESHOLD = 45
NAME_MATCH_STRONG_THRESHOLD = 70


# =========================
# OUTPUT COLUMNS
# =========================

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
    "P=None?"
]


# =========================
# SEARCH FILTERS
# =========================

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
    "pitchbook.com"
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
    "linkedin"
]

LEGAL_SUFFIXES = [
    "sdn bhd",
    "sdn. bhd.",
    "sendirian berhad",
    "bhd",
    "berhad",
    "plc",
    "ltd",
    "limited",
    "inc",
    "llc",
    "corp",
    "corporation",
    "company",
    "co.",
    "co",
    "group",
    "holdings",
    "holding"
]

# Generic words are ignored only for the final company-name/domain similarity
# check. They are still retained by the website search scoring logic.
NAME_MATCH_GENERIC_WORDS = {
    "trading",
    "service",
    "services",
    "solution",
    "solutions",
    "enterprise",
    "enterprises",
    "technology",
    "technologies",
    "tech",
    "international",
    "malaysia",
    "resource",
    "resources",
    "industry",
    "industries",
    "management",
    "consulting",
    "consultancy",
    "logistic",
    "logistics",
    "engineering",
    "marketing"
}


# =========================
# EMAIL PROVIDER PATTERNS
# =========================

PUBLIC_EMAIL_DOMAINS = {
    "gmail.com",
    "yahoo.com",
    "outlook.com",
    "hotmail.com",
    "live.com",
    "icloud.com",
    "aol.com",
    "proton.me",
    "protonmail.com"
}

MICROSOFT_PATTERNS = [
    "mail.protection.outlook.com",
    "protection.outlook.com",
    "outlook.com"
]

GOOGLE_PATTERNS = [
    "aspmx.l.google.com",
    "alt1.aspmx.l.google.com",
    "alt2.aspmx.l.google.com",
    "alt3.aspmx.l.google.com",
    "alt4.aspmx.l.google.com",
    "googlemail.com",
    "gmail-smtp-in.l.google.com",
    "smtp.google.com"
]

PUBLIC_MX_PATTERNS = [
    "mx1.mail.yahoo.com",
    "mx2.mail.yahoo.com",
    "yahoodns.net",
    "mail.icloud.com",
    "aol.com",
    "protonmail.ch",
    "protonmail.com"
]

GATEWAY_PATTERNS = {
    "Proofpoint": [
        "pphosted.com",
        "ppe-hosted.com",
        "proofpoint"
    ],
    "Mimecast": [
        "mimecast"
    ],
    "Barracuda": [
        "barracuda"
    ],
    "MessageLabs": [
        "messagelabs"
    ],
    "Cisco IronPort": [
        "iphmx.com",
        "ironport"
    ],
    "Cisco Secure Email": [
        "iphmx.com"
    ],
    "Trend Micro": [
        "trendmicro",
        "tmes",
        "trendmicro.com"
    ],
    "Sophos": [
        "sophos"
    ],
    "Fortinet": [
        "fortimail",
        "fortinet"
    ],
    "SpamExperts": [
        "spamexperts",
        "antispamcloud.com"
    ],
    "Cloudflare Area 1": [
        "mx.cloudflare.net",
        "cloudflare.net"
    ]
}

OTHER_PROVIDER_PATTERNS = {
    "Cloudflare": [
        "mx.cloudflare.net",
        "cloudflare.net"
    ],
    "Zoho Mail": [
        "zoho.com",
        "zohomail"
    ],
    "GoDaddy": [
        "secureserver.net"
    ],
    "Namecheap Private Email": [
        "privateemail.com"
    ],
    "MailChannels": [
        "mailchannels.net"
    ],
    "cPanel / Web Hosting": [
        "cpanel",
        "websitewelcome.com",
        "web-hosting.com"
    ],
    "Exabytes": [
        "exabytes",
        "mailspamprotection.com"
    ],
    "Hostinger": [
        "hostinger",
        "hostingermail.com"
    ],
    "SiteGround": [
        "siteground"
    ],
    "Fastmail": [
        "fastmail",
        "messagingengine.com"
    ],
    "Proton Mail": [
        "protonmail",
        "proton.ch"
    ],
    "Titan Mail": [
        "titan.email"
    ],
    "Yandex": [
        "yandex"
    ],
    "Amazon SES": [
        "amazonses",
        "amazonaws.com"
    ],
    "Mailgun": [
        "mailgun"
    ],
    "SendGrid": [
        "sendgrid"
    ],
    "Rackspace": [
        "emailsrvr.com"
    ],
    "OVH": [
        "ovh.net"
    ],
    "IONOS": [
        "ionos",
        "kundenserver.de"
    ],
    "DreamHost": [
        "dreamhost.com"
    ],
    "Wix": [
        "wix.com"
    ],
    "Squarespace": [
        "squarespace"
    ],
    "Shopify Email": [
        "shopifyemail.com"
    ],
    "Alibaba Mail": [
        "hichina.com",
        "aliyun.com"
    ],
    "Tencent Exmail": [
        "exmail.qq.com"
    ]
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
    "46015": "Exabytes Network Sdn Bhd"
}


# =========================
# DNS SETUP
# =========================

resolver = dns.resolver.Resolver()
resolver.nameservers = ["1.1.1.1", "8.8.8.8", "9.9.9.9"]
resolver.timeout = 3
resolver.lifetime = 5
resolver.cache = dns.resolver.Cache()

extractor = tldextract.TLDExtract(suffix_list_urls=None)


# =========================
# CACHE FUNCTIONS
# =========================

def load_json_cache(file_path):
    if not os.path.exists(file_path):
        return {}

    try:
        with open(file_path, "r", encoding="utf-8") as file:
            return json.load(file)
    except Exception:
        return {}


def save_json_cache(file_path, cache):
    try:
        with open(file_path, "w", encoding="utf-8") as file:
            json.dump(cache, file, indent=4, ensure_ascii=False)
    except Exception as e:
        print(f"Failed to save cache {file_path}: {e}")


# =========================
# BASIC HELPERS
# =========================

def safe_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_domain(value):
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

    for bad in BAD_DOMAINS:
        if domain == bad or domain.endswith("." + bad):
            return True

    return False


def clean_company_name(company_name):
    company_name = str(company_name).lower()

    for suffix in LEGAL_SUFFIXES:
        company_name = re.sub(rf"\b{re.escape(suffix)}\b", " ", company_name)

    company_name = re.sub(r"[^a-z0-9\s]", " ", company_name)
    company_name = re.sub(r"\s+", " ", company_name).strip()

    return company_name


def company_tokens(company_name):
    cleaned = clean_company_name(company_name)
    return [token for token in cleaned.split() if len(token) >= 2]


def company_joined_name(company_name):
    return "".join(company_tokens(company_name))


def company_match_tokens(company_name):
    """
    Returns the meaningful company-name words used for the final website/domain
    cross-check. Generic business words are ignored to reduce false warnings.

    Example:
    Maju Jaya Trading Sdn Bhd -> ["maju", "jaya"]
    """

    original_tokens = company_tokens(company_name)
    filtered_tokens = [
        token for token in original_tokens
        if token not in NAME_MATCH_GENERIC_WORDS
    ]

    # Never return an empty list merely because the company name is generic.
    return filtered_tokens if filtered_tokens else original_tokens


def compact_alphanumeric(value):
    """Converts text into a lowercase alphanumeric comparison string."""

    if not value:
        return ""

    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def calculate_name_match(company_name, website, domain):
    """
    Compares the company name against the selected website/domain.

    The score combines:
    - fuzzy character similarity;
    - company-token coverage inside the domain;
    - joined-name containment;
    - acronym matching, such as International Business Machines -> ibm.com.

    Returns:
        score: integer from 0 to 100
        status: Strong Match, Possible Match, Review, or No Domain
    """

    tokens = company_match_tokens(company_name)
    joined_name = "".join(tokens)

    if not joined_name:
        return 0, "Review"

    normalized_domain = normalize_domain(domain or website)

    if not normalized_domain:
        return 0, "No Domain"

    domain_label = compact_alphanumeric(get_domain_label(normalized_domain))

    try:
        website_host = urlparse(
            website if str(website).startswith(("http://", "https://"))
            else "https://" + str(website)
        ).hostname or ""
    except Exception:
        website_host = ""

    host_without_www = website_host.lower().removeprefix("www.")
    host_compact = compact_alphanumeric(host_without_www)
    website_compact = compact_alphanumeric(website)

    candidates = {
        candidate for candidate in [domain_label, host_compact, website_compact]
        if candidate
    }

    if not candidates:
        return 0, "No Domain"

    acronym = "".join(token[0] for token in tokens if token)
    best_score = 0.0

    for candidate in candidates:
        sequence_score = SequenceMatcher(
            None, joined_name, candidate
        ).ratio() * 100

        token_hits = sum(1 for token in tokens if token in candidate)
        token_coverage = (token_hits / len(tokens)) * 100 if tokens else 0

        containment_score = 0
        if joined_name == candidate:
            containment_score = 100
        elif (
            len(joined_name) >= 4
            and len(candidate) >= 4
            and (joined_name in candidate or candidate in joined_name)
        ):
            containment_score = 90

        acronym_score = 0
        if len(acronym) >= 2:
            if acronym == candidate:
                acronym_score = 100
            elif acronym in candidate:
                acronym_score = 85

        candidate_score = max(
            sequence_score,
            token_coverage,
            containment_score,
            acronym_score
        )

        best_score = max(best_score, candidate_score)

    score = max(0, min(100, round(best_score)))

    if score >= NAME_MATCH_STRONG_THRESHOLD:
        status = "Strong Match"
    elif score >= NAME_MATCH_REVIEW_THRESHOLD:
        status = "Possible Match"
    else:
        status = "Review"

    return score, status


# =========================
# SEARCH ENGINE LAYER
# =========================

def build_homepage_url(url):
    """
    Converts a search-result URL into a clean website homepage URL.

    Example:
    https://www.example.com/about-us -> https://www.example.com
    """

    if not url:
        return ""

    try:
        parsed = urlparse(str(url).strip())
        scheme = parsed.scheme if parsed.scheme in {"http", "https"} else "https"
        hostname = parsed.hostname

        if not hostname:
            return ""

        return f"{scheme}://{hostname.rstrip('.')}"

    except Exception:
        return ""


def score_search_result(company_name, result):
    """
    Scores a DuckDuckGo result to estimate whether it is the company's
    official website. A higher score means a stronger match.
    """

    url = result.get("href") or result.get("url") or ""

    if not url:
        return None

    domain = normalize_domain(url)

    if not domain or is_bad_domain(domain):
        return None

    title = str(result.get("title", "")).lower()
    body = str(result.get("body", "")).lower()
    url_lower = str(url).lower()

    cleaned_company = clean_company_name(company_name)
    tokens = company_tokens(company_name)
    joined_name = company_joined_name(company_name)
    domain_label = get_domain_label(domain)

    score = 0

    # Strong domain-name match.
    if joined_name and domain_label == joined_name:
        score += 65
    elif joined_name and len(joined_name) >= 4:
        if joined_name in domain_label or domain_label in joined_name:
            score += 38

    # Exact company name in title/snippet.
    if cleaned_company and cleaned_company in title:
        score += 28
    if cleaned_company and cleaned_company in body:
        score += 12

    # Individual company-name token matches.
    for token in tokens:
        if token in domain_label:
            score += 12
        if token in title:
            score += 6
        if token in body:
            score += 2

    # Official-site wording.
    if "official" in title or "official" in body:
        score += 10
    if "official website" in title or "official website" in body:
        score += 12

    # Prefer homepage-like URLs.
    try:
        parsed = urlparse(url)
        path = parsed.path.strip("/")

        if path == "":
            score += 10
        elif len(path.split("/")) >= 3:
            score -= 6
    except Exception:
        pass

    # Small Malaysia preference for the current project.
    if domain.endswith(".my"):
        score += 5

    # Penalise directories, profiles, news, recruitment pages, and similar
    # non-official results.
    for keyword in BAD_URL_KEYWORDS:
        if keyword in url_lower or keyword in title:
            score -= 28

    if url_lower.startswith("https://"):
        score += 2

    return {
        "url": url,
        "domain": domain,
        "score": score,
        "title": title,
        "result_type": "organic"
    }


def ddg_search(query):
    """
    Searches DuckDuckGo through the DDGS package.

    DDGS does not require an API key. Because it is an unofficial search
    interface, temporary rate limits and inconsistent results can occur.
    """

    last_error = None

    for attempt in range(1, DDG_SEARCH_RETRIES + 1):
        try:
            with DDGS() as ddgs:
                raw_results = ddgs.text(
                    query,
                    max_results=MAX_SEARCH_RESULTS_PER_QUERY
                )

                results = []

                for item in raw_results:
                    url = item.get("href") or item.get("url") or ""

                    if not url:
                        continue

                    results.append({
                        "title": item.get("title", ""),
                        "href": url,
                        "url": url,
                        "body": item.get("body", ""),
                        "result_type": "organic"
                    })

                return results

        except Exception as exc:
            last_error = exc
            print(
                f"DuckDuckGo attempt {attempt}/{DDG_SEARCH_RETRIES} failed "
                f"for query '{query}': {exc}"
            )

            if attempt < DDG_SEARCH_RETRIES:
                time.sleep(DDG_RETRY_DELAY_SECONDS)

    if last_error:
        print(f"DuckDuckGo search failed completely: {last_error}")

    return []


def get_company_website(company_name, search_cache):
    """
    Finds the most likely official company website using DuckDuckGo.

    Several query variations can be compared, while the selected result is
    cached so later runs remain consistent.
    """

    company_name = safe_text(company_name)

    if not company_name:
        return None, None

    cache_key = company_name.lower()

    # Only reuse results produced by this DuckDuckGo version. This avoids
    # accidentally reusing old DuckDuckGo or earlier DDG cache entries.
    if cache_key in search_cache:
        cached_entry = search_cache[cache_key]
        cached_website = cached_entry.get("website")
        cached_domain = cached_entry.get("domain")
        cached_provider = cached_entry.get("search_provider")

        if (
            cached_provider == "DuckDuckGo"
            and cached_domain
            and not is_bad_domain(cached_domain)
        ):
            print(f"Using cached DuckDuckGo result: {cached_domain}")
            return cached_website, cached_domain

    query_options = [
        f'"{company_name}" official website {DDG_QUERY_SUFFIX}',
        f'"{company_name}" {DDG_QUERY_SUFFIX}',
        f'{company_name} company website {DDG_QUERY_SUFFIX}'
    ]

    queries = query_options[:max(1, MAX_DDG_QUERIES_PER_COMPANY)]
    candidates = {}

    for query in queries:
        print(f"Searching DuckDuckGo: {query}")
        results = ddg_search(query)

        for result in results:
            scored = score_search_result(company_name, result)

            if not scored:
                continue

            domain = scored["domain"]

            if domain not in candidates or scored["score"] > candidates[domain]["score"]:
                candidates[domain] = scored

        time.sleep(0.35)

    if not candidates:
        print(f"DuckDuckGo returned no acceptable website for: {company_name}")
        return None, None

    ranked = sorted(
        candidates.values(),
        key=lambda item: item["score"],
        reverse=True
    )

    best = ranked[0]

    if best["score"] < MIN_SEARCH_SCORE:
        print(
            f"Low-confidence DuckDuckGo result rejected for {company_name}: "
            f"{best['domain']} (score {best['score']})"
        )
        return None, None

    website = build_homepage_url(best["url"])
    domain = best["domain"]

    if not website:
        website = f"https://{domain}"

    search_cache[cache_key] = {
        "website": website,
        "domain": domain,
        "score": best["score"],
        "search_provider": "DuckDuckGo",
        "result_type": best.get("result_type", "organic"),
        "queries": queries
    }

    save_json_cache(CACHE_FILE, search_cache)

    print(
        f"Selected website: {website} | domain: {domain} | "
        f"score: {best['score']}"
    )

    return website, domain

def guess_domain(company_name):
    joined_name = company_joined_name(company_name)

    if not joined_name:
        return None

    candidate_domains = [
        joined_name + ".com",
        joined_name + ".com.my",
        joined_name + ".my",
        joined_name + ".net",
        joined_name + ".org"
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


# =========================
# MX LOOKUP LAYER
# =========================

def get_mx_info(domain):
    if not domain:
        return []

    try:
        answers = resolver.resolve(domain, "MX")

        mx_records = []

        for answer in sorted(answers, key=lambda x: x.preference):
            mx = answer.exchange.to_text().lower().rstrip(".")

            if mx:
                mx_records.append(mx)

        return mx_records

    except Exception as e:
        print(f"MX lookup failed for {domain}: {e}")
        return []


def detect_from_patterns(mx_records, pattern_dict):
    detected = []

    for provider_name, patterns in pattern_dict.items():
        for mx in mx_records:
            mx = str(mx).lower().rstrip(".")

            if any(pattern in mx for pattern in patterns):
                detected.append(provider_name)

    return sorted(set(detected))


def mx_matches_provider_root(mx, provider_roots):
    if not mx:
        return False

    mx = str(mx).lower().rstrip(".")
    mx_root = normalize_domain(mx)

    if mx_root in provider_roots:
        return True

    for root in provider_roots:
        if mx == root or mx.endswith("." + root):
            return True

    return False


def is_microsoft_mx(mx):
    microsoft_roots = {
        "outlook.com",
        "microsoft.com"
    }

    return (
        mx_matches_provider_root(mx, microsoft_roots)
        or any(pattern in str(mx).lower() for pattern in MICROSOFT_PATTERNS)
    )


def is_google_mx(mx):
    google_roots = {
        "google.com",
        "googlemail.com"
    }

    return (
        mx_matches_provider_root(mx, google_roots)
        or any(pattern in str(mx).lower() for pattern in GOOGLE_PATTERNS)
    )


def is_public_mx(mx):
    public_roots = {
        "yahoo.com",
        "yahoodns.net",
        "icloud.com",
        "aol.com",
        "protonmail.com",
        "protonmail.ch"
    }

    return (
        mx_matches_provider_root(mx, public_roots)
        or any(pattern in str(mx).lower() for pattern in PUBLIC_MX_PATTERNS)
    )


def mx_is_under_company_domain(mx, domain):
    if not mx or not domain:
        return False

    mx = str(mx).lower().rstrip(".")
    domain_root = normalize_domain(domain)
    mx_root = normalize_domain(mx)

    if not domain_root or not mx_root:
        return False

    return (
        mx == domain_root
        or mx.endswith("." + domain_root)
        or mx_root == domain_root
    )


def is_self_hosted(mx_records, domain):
    """
    Self Hosted = 1 when the MX hostname belongs to the company domain.

    Example:
    MX Records: majujaya.biz
    Company Domain: majujaya.biz
    Self Hosted: 1

    The real infrastructure provider behind the IP is shown separately
    in Hosting Provider.
    """

    if not domain or not mx_records:
        return 0

    for mx in mx_records:
        mx = str(mx).lower().rstrip(".")

        if is_microsoft_mx(mx) or is_google_mx(mx) or is_public_mx(mx):
            continue

        gateway_matches = detect_from_patterns([mx], GATEWAY_PATTERNS)
        if gateway_matches:
            continue

        known_other_matches = detect_from_patterns([mx], OTHER_PROVIDER_PATTERNS)
        if known_other_matches:
            continue

        if mx_is_under_company_domain(mx, domain):
            return 1

    return 0


def detect_other_provider(mx_records, domain):
    """
    Others column:
    - excludes Microsoft, Google, and Public providers
    - includes Gateway provider names
    - includes known third-party provider names
    - includes raw MX hostname for self-hosted
    - includes root MX domain for unknown third-party providers
    """

    detected = []

    if not mx_records:
        return ""

    for mx in mx_records:
        mx = str(mx).lower().rstrip(".")
        mx_root = normalize_domain(mx)

        if not mx_root:
            continue

        if is_microsoft_mx(mx) or is_google_mx(mx) or is_public_mx(mx):
            continue

        gateway_matches = detect_from_patterns([mx], GATEWAY_PATTERNS)
        if gateway_matches:
            detected.extend(gateway_matches)

        other_matches = detect_from_patterns([mx], OTHER_PROVIDER_PATTERNS)
        if other_matches:
            detected.extend(other_matches)

        if gateway_matches or other_matches:
            continue

        if mx_is_under_company_domain(mx, domain):
            detected.append(mx)
        else:
            detected.append(mx_root)

    return ", ".join(sorted(set(detected)))


# =========================
# MX IP + HOSTING PROVIDER LAYER
# =========================

def resolve_mx_ips(mx_records):
    ips = []

    for mx in mx_records:
        mx = str(mx).lower().rstrip(".")

        if not mx:
            continue

        for record_type in ["A", "AAAA"]:
            try:
                answers = resolver.resolve(mx, record_type)

                for answer in answers:
                    ips.append(answer.to_text())

            except Exception:
                continue

    return sorted(set(ips))


def build_cymru_query(ip_value):
    try:
        ip_obj = ipaddress.ip_address(ip_value)
    except ValueError:
        return None

    if ip_obj.version == 4:
        reversed_ip = ".".join(reversed(str(ip_obj).split(".")))
        return f"{reversed_ip}.origin.asn.cymru.com"

    if ip_obj.version == 6:
        exploded = ip_obj.exploded.replace(":", "")
        reversed_nibbles = ".".join(reversed(exploded))
        return f"{reversed_nibbles}.origin6.asn.cymru.com"

    return None


def read_txt_answer(answer):
    txt_parts = []

    for part in answer.strings:
        if isinstance(part, bytes):
            txt_parts.append(part.decode("utf-8", errors="ignore"))
        else:
            txt_parts.append(str(part))

    return "".join(txt_parts).replace('"', "").strip()


def parse_cymru_origin_record(record):
    """
    Origin record format:
    ASN | Prefix | CC | Registry | Allocated
    """

    if not record:
        return {}

    record = str(record).strip().replace('"', "")
    parts = [part.strip() for part in record.split("|")]

    if len(parts) < 5:
        return {}

    return {
        "asn": parts[0],
        "prefix": parts[1],
        "country": parts[2],
        "registry": parts[3],
        "allocated": parts[4],
        "raw": record
    }


def parse_cymru_asn_name_record(record):
    """
    ASN name record format:
    ASN | CC | Registry | Allocated | AS Name
    """

    if not record:
        return ""

    record = str(record).strip().replace('"', "")
    parts = [part.strip() for part in record.split("|")]

    if len(parts) >= 5:
        return parts[4]

    return ""


def clean_provider_name(provider_name):
    if not provider_name:
        return ""

    name = str(provider_name).strip()
    name = re.sub(r"\s+", " ", name)
    name = re.sub(r",\s*[A-Z]{2}$", "", name).strip()

    upper_name = name.upper()

    if "GOOGLE" in upper_name:
        return "Google LLC"

    if "MICROSOFT" in upper_name or "MSN" in upper_name:
        return "Microsoft Corporation"

    if "AMAZON" in upper_name or "AWS" in upper_name:
        return "Amazon Web Services"

    if "APPLE" in upper_name:
        return "Apple Inc."

    if "PROOFPOINT" in upper_name:
        return "Proofpoint"

    if "MIMECAST" in upper_name:
        return "Mimecast"

    if "ICORE" in upper_name:
        return "iCore Technology Sdn Bhd"

    if "EXABYTES" in upper_name:
        return "Exabytes Network Sdn Bhd"

    return name


def lookup_asn_name(asn, ip_owner_cache):
    if not asn:
        return ""

    asn = str(asn).strip()

    if asn in ASN_PROVIDER_ALIASES:
        return ASN_PROVIDER_ALIASES[asn]

    if "_asn_names" not in ip_owner_cache:
        ip_owner_cache["_asn_names"] = {}

    if asn in ip_owner_cache["_asn_names"]:
        return ip_owner_cache["_asn_names"][asn]

    query_name = f"AS{asn}.asn.cymru.com"

    try:
        answers = resolver.resolve(query_name, "TXT")

        for answer in answers:
            record = read_txt_answer(answer)
            provider_name = parse_cymru_asn_name_record(record)
            provider_name = clean_provider_name(provider_name)

            if provider_name:
                ip_owner_cache["_asn_names"][asn] = provider_name
                save_json_cache(IP_OWNER_CACHE_FILE, ip_owner_cache)
                return provider_name

    except Exception:
        pass

    return ""


def lookup_ip_owner(ip_value, ip_owner_cache):
    if not ip_value:
        return ""

    cached = ip_owner_cache.get(ip_value)

    if isinstance(cached, str) and cached:
        if "|" not in cached:
            return cached

    query_name = build_cymru_query(ip_value)

    if not query_name:
        return ""

    try:
        answers = resolver.resolve(query_name, "TXT")

        for answer in answers:
            record = read_txt_answer(answer)
            origin_info = parse_cymru_origin_record(record)

            asn = origin_info.get("asn", "")

            if not asn:
                continue

            provider_name = lookup_asn_name(asn, ip_owner_cache)

            if provider_name:
                final_provider = f"{provider_name} (AS{asn})"
            else:
                final_provider = f"AS{asn}"

            ip_owner_cache[ip_value] = final_provider
            save_json_cache(IP_OWNER_CACHE_FILE, ip_owner_cache)

            return final_provider

    except Exception:
        return ""

    return ""


def detect_hosting_provider(mx_ips, ip_owner_cache):
    if not ENABLE_HOSTING_PROVIDER_LOOKUP or not mx_ips:
        return ""

    providers = []

    for ip_value in mx_ips:
        owner = lookup_ip_owner(ip_value, ip_owner_cache)

        if owner:
            providers.append(owner)

    return ", ".join(sorted(set(providers)))


# =========================
# MX ANALYSIS
# =========================

def analyze_mx(mx_records, domain, ip_owner_cache):
    result = {
        "MX IPs": "",
        "M365": 0,
        "Google workspace": 0,
        "Public": 0,
        "Gateway": "",
        "Self Hosted": 0,
        "Others": "",
        "Hosting Provider": ""
    }

    if not mx_records:
        return result

    if any(is_microsoft_mx(mx) for mx in mx_records):
        result["M365"] = 1

    if any(is_google_mx(mx) for mx in mx_records):
        result["Google workspace"] = 1

    if domain in PUBLIC_EMAIL_DOMAINS:
        result["Public"] = 1
    elif any(is_public_mx(mx) for mx in mx_records):
        result["Public"] = 1

    gateways = detect_from_patterns(mx_records, GATEWAY_PATTERNS)
    result["Gateway"] = ", ".join(gateways)

    result["Self Hosted"] = is_self_hosted(mx_records, domain)
    result["Others"] = detect_other_provider(mx_records, domain)

    mx_ips = resolve_mx_ips(mx_records)
    result["MX IPs"] = ", ".join(mx_ips)
    result["Hosting Provider"] = detect_hosting_provider(mx_ips, ip_owner_cache)

    return result


# =========================
# DMARC LAYER
# =========================

def check_dmarc(domain):
    if not domain:
        return 0, 0

    try:
        answers = resolver.resolve(f"_dmarc.{domain}", "TXT")

        for answer in answers:
            txt_parts = []

            for part in answer.strings:
                if isinstance(part, bytes):
                    txt_parts.append(part.decode("utf-8", errors="ignore"))
                else:
                    txt_parts.append(str(part))

            record = "".join(txt_parts).lower()
            record = record.replace('"', "").replace(" ", "")

            if "v=dmarc1" in record:
                has_dmarc = 1
                p_none = 1 if re.search(r"(^|;)p=none(;|$)", record) else 0

                return has_dmarc, p_none

        return 0, 0

    except Exception:
        return 0, 0


# =========================
# MAIN ROW PROCESSING
# =========================

def process_company(row, search_cache, ip_owner_cache):
    company_name = safe_text(row.get("Company Name", ""))

    output = {
        "Company Website": "",
        "Company Domain": "",
        "Name Match Score": 0,
        "Name Match Status": "",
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
        "P=None?": 0
    }

    if not company_name:
        return pd.Series(output)

    print(f"Processing: {company_name}")

    website = ""
    domain = ""

    existing_website = safe_text(row.get("Company Website", ""))
    existing_domain = safe_text(row.get("Company Domain", ""))

    if TRUST_EXISTING_WEBSITE_DOMAIN and existing_domain:
        domain = normalize_domain(existing_domain)
        website = existing_website if existing_website else f"https://{domain}"

    elif TRUST_EXISTING_WEBSITE_DOMAIN and existing_website:
        website = existing_website
        domain = normalize_domain(existing_website)

    else:
        website, domain = get_company_website(company_name, search_cache)
        time.sleep(SEARCH_DELAY_SECONDS)

    if not domain:
        domain = guess_domain(company_name)

        if domain:
            website = "https://" + domain

    if not domain:
        print(f"No domain found for: {company_name}")
        return pd.Series(output)

    domain = normalize_domain(domain)

    if not domain:
        return pd.Series(output)

    name_match_score, name_match_status = calculate_name_match(
        company_name, website, domain
    )

    mx_records = get_mx_info(domain)
    mx_analysis = analyze_mx(mx_records, domain, ip_owner_cache)

    dmarc, p_none = check_dmarc(domain)

    output["Company Website"] = website if website else ""
    output["Company Domain"] = domain
    output["Name Match Score"] = name_match_score
    output["Name Match Status"] = name_match_status
    output["MX Records"] = ", ".join(mx_records)
    output["MX IPs"] = mx_analysis["MX IPs"]
    output["M365"] = mx_analysis["M365"]
    output["Google workspace"] = mx_analysis["Google workspace"]
    output["Public"] = mx_analysis["Public"]
    output["Gateway"] = mx_analysis["Gateway"]
    output["Self Hosted"] = mx_analysis["Self Hosted"]
    output["Others"] = mx_analysis["Others"]
    output["Hosting Provider"] = mx_analysis["Hosting Provider"]
    output["DMARC?"] = dmarc
    output["P=None?"] = p_none

    return pd.Series(output)


# =========================
# EXCEL OUTPUT FORMATTING
# =========================

def write_output_excel(df, output_file):
    """
    Writes the final workbook and highlights suspicious company/domain matches.

    Red: low similarity or no domain, requiring manual review.
    Yellow: possible match.
    Green: strong match.
    """

    try:
        import xlsxwriter  # noqa: F401
        from xlsxwriter.utility import xl_col_to_name
    except ImportError as exc:
        raise RuntimeError(
            "The xlsxwriter package is required for highlighting. Install it "
            "with: python -m pip install xlsxwriter"
        ) from exc

    sheet_name = "Results"

    with pd.ExcelWriter(
        output_file,
        engine="xlsxwriter"
    ) as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)

        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        header_format = workbook.add_format({
            "bold": True,
            "font_color": "#FFFFFF",
            "bg_color": "#1F4E78",
            "border": 1,
            "align": "center",
            "valign": "vcenter"
        })

        red_format = workbook.add_format({
            "bg_color": "#FFC7CE",
            "font_color": "#9C0006",
            "border": 1
        })

        yellow_format = workbook.add_format({
            "bg_color": "#FFEB9C",
            "font_color": "#9C6500",
            "border": 1
        })

        green_format = workbook.add_format({
            "bg_color": "#C6EFCE",
            "font_color": "#006100",
            "border": 1
        })

        # Restyle headers written by pandas.
        for column_number, column_name in enumerate(df.columns):
            worksheet.write(0, column_number, column_name, header_format)

        worksheet.freeze_panes(1, 0)
        worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)
        worksheet.set_row(0, 24)

        # Sensible widths for the generated report.
        width_map = {
            "Company Name": 34,
            "Company Website": 38,
            "Company Domain": 28,
            "Name Match Score": 17,
            "Name Match Status": 18,
            "MX Records": 52,
            "MX IPs": 30,
            "Gateway": 24,
            "Others": 30,
            "Hosting Provider": 38
        }

        for column_number, column_name in enumerate(df.columns):
            worksheet.set_column(
                column_number,
                column_number,
                width_map.get(column_name, 15)
            )

        if len(df) == 0:
            return

        status_column = df.columns.get_loc("Name Match Status")
        status_letter = xl_col_to_name(status_column)

        highlight_columns = [
            df.columns.get_loc("Company Name"),
            df.columns.get_loc("Company Website"),
            df.columns.get_loc("Company Domain"),
            df.columns.get_loc("Name Match Score"),
            df.columns.get_loc("Name Match Status")
        ]

        first_excel_row = 2
        last_zero_based_row = len(df)

        for column_number in highlight_columns:
            # The row number in the formula is relative, while the status
            # column is fixed. This applies the correct status to every row.
            worksheet.conditional_format(
                1, column_number, last_zero_based_row, column_number,
                {
                    "type": "formula",
                    "criteria": f'=${status_letter}{first_excel_row}="Review"',
                    "format": red_format
                }
            )

            worksheet.conditional_format(
                1, column_number, last_zero_based_row, column_number,
                {
                    "type": "formula",
                    "criteria": f'=${status_letter}{first_excel_row}="No Domain"',
                    "format": red_format
                }
            )

            worksheet.conditional_format(
                1, column_number, last_zero_based_row, column_number,
                {
                    "type": "formula",
                    "criteria": f'=${status_letter}{first_excel_row}="Possible Match"',
                    "format": yellow_format
                }
            )

            worksheet.conditional_format(
                1, column_number, last_zero_based_row, column_number,
                {
                    "type": "formula",
                    "criteria": f'=${status_letter}{first_excel_row}="Strong Match"',
                    "format": green_format
                }
            )


# =========================
# MAIN PROGRAM
# =========================

def main():
    print("MAIN FUNCTION STARTED")
    print("Search provider: DuckDuckGo via DDGS")
    print("Checking input file:", INPUT_FILE)
    print("File exists:", os.path.exists(INPUT_FILE))

    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    search_cache = load_json_cache(CACHE_FILE)
    ip_owner_cache = load_json_cache(IP_OWNER_CACHE_FILE)

    df = pd.read_excel(INPUT_FILE)
    df.columns = df.columns.str.strip()

    print("Excel loaded successfully")
    print("Columns found:", df.columns.tolist())

    if "Company Name" not in df.columns:
        raise ValueError("Excel file must contain a column named 'Company Name'.")

    for col in OUTPUT_COLUMNS:
        if col not in df.columns:
            df[col] = ""

    df[OUTPUT_COLUMNS] = df.apply(
        lambda row: process_company(row, search_cache, ip_owner_cache),
        axis=1
    )

    final_columns = ["Company Name"] + OUTPUT_COLUMNS

    other_columns = [
        col for col in df.columns
        if col not in final_columns
    ]

    df = df[final_columns + other_columns]

    write_output_excel(df, OUTPUT_FILE)

    print("DONE")
    print(f"Output saved to: {OUTPUT_FILE}")
    print(f"DuckDuckGo search cache saved to: {CACHE_FILE}")
    print(f"IP owner cache saved to: {IP_OWNER_CACHE_FILE}")


if __name__ == "__main__":
    main()