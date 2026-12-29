"""Zero-popup live online search and factual verification engine for Budie.

Fetches concise authoritative facts from live web search endpoints (Bing RSS,
DuckDuckGo HTML/Instant Answer, Wikipedia MediaWiki Action API) over HTTPS using
``httpx`` — zero browser launches, zero OS popups, zero API keys required.

Used by:
- ``ScreenSolverWorker``: Grounds every quiz/exam question in live online search
  before inference AND runs a post-answer conflict check so outdated training
  cutoffs or OCR option confusion never silently select the wrong choice.
- ``LLMWorker``: Enriches manual questions and live calls with current factual
  context whenever local knowledge-base docs do not already cover the query.
"""

from __future__ import annotations

import difflib
import html
import logging
import os
import re
import threading
import time
import urllib.parse
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import httpx

logger = logging.getLogger("budie.web_verifier")

_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

_STOPWORDS = frozenset({
    "the", "is", "are", "was", "were", "be", "been", "being", "am", "a", "an",
    "and", "or", "but", "if", "of", "in", "on", "at", "to", "for", "from", "by",
    "with", "as", "into", "onto", "upon", "about", "above", "below", "under",
    "over", "what", "which", "who", "whom", "whose", "when", "where", "why",
    "how", "does", "do", "did", "have", "has", "had", "can", "could", "will",
    "would", "shall", "should", "may", "might", "must", "that", "this", "these",
    "those", "they", "them", "their", "there", "here", "such", "some", "each",
    "every", "any", "all", "many", "much", "more", "most", "other", "than",
    "then", "only", "following", "statement", "statements", "correct",
    "option", "options", "select", "choose", "best", "describes", "according",
    "regarded", "considered", "refers", "refer", "called", "known", "true",
    "false", "yes", "no", "india",
})

_NUM_WORD_ALIASES: Dict[str, str] = {
    "zero": "0",
    "one": "1",
    "two": "2",
    "three": "3",
    "four": "4",
    "five": "5",
    "six": "6",
    "seven": "7",
    "eight": "8",
    "nine": "9",
    "ten": "10",
    "eleven": "11",
    "twelve": "12",
}

_NEGATIVE_Q_RE = re.compile(
    r"\b(?:not|never|except|incorrect|false|neither|least|cannot|can't|isn't|aren't|doesn't|don't)\b",
    re.IGNORECASE,
)

# Thread-safe in-memory TTL cache (speeds up 4s quiz polling & follow-ups to ~0ms)
_SEARCH_CACHE_LOCK = threading.Lock()
_SEARCH_CACHE: Dict[str, Tuple[float, List["WebSearchHit"]]] = {}
_CACHE_TTL_SECONDS = 600.0
_CACHE_MAX_ENTRIES = 256


@dataclass
class WebSearchHit:
    """Single normalized online search result."""

    title: str
    snippet: str
    url: str = ""
    source: str = "web"

    def combined_text(self) -> str:
        return f"{self.title} {self.snippet}".strip()


@dataclass
class VerificationResult:
    """Result of cross-checking MCQ options against live online evidence."""

    query: str
    hits: List[WebSearchHit] = field(default_factory=list)
    evidence_block: str = ""
    scores: Dict[str, float] = field(default_factory=dict)
    recommended_option: str = ""
    confidence_gap: float = 0.0
    top_score: float = 0.0
    is_negative_question: bool = False


def clean_search_query(question: str) -> str:
    """Normalize a noisy OCR or speech question into a sharp web search query."""
    q = (question or "").replace("\uff1f", "?").replace("“", '"').replace("”", '"').replace("’", "'").replace("‘", "'")
    q = re.sub(r"^(?:(?:\d+[\.\)\:\-]\s*)?(?:q(?:uestion)?|test\s*q)\s*[:\.\-]?\s*)+", "", q, flags=re.IGNORECASE)
    q = re.sub(r"\b_{2,}\b", " ", q)
    q = re.sub(r"\s+", " ", q).strip()
    if len(q) > 220:
        q = q[:220].rsplit(" ", 1)[0].strip()
    return q


def _tokenize(text: str, min_len: int = 2) -> List[str]:
    cleaned = (text or "").lower().replace("'", "").replace("’", "")
    raw_tokens = re.findall(r"[a-z0-9]+", cleaned)
    out: List[str] = []
    for tok in raw_tokens:
        if len(tok) < min_len and not tok.isdigit():
            continue
        out.append(_NUM_WORD_ALIASES.get(tok, tok))
    return out


def _clean_html_text(raw: str) -> str:
    if not raw:
        return ""
    txt = re.sub(r"<[^>]+>", " ", raw)
    txt = html.unescape(txt)
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt


# ---------------------------------------------------------------------------
# Individual zero-key HTTPS search backends (all fail-safe, zero popups)
# ---------------------------------------------------------------------------

def _search_bing_rss(query: str, timeout_s: float = 3.0) -> List[WebSearchHit]:
    url = "https://www.bing.com/search"
    params = {"q": query, "format": "rss", "setlang": "en"}
    headers = {"User-Agent": _USER_AGENT, "Accept-Language": "en-US,en;q=0.9"}
    with httpx.Client(timeout=httpx.Timeout(timeout_s, connect=min(2.0, timeout_s)), follow_redirects=True) as client:
        resp = client.get(url, params=params, headers=headers)
        if resp.status_code != 200 or "<item" not in resp.text:
            return []
        root = ET.fromstring(resp.text)
        hits: List[WebSearchHit] = []
        for item in root.findall(".//item")[:6]:
            title = _clean_html_text(item.findtext("title") or "")
            desc = _clean_html_text(item.findtext("description") or "")
            link = (item.findtext("link") or "").strip()
            if title or desc:
                hits.append(WebSearchHit(title=title, snippet=desc, url=link, source="bing"))
        return hits


def _search_duckduckgo_html(query: str, timeout_s: float = 3.2) -> List[WebSearchHit]:
    headers = {
        "User-Agent": _USER_AGENT,
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://html.duckduckgo.com/",
    }
    hits: List[WebSearchHit] = []
    with httpx.Client(timeout=httpx.Timeout(timeout_s, connect=min(2.0, timeout_s)), follow_redirects=True) as client:
        resp = client.post(
            "https://html.duckduckgo.com/html/",
            data={"q": query, "kl": "wt-wt"},
            headers=headers,
        )
        if resp.status_code == 200 and "result__a" in resp.text:
            titles = re.findall(
                r'<a[^>]*class="result__a"[^>]*href="([^"]*)"[^>]*>(.*?)</a>',
                resp.text,
                flags=re.IGNORECASE | re.DOTALL,
            )
            snippets = re.findall(
                r'class="result__snippet"[^>]*>(.*?)</(?:a|div|span)>',
                resp.text,
                flags=re.IGNORECASE | re.DOTALL,
            )
            for idx, (href, raw_title) in enumerate(titles[:6]):
                title = _clean_html_text(raw_title)
                snip = _clean_html_text(snippets[idx]) if idx < len(snippets) else ""
                if title or snip:
                    hits.append(WebSearchHit(title=title, snippet=snip, url=html.unescape(href), source="ddg"))
        if hits:
            return hits

        # Instant Answer fallback
        ia_resp = client.get(
            "https://api.duckduckgo.com/",
            params={"q": query, "format": "json", "no_html": "1", "skip_disambig": "1"},
            headers={"User-Agent": _USER_AGENT},
        )
        if ia_resp.status_code == 200:
            data = ia_resp.json()
            abstract = (data.get("AbstractText") or "").strip()
            heading = (data.get("Heading") or query).strip()
            if abstract:
                hits.append(
                    WebSearchHit(
                        title=heading,
                        snippet=abstract[:500],
                        url=(data.get("AbstractURL") or "").strip(),
                        source="ddg-ia",
                    )
                )
            for topic in (data.get("RelatedTopics") or [])[:4]:
                if isinstance(topic, dict) and topic.get("Text"):
                    hits.append(
                        WebSearchHit(
                            title=heading,
                            snippet=str(topic["Text"])[:350],
                            url=str(topic.get("FirstURL") or ""),
                            source="ddg-ia",
                        )
                    )
    return hits


def _search_wikipedia(query: str, timeout_s: float = 3.0) -> List[WebSearchHit]:
    # Strip question fluff so MediaWiki search hits core nouns cleanly
    sr_q = re.sub(
        r"\b(?:which of the following|what does|what is|who was|when did|according to|in which|into how many)\b",
        " ",
        query,
        flags=re.IGNORECASE,
    )
    sr_q = re.sub(r"[?\"']", " ", sr_q)
    sr_q = re.sub(r"\s+", " ", sr_q).strip() or query

    headers = {"User-Agent": "BudieCopilot/1.0 (https://github.com/budie-ai/budie)"}
    hits: List[WebSearchHit] = []
    with httpx.Client(timeout=httpx.Timeout(timeout_s, connect=min(1.8, timeout_s)), follow_redirects=True) as client:
        resp = client.get(
            "https://en.wikipedia.org/w/api.php",
            params={
                "action": "query",
                "list": "search",
                "srsearch": sr_q[:160],
                "srlimit": 4,
                "format": "json",
            },
            headers=headers,
        )
        if resp.status_code != 200:
            return []
        search_items = ((resp.json().get("query") or {}).get("search") or [])
        for it in search_items[:4]:
            title = str(it.get("title") or "").strip()
            snip = _clean_html_text(str(it.get("snippet") or ""))
            page_url = f"https://en.wikipedia.org/wiki/{urllib.parse.quote(title.replace(' ', '_'))}" if title else ""
            if title or snip:
                hits.append(WebSearchHit(title=title, snippet=snip, url=page_url, source="wikipedia"))

        # Fetch concise lead extract for top matching Wikipedia page
        if search_items:
            top_title = str(search_items[0].get("title") or "").strip()
            if top_title:
                ext_resp = client.get(
                    "https://en.wikipedia.org/w/api.php",
                    params={
                        "action": "query",
                        "prop": "extracts",
                        "exintro": 1,
                        "explaintext": 1,
                        "exchars": 750,
                        "titles": top_title,
                        "format": "json",
                    },
                    headers=headers,
                )
                if ext_resp.status_code == 200:
                    pages = ((ext_resp.json().get("query") or {}).get("pages") or {})
                    for pg in pages.values():
                        ext_txt = re.sub(r"\s+", " ", str(pg.get("extract") or "")).strip()
                        if ext_txt:
                            hits.insert(
                                0,
                                WebSearchHit(
                                    title=f"{top_title} (Wikipedia Overview)",
                                    snippet=ext_txt[:700],
                                    url=f"https://en.wikipedia.org/wiki/{urllib.parse.quote(top_title.replace(' ', '_'))}",
                                    source="wikipedia",
                                ),
                            )
                            break
    return hits


def search_web_hits(
    query: str,
    timeout_s: float = 3.8,
    max_results: int = 6,
    use_cache: bool = True,
) -> List[WebSearchHit]:
    """Query live online search engines in parallel and return deduplicated hits."""
    clean_q = clean_search_query(query)
    if not clean_q or len(clean_q) < 4:
        return []

    cache_key = clean_q.lower()
    now = time.monotonic()
    if use_cache:
        with _SEARCH_CACHE_LOCK:
            cached = _SEARCH_CACHE.get(cache_key)
            if cached and (now - cached[0]) <= _CACHE_TTL_SECONDS:
                return list(cached[1])[:max_results]

    backends: Sequence[Callable[[str, float], List[WebSearchHit]]] = (
        _search_bing_rss,
        _search_duckduckgo_html,
        _search_wikipedia,
    )
    collected: List[WebSearchHit] = []
    pool = ThreadPoolExecutor(max_workers=len(backends), thread_name_prefix="budie-web")
    try:
        futures = [pool.submit(fn, clean_q, max(1.5, timeout_s - 0.3)) for fn in backends]
        try:
            for fut in as_completed(futures, timeout=timeout_s):
                try:
                    res = fut.result()
                    if res:
                        collected.extend(res)
                except Exception as exc:
                    logger.debug("Online search backend error: %s", exc)
        except TimeoutError:
            pass
    finally:
        pool.shutdown(wait=False, cancel_futures=True)

    # Prioritize live web search (Bing/DDG) before Wikipedia overview, deduplicated cleanly
    priority = {"bing": 0, "ddg": 1, "ddg-ia": 2, "wikipedia": 3}
    collected.sort(key=lambda h: priority.get(h.source, 9))

    deduped: List[WebSearchHit] = []
    seen_keys: set[str] = set()
    for hit in collected:
        k = re.sub(r"\W+", " ", f"{hit.title} {hit.snippet[:90]}").lower().strip()
        if not k or k in seen_keys:
            continue
        seen_keys.add(k)
        deduped.append(hit)
        if len(deduped) >= max_results:
            break

    if use_cache and deduped:
        with _SEARCH_CACHE_LOCK:
            if len(_SEARCH_CACHE) >= _CACHE_MAX_ENTRIES:
                oldest = min(_SEARCH_CACHE.keys(), key=lambda k: _SEARCH_CACHE[k][0])
                _SEARCH_CACHE.pop(oldest, None)
            _SEARCH_CACHE[cache_key] = (now, deduped)

    return deduped


def format_online_evidence(hits: Sequence[WebSearchHit], max_chars: int = 2400) -> str:
    """Format online search hits into a compact prompt context block."""
    if not hits:
        return ""
    lines: List[str] = []
    used = 0
    for idx, hit in enumerate(hits, start=1):
        title = (hit.title or "Web Result").strip()
        snip = (hit.snippet or "").strip()
        src = (hit.source or "web").upper()
        entry = f"{idx}. [{src}] {title}: {snip}" if snip else f"{idx}. [{src}] {title}"
        if used + len(entry) + 1 > max_chars and lines:
            break
        lines.append(entry[: max(120, max_chars - used)])
        used += len(lines[-1]) + 1
    return "\n".join(lines)


def _extract_option_pairs(options: Sequence[str]) -> List[Tuple[str, str, str]]:
    """Return list of (full_option_line, letter, option_body)."""
    parsed: List[Tuple[str, str, str]] = []
    for idx, opt in enumerate(options):
        raw = (opt or "").strip()
        if not raw:
            continue
        m = re.match(r"^\s*(?:Option\s+)?([A-Z0-9]+)\s*:\s*(.+)$", raw, re.IGNORECASE)
        if m:
            let = m.group(1).upper()
            body = m.group(2).strip()
            parsed.append((f"Option {let}: {body}", let, body))
        else:
            let = chr(ord("A") + idx)
            parsed.append((f"Option {let}: {raw}", let, raw))
    return parsed


def score_options_against_hits(
    question: str,
    options: Sequence[str],
    hits: Sequence[WebSearchHit],
) -> Dict[str, float]:
    """Score each MCQ option against retrieved live online evidence hits."""
    pairs = _extract_option_pairs(options)
    if not pairs or not hits:
        return {}

    q_norm = re.sub(r"\W+", " ", (question or "").lower()).strip()
    q_tokens = {t for t in _tokenize(question) if t not in _STOPWORDS}

    # Count token frequency across all options so distinguishing tokens (e.g. 'Ramayana' vs 'Thirukkural')
    # receive far higher weight than shared option boilerplate (e.g. 'Russian translation').
    opt_token_sets: List[set[str]] = []
    token_df: Dict[str, int] = {}
    for _, _, body in pairs:
        toks = {t for t in _tokenize(body) if t not in _STOPWORDS and t not in q_tokens}
        if not toks:
            toks = {t for t in _tokenize(body) if t not in _STOPWORDS}
        opt_token_sets.append(toks)
        for t in toks:
            token_df[t] = token_df.get(t, 0) + 1

    scores: Dict[str, float] = {full: 0.0 for full, _, _ in pairs}
    n_opts = len(pairs)

    for hit in hits:
        hit_text = hit.combined_text()
        if not hit_text:
            continue
        hit_low = hit_text.lower()
        hit_tokens = set(_tokenize(hit_text))

        # Measure how relevant this hit actually is to the asked question
        q_overlap = len(q_tokens & hit_tokens)
        hit_rel = 0.35 + min(1.8, (q_overlap / max(1, len(q_tokens))) * 2.2)
        if hit_rel < 0.45 and q_tokens:
            continue

        # Precompute positions of question tokens in hit for proximity boosts
        q_positions = [
            m.start()
            for qt in list(q_tokens)[:6]
            if len(qt) >= 4
            for m in re.finditer(rf"\b{re.escape(qt)}\b", hit_low)
        ]

        for (full, _let, body), opt_toks in zip(pairs, opt_token_sets):
            body_clean = re.sub(r"[\"'“”‘’]+", "", body).strip().lower()
            if not body_clean or body_clean in q_norm:
                continue

            opt_score = 0.0
            # 1. Strong exact option body match inside relevant snippet/title
            if len(body_clean) >= 4 and re.search(rf"\b{re.escape(body_clean)}\b", hit_low):
                opt_score += 10.0 * hit_rel

            # 2. Distinguishing token matches (tokens unique to 1 option get full weight)
            matched_distinct = 0
            for tok in opt_toks:
                if tok in hit_tokens:
                    df = token_df.get(tok, 1)
                    if n_opts >= 2 and df >= n_opts:
                        continue  # Ignore tokens shared across EVERY option
                    uniqueness = 1.0 if df == 1 else (0.45 / df)
                    matched_distinct += 1
                    tok_weight = 4.2 * uniqueness * hit_rel
                    # Extra proximity boost if unique entity/value appears close to question keywords
                    if q_positions:
                        for om in re.finditer(rf"\b{re.escape(tok)}\b", hit_low):
                            if any(abs(om.start() - qp) <= 140 for qp in q_positions):
                                tok_weight += 2.2 * uniqueness * hit_rel
                                break
                    opt_score += tok_weight

            # Reward matching multiple distinguishing words from multi-word option (or shorter direct options)
            if len(opt_toks) > 0 and matched_distinct > 0:
                coverage = matched_distinct / max(1, len([t for t in opt_toks if token_df.get(t, 1) < n_opts]))
                opt_score += 3.0 * coverage * hit_rel

            scores[full] += opt_score

    return scores


def verify_question_and_options_online(
    question: str,
    options: Optional[Sequence[str]] = None,
    timeout_s: float = 3.8,
    search_fn: Optional[Callable[[str, float], List[WebSearchHit]]] = None,
) -> VerificationResult:
    """Search online for `question` and score candidate MCQ `options` against live evidence."""
    clean_q = clean_search_query(question)
    is_neg = bool(_NEGATIVE_Q_RE.search(clean_q))
    if not clean_q:
        return VerificationResult(query="", is_negative_question=is_neg)

    fn = search_fn or (lambda q, t: search_web_hits(q, timeout_s=t, max_results=6))
    hits = fn(clean_q, timeout_s)

    # If the stem is generic (e.g. "Which of the following is true?") or yielded few hits,
    # also run a targeted secondary search combining stem nouns + distinguishing option entities.
    if options and (len(hits) < 2 or len([t for t in _tokenize(clean_q) if t not in _STOPWORDS]) <= 3):
        opt_terms: List[str] = []
        for _, _, body in _extract_option_pairs(options[:4]):
            words = [w for w in re.findall(r"[A-Za-z0-9]{3,}", body) if w.lower() not in _STOPWORDS]
            if words:
                opt_terms.append(" ".join(words[:3]))
        if opt_terms:
            combo_q = f"{clean_q} {' '.join(opt_terms[:3])}".strip()
            more_hits = fn(combo_q, min(2.8, timeout_s))
            seen = {h.combined_text().lower()[:100] for h in hits}
            for mh in more_hits:
                if mh.combined_text().lower()[:100] not in seen:
                    hits.append(mh)
                    seen.add(mh.combined_text().lower()[:100])

    evidence = format_online_evidence(hits)
    scores: Dict[str, float] = {}
    rec_opt = ""
    top_score = 0.0
    gap = 0.0

    if options and hits:
        scores = score_options_against_hits(clean_q, options, hits)
        if scores:
            ranked = sorted(scores.items(), key=lambda kv: kv[1], reverse=True)
            top_opt, top_score = ranked[0]
            runner_up = ranked[1][1] if len(ranked) > 1 else 0.0
            gap = top_score - runner_up
            # Only auto-recommend directly on non-negative questions with strong clear margin
            if not is_neg and top_score >= 5.5 and gap >= 2.2:
                rec_opt = top_opt

    return VerificationResult(
        query=clean_q,
        hits=hits,
        evidence_block=evidence,
        scores=scores,
        recommended_option=rec_opt,
        confidence_gap=gap,
        top_score=top_score,
        is_negative_question=is_neg,
    )


def should_search_online_for_query(question: str, has_strong_local_kb: bool = False) -> bool:
    """Return True when a live-call/manual question benefits from live web verification."""
    q = (question or "").strip().lower()
    if len(q) < 6:
        return False
    if has_strong_local_kb:
        return False
    # Skip purely personal behavioral / career prompts where the candidate's own resume applies
    personal_re = re.compile(
        r"\b(?:tell me about yourself|walk me through your resume|your (?:greatest )?(?:strength|weakness)|"
        r"describe a time you|tell me about a time when|why do you want to work|where do you see yourself)\b",
        re.IGNORECASE,
    )
    if personal_re.search(q) and not re.search(r"\b(?:20\d\d|which|kural|who|capital|invented|formula)\b", q):
        return False
    return True
