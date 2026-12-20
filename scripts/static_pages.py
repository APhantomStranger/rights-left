#!/usr/bin/env python3
"""
static_pages.py — plain-HTML pages that search engines and link previews can read.

The main site (index.html) builds itself in the browser, so Google and the
Facebook/X/Bluesky preview fetchers mostly see one page with one title. This
module writes, next to index.html:

    week/<YYYY-MM-DD>/index.html     one readable page per week of the Record
    crimes/<name>-<id>/index.html    one readable page per MAGA Crime Tracker case
    sitemap.xml                      every page, for Google Search Console
    feed.xml                         RSS feed of the most recent weeks
    robots.txt                       points crawlers at the sitemap

Each page has its own title, description and preview tags, the entries as
plain text with source links, and a button into the interactive site.

Called by build_site.py on every build (Ingest and Rebuild workflows), so the
pages always match the workbooks. Generated folders are wiped and rewritten
each time; the hand-made crimes/index.html share page is left alone.
"""

import datetime as dt
import html
import os
import re
import shutil

PAGES_VERSION = "1.0"
SITE = "https://rightsleft.org"
FEED_WEEKS = 20

CASE_DIR_RE = re.compile(r"-i-\d+$")

ANALYTICS = ("<!-- Cloudflare Web Analytics --><script type='module' "
             "src='https://static.cloudflareinsights.com/beacon.min.js' "
             "data-cf-beacon='{\"token\": \"e3c4c07265df4890ad031eae80de8e4b\"}'></script>"
             "<!-- End Cloudflare Web Analytics -->")

CSS = """
:root{--ink:#0A0A0B;--panel:#121216;--panel2:#17171c;--paper:#F6F6F4;--paper-dim:#B6B7BD;
 --paper-faint:#77787F;--line:rgba(246,246,244,.13);--line-strong:rgba(246,246,244,.28);
 --blue:#3B6FF6;--blue-bright:#7CA6FF;--red:#E53935}
*{box-sizing:border-box}html,body{margin:0;padding:0}
body{background:var(--ink);color:var(--paper-dim);font-family:"IBM Plex Sans",system-ui,sans-serif;
 font-size:16px;line-height:1.6}
a{color:var(--blue-bright)}
.wrap{max-width:860px;margin:0 auto;padding:0 22px}
header.top{border-bottom:1px solid var(--line);padding:16px 0}
header.top .wrap{display:flex;align-items:center;justify-content:space-between;gap:16px;flex-wrap:wrap}
.brand{font-family:"Archivo",sans-serif;font-weight:800;font-size:20px;letter-spacing:.02em;
 text-decoration:none;color:var(--paper)}
.brand b{background:var(--blue);color:#fff;padding:1px 8px;margin-left:4px}
nav.links a{font-family:"IBM Plex Mono",monospace;font-size:11px;letter-spacing:.14em;
 text-transform:uppercase;color:var(--paper-dim);margin-left:16px;text-decoration:none}
nav.links a:hover{color:var(--paper)}
.eyebrow{font-family:"IBM Plex Mono",monospace;font-size:11px;letter-spacing:.18em;
 text-transform:uppercase;color:var(--blue-bright);margin:36px 0 10px}
h1{font-family:"Archivo",sans-serif;font-weight:800;color:var(--paper);font-size:clamp(30px,5vw,46px);
 line-height:1.08;margin:0 0 12px}
h1 .red{color:var(--red)}
.lead{font-size:17px;color:var(--paper-dim);margin:0 0 22px}
.cta{display:inline-block;font-family:"IBM Plex Mono",monospace;font-size:12px;letter-spacing:.1em;
 text-transform:uppercase;color:#fff;background:var(--blue);padding:10px 16px;border-radius:3px;
 text-decoration:none;margin:4px 0 30px}
.cta:hover{background:#2f5ee0}
.entry,.box{background:var(--panel);border:1px solid var(--line);border-radius:6px;padding:18px 20px;margin:0 0 14px}
.meta{font-family:"IBM Plex Mono",monospace;font-size:11px;letter-spacing:.1em;text-transform:uppercase;
 color:var(--paper-faint);margin-bottom:8px}
.meta .cat{color:var(--blue-bright)}
.entry h2,.box h2{font-family:"Archivo",sans-serif;font-size:19px;line-height:1.3;color:var(--paper);margin:0 0 8px}
.entry p{margin:0 0 8px}
.src{font-size:14px;color:var(--paper-faint)}
dl{display:grid;grid-template-columns:150px 1fr;gap:6px 14px;margin:0}
dt{font-family:"IBM Plex Mono",monospace;font-size:11px;letter-spacing:.1em;text-transform:uppercase;
 color:var(--paper-faint);padding-top:3px}
dd{margin:0;color:var(--paper)}
@media(max-width:560px){dl{grid-template-columns:1fr}dt{padding-top:8px}}
ul.hist{list-style:none;padding:0;margin:0}
ul.hist li{border-left:2px solid var(--line-strong);padding:2px 0 10px 14px}
ul.hist .d{font-family:"IBM Plex Mono",monospace;font-size:12px;color:var(--blue-bright);display:block}
.pager{display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap;margin:26px 0;
 font-family:"IBM Plex Mono",monospace;font-size:12px}
footer{border-top:1px solid var(--line);margin-top:40px;padding:22px 0 40px;font-size:13px;color:var(--paper-faint)}
"""


# ---------------------------------------------------------------- helpers

def esc(s):
    return html.escape(str(s or ""), quote=True)


def parse_week(label):
    try:
        return dt.datetime.strptime(str(label).strip(), "%b %d, %Y").date()
    except ValueError:
        return None


def week_slug(label):
    d = parse_week(label)
    return d.isoformat() if d else ""


def week_range(label):
    """'Dec 14, 2026' -> 'Dec 14 – Dec 20, 2026' (or across years)."""
    d = parse_week(label)
    if not d:
        return str(label)
    e = d + dt.timedelta(days=6)
    if d.year != e.year:
        return f"{d:%b} {d.day}, {d.year} – {e:%b} {e.day}, {e.year}"
    return f"{d:%b} {d.day} – {e:%b} {e.day}, {e.year}"


def slugify(s):
    s = re.sub(r"[^a-z0-9]+", "-", str(s or "").lower()).strip("-")
    return s or "case"


def case_slug(m):
    return f"{slugify(m.get('name'))}-{str(m.get('id') or '').lower()}"


def nice_date(iso):
    try:
        d = dt.date.fromisoformat(str(iso)[:10])
        return f"{d:%b} {d.day}, {d.year}"
    except ValueError:
        return str(iso or "")


def headline(e):
    return e.get("event") or e.get("srcdesc") or "Untitled entry"


def clip(s, n=155):
    s = re.sub(r"\s+", " ", str(s or "")).strip()
    return s if len(s) <= n else s[:n - 1].rsplit(" ", 1)[0] + "…"


def page(title, description, path, body, today, og_image="og-image.png"):
    url = SITE + path
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title>
<meta name="description" content="{esc(description)}">
<meta name="generator" content="Rights Left static pages v{PAGES_VERSION}">
<link rel="canonical" href="{esc(url)}">
<link rel="alternate" type="application/rss+xml" title="Rights Left — weekly record" href="/feed.xml">
<meta property="og:type" content="article">
<meta property="og:site_name" content="Rights Left">
<meta property="og:title" content="{esc(title)}">
<meta property="og:description" content="{esc(description)}">
<meta property="og:url" content="{esc(url)}">
<meta property="og:image" content="{SITE}/{og_image}">
<meta property="og:image:width" content="1200">
<meta property="og:image:height" content="630">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:title" content="{esc(title)}">
<meta name="twitter:description" content="{esc(description)}">
<meta name="twitter:image" content="{SITE}/{og_image}">
<link rel="icon" type="image/svg+xml" href="/favicon.svg">
<link rel="icon" type="image/x-icon" href="/favicon.ico">
<link rel="apple-touch-icon" href="/apple-touch-icon.png">
{ANALYTICS}
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Archivo:wght@600;800&family=IBM+Plex+Mono:wght@400;500&family=IBM+Plex+Sans:wght@400;500&display=swap" rel="stylesheet">
<style>{CSS}</style>
</head>
<body>
<header class="top"><div class="wrap">
  <a class="brand" href="/">RIGHTS<b>LEFT</b></a>
  <nav class="links"><a href="/">The Record</a><a href="/#crimes">MAGA Crime Tracker</a></nav>
</div></header>
<main class="wrap">
{body}
</main>
<footer><div class="wrap">
  Rights Left — The Rights That Have Left of Us Project. A weekly, source-linked record of the second
  Trump administration. <a href="/">rightsleft.org</a> · <a href="/feed.xml">RSS</a><br>
  Page built {today:%b} {today.day}, {today.year} · v{PAGES_VERSION}
</div></footer>
</body>
</html>
"""


def write(root, rel, text):
    path = os.path.join(root, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)


# ---------------------------------------------------------------- week pages

def entry_html(e):
    bits = [f'<article class="entry"><div class="meta">']
    if e.get("cat"):
        bits.append(f'<span class="cat">{esc(e["cat"])}</span> · ')
    bits.append(f'{esc(e.get("date") or "")} · File No. {esc(e.get("n"))}</div>')
    bits.append(f'<h2>{esc(headline(e))}</h2>')
    if e.get("event") and e.get("srcdesc") and e["srcdesc"] != e["event"]:
        bits.append(f'<p>{esc(e["srcdesc"])}</p>')
    if e.get("impact"):
        bits.append(f'<p><strong>Impact:</strong> {esc(e["impact"])}</p>')
    src = esc(e.get("outlet") or "Source")
    if e.get("url"):
        src = f'<a href="{esc(e["url"])}" rel="noopener">{src}</a>'
    when = f' · {esc(e["srcdate"])}' if e.get("srcdate") else ""
    bits.append(f'<div class="src">Source: {src}{when}</div></article>')
    return "".join(bits)


def week_page(g, newer, older, today):
    slug = week_slug(g["week"])
    rng = week_range(g["week"])
    n = len(g["entries"])
    title = f"Week of {rng} — Rights Left"
    cats = sorted({e["cat"] for e in g["entries"] if e.get("cat")})
    desc = clip(f"{n} documented {'action' if n == 1 else 'actions'} of the Trump administration, "
                f"week of {rng}, with sources: " + "; ".join(headline(e) for e in g["entries"][:3]))
    body = [f'<div class="eyebrow">The Record · {n} {"entry" if n == 1 else "entries"}'
            + (f' · {esc(", ".join(cats[:4]))}' if cats else "") + '</div>',
            f'<h1>Week of {esc(rng)}</h1>',
            '<p class="lead">What the second Trump administration did this week, and what it cost '
            'rights, institutions and the rule of law. Every entry links to its source.</p>',
            f'<a class="cta" href="/#week={slug}">Open this week in the interactive record →</a>']
    body += [entry_html(e) for e in g["entries"]]
    pager = ['<div class="pager"><span>']
    if older:
        pager.append(f'<a href="/week/{week_slug(older["week"])}/">← Week of {esc(week_range(older["week"]))}</a>')
    pager.append('</span><span>')
    if newer:
        pager.append(f'<a href="/week/{week_slug(newer["week"])}/">Week of {esc(week_range(newer["week"]))} →</a>')
    pager.append('</span></div>')
    body.append("".join(pager))
    return f"/week/{slug}/", page(title, desc, f"/week/{slug}/", "\n".join(body), today)


# ---------------------------------------------------------------- case pages

def history_items(hist):
    out = []
    if isinstance(hist, list):            # site_payload gives [{"date":..., "event":...}, ...]
        for h in hist:
            if isinstance(h, dict) and (h.get("event") or h.get("date")):
                d = f'<span class="d">{esc(nice_date(h["date"]))}</span>' if h.get("date") else ""
                out.append(f"<li>{d}{esc(h.get('event'))}</li>")
        return out
    for line in str(hist or "").splitlines():
        line = line.strip()
        if not line:
            continue
        m = re.match(r"(\d{4}-\d{2}-\d{2})\s*[—–-]\s*(.*)", line)
        if m:
            out.append(f'<li><span class="d">{esc(nice_date(m.group(1)))}</span>{esc(m.group(2))}</li>')
        else:
            out.append(f"<li>{esc(line)}</li>")
    return out


def case_page(m, others, today):
    slug = case_slug(m)
    name, matter, status = m.get("name", ""), m.get("matter", ""), m.get("status", "")
    title = f"{name}: {matter} — MAGA Crime Tracker"
    desc = clip(f"{status}. {m.get('summary') or matter}" if status else (m.get("summary") or matter))
    rows = []
    for label, key in (("Status", "status"), ("Type", "matter_type"), ("Offense", "offense"),
                       ("Role", "role"), ("Group", "group"), ("State", "state"),
                       ("Jurisdiction", "jurisdiction"), ("Case No.", "case_number")):
        if m.get(key):
            rows.append(f"<dt>{label}</dt><dd>{esc(m[key])}</dd>")
    if m.get("filed_date"):
        rows.append(f"<dt>Filed / began</dt><dd>{esc(nice_date(m['filed_date']))}</dd>")
    if m.get("latest_date"):
        rows.append(f"<dt>Latest development</dt><dd>{esc(nice_date(m['latest_date']))}</dd>")
    links = []
    if m.get("court_url"):
        links.append(f'<a href="{esc(m["court_url"])}" rel="noopener">Court record</a>')
    if m.get("source_url"):
        outlet = re.split(r"\s+[-|–]\s+", str(m.get("source_outlet") or ""))[0] or "Latest source"
        links.append(f'<a href="{esc(m["source_url"])}" rel="noopener">{esc(outlet)}</a>')
    if links:
        rows.append(f"<dt>Sources</dt><dd>{' · '.join(links)}</dd>")
    body = [f'<div class="eyebrow">MAGA Crime Tracker · {esc(m.get("id"))}</div>',
            f'<h1>{esc(name)}</h1>',
            f'<p class="lead">{esc(matter)}</p>',
            '<a class="cta" href="/#crimes">Open the MAGA Crime Tracker →</a>']
    if m.get("summary"):
        body.append(f'<div class="box"><h2>Summary</h2><p>{esc(m["summary"])}</p></div>')
    body.append(f'<div class="box"><dl>{"".join(rows)}</dl></div>')
    hist = history_items(m.get("history"))
    if hist:
        body.append(f'<div class="box"><h2>History</h2><ul class="hist">{"".join(hist)}</ul></div>')
    if others:
        items = "".join(f'<li><a href="/crimes/{case_slug(o)}/">{esc(o.get("matter"))}</a>'
                        f' — {esc(o.get("status"))}</li>' for o in others)
        body.append(f'<div class="box"><h2>Other matters involving {esc(name)}</h2><ul>{items}</ul></div>')
    body.append('<p class="src">Entries are tied to court records or reporting from established outlets and '
                'are updated as cases move, including when charges are dropped, defendants are acquitted, '
                'or a pardon is issued. Being listed is not a finding of guilt unless the status says so.</p>')
    return (f"/crimes/{slug}/",
            page(title, desc, f"/crimes/{slug}/", "\n".join(body), today, og_image="og-image-crimes.png"))


# ---------------------------------------------------------------- feed, sitemap

def rss(groups, today):
    items = []
    for g in groups[:FEED_WEEKS]:
        slug = week_slug(g["week"])
        d = parse_week(g["week"])
        if not slug or not d:
            continue
        end = min(d + dt.timedelta(days=6), today)
        pub = dt.datetime(end.year, end.month, end.day, 12, 0).strftime("%a, %d %b %Y %H:%M:%S +0000")
        lis = "".join(f"<li>{esc(headline(e))} ({esc(e.get('outlet'))})</li>" for e in g["entries"])
        n = len(g["entries"])
        items.append(f"""  <item>
    <title>{esc(f"Week of {week_range(g['week'])}: {n} {'entry' if n == 1 else 'entries'}")}</title>
    <link>{SITE}/week/{slug}/</link>
    <guid isPermaLink="true">{SITE}/week/{slug}/</guid>
    <pubDate>{pub}</pubDate>
    <description>{esc("<ul>" + lis + "</ul>")}</description>
  </item>""")
    now = dt.datetime(today.year, today.month, today.day, 12, 0).strftime("%a, %d %b %Y %H:%M:%S +0000")
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0" xmlns:atom="http://www.w3.org/2005/Atom">
<channel>
  <title>Rights Left — weekly record</title>
  <link>{SITE}/</link>
  <atom:link href="{SITE}/feed.xml" rel="self" type="application/rss+xml"/>
  <description>A weekly, source-linked record of actions against rights and institutions under the second Trump administration.</description>
  <language>en-us</language>
  <lastBuildDate>{now}</lastBuildDate>
{chr(10).join(items)}
</channel>
</rss>
"""


def sitemap(urls):
    rows = "\n".join(f"  <url><loc>{esc(SITE + p)}</loc>" + (f"<lastmod>{lm}</lastmod>" if lm else "") + "</url>"
                     for p, lm in urls)
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
{rows}
</urlset>
"""


# ---------------------------------------------------------------- main entry

def clean(root):
    """Remove previously generated pages so renamed/removed ones don't linger."""
    shutil.rmtree(os.path.join(root, "week"), ignore_errors=True)
    cdir = os.path.join(root, "crimes")
    if os.path.isdir(cdir):
        for name in os.listdir(cdir):
            p = os.path.join(cdir, name)
            if os.path.isdir(p) and CASE_DIR_RE.search(name):
                shutil.rmtree(p)


def build(root, groups, matters, today=None):
    """groups: build_site.group_by_week output (newest first).
    matters: individuals.site_payload()['matters']."""
    today = today or dt.date.today()
    clean(root)
    urls = [("/", today.isoformat())]   # /crimes/ is a redirect page, so it is left out

    weeks = [g for g in groups if week_slug(g["week"])]
    for i, g in enumerate(weeks):
        newer = weeks[i - 1] if i > 0 else None
        older = weeks[i + 1] if i + 1 < len(weeks) else None
        path, text = week_page(g, newer, older, today)
        write(root, path.strip("/") + "/index.html", text)
        end = parse_week(g["week"]) + dt.timedelta(days=6)
        urls.append((path, min(end, today).isoformat()))

    by_person = {}
    for m in matters:
        by_person.setdefault(m.get("name"), []).append(m)
    n_cases = 0
    for m in matters:
        if not m.get("id") or not m.get("name"):
            continue
        others = [o for o in by_person.get(m["name"], []) if o is not m and o.get("id")]
        path, text = case_page(m, others, today)
        write(root, path.strip("/") + "/index.html", text)
        lm = str(m.get("latest_date") or "")[:10]
        urls.append((path, lm if re.match(r"\d{4}-\d{2}-\d{2}$", lm) else None))
        n_cases += 1

    write(root, "sitemap.xml", sitemap(urls))
    write(root, "feed.xml", rss(weeks, today))
    write(root, "robots.txt", f"User-agent: *\nAllow: /\n\nSitemap: {SITE}/sitemap.xml\n")
    print(f"  Static pages v{PAGES_VERSION}: {len(weeks)} week pages, {n_cases} case pages, "
          f"sitemap ({len(urls)} URLs), feed ({min(len(weeks), FEED_WEEKS)} weeks), robots.txt")
