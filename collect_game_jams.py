import csv
import os
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import quote, parse_qs, urlparse

import requests

API = 'https://api.github.com'
MIN_COMMITS = 11  # More than 10 commits
TARGET_ACCEPTED = 150
PER_SEARCH = 100
# Exact GitHub topic: https://github.com/topics/game-jam
# Search API syntax: topic:game-jam
SEARCHES = [
    'topic:game-jam fork:false',
]
ACCEPTED = Path('game_jam_filtered.csv')
EXCLUDED = Path('game_jam_excluded.csv')
FIELDS = ['name', 'url', 'search_query', 'description', 'engine', 'engine_evidence',
          'commit_count', 'contributors_count', 'first_commit', 'last_commit',
          'history_span_days', 'created_at', 'default_branch', 'game_jam_verified',
          'event_name', 'event_start', 'event_end', 'jam_evidence', 'evidence_source', 'evidence_url', 'screening_notes', 'exclusion_reason']

session = requests.Session()
session.headers.update({'Accept': 'application/vnd.github+json',
                        'User-Agent': 'game-jam-msr-research',
                        'X-GitHub-Api-Version': '2022-11-28'})
if os.getenv('GITHUB_TOKEN'):
    session.headers['Authorization'] = 'Bearer ' + os.environ['GITHUB_TOKEN']
else:
    print('WARNING: GITHUB_TOKEN not set; rate limits will be low.', flush=True)

class APIStop(Exception):
    pass


def get(path, params=None, missing_ok=False):
    url = path if path.startswith('https://') else API + path
    for attempt in range(3):
        try:
            r = session.get(url, params=params, timeout=25)
        except requests.RequestException as e:
            if attempt == 2:
                raise APIStop(f'Network failure: {e}') from e
            time.sleep(2 ** attempt)
            continue
        if r.status_code == 404 and missing_ok:
            return None
        if r.status_code in (403, 429):
            message = r.json().get('message', '') if 'json' in r.headers.get('content-type', '') else r.text[:150]
            raise APIStop(f'GitHub {r.status_code}: {message}. Check token/rate limit.')
        if r.status_code >= 500:
            if attempt < 2:
                time.sleep(2 ** attempt)
                continue
        if not r.ok:
            raise APIStop(f'GitHub HTTP {r.status_code}: {r.text[:200]}')
        return r
    raise APIStop('GitHub unavailable')


def last_page(r):
    link = r.links.get('last', {}).get('url')
    if not link:
        return 1
    pages = parse_qs(urlparse(link).query).get('page')
    if not pages:
        raise APIStop('Unrecognized GitHub pagination')
    return int(pages[0])


def commits(full_name, branch):
    path = f'/repos/{quote(full_name, safe="/")}/commits'
    r = get(path, {'sha': branch, 'per_page': 1}, missing_ok=True)
    if r is None:
        return None, '', '', ''
    data = r.json()
    if not data:
        return 0, '', '', ''
    count = last_page(r)
    last = data[0]['commit']['committer']['date']
    if count == 1:
        first = last
    else:
        old = get(path, {'sha': branch, 'per_page': 1, 'page': count})
        first = old.json()[0]['commit']['committer']['date']
    span = (datetime.fromisoformat(last.replace('Z', '+00:00')) -
            datetime.fromisoformat(first.replace('Z', '+00:00'))).total_seconds() / 86400
    return count, first, last, round(span, 2)


def contributors(full_name):
    r = get(f'/repos/{quote(full_name, safe="/")}/contributors',
            {'per_page': 1, 'anon': 'true'}, missing_ok=True)
    return last_page(r) if r is not None and r.json() else 0


def classify_tree(full_name, branch):
    r = get(f'/repos/{quote(full_name, safe="/")}/git/trees/{quote(branch, safe="")}',
            {'recursive': 1}, missing_ok=True)
    if r is None:
        return 'Unknown', '', 'Tree unavailable'
    data = r.json()
    if data.get('truncated'):
        return 'Unknown', '', 'Tree truncated; manual review required'
    paths = [x['path'] for x in data.get('tree', [])]
    lower = [p.lower() for p in paths]
    dirs = {p for p, x in zip(lower, data.get('tree', [])) if x.get('type') == 'tree'}
    matches = []
    for p in lower:
        if p.endswith('project.godot') and (p == 'project.godot' or p.count('/') <= 2):
            matches.append(('Godot', p))
        if p.endswith('.uproject'):
            matches.append(('Unreal', p))
        if p.endswith('.yyp'):
            matches.append(('GameMaker', p))
    # Unity requires both project structure directories under same parent.
    for d in dirs:
        if d.endswith('projectsettings'):
            parent = d[:-len('projectsettings')]
            if parent + 'assets' in dirs:
                matches.append(('Unity', parent + 'Assets/ + ProjectSettings/'))
    engines = sorted({e for e, _ in matches})
    if not engines:
        return 'Unknown', '', 'No recognizable engine project files'
    if len(engines) > 1:
        return 'Multiple/Review', '; '.join(p for _, p in matches[:5]), 'Multiple engines; manual review'
    engine = engines[0]
    # Check for possible development tools and plugins.
    tool_terms = ('plugin', 'addon', 'add-on', 'template', 'boilerplate', 'toolkit',
                  'editor-extension', 'sdk', 'framework', 'asset-pack', 'starter-kit')
    path_hints = [p for p in lower if any('/' + t + '/' in '/' + p + '/' for t in tool_terms)]
    return engine, '; '.join(p for e, p in matches[:5]), ('Possible tooling paths; review' if path_hints else '')



# Named events and jam-date patterns are evidence for screening, not verified event dates.
NAMED_JAMS = [
    ("GMTK Game Jam", r"\b(?:gmtk(?:[ -]?game[ -]?jam)?|game[ -]?maker(?:'s|s)?[ -]?toolkit[ -]?jam)\b"),
    ("Ludum Dare", r"\b(?:ludum[ -]?dare|ldjam|ld[ -]?[0-9]{2,3})\b"),
    ("Global Game Jam", r"\b(?:global[ -]?game[ -]?jam|ggj[ -]?[0-9]{2,4})\b"),
    ("Brackeys Game Jam", r"\bbrackeys[ -]?(?:game[ -]?)?jam\b"),
    ("Mini Jam", r"\bmini[ -]?jam\b"),
    ("Weekly Game Jam", r"\bweekly[ -]?game[ -]?jam\b"),
    ("Godot Wild Jam", r"\bgodot[ -]?wild[ -]?jam\b"),
    ("Pirate Software Game Jam", r"\bpirate[ -]?software[ -]?(?:game[ -]?)?jam\b"),
    ("Kenney Jam", r"\bkenney[ -]?jam\b"),
]
JAM_WORD = re.compile(r"(?i)\b(?:game[ -]?jam|gamejam|jam[ -]?entry|jam[ -]?submission|jam[ -]?project)\b")
DATE_WORD = re.compile(
    r"(?i)\b(?:20[0-3][0-9][-/][01]?[0-9](?:[-/][0-3]?[0-9])?|"
    r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
    r"jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
    r"\s+[0-3]?[0-9](?:st|nd|rd|th)?(?:,?\s+20[0-3][0-9])?|"
    r"[0-3]?[0-9]\s+(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|"
    r"jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
    r"(?:\s+20[0-3][0-9])?|20[0-3][0-9])\b"
)


def jam_evidence(full_name, branch, description):
    sources = [('Repository name', full_name.split('/')[-1], '')]
    if description:
        sources.append(('Description', description, ''))
    r = get(f'/repos/{quote(full_name, safe="/")}/readme', missing_ok=True)
    if r is not None:
        raw_url = r.json().get('download_url', '')
        # Decode README content.
        import base64
        data = r.json()
        if data.get('encoding') == 'base64' and data.get('content'):
            try:
                readme = base64.b64decode(data['content']).decode('utf-8', errors='replace')
                sources.append(('README', readme[:100000], data.get('html_url') or raw_url))
            except (ValueError, TypeError):
                pass
    for source, content, url in sources:
        normalized = re.sub(r'(?<=[a-z])(?=[A-Z])', ' ', content)
        for event, pattern in NAMED_JAMS:
            match = re.search(pattern, normalized, flags=re.I)
            if match:
                excerpt = normalized[max(0, match.start()-70):match.end()+100].replace('\n', ' ')
                return event, excerpt[:200], source, url
        # An explicit game-jam reference AND a date/year close to it.
        for match in JAM_WORD.finditer(normalized):
            excerpt = normalized[max(0, match.start()-100):match.end()+130].replace('\n', ' ')
            if DATE_WORD.search(excerpt):
                return 'Game jam (name unspecified)', excerpt[:200], source, url
    return '', '', '', ''

def write_csv(path, rows):
    # Quote all CSV fields; use a CSV-aware viewer for clickable URL columns.
    with path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=FIELDS, extrasaction='ignore', quoting=csv.QUOTE_ALL)
        writer.writeheader()
        writer.writerows(rows)


def read_csv(path):
    if not path.exists():
        return []
    with path.open(encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


def main():
    included = read_csv(ACCEPTED)
    excluded = read_csv(EXCLUDED)
    processed = {r['name'].lower() for r in included + excluded}
    print(f'Resuming with {len(included)} included and {len(excluded)} excluded.', flush=True)
    seen = set()
    tool_re = re.compile(r'(?i)(?:^|[\s_\-/])(tool|tools|plugin|plugins|addon|addons|template|boilerplate|framework|sdk|assets?|tutorial|guide|portfolio|website|ranking|team.finder)(?:$|[\s_\-/])')
    try:
        for query in SEARCHES:
            if len(included) >= TARGET_ACCEPTED:
                break
            print('Searching:', query, flush=True)
            # Page through multiple results to avoid stopping after a handful of exclusions.
            for page in range(1, 11):  # GitHub Search API exposes at most 1,000 results per query
                result = get('/search/repositories', {'q': query, 'per_page': PER_SEARCH, 'page': page, 'sort': 'updated', 'order': 'desc'})
                items = result.json().get('items', [])
                if not items:
                    break
                for item in items:
                    if len(included) >= TARGET_ACCEPTED:
                        break
                    name = item['full_name']
                    if item['id'] in seen or name.lower() in processed:
                        continue
                    seen.add(item['id'])
                    print('Checking:', name, flush=True)
                    record = dict.fromkeys(FIELDS, '')
                    record.update(name=name, url=item['html_url'], search_query=query,
                                  description=item.get('description') or '',
                                  created_at=item.get('created_at', ''),
                                  default_branch=item.get('default_branch') or '')
                    reason = ''
                    if item.get('fork') or item.get('size', 0) == 0:
                        reason = 'Fork or empty repository'
                    elif item.get('private'):
                        reason = 'Private repository'
                    # Exclude obvious tooling by name/description, but do not claim perfect classification.
                    elif tool_re.search(name.split('/')[-1] + ' ' + (item.get('description') or '')):
                        reason = 'Likely tool/template/asset rather than game (text heuristic)'
                    else:
                        details = get(f'/repos/{quote(name, safe="/")}', missing_ok=True)
                        if details is None:
                            reason = 'Repository inaccessible'
                        else:
                            repo = details.json()
                            if repo.get('private') or repo.get('fork') or repo.get('size', 0) == 0:
                                reason = 'Private, fork, or empty repository'
                            else:
                                record['url'] = repo['html_url']
                                branch = repo['default_branch']
                                record['default_branch'] = branch
                                count, first, last, span = commits(repo['full_name'], branch)
                                record.update(commit_count=count, first_commit=first,
                                              last_commit=last, history_span_days=span)
                                if count is None:
                                    reason = 'Commit history unavailable'
                                elif count < MIN_COMMITS:
                                    reason = f'Only {count} commits (minimum {MIN_COMMITS})'
                                else:
                                    engine, evidence, warning = classify_tree(repo['full_name'], branch)
                                    record.update(engine=engine, engine_evidence=evidence,
                                                  screening_notes=warning)
                                    if engine in ('Unknown', 'Multiple/Review'):
                                        reason = 'No single identifiable game engine'
                                    else:
                                        event, evidence_text, source, evidence_url = jam_evidence(repo['full_name'], branch, record['description'])
                                        record.update(event_name=event, jam_evidence=evidence_text,
                                                      evidence_source=source, evidence_url=evidence_url)
                                        if not event:
                                            reason = 'No named game jam or jam-related date in name, description, or README'
                                        else:
                                            record['contributors_count'] = contributors(repo['full_name'])
                                            record['game_jam_verified'] = 'Needs manual review'
                    if reason:
                        record['exclusion_reason'] = reason
                        excluded.append(record)
                        write_csv(EXCLUDED, excluded)
                        print('  Excluded:', reason, flush=True)
                    else:
                        included.append(record)
                        write_csv(ACCEPTED, included)
                        print(f'  Included: {record["engine"]}, {record["commit_count"]} commits', flush=True)
                    processed.add(name.lower())
                if len(included) >= TARGET_ACCEPTED or len(items) < PER_SEARCH:
                    break
    except (APIStop, KeyboardInterrupt) as exc:
        print(f'Stopped: {exc}. Existing CSV progress is saved.', flush=True)
        return
    print(f'Done: {len(included)} candidates included, {len(excluded)} excluded.', flush=True)


if __name__ == '__main__':
    main()
