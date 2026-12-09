#!/usr/bin/env python3
"""Reproducible GitHub game-jam repository analysis (RQ1–RQ4).

Usage: python analyze_game_jams_final.py --input game_jam_repositories.xlsx
Optional: GITHUB_TOKEN=... for higher GitHub API limits.
Python 3.10+. Extended statistics require scipy, numpy, pandas, statsmodels.
Offline: python analyze_game_jams_final.py --from-csv analysis_results --output extended_results
"""
import argparse
import csv
import datetime as dt
import json
import os
from pathlib import Path
import re
import statistics
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
BASE = dt.datetime(1899, 12, 30, tzinfo=dt.timezone.utc)
UTC = dt.timezone.utc


def read_xlsx(path):
    """Read first worksheet as dictionaries without modifying original Excel."""
    with zipfile.ZipFile(path) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.text or '' for t in x.findall('.//m:t', NS)) for x in root.findall('m:si', NS)]
        root = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        rows = []
        for row in root.findall('.//m:sheetData/m:row', NS):
            d = {}
            for c in row.findall('m:c', NS):
                key = re.match(r'[A-Z]+', c.get('r', '')).group()
                v = c.find('m:v', NS)
                inline = c.find('m:is', NS)
                value = v.text if v is not None and v.text is not None else ''
                if c.get('t') == 's' and value:
                    value = strings[int(value)]
                elif c.get('t') == 'inlineStr' and inline is not None:
                    value = ''.join(t.text or '' for t in inline.findall('.//m:t', NS))
                d[key] = value
            rows.append(d)
        if not rows:
            raise ValueError('Empty first worksheet')
        columns = {v: k for k, v in rows[0].items()}
        required = ['name', 'event_start', 'event_end', 'engine']
        if any(x not in columns for x in required):
            raise ValueError(f'Missing columns: {set(required) - set(columns)}')
        return [{name: row.get(col, '') for name, col in columns.items()} for row in rows[1:]]


def parse_date(value):
    value = str(value).strip()
    if not value:
        return None
    if re.fullmatch(r'\d+(\.\d+)?', value):
        num = float(value)
        # Prevent accidental small integers (e.g. 28) from becoming 1900 dates.
        if num < 30000 or num > 80000:
            return None
        return (BASE + dt.timedelta(days=num)).date()
    try:
        return dt.date.fromisoformat(value[:10])
    except ValueError:
        return None


def iso_timestamp(s):
    if not s:
        return None
    return dt.datetime.fromisoformat(s.replace('Z', '+00:00')).astimezone(UTC)


def save_csv(path, records, columns):
    with open(path, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=columns, extrasaction='ignore')
        w.writeheader()
        w.writerows(records)


def gini(values):
    if not values or sum(values) == 0:
        return 0.0
    x = sorted(values)
    n = len(x)
    return sum((2 * i - n - 1) * v for i, v in enumerate(x, 1)) / (n * sum(x))


def github_pages(repo, token, cache_dir, refresh=False):
    """Download complete default-branch commit list, cache each repository's result."""
    cache_file = cache_dir / (repo.replace('/', '__') + '.json')
    if cache_file.exists() and not refresh:
        data = json.loads(cache_file.read_text(encoding='utf-8'))
        return data['commits']
    url = f'https://api.github.com/repos/{repo}/commits?per_page=100&page=1'
    commits = []
    while url:
        req = urllib.request.Request(url, headers={
            'Accept': 'application/vnd.github+json',
            'User-Agent': 'academic-game-jam-msr-study',
            'X-GitHub-Api-Version': '2022-11-28',
            **({'Authorization': f'Bearer {token}'} if token else {}),
        })
        try:
            with urllib.request.urlopen(req, timeout=40) as res:
                batch = json.load(res)
                links = res.headers.get('Link', '')
                remain = res.headers.get('X-RateLimit-Remaining', '?')
        except urllib.error.HTTPError as e:
            msg = e.read().decode('utf-8', errors='replace')[:400]
            raise RuntimeError(f'GitHub HTTP {e.code} for {repo}: {msg}') from e
        if not isinstance(batch, list):
            raise RuntimeError(f'Unexpected GitHub response for {repo}: {batch}')
        for item in batch:
            commit = item.get('commit') or {}
            author = commit.get('author') or {}
            committer = commit.get('committer') or {}
            user = item.get('author') or {}
            commits.append({
                'sha': item.get('sha', ''),
                'author_date_utc': author.get('date', ''),
                'committer_date_utc': committer.get('date', ''),
                'author_name': author.get('name', ''),
                'author_email': author.get('email', ''),
                'github_login': user.get('login', ''),
                'github_author_type': user.get('type', ''),
            })
        url = None
        for part in links.split(','):
            if 'rel="next"' in part:
                match = re.search(r'<([^>]+)>', part)
                if match:
                    url = match.group(1)
        if remain == '0' and url:
            raise RuntimeError('GitHub API rate limit reached. Set GITHUB_TOKEN and rerun; cached repositories will be reused.')
    cache_file.write_text(json.dumps({'repository': repo, 'commits': commits}, ensure_ascii=False), encoding='utf-8')
    return commits


def contributor_id(commit):
    """Prefer GitHub login; fallback to normalized author email/name."""
    login = (commit.get('github_login') or '').strip().lower()
    if login:
        return 'github:' + login
    email = (commit.get('author_email') or '').strip().lower()
    if email:
        return 'email:' + email
    name = (commit.get('author_name') or '').strip().lower()
    return 'name:' + name if name else 'unknown'


def is_bot(commit):
    return (commit.get('github_author_type') == 'Bot'
            or '[bot]' in (commit.get('github_login') or '').lower()
            or '[bot]' in (commit.get('author_name') or '').lower())


def analyze(repo, commits):
    start = repo['start']
    end = repo['end']
    start_dt = dt.datetime.combine(start, dt.time.min, UTC)
    end_exclusive = dt.datetime.combine(end + dt.timedelta(days=1), dt.time.min, UTC)
    duration = (end_exclusive - start_dt).total_seconds()
    days = (end - start).days + 1
    periods = Counter()
    per_contributor = Counter()
    quarters = Counter()
    daily = Counter()
    output_commits = []
    for c in commits:
        timestamp = iso_timestamp(c['author_date_utc'])
        if timestamp is None:
            continue
        who = contributor_id(c)
        bot = is_bot(c)
        phase = 'before' if timestamp < start_dt else ('during' if timestamp < end_exclusive else 'after')
        quarter = ''
        if phase == 'during':
            fraction = (timestamp - start_dt).total_seconds() / duration
            quarter = min(4, int(fraction * 4) + 1)
        # Exclude identified bots from activity and team metrics, but keep in raw CSV.
        if not bot:
            periods[phase] += 1
            if phase == 'during':
                quarters[quarter] += 1
                daily[timestamp.date().isoformat()] += 1
                per_contributor[who] += 1
        output_commits.append({
            'repository': repo['name'], 'engine': repo['engine'], 'sha': c['sha'],
            'author_date_utc': c['author_date_utc'], 'committer_date_utc': c['committer_date_utc'],
            'contributor_id': who, 'github_login': c['github_login'],
            'is_bot': int(bot), 'phase': phase, 'jam_quarter': quarter,
        })
    during = periods['during']
    all_nonbot = sum(periods.values())
    team = len(per_contributor)
    shares = sorted(per_contributor.values(), reverse=True)
    result = {
        'repository': repo['name'], 'engine': repo['engine'], 'event_start': start.isoformat(),
        'event_end': end.isoformat(), 'jam_days': days,
        'commits_before': periods['before'], 'commits_during': during,
        'commits_after': periods['after'], 'commits_all': all_nonbot,
        'pct_commits_during': round(100 * during / all_nonbot, 3) if all_nonbot else '',
        'commits_per_jam_day': round(during / days, 4),
        'active_contributors_during': team,
        'commits_per_active_contributor': round(during / team, 4) if team else '',
        'top_contributor_share_pct': round(100 * shares[0] / during, 3) if during else '',
        'gini_commit_distribution': round(gini(shares), 4) if during else '',
        'q1_commits': quarters[1], 'q2_commits': quarters[2],
        'q3_commits': quarters[3], 'q4_commits': quarters[4],
        'active_days': len(daily),
    }
    contrib_rows = [
        {'repository': repo['name'], 'engine': repo['engine'], 'contributor_id': person,
         'commits_during': count, 'share_pct': round(100 * count / during, 3)}
        for person, count in sorted(per_contributor.items(), key=lambda kv: -kv[1])
    ]
    quarter_rows = [
        {'repository': repo['name'], 'engine': repo['engine'], 'quarter': q,
         'commits': quarters[q], 'share_of_jam_commits_pct': round(100 * quarters[q] / during, 3) if during else ''}
        for q in range(1, 5)
    ]
    daily_rows = [
        {'repository': repo['name'], 'engine': repo['engine'], 'date_utc': (start + dt.timedelta(days=i)).isoformat(),
         'commits': daily[(start + dt.timedelta(days=i)).isoformat()]}
        for i in range(days)
    ]
    return result, contrib_rows, quarter_rows, daily_rows, output_commits


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--input', default='game_jam_repositories.xlsx')
    p.add_argument('--output', default='analysis_results')
    p.add_argument('--refresh', action='store_true', help='Redownload cached commit histories')
    p.add_argument('--limit', type=int, default=0, help='Test on first N selected repositories')
    p.add_argument('--from-csv', type=Path, help='Reuse existing repository metrics and raw commits without GitHub access')
    p.add_argument('--code-changes', action='store_true', help='Collect source-code changes for existing jam commits (requires GitHub token)')
    p.add_argument('--project-size', action='store_true', help='Measure initial and final Git snapshots and duration-adjusted RQ3 models')
    args = p.parse_args()
    output = Path(args.output)
    output.mkdir(parents=True, exist_ok=True)
    if args.from_csv:
        offline_analysis(args.from_csv, output)
        if args.code_changes:
            code_change_analysis(output, read_csv(args.from_csv / 'repository_metrics_RQ1_RQ2_RQ3_RQ4.csv'), read_csv(args.from_csv / 'raw_commits.csv'))
        if args.project_size:
            project_size_analysis(output, read_csv(args.from_csv / 'repository_metrics_RQ1_RQ2_RQ3_RQ4.csv'), read_csv(args.from_csv / 'raw_commits.csv'))
        return
    cache = output / 'github_cache'
    cache.mkdir(exist_ok=True)
    rows = read_xlsx(args.input)
    selected = []
    excluded = []
    seen = set()
    for r in rows:
        name = r.get('name', '').strip()
        if not name:
            continue
        start, end = parse_date(r.get('event_start')), parse_date(r.get('event_end'))
        reason = ''
        if not re.fullmatch(r'[^/\s]+/[^/\s]+', name):
            reason = 'invalid_repository_name'
        elif name.lower() in seen:
            reason = 'duplicate_repository'
        elif start is None or end is None:
            reason = 'missing_or_invalid_event_date'
        elif start > end:
            reason = 'event_start_after_end'
        if reason:
            excluded.append({'repository': name, 'reason': reason})
            continue
        seen.add(name.lower())
        selected.append({'name': name, 'engine': (r.get('engine') or 'Unknown').strip(), 'start': start, 'end': end})
    save_csv(output / 'screening_exclusions.csv', excluded, ['repository', 'reason'])
    print(f'Selected {len(selected)} repositories; excluded {len(excluded)}.')
    if len(selected) != 104:
        print('WARNING: Expected 104 valid repositories based on supplied workbook. Review exclusions.', file=sys.stderr)
    if args.limit:
        selected = selected[:args.limit]
    token = os.environ.get('GITHUB_TOKEN', '')
    summaries, contributors, quarters, days, raw, errors = [], [], [], [], [], []
    for i, repo in enumerate(selected, 1):
        print(f'[{i}/{len(selected)}] {repo["name"]}', flush=True)
        try:
            commits = github_pages(repo['name'], token, cache, args.refresh)
            result = analyze(repo, commits)
            summaries.append(result[0])
            contributors.extend(result[1])
            quarters.extend(result[2])
            days.extend(result[3])
            raw.extend(result[4])
        except (RuntimeError, urllib.error.URLError, ValueError, OSError) as exc:
            errors.append({'repository': repo['name'], 'error': str(exc)})
            print(f'  ERROR: {exc}', file=sys.stderr)
        # Save results every ten repositories.
        if i % 10 == 0 or i == len(selected):
            write_outputs(output, summaries, contributors, quarters, days, raw, errors)
    extended_analysis(output, summaries, raw)
    if args.code_changes:
        code_change_analysis(output, summaries, raw)
    if args.project_size:
        project_size_analysis(output, summaries, raw)
    print(f'Done. Successful: {len(summaries)}, failed: {len(errors)}. Output: {output.resolve()}')


def write_outputs(out, summaries, contributors, quarters, days, raw, errors):
    cols = ['repository','engine','event_start','event_end','jam_days','commits_before','commits_during',
            'commits_after','commits_all','pct_commits_during','commits_per_jam_day',
            'active_contributors_during','commits_per_active_contributor','top_contributor_share_pct',
            'gini_commit_distribution','q1_commits','q2_commits','q3_commits','q4_commits','active_days']
    save_csv(out / 'repository_metrics_RQ1_RQ2_RQ3_RQ4.csv', summaries, cols)
    save_csv(out / 'RQ1_quarter_activity.csv', quarters, ['repository','engine','quarter','commits','share_of_jam_commits_pct'])
    save_csv(out / 'RQ1_daily_activity.csv', days, ['repository','engine','date_utc','commits'])
    save_csv(out / 'RQ2_contributor_distribution.csv', contributors, ['repository','engine','contributor_id','commits_during','share_pct'])
    save_csv(out / 'RQ3_team_size_activity.csv', summaries,
             ['repository','engine','jam_days','active_contributors_during','commits_during','commits_per_jam_day','commits_per_active_contributor'])
    save_csv(out / 'RQ4_engine_comparison_projects.csv', summaries, cols)
    save_csv(out / 'raw_commits.csv', raw,
             ['repository','engine','sha','author_date_utc','committer_date_utc','contributor_id','github_login','is_bot','phase','jam_quarter'])
    save_csv(out / 'download_errors.csv', errors, ['repository','error'])
    groups = defaultdict(list)
    for row in summaries:
        groups[row['engine']].append(row)
    engine_summary = []
    for engine, items in sorted(groups.items()):
        engine_summary.append({
            'engine': engine, 'repositories': len(items),
            'median_commits_during': statistics.median(x['commits_during'] for x in items),
            'median_commits_per_jam_day': statistics.median(x['commits_per_jam_day'] for x in items),
            'median_active_contributors': statistics.median(x['active_contributors_during'] for x in items),
            'median_top_contributor_share_pct': statistics.median(x['top_contributor_share_pct'] for x in items if x['top_contributor_share_pct'] != '') if any(x['top_contributor_share_pct'] != '' for x in items) else '',
            'median_pct_commits_during': statistics.median(x['pct_commits_during'] for x in items if x['pct_commits_during'] != '') if any(x['pct_commits_during'] != '' for x in items) else '',
        })
    save_csv(out / 'RQ4_engine_summary.csv', engine_summary,
             ['engine','repositories','median_commits_during','median_commits_per_jam_day',
              'median_active_contributors','median_top_contributor_share_pct','median_pct_commits_during'])



def read_csv(path):
    with path.open(encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


def offline_analysis(source, out):
    summaries = read_csv(source / 'repository_metrics_RQ1_RQ2_RQ3_RQ4.csv')
    raw = read_csv(source / 'raw_commits.csv')
    extended_analysis(out, summaries, raw)


def extended_analysis(out, summaries, raw):
    """Repository-weighted descriptive statistics; no changes to original screening."""
    import numpy as np
    from scipy.stats import spearmanr
    import statsmodels.api as sm
    from statsmodels.discrete.discrete_model import NegativeBinomial

    lifetime = defaultdict(set)
    counts = Counter()
    for c in raw:
        if str(c['is_bot']) == '0':
            lifetime[c['repository']].add(c['contributor_id'])
            counts[c['repository']] += 1
    projects = []
    for original in summaries:
        r = dict(original)
        for k in r:
            if k not in ('repository', 'engine', 'event_start', 'event_end'):
                r[k] = float(r[k]) if r[k] != '' else None
        n, d, c = r['active_contributors_during'], r['jam_days'], r['commits_during']
        if counts[r['repository']] != r['commits_all']:
            raise ValueError('Raw commit count mismatch: ' + r['repository'])
        r['total_contributors'] = len(lifetime[r['repository']])
        r['commits_per_jam_day'] = c / d
        r['commits_per_active_contributor'] = c / n if n else None
        r['commits_per_contributor_per_day'] = c / (n*d) if n else None
        r['team_size_group'] = 'Solo' if n == 1 else '2-3' if 2 <= n <= 3 else '4+' if n >= 4 else 'No active contributors'
        projects.append(r)
    if not projects:
        print('No repositories available for extended analysis.')
        return
    save_csv(out / 'RQ3_extended_projects.csv', projects, list(projects[0]))
    active = [r for r in projects if r['active_contributors_during'] > 0]
    metrics = ['jam_days', 'commits_all', 'total_contributors', 'commits_before', 'commits_during', 'commits_after', 'active_contributors_during', 'commits_per_active_contributor', 'commits_per_jam_day', 'commits_per_contributor_per_day', 'pct_commits_during']
    def describe(group, metric, values):
        x = [float(v) for v in values if v is not None and v != '']
        q1, q3 = np.percentile(x, [25,75]) if x else (None,None)
        return dict(group=group, metric=metric, n=len(x), mean=np.mean(x) if x else '', median=np.median(x) if x else '', sd=np.std(x, ddof=1) if len(x)>1 else '', q1=q1, q3=q3, iqr=q3-q1 if x else '', minimum=min(x) if x else '', maximum=max(x) if x else '')
    def export(name, rows):
        if rows:
            save_csv(out / name, rows, list(rows[0]))
    labels = ['Solo','2-3','4+']
    groups = {g:[r for r in active if r['team_size_group']==g] for g in labels}
    export('RQ3_extended_summary.csv', [describe(g,m,[r[m] for r in items]) for g,items in groups.items() for m in metrics])
    export('dataset_descriptive_statistics.csv', [describe('All',m,[r[m] for r in projects]) for m in metrics])
    export('RQ4_engine_descriptive_statistics.csv', [describe(e,m,[r[m] for r in projects if r['engine']==e]) for e in sorted({r['engine'] for r in projects}) for m in metrics+['top_contributor_share_pct','gini_commit_distribution']])
    export('RQ1_phase_descriptive_statistics.csv', [describe('Q'+str(q),'commit_share_pct',[100*r[f'q{q}_commits']/r['commits_during'] for r in active]) for q in range(1,5)])
    multi = [r for r in active if r['active_contributors_during']>1]
    export('RQ2_descriptive_statistics.csv', [describe(g,m,[r[m] for r in items]) for g,items in [('All active',active),('Multi-contributor',multi)] for m in ['active_contributors_during','top_contributor_share_pct','gini_commit_distribution']])
    pairs = [('active_contributors_during','commits_per_jam_day'),('active_contributors_during','commits_per_contributor_per_day'),('jam_days','active_contributors_during'),('jam_days','commits_per_jam_day'),('jam_days','commits_per_contributor_per_day')]
    correlations=[]
    for a,b in pairs:
        x,y = [r[a] for r in active],[r[b] for r in active]
        rho,p = spearmanr(x,y) if len(x)>2 and len(set(x))>1 and len(set(y))>1 else (float('nan'),float('nan'))
        correlations.append(dict(variable_x=a,variable_y=b,n=len(x),spearman_rho=rho,p_value=p))
    export('RQ3_correlations.csv',correlations)
    # Count model with duration as a freely estimated covariate, not a forced offset.
    # log(E[commits]) = intercept + beta*log(contributors) + gamma*log(days).
    if len(active)>5:
        try:
            x = sm.add_constant(np.log([[r['active_contributors_during'],r['jam_days']] for r in active]))
            model = NegativeBinomial([r['commits_during'] for r in active],x).fit(disp=False,maxiter=500)
            if not model.mle_retvals.get('converged',False):
                raise RuntimeError('Model did not converge')
            ci=model.conf_int()
            export('RQ3_regression.csv',[dict(term=t,coefficient=model.params[i],p_value=model.pvalues[i],ci_lower=ci[i,0],ci_upper=ci[i,1],n=len(active)) for i,t in enumerate(['intercept','log_contributors','log_jam_days','dispersion_alpha'])])
            (out/'RQ3_regression.txt').write_text(model.summary().as_text(),encoding='utf-8')
        except Exception as exc:
            (out/'RQ3_regression.txt').write_text('Regression unavailable: '+str(exc),encoding='utf-8')
    print(f'Extended analysis: {len(projects)} repositories; {len(active)} with active contributors. Output: {out.resolve()}')



# Source-code extensions only; scenes, textures, audio and project metadata excluded.
SOURCE_EXTENSIONS = {'.cs', '.gd', '.gdshader', '.gml', '.cpp', '.c', '.cc', '.cxx', '.h', '.hpp', '.hh', '.hlsl', '.glsl', '.shader', '.cginc', '.py', '.js', '.ts', '.lua', '.java', '.kt', '.rs', '.go', '.swift', '.compute', '.usf', '.ush'}
EXCLUDED_DIRS = {'library', 'temp', 'obj', 'bin', 'build', 'builds', 'packages', 'node_modules', 'vendor', 'thirdparty', 'third_party', 'third-party', 'external', 'addons', '.godot', 'intermediate', 'binaries', 'generated', 'plugins'}


def source_file(name):
    parts = name.lower().split('/')
    return (Path(name.lower()).suffix in SOURCE_EXTENSIONS
            and not EXCLUDED_DIRS.intersection(parts[:-1])
            and not parts[-1].endswith(('.g.cs', '.generated.cs', '.generated.h', '.designer.cs', '.min.js')))


# File-level analysis: cache compact records, not patches or source contents.
def category(name):
    if source_file(name): return 'Programming'
    if set(name.lower().split('/')[:-1]) & EXCLUDED_DIRS: return 'Excluded'
    ext = Path(name.lower()).suffix
    for label, extensions in {
        'Graphics': '.png .jpg .jpeg .svg .psd .ase .aseprite .webp .blend .fbx .obj .tga .gif .glb .gltf',
        'Audio': '.wav .ogg .mp3 .flac .aiff',
        'Scenes and resources': '.unity .tscn .tres .umap .uasset .prefab .mat .yy',
        'Documentation': '.md .txt .rst',
        'Configuration': '.json .ini .cfg .yaml .yml .toml .godot .uproject .yyp .xml',
        'Metadata': '.meta .uid'}.items():
        if ext in extensions.split(): return label
    return 'Other'


def file_detail(repo, sha, token, cache):
    path = cache / (repo.replace('/', '__') + '__' + sha + '.json')
    if path.exists():
        d = json.loads(path.read_text(encoding='utf-8'))
        if d.get('version') == 1 and isinstance(d.get('files'), list): return d
    if not token: raise RuntimeError('GITHUB_TOKEN required for uncached commits')
    url = f'https://api.github.com/repos/{repo}/commits/{sha}?per_page=100'
    files = []; parents = None
    while url:
        req = urllib.request.Request(url, headers={'Accept':'application/vnd.github+json','Authorization':f'Bearer {token}','User-Agent':'game-jam-msr','X-GitHub-Api-Version':'2022-11-28'})
        for attempt in range(5):
            try:
                with urllib.request.urlopen(req, timeout=60) as response:
                    data = json.load(response); links = response.headers.get('Link','')
                break
            except urllib.error.HTTPError as exc:
                if exc.code in (403,429) and (exc.headers.get('X-RateLimit-Remaining') == '0' or exc.headers.get('Retry-After')):
                    wait = max(1, int(exc.headers.get('Retry-After') or 0), int(exc.headers.get('X-RateLimit-Reset') or 0)-int(time.time())+5)
                    print(f'Rate limit: waiting {wait}s', flush=True); time.sleep(wait)
                elif exc.code >= 500 and attempt < 4: time.sleep(2**attempt)
                else: raise
            except (TimeoutError, urllib.error.URLError):
                if attempt == 4: raise
                time.sleep(2**attempt)
        else: raise RuntimeError('Request retries exhausted')
        if parents is None: parents = len(data['parents'])
        files.extend({k:f[k] for k in ('filename','additions','deletions','status') if k in f} for f in data['files'])
        url = next((re.search(r'<([^>]+)>', part).group(1) for part in links.split(',') if 'rel="next"' in part), None)
    if len(files) >= 3000: raise ValueError('File list may be truncated at GitHub limit')
    d = dict(version=1, merge=int(parents>1), files=files)
    tmp = path.with_suffix('.tmp'); tmp.write_text(json.dumps(d),encoding='utf-8'); tmp.replace(path)
    return d


def code_change_analysis(out, summaries, raw):
    import pandas as pd
    import numpy as np
    from scipy.stats import spearmanr
    cache = out/'file_detail_cache_v1'; cache.mkdir(exist_ok=True)
    token = os.getenv('GITHUB_TOKEN','')
    targets = [c for c in raw if c['phase']=='during' and str(c['is_bot'])=='0']
    targets = list({(c['repository'],c['sha']):c for c in targets}.values())
    commits=[]; files=[]; errors=[]
    for i,c in enumerate(targets,1):
        try:
            d=file_detail(c['repository'],c['sha'],token,cache)
            base={k:c[k] for k in ('repository','engine','sha','contributor_id','jam_quarter')}
            base['quarter']=int(float(base.pop('jam_quarter')))
            selected=[f for f in d['files'] if category(f['filename'])=='Programming' and not d['merge']]
            commits.append(dict(base,merge=d['merge'],additions=sum(f['additions'] for f in selected),deletions=sum(f['deletions'] for f in selected)))
            if not d['merge']:
                files.extend(dict(base,filename=f['filename'],category=category(f['filename'])) for f in d['files'] if category(f['filename'])!='Excluded')
        except (OSError,ValueError,RuntimeError,KeyError) as exc:
            errors.append(dict(repository=c['repository'],sha=c['sha'],error=str(exc)))
            if not token or isinstance(exc,urllib.error.HTTPError) and exc.code in (401,403,429):
                print('Stopping collection: '+str(exc)); break
        if i%50==0 or i==len(targets): print(f'File details {i}/{len(targets)}; successful {len(commits)}',flush=True)
    def export(name,df): df.to_csv(out/(name+'.csv'),index=False,encoding='utf-8-sig')
    export('file_download_errors',pd.DataFrame(errors,columns=['repository','sha','error']))
    p=pd.DataFrame(summaries).set_index('repository'); p['expected']=p.index.map(Counter(c['repository'] for c in targets)).fillna(0)
    p['downloaded']=p.index.map(Counter(c['repository'] for c in commits)).fillna(0)
    p['complete']=(p.expected==p.downloaded)&(p.expected==pd.to_numeric(p.commits_during))&(p.expected>0)
    export('file_coverage',p.reset_index()[['repository','engine','expected','downloaded','complete']])
    valid=p.index[p.complete]; print(f'Complete repositories: {len(valid)}/{len(p)}')
    if not len(valid): return
    c=pd.DataFrame(commits); c=c[c.repository.isin(valid)].copy(); c['churn']=c.additions+c.deletions; c['nonmerge']=1-c['merge']
    f=pd.DataFrame(files,columns=['repository','engine','sha','contributor_id','quarter','filename','category']); f=f[f.repository.isin(valid)]
    export('file_commit_details',c); export('file_changes',f)
    p=p.loc[valid].copy(); p['days']=pd.to_numeric(p.jam_days); p['team']=pd.to_numeric(p.active_contributors_during)
    def aggregate(keys):
        return c.groupby(keys).agg(commits=('sha','size'),nonmerge=('nonmerge','sum'),merges=('merge','sum'),additions=('additions','sum'),deletions=('deletions','sum'),churn=('churn','sum'))
    def ratio(a,b): return a/b.replace(0,np.nan)
    def describe(df,group,metrics,name):
        export(name,df.groupby(group)[metrics].agg(['count','mean','median','std']).stack(level=0).reset_index().rename(columns={'level_1':'metric'}))
    # RQ1: equal repository weighting; zero-activity quarters retained.
    q=aggregate(['repository','quarter']).reindex(pd.MultiIndex.from_product([valid,range(1,5)],names=['repository','quarter']),fill_value=0)
    for m in ('commits','churn'): q[m+'_share_pct']=100*ratio(q[m],q.groupby(level=0)[m].transform('sum'))
    q['churn_per_nonmerge']=ratio(q.churn,q.nonmerge); export('RQ1_file_quarters',q.reset_index())
    qm=q.groupby('quarter')[['commits_share_pct','churn_share_pct','churn_per_nonmerge']].mean().reset_index(); export('RQ1_file_summary',qm)
    # RQ2: contributor shares and shared paths, including zero-code contributors.
    a=aggregate(['repository','contributor_id']); a['commit_share_pct']=100*ratio(a.commits,a.groupby(level=0).commits.transform('sum')); a['code_share_pct']=100*ratio(a.churn,a.groupby(level=0).churn.transform('sum'))
    export('RQ2_file_contributors',a.reset_index())
    p['top_code_share_pct']=a.groupby(level=0).code_share_pct.max(); p['code_gini']=a.groupby(level=0).churn.apply(lambda x:gini(list(x)) if x.sum()>0 else np.nan)
    p['shared_file_pct']=f.groupby(['repository','filename']).contributor_id.nunique().groupby(level=0).apply(lambda x:100*(x>1).mean())
    export('RQ2_file_projects',p.reset_index()[['repository','team','top_contributor_share_pct','top_code_share_pct','code_gini','shared_file_pct']])
    # File-touch counts, not lines, for asset categories; each changed path per commit is one touch.
    for keys,name in [(['repository','quarter'],'RQ1_file_types'),(['repository','contributor_id'],'RQ2_file_types'),(['repository','engine'],'RQ4_file_types')]:
        t=f.groupby(keys+['category']).size().rename('file_touches').reset_index(); t['share_pct']=100*t.file_touches/t.groupby(keys).file_touches.transform('sum'); export(name,t)
    # RQ3 and RQ4: identical project metrics, different grouping.
    p=p.join(aggregate('repository')); p['code_per_day']=ratio(p.churn,p.days); p['code_per_contributor_day']=ratio(p.churn,p.days*p.team); p['code_per_nonmerge']=ratio(p.churn,p.nonmerge); p['merge_share_pct']=100*ratio(p.merges,p.commits); p['commits_per_day']=ratio(p.commits,p.days); p['commits_per_contributor_day']=ratio(p.commits,p.days*p.team)
    p['team_group']=np.select([p.team==1,p.team<=3],['Solo','2-3'],default='4+')
    metrics=['team','days','commits_per_day','commits_per_contributor_day','code_per_day','code_per_contributor_day','code_per_nonmerge','merge_share_pct','top_code_share_pct','shared_file_pct']
    export('RQ3_RQ4_file_projects',p.reset_index()); describe(p,'team_group',metrics,'RQ3_file_summary'); describe(p,'engine',metrics,'RQ4_file_summary')
    stats=[]
    for m in metrics[2:]:
        z=p[['team',m]].dropna(); rho,pval=spearmanr(z.team,z[m]) if len(z)>2 and z.team.nunique()>1 and z[m].nunique()>1 else (np.nan,np.nan); stats.append(dict(metric=m,n=len(z),rho=rho,p_value=pval))
    export('RQ3_file_correlations',pd.DataFrame(stats))
    print('File-level analysis complete for covered repositories. Review file_coverage.csv before interpretation.')



def project_size_analysis(out, summaries, raw):
    """Measure tracked project snapshots, not cumulative churn. Requires Git."""
    import subprocess
    import shutil
    import pandas as pd
    import numpy as np
    import statsmodels.formula.api as smf
    from scipy.stats import spearmanr
    if not shutil.which('git'):
        raise RuntimeError('Git is required: conda install -c conda-forge git')
    cache = out / 'snapshot_git_cache'; cache.mkdir(exist_ok=True)
    env = dict(os.environ, GIT_TERMINAL_PROMPT='0', GIT_LFS_SKIP_SMUDGE='1')
    def git(path, *args):
        cmd = ['git'] + (['--git-dir', str(path)] if path else []) + list(args)
        result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env, timeout=900)
        if result.returncode:
            raise RuntimeError(result.stderr.decode('utf-8', 'replace')[-500:])
        return result.stdout
    tips = {}
    for c in raw: tips.setdefault(c['repository'], c['sha'])
    fields = ['loc','source_files','graphics','audio','scenes','assets']
    def snapshot(path, sha, memo):
        counts = dict.fromkeys(fields, 0)
        if not sha: return counts
        for entry in git(path, 'ls-tree','-r','-z',sha).split(b'\0'):
            if not entry: continue
            meta, filename = entry.split(b'\t',1)
            mode, kind, oid = meta.decode().split()
            if kind != 'blob' or mode == '120000': continue
            name = filename.decode('utf-8','replace'); cat = category(name)
            if cat == 'Programming':
                if oid not in memo:
                    data = git(path,'cat-file','blob',oid)
                    if b'\0' in data or data.startswith(b'version https://git-lfs.github.com/spec/v1'):
                        raise ValueError('Non-text or LFS source file: '+name)
                    memo[oid] = len(data.splitlines())
                counts['loc'] += memo[oid]; counts['source_files'] += 1
            elif cat == 'Graphics': counts['graphics'] += 1
            elif cat == 'Audio': counts['audio'] += 1
            elif cat != 'Excluded' and Path(name.lower()).suffix in {'.unity','.tscn','.umap'}: counts['scenes'] += 1
            elif cat != 'Excluded' and name.lower().endswith('.yy') and '/rooms/' in '/'+name.lower(): counts['scenes'] += 1
        counts['assets'] = counts['graphics'] + counts['audio']
        return counts
    rows=[]; errors=[]
    for i,r in enumerate(summaries,1):
        repo=r['repository']; print(f'Snapshots {i}/{len(summaries)}: {repo}',flush=True)
        try:
            if not re.fullmatch(r'[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+',repo): raise ValueError('Invalid repository name')
            tip=tips[repo]
            if not re.fullmatch(r'[0-9a-f]{40}',tip): raise ValueError('Invalid SHA')
            path=cache/(repo.replace('/','__')+'.git')
            if not path.exists():
                tmp=path.with_suffix('.partial')
                if tmp.exists(): shutil.rmtree(tmp)
                git(None,'clone','--bare','--no-tags','https://github.com/'+repo+'.git',str(tmp)); tmp.rename(path)
            try: git(path,'cat-file','-e',tip+'^{commit}')
            except RuntimeError: git(path,'fetch','--no-tags','origin',tip)
            history=[(sha,int(t)) for sha,t in (line.split() for line in git(path,'log','--first-parent','--format=%H %ct',tip).decode().splitlines())]
            start=int(dt.datetime.combine(parse_date(r['event_start']),dt.time.min,UTC).timestamp())
            end=int(dt.datetime.combine(parse_date(r['event_end'])+dt.timedelta(days=1),dt.time.min,UTC).timestamp())
            # First-parent history represents integrated states; committer dates approximate integration time.
            before=next((sha for sha,t in history if t<start),None)
            final=next((sha for sha,t in history if t<end),None)
            if not final: raise ValueError('No integrated snapshot by jam end')
            if any(history[j][1]<history[j+1][1] for j in range(len(history)-1)): raise ValueError('Non-monotonic first-parent committer timestamps')
            memo={}; a=snapshot(path,before,memo); b=snapshot(path,final,memo)
            d=float(r['jam_days']); n=float(r['active_contributors_during'])
            if d<=0 or n<=0: raise ValueError('Invalid duration or contributor count')
            row=dict(repository=repo,engine=r['engine'],days=d,team=n,initial_sha=before or '',final_sha=final,commits_per_day=float(r['commits_during'])/d,commits_per_contributor_day=float(r['commits_during'])/(d*n))
            for k in fields:
                row.update({f'initial_{k}':a[k],f'final_{k}':b[k],f'net_{k}':b[k]-a[k],f'net_{k}_per_day':(b[k]-a[k])/d,f'net_{k}_per_contributor_day':(b[k]-a[k])/(d*n)})
            rows.append(row)
        except (OSError,ValueError,RuntimeError,KeyError,subprocess.TimeoutExpired) as exc: errors.append(dict(repository=repo,error=str(exc)))
        pd.DataFrame(rows).to_csv(out/'RQ3_snapshot_projects.csv',index=False)
        pd.DataFrame(errors,columns=['repository','error']).to_csv(out/'RQ3_snapshot_errors.csv',index=False)
    if not rows: return
    p=pd.DataFrame(rows)
    file_projects=out/'RQ3_RQ4_file_projects.csv'
    if file_projects.exists():
        f=pd.read_csv(file_projects)
        p=p.merge(f[['repository','code_per_day','code_per_contributor_day','code_per_nonmerge']],on='repository',how='left',validate='one_to_one')
    p['team_group']=np.select([p.team==1,p.team<=3],['Solo','2-3'],default='4+')
    p.to_csv(out/'RQ3_snapshot_projects.csv',index=False)
    metrics=['commits_per_day','commits_per_contributor_day']+[f'{prefix}_{k}' for k in fields for prefix in ('initial','final')]+[f'net_{k}{suffix}' for k in fields for suffix in ('_per_day','_per_contributor_day')]+[k for k in ['code_per_day','code_per_contributor_day','code_per_nonmerge'] if k in p]
    p.groupby('team_group')[metrics].agg(['count','median','mean','std']).stack(level=0).reset_index().to_csv(out/'RQ3_snapshot_summary.csv',index=False)
    # HC3 robust regression: signed growth can be negative; asinh preserves zero and sign.
    # Duration is freely estimated rather than assuming growth is proportional to days.
    results=[]; correlations=[]
    for m in metrics:
        z=p[['team',m]].dropna(); rho,pval=spearmanr(z.team,z[m]) if len(z)>2 and z.team.nunique()>1 and z[m].nunique()>1 else (np.nan,np.nan)
        correlations.append(dict(metric=m,n=len(z),rho=rho,p_value=pval))
        if m.startswith('initial_'): continue
        q=p.dropna(subset=[m]).copy(); q['engine_group']=q.engine.where(q.engine.isin(['Unity','Godot']),'Other'); q['y']=np.arcsinh(q[m]); q['log_team']=np.log(q.team); q['log_days']=np.log(q.days)
        formula='y ~ log_team + log_days + C(engine_group)'
        if m.startswith('final_') or m.startswith('net_'):
            k=next(k for k in sorted(fields,key=len,reverse=True) if m.startswith('final_'+k) or m.startswith('net_'+k)); q['baseline']=np.log1p(q['initial_'+k]); formula+=' + baseline'
        try:
            model=smf.ols(formula,q).fit(cov_type='HC3')
            if len(q)<15 or model.df_resid<5 or np.linalg.matrix_rank(model.model.exog)<model.model.exog.shape[1] or q.y.nunique()<2: raise ValueError('Insufficient variation or sample size')
            ci=model.conf_int().loc['log_team']; results.append(dict(metric=m,n=len(q),formula=formula,team_coefficient=model.params['log_team'],ci_lower=ci.iloc[0],ci_upper=ci.iloc[1],p_value=model.pvalues['log_team'],status='ok'))
        except (ValueError,KeyError,np.linalg.LinAlgError) as exc: results.append(dict(metric=m,n=len(q),formula=formula,status=str(exc)))
    pd.DataFrame(correlations).to_csv(out/'RQ3_snapshot_correlations.csv',index=False)
    pd.DataFrame(results).to_csv(out/'RQ3_duration_adjusted_models.csv',index=False)
    print(f'Snapshot coverage: {len(rows)}/{len(summaries)}. Review errors and duration-adjusted models.')


if __name__ == '__main__':
    main()
