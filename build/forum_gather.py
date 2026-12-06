#!/usr/bin/env python3
"""Dump recent Leasehackr forum threads (public Discourse JSON) for posted_date fallbacks and new-sheet discovery.
Usage: python3 forum_gather.py --since 2026-11-15 --month december --out forum/threads.json [--tids 559196,543300,...]"""
import argparse, json, re, subprocess, time, urllib.parse
def get(url):
    for i in range(3):
        p = subprocess.run(['curl', '-s', '-A', 'Mozilla/5.0', url], capture_output=True, text=True)
        try: return json.loads(p.stdout)
        except Exception: time.sleep(4)
    return {}
SR = re.compile(r'docs\.google\.com/spreadsheets/d/(?:e/)?([A-Za-z0-9_-]{20,})')
def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--since', required=True); ap.add_argument('--month', required=True)
    ap.add_argument('--tids', default=''); ap.add_argument('--out', default='forum/threads.json'); a = ap.parse_args()
    topics = {t: {} for t in a.tids.split(',') if t}
    for q in [f"{a.month} docs.google.com after:{a.since}", f"{a.month} spreadsheet after:{a.since}", f"{a.month} sheet after:{a.since}",
              f"docs.google.com/spreadsheets after:{a.since}", f"{a.month} deals after:{a.since}", f"{a.month} specials after:{a.since}",
              f"{a.month[:3]} after:{a.since} broker"]:
        for page in (1, 2, 3):
            d = get("https://forum.leasehackr.com/search.json?" + urllib.parse.urlencode({'q': q, 'page': page}))
            for t in d.get('topics', []): topics[str(t['id'])] = t
            time.sleep(1)
    for c in (14, 15, 16, 17, 18, 19):
        for page in range(0, 3):
            d = get(f"https://forum.leasehackr.com/c/{c}.json?page={page}")
            for t in d.get('topic_list', {}).get('topics', []):
                if (t.get('last_posted_at') or '') >= a.since: topics[str(t['id'])] = t
            time.sleep(1)
    print('topics', len(topics), flush=True)
    out = {}
    for tid, t in topics.items():
        d = get(f"https://forum.leasehackr.com/t/{tid}.json")
        posts = d.get('post_stream', {}).get('posts', []); stream = d.get('post_stream', {}).get('stream', [])
        have = {x['id'] for x in posts}; tail = [p for p in stream[-20:] if p not in have]
        if tail:
            d2 = get(f"https://forum.leasehackr.com/t/{tid}/posts.json?" + '&'.join(f'post_ids[]={i}' for i in tail))
            posts += d2.get('post_stream', {}).get('posts', [])
        sheets = {}
        for p in posts:
            for m in SR.findall(p.get('cooked', '')): sheets.setdefault(m, []).append((p['username'], p['created_at'], p.get('updated_at')))
        out[tid] = {'title': d.get('title', t.get('title')), 'created_at': d.get('created_at'), 'last_posted_at': d.get('last_posted_at'),
                    'op': (d.get('details', {}).get('created_by') or {}).get('username'), 'category': d.get('category_id'), 'sheets': sheets,
                    'posts': [(p['username'], p['created_at'], re.sub('<[^>]+>', ' ', p['cooked'])[:1500]) for p in posts]}
        time.sleep(1.2)
    json.dump(out, open(a.out, 'w')); print('done', len(out))
if __name__ == '__main__': main()
