import json,collections,sys
raw=json.load(open(sys.argv[1])); old=json.load(open(sys.argv[2])); brokers=sys.argv[3:] 
def key(r): return (r['broker'],r['source_tab'],r['model'],r['trim_description'],r['monthly_payment_usd'],r['term_mo'],r['msrp_usd'],r['miles_yr'])
for b in brokers:
    R=[r for r in raw if r['broker']==b]; O=[r for r in old if r['broker']==b]
    om=collections.defaultdict(list)
    for r in O: om[key(r)].append(r)
    miss=0; diffs=collections.Counter(); ex=[]
    for r in R:
        if om.get(key(r)):
            o=om[key(r)].pop(0)
            for k in o:
                if o[k]!=r.get(k):
                    diffs[k]+=1
                    if diffs[k]<=2: ex.append((k,o[k],r.get(k)))
        else: miss+=1
    left=sum(len(v) for v in om.values())
    print(f'== {b}: raw {len(R)} published {len(O)} | published rows not produced: {left} | raw not in published: {miss} | field diffs {dict(diffs)}')
    for e in ex: print('   ',e)
    for k,v in om.items():
        for o in v[:3]: print('   MISSING', k)
