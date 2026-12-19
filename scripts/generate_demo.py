"""Generate and validate a fictional brand's social media analytics snapshot."""
from pathlib import Path
from datetime import date,timedelta
import csv,json,random,collections,math,statistics

ROOT=Path(__file__).resolve().parents[1]
P=["Facebook","Instagram","Twitter","YouTube"]
T=["Image","Carousel","Reel","Story","Video","Text"]
TAGS=["#innovation","#productdemo","#evtechnology","#community","#sustainability","#launch","#design","#behindthescenes"]
START=date(2024,6,3)
WEEKS=50
END=START+timedelta(days=WEEKS*7-1)
CAMPAIGNS=[
 ("C01","Product Preview",START+timedelta(days=14),START+timedelta(days=69),"Awareness",9000),
 ("C02","Clean Mobility",START+timedelta(days=84),START+timedelta(days=139),"Engagement",12000),
 ("C03","Customer Stories",START+timedelta(days=154),START+timedelta(days=209),"Community",6500),
 ("C04","Innovation Week",START+timedelta(days=245),START+timedelta(days=300),"Traffic",10500),
]
def save(name,rows):
    with (ROOT/"data"/f"{name}.csv").open("w",newline="",encoding="utf-8") as f:
        w=csv.DictWriter(f,fieldnames=list(rows[0]));w.writeheader();w.writerows(rows)
def generate():
    rng=random.Random(42)
    posts=[]
    for i in range(1,301):
        platform=rng.choice(P); content=rng.choice(T)
        d=START+timedelta(days=rng.randrange(WEEKS*7))
        matches=[c for c in CAMPAIGNS if c[2]<=d<=c[3]]
        campaign=matches[0][0] if matches and rng.random()<.75 else "Organic"
        imp=rng.randint(900,38000)
        factor={"Image":.032,"Carousel":.044,"Reel":.054,"Story":.027,"Video":.048,"Text":.022}[content]
        factor*= {"Facebook":.85,"Instagram":1.18,"Twitter":.92,"YouTube":1.10}[platform]
        rate=max(.002,factor*rng.uniform(.45,1.7))
        likes=round(imp*rate*.72);shares=round(imp*rate*.18);comments=round(imp*rate*.10)
        reach=round(imp*rng.uniform(.50,.91));clicks=round(imp*rng.uniform(.004,.045))
        tags=rng.sample(TAGS,rng.choice([1,2,3]))
        if i==17:tags.append(tags[0].upper()) # intentional repeated token
        if i==42:imp=reach=likes=shares=comments=clicks=0 # undefined ratio
        posts.append({"Post_ID":f"P{i:04}","Platform":platform,"Date":d.isoformat(),"Content_Type":content,
                     "Likes":likes,"Shares":shares,"Comments":comments,"Impressions":imp,"Reach":reach,"Clicks":clicks,
                     "Campaign_ID":campaign,"Hashtags":";".join(tags)})
    # Intentional defects: exact duplicate and negative impressions; documented exclusions.
    posts.append(posts[4].copy())
    posts.append({**posts[5],"Post_ID":"P_BAD","Impressions":-1})
    weekly=[]
    balances=dict(zip(P,[68000,94000,73000,52000]))
    for k in range(WEEKS):
        for p in P:
            new=rng.randint(180,1100);unfollows=rng.randint(60,330)
            opening=balances[p];closing=opening+new-unfollows;balances[p]=closing
            weekly.append({"Week_Start":(START+timedelta(weeks=k)).isoformat(),"Platform":p,"Opening_Followers":opening,
                 "New_Followers":new,"Unfollows":unfollows,"Closing_Followers":closing,"Ad_Spend":rng.randint(150,2300)})
    campaigns=[dict(Campaign_ID=c[0],Campaign_Name=c[1],Start_Date=c[2].isoformat(),End_Date=c[3].isoformat(),Objective=c[4],Budget=c[5]) for c in CAMPAIGNS]
    return posts,weekly,campaigns

def clean(posts,weekly,campaigns):
    byid={};duplicates=0;bad=0;tag_duplicates=0;bridge=[];cleaned=[]
    campaign_index={r["Campaign_ID"]:r for r in campaigns}
    for p in posts:
        id=p["Post_ID"]
        if id in byid:
            if p!=byid[id]:raise ValueError("Conflicting duplicate post")
            duplicates+=1;continue
        byid[id]=p
        counts=[p[k] for k in ["Likes","Shares","Comments","Impressions","Reach","Clicks"]]
        if any(v<0 for v in counts) or p["Reach"]>p["Impressions"] or p["Clicks"]>p["Impressions"]:
            bad+=1;continue
        if p["Platform"] not in P or p["Content_Type"] not in T:raise ValueError("Unknown platform or format")
        if p["Campaign_ID"]!="Organic":
            c=campaign_index[p["Campaign_ID"]]
            if not c["Start_Date"]<=p["Date"]<=c["End_Date"]:raise ValueError("Out of campaign window")
        tags=[t.strip().lower() for t in p["Hashtags"].split(";") if t.strip()]
        unique=sorted(set(tags));tag_duplicates+=len(tags)-len(unique)
        cleaned.append({**p,"Hashtags":";".join(unique)})
        bridge.extend({"Post_ID":id,"Hashtag":tag} for tag in unique)
    keys=set();last={}
    for r in weekly:
        key=(r["Platform"],r["Week_Start"])
        if key in keys:raise ValueError("Duplicate platform/week")
        keys.add(key);p=r["Platform"]
        if r["Closing_Followers"]!=r["Opening_Followers"]+r["New_Followers"]-r["Unfollows"]:raise ValueError("Follower balance mismatch")
        if p in last:
            previous=last[p]
            if r["Opening_Followers"]!=previous["Closing_Followers"] or date.fromisoformat(r["Week_Start"])-date.fromisoformat(previous["Week_Start"])!=timedelta(days=7):raise ValueError("Follower series gap")
        last[p]=r
    audit={"raw_posts":len(posts),"exact_duplicate_posts":duplicates,"invalid_metric_posts":bad,"clean_posts":len(cleaned),
           "duplicate_hashtag_tokens_removed":tag_duplicates,"zero_impression_posts":sum(p["Impressions"]==0 for p in cleaned),
           "platform_week_records":len(weekly),"campaigns":len(campaigns),"unique_post_hashtag_pairs":len(bridge)}
    return cleaned,bridge,audit

def engagement(r):return r["Likes"]+r["Shares"]+r["Comments"]
def aggregate(rows):
    imp=sum(r["Impressions"] for r in rows);eng=sum(engagement(r) for r in rows)
    return {"posts":len(rows),"impressions":imp,"engagements":eng,"engagement_rate":eng/imp if imp else None,
            "clicks":sum(r["Clicks"] for r in rows),"ctr":sum(r["Clicks"] for r in rows)/imp if imp else None}
def summarize(posts,weekly,campaigns,bridge,audit):
    idx={p["Post_ID"]:p for p in posts};bytag=collections.defaultdict(list)
    for r in bridge:bytag[r["Hashtag"]].append(idx[r["Post_ID"]])
    tags=[{"hashtag":tag,**aggregate(rows),"mean_engagement":sum(engagement(r) for r in rows)/len(rows)} for tag,rows in sorted(bytag.items())]
    cs=[]
    for c in campaigns:
        m=aggregate([r for r in posts if r["Campaign_ID"]==c["Campaign_ID"]])
        cs.append({"campaign":c["Campaign_Name"],"budget":c["Budget"],**m,"engagement_per_budget":m["engagements"]/c["Budget"],"clicks_per_budget":m["clicks"]/c["Budget"]})
    weeks=[]
    for w in sorted({r["Week_Start"] for r in weekly}):
        rows=[r for r in weekly if r["Week_Start"]==w]
        weeks.append({"week":w,"new":sum(r["New_Followers"] for r in rows),"unfollows":sum(r["Unfollows"] for r in rows),"spend":sum(r["Ad_Spend"] for r in rows)})
    r=statistics.correlation([r["spend"] for r in weeks],[r["new"] for r in weeks])
    peak=max(weeks,key=lambda r:r["new"])
    return {"synthetic":True,"start":START.isoformat(),"end":END.isoformat(),"audit":audit,"overall":aggregate(posts),
            "platforms":[{"platform":p,**aggregate([r for r in posts if r["Platform"]==p])} for p in P],
            "content_types":[{"content_type":c,**aggregate([r for r in posts if r["Content_Type"]==c])} for c in T],
            "campaigns":cs,"hashtags":tags,"weekly":weeks,"new_followers":sum(r["New_Followers"] for r in weekly),
            "unfollows":sum(r["Unfollows"] for r in weekly),"net_followers":sum(r["New_Followers"]-r["Unfollows"] for r in weekly),
            "peak_week":peak,"weekly_spend_new_followers_r2":r*r,
            "top10":[r["Post_ID"] for r in sorted([r for r in posts if r["Impressions"]>0],key=lambda r:(-engagement(r)/r["Impressions"],r["Post_ID"]))[:10]]}

def main():
    posts,weekly,campaigns=generate();cleaned,bridge,audit=clean(posts,weekly,campaigns)
    for name,rows in [("raw_posts",posts),("clean_posts",cleaned),("weekly",weekly),("campaigns",campaigns),("hashtag_bridge",bridge)]:save(name,rows)
    # JSON is a typed input to the workbook authoring script, while CSVs are public inputs.
    data={"posts":cleaned,"weekly":weekly,"campaigns":campaigns,"bridge":bridge,"audit":audit}
    (ROOT/"data/workbook_inputs.json").write_text(json.dumps(data,separators=(",",":"),allow_nan=False)+"\n",encoding="utf-8")
    summary=summarize(cleaned,weekly,campaigns,bridge,audit)
    (ROOT/"data/summary.json").write_text(json.dumps(summary,indent=2,allow_nan=False)+"\n",encoding="utf-8")
    print(json.dumps({k:summary[k] for k in ["audit","overall","new_followers","unfollows","net_followers","peak_week","weekly_spend_new_followers_r2","top10"]},indent=2))
if __name__=="__main__":main()
