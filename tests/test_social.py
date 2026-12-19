import collections,json,sys,unittest
from pathlib import Path
from datetime import date
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/"scripts"))
from generate_demo import generate,clean,summarize,aggregate

class SocialTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        r,cls.weekly,cls.campaigns=generate()
        cls.posts,cls.bridge,cls.audit=clean(r,cls.weekly,cls.campaigns)
        cls.s=summarize(cls.posts,cls.weekly,cls.campaigns,cls.bridge,cls.audit)
    def test_cleaning(self):
        self.assertEqual(self.audit,{"raw_posts":302,"exact_duplicate_posts":1,"invalid_metric_posts":1,"clean_posts":300,"duplicate_hashtag_tokens_removed":1,"zero_impression_posts":1,"platform_week_records":200,"campaigns":4,"unique_post_hashtag_pairs":598})
        self.assertEqual(len({(r["Post_ID"],r["Hashtag"]) for r in self.bridge}),598)
    def test_weighted_rates(self):
        m=self.s["overall"]
        self.assertEqual(m["impressions"],6080808);self.assertEqual(m["engagements"],237112)
        self.assertAlmostEqual(m["engagement_rate"],237112/6080808)
        self.assertAlmostEqual(m["ctr"],151409/6080808)
        self.assertIsNone(aggregate([r for r in self.posts if r["Impressions"]==0])["engagement_rate"])
    def test_weekly_rollforward(self):
        self.assertEqual(self.s["net_followers"],81333)
        self.assertEqual(sum(r["New_Followers"] for r in self.weekly)-sum(r["Unfollows"] for r in self.weekly),81333)
        by=collections.defaultdict(list)
        for r in self.weekly:by[r["Platform"]].append(r)
        for rows in by.values():self.assertEqual(rows[-1]["Closing_Followers"]-rows[0]["Opening_Followers"],sum(r["New_Followers"]-r["Unfollows"] for r in rows))
    def test_campaigns_and_hashtags(self):
        self.assertLess(sum(c["posts"] for c in self.s["campaigns"]),300)
        self.assertEqual(sum(h["posts"] for h in self.s["hashtags"]),598)
        for c in self.s["campaigns"]:self.assertAlmostEqual(c["engagement_per_budget"],c["engagements"]/c["budget"])
    def test_reproducible_summary(self):
        self.assertEqual(self.s,json.loads((ROOT/"data/summary.json").read_text()))
    def test_workbook(self):
        # Read-only verification of the saved formula caches and Excel package.
        import openpyxl
        file=ROOT/"workbook/Social-Media-Analytics.xlsx"
        w=openpyxl.load_workbook(file,data_only=True,read_only=True)
        expected=self.s["overall"]
        vals=[300,expected["impressions"],expected["engagements"],expected["engagement_rate"],expected["clicks"],expected["ctr"],self.s["new_followers"],self.s["unfollows"],self.s["net_followers"],self.s["net_followers"]/287000]
        for i,a in enumerate(vals,7):self.assertAlmostEqual(w["Dashboard"][f"C{i}"].value,a)
        self.assertEqual([w["Content"][f"C{i}"].value for i in range(54,64)],self.s["top10"])
        self.assertAlmostEqual(w["Trends"]["C71"].value,self.s["weekly_spend_new_followers_r2"])
        self.assertEqual(w["Trends"]["C70"].value,self.s["peak_week"]["new"])
        self.assertEqual(w["Posts"]["O47"].value,"n.a.");self.assertIsNone(w["Posts"]["Q47"].value)
        self.assertEqual(sum(r[0].value!=0 for r in w["Weekly"].iter_rows(min_row=6,max_row=205,min_col=11,max_col=11)),0)
        for sheet in w:
            self.assertFalse(any(c.data_type=="e" for row in sheet for c in row))
        w.close()
        f=openpyxl.load_workbook(file,data_only=False,read_only=False)
        self.assertEqual(sum(len(s._charts) for s in f),3)
        self.assertEqual(f.calculation.calcMode,"autoNoTable")
        self.assertTrue(f.calculation.iterate)
        f.close()
if __name__=="__main__":unittest.main()
