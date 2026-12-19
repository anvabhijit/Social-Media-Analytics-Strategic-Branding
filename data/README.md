# Fictional social media analytics records

Seed 42, 50 Monday-start weeks from 2024-06-03 to 2025-05-18. This dataset was generated from scratch, not downloaded from a social platform. It contains no real brand records, account handles, personal identifiers, posts, or external links.

| File | Grain and purpose |
|---|---|
| raw_posts.csv | 302 raw simulated post records including one exact duplicate and one invalid negative impression record |
| clean_posts.csv | 300 valid distinct post records; one post has zero impressions and undefined rates |
| weekly.csv | 200 unique platform/week rows across four platforms, one row per Monday per platform, with opening/new/unfollow/closing followers and simulated ad spend |
| campaigns.csv | Four fictional campaigns, with ID, name, date range, objective, planned budget |
| hashtag_bridge.csv | 598 unique post/tag pairs, lowercased and deduplicated within post |
| workbook_inputs.json | Typed clean inputs consumed by the optional workbook authoring script |
| summary.json | Independent aggregated metrics, cleaning audit, top ten posts and follower correlation |

All amount and budget figures use simulated currency units. Campaign budgets are plans, not attributed spend; weekly spend is separately simulated and must not be allocated to campaigns without an attribution model. Post impressions, reach and clicks are per-post observations, not unique platform-level audience counts. Reach and impressions cannot establish individual user retention.

The synthetic dataset deliberately introduces an exact duplicate, invalid metric row, repeated case-varied hashtag and a zero-impression row. Missing denominators are never treated as real zero rates. The source Excel workbook stays private.
