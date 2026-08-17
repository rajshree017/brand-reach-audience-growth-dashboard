"""
Generates source data for the Brand Reach & Audience Growth Dashboard:
- audience_growth.csv : daily followers/reach/impressions per platform
"""
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

np.random.seed(33)

platforms = ["Instagram", "YouTube", "TikTok", "Facebook", "LinkedIn"]
start_date = datetime(2025, 1, 1)
n_days = 365

rows = []
base_followers = {"Instagram": 12000, "YouTube": 5000, "TikTok": 8000, "Facebook": 20000, "LinkedIn": 3000}
daily_growth_rate = {"Instagram": 0.0025, "YouTube": 0.0018, "TikTok": 0.004, "Facebook": 0.0006, "LinkedIn": 0.0022}

for platform in platforms:
    followers = base_followers[platform]
    for d in range(n_days):
        date = start_date + timedelta(days=d)
        noise = np.random.normal(1, 0.4)
        new_followers = max(0, int(followers * daily_growth_rate[platform] * noise))
        followers += new_followers
        reach = int(followers * np.random.uniform(0.25, 0.55))
        impressions = int(reach * np.random.uniform(1.2, 2.0))
        posts = np.random.choice([0, 1, 1, 2], p=[0.3, 0.4, 0.2, 0.1])

        rows.append({
            "date": date.strftime("%Y-%m-%d"),
            "platform": platform,
            "followers": followers,
            "new_followers": new_followers,
            "reach": reach,
            "impressions": impressions,
            "posts_published": posts,
        })

df = pd.DataFrame(rows)
df.to_csv("/home/claude/brand-reach-audience-growth-dashboard/data/audience_growth.csv", index=False)
print(f"audience_growth.csv: {len(df)} rows")
