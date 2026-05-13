#!/usr/bin/env python3
"""
WC26 Daily Radar — Auto Runner
Calls Claude (Sonnet 4) with web search, gets structured JSON, passes to Excel formatter.

Usage:
  python run_radar.py
  python run_radar.py --date 2026-05-13
  python run_radar.py --output ./reports
"""

import os
import sys
import json
import argparse
import anthropic
from datetime import date
from pathlib import Path

# ── Config ──────────────────────────────────────────────────────────────────

MODEL = "claude-sonnet-4-20250514"
MAX_TOKENS = 16000
OUTPUT_DIR = Path("reports")

SYSTEM_PROMPT = """You are a senior digital intelligence analyst specialising in Southeast Asian sports media, 
influencer marketing, and FIFA World Cup 2026 content strategy. 

You have web search access. Always search before answering — prioritise results from the last 7 days.

You MUST respond with a single valid JSON object only. No markdown, no prose, no code fences.
The JSON must exactly match the schema provided in the user message.

Rules:
- Never fabricate follower counts. Use null or "needs native verification" when unknown.
- Gambling/logo status options: "Clean / low risk", "Watchlist", "Confirmed visible", 
  "Exclude pending legal review", "Not visually verified"
- Priority options: "High", "Medium", "Low"
- Emerging score: integer 1-5
- Be conservative on gambling risk flags
- Source every claim where possible"""

USER_PROMPT_TEMPLATE = """Run today's FIFA World Cup 2026 Viral Radar for Vietnam and Thailand.

Date: {today}
Region focus: Vietnam and Thailand
Platforms: TikTok, YouTube, Facebook, Google/Search
Date range: Last 7 days priority

Use web search to find the latest public information. 

Return ONLY a JSON object with this exact structure (no markdown, no explanation):

{{
  "report_date": "{today}",
  "executive_summary": {{
    "vn_top3": ["opportunity 1", "opportunity 2", "opportunity 3"],
    "th_top3": ["opportunity 1", "opportunity 2", "opportunity 3"],
    "biggest_risk": "string",
    "fastest_growing_theme": "string",
    "recommended_action_24h": "string"
  }},
  "viral_triggers": [
    {{
      "country": "Vietnam or Thailand",
      "trigger": "string",
      "platform": "string",
      "why_viral": "string",
      "evidence": "string",
      "content_angle": "string",
      "priority": "High|Medium|Low"
    }}
  ],
  "google_search_radar": [
    {{
      "country": "Vietnam or Thailand",
      "search_topic": "string",
      "local_query": "string (keep in original language)",
      "top_source": "string",
      "why_it_matters": "string",
      "suggested_headline": "string"
    }}
  ],
  "tiktok_kols": [
    {{
      "country": "Vietnam or Thailand",
      "handle": "string",
      "tier": "Nano|Micro|Mid-tier|Macro|Mega",
      "follower_range": "string or null",
      "content_type": "string",
      "wc26_relevance": "string",
      "emerging_score": 1,
      "gambling_status": "Clean / low risk|Watchlist|Confirmed visible|Exclude pending legal review|Not visually verified",
      "recommended_action": "string",
      "is_top10": false
    }}
  ],
  "emerging_kols": [
    {{
      "country": "Vietnam or Thailand",
      "handle": "string",
      "tier": "Nano|Micro|Mid-tier|Macro|Mega",
      "platform": "string",
      "why_emerging": "string",
      "best_content_angle": "string",
      "gambling_risk": "Clean / low risk|Watchlist|Confirmed visible|Exclude pending legal review|Not visually verified",
      "outreach_priority": "High|Medium|Low"
    }}
  ],
  "youtube_radar": [
    {{
      "country": "Vietnam or Thailand",
      "channel": "string",
      "tier": "Nano|Micro|Mid-tier|Macro|Mega",
      "video_topic": "string",
      "signal": "string",
      "wc26_angle": "string",
      "gambling_risk": "Clean / low risk|Watchlist|Confirmed visible|Exclude pending legal review|Not visually verified",
      "action": "string"
    }}
  ],
  "facebook_radar": [
    {{
      "country": "Vietnam or Thailand",
      "page_group": "string",
      "type": "string",
      "topic": "string",
      "viral_signal": "string",
      "gambling_risk": "Clean / low risk|Watchlist|Confirmed visible|Exclude pending legal review|Not visually verified",
      "action": "string"
    }}
  ],
  "hashtags": [
    {{
      "category": "Global FIFA|Vietnam|Thailand|Entertainment crossover|Gambling risk - monitor only",
      "hashtag": "string (keep in original language)",
      "platform": "string",
      "use_case": "string",
      "risk_level": "Low|Medium|High"
    }}
  ],
  "brand_safety_audit": [
    {{
      "country": "Vietnam or Thailand",
      "account": "string",
      "platform": "string",
      "risk_status": "Safe to monitor|Safe to approach after visual review|Needs compliance review|Exclude from paid activity|Not enough evidence",
      "what_to_check": "string",
      "evidence": "string",
      "recommendation": "string"
    }}
  ],
  "top_opportunities": [
    {{
      "priority_rank": 1,
      "country": "Vietnam or Thailand or Both",
      "opportunity": "string",
      "platform": "string",
      "suggested_content": "string",
      "kol_to_approach": "string",
      "risk_note": "string",
      "action_label": "Execute today|Monitor 24h|Visual-review|Watchlist"
    }}
  ],
  "final_shortlist": {{
    "vn_top10_monitor": ["handle1", "handle2", "handle3", "handle4", "handle5", "handle6", "handle7", "handle8", "handle9", "handle10"],
    "th_top10_monitor": ["handle1", "handle2", "handle3", "handle4", "handle5", "handle6", "handle7", "handle8", "handle9", "handle10"],
    "vn_top5_emerging": ["handle1", "handle2", "handle3", "handle4", "handle5"],
    "th_top5_emerging": ["handle1", "handle2", "handle3", "handle4", "handle5"],
    "top5_gambling_review": ["handle1", "handle2", "handle3", "handle4", "handle5"],
    "top10_hashtags_use": ["#tag1", "#tag2", "#tag3", "#tag4", "#tag5", "#tag6", "#tag7", "#tag8", "#tag9", "#tag10"],
    "top10_hashtags_monitor": ["#tag1", "#tag2", "#tag3", "#tag4", "#tag5", "#tag6", "#tag7", "#tag8", "#tag9", "#tag10"]
  }},
  "sources": [
    {{
      "claim": "string",
      "source": "string",
      "url": "string or null",
      "date": "string or null"
    }}
  ]
}}

Search for:
- Vietnam World Cup 2026 broadcast VTV VTVgo latest news
- Thailand World Cup 2026 broadcast rights NBTC latest
- TikTok Vietnam football KOL trending bong da
- Thailand football TikTok creators บอลโลก 2026
- Shakira Dai Dai World Cup song viral
- Vietnam Facebook football page trending
- Thailand gambling betting enforcement 2026

Include all Vietnamese/Thai hashtags in their original script.
Top opportunities list must have at least 10 items ordered by priority_rank.
TikTok KOL list: at least 15 accounts covering nano to mega tiers for both countries.
Mark is_top10=true for the top 10 most actionable TikTok KOLs overall."""


def run_radar(report_date: str, output_dir: Path) -> dict:
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])

    print(f"[{report_date}] Calling Claude with web search...")

    response = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        system=SYSTEM_PROMPT,
        tools=[{"type": "web_search_20250305", "name": "web_search"}],
        messages=[
            {
                "role": "user",
                "content": USER_PROMPT_TEMPLATE.format(today=report_date),
            }
        ],
    )

    # Extract text from all content blocks
    full_text = ""
    for block in response.content:
        if hasattr(block, "text"):
            full_text += block.text

    # Strip any accidental markdown fences
    clean = full_text.strip()
    if clean.startswith("```"):
        clean = clean.split("\n", 1)[1]
        if "```" in clean:
            clean = clean.rsplit("```", 1)[0]
    clean = clean.strip()

    data = json.loads(clean)
    print(f"[{report_date}] JSON parsed OK — {len(data.get('tiktok_kols', []))} TikTok KOLs, "
          f"{len(data.get('top_opportunities', []))} opportunities")

    # Save raw JSON for debugging
    output_dir.mkdir(parents=True, exist_ok=True)
    raw_path = output_dir / f"raw_{report_date}.json"
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"[{report_date}] Raw JSON saved → {raw_path}")

    return data


def main():
    parser = argparse.ArgumentParser(description="WC26 Daily Radar Runner")
    parser.add_argument("--date", default=str(date.today()), help="Report date YYYY-MM-DD")
    parser.add_argument("--output", default="reports", help="Output directory")
    args = parser.parse_args()

    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("ERROR: ANTHROPIC_API_KEY environment variable not set.")
        sys.exit(1)

    output_dir = Path(args.output)
    data = run_radar(args.date, output_dir)

    # Pass to Excel formatter
    from format_excel import build_excel
    excel_path = build_excel(data, args.date, output_dir)
    print(f"[{args.date}] ✅ Done → {excel_path}")


if __name__ == "__main__":
    main()
