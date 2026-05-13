import os
import json
import time
import threading
import anthropic
import streamlit as st
from datetime import date, datetime
from pathlib import Path
from format_excel import build_excel

# ── Page config ──────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="WC26 Viral Radar",
    page_icon="⚽",
    layout="wide",
)

# ── Styles ───────────────────────────────────────────────────────────────────

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700&display=swap');

html, body, [class*="css"] { font-family: 'Space Grotesk', sans-serif; }

.radar-title {
    font-size: 2.2rem; font-weight: 700; letter-spacing: -0.03em;
    background: linear-gradient(135deg, #FF6B00 0%, #FF9A3C 100%);
    -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    margin-bottom: 0;
}
.radar-sub { color: #888; font-size: 0.95rem; margin-top: 2px; }

.status-box {
    padding: 14px 18px; border-radius: 10px; font-size: 0.9rem;
    border-left: 4px solid;
}
.status-running { background: #FFF8F0; border-color: #FF6B00; color: #7B3100; }
.status-done    { background: #F0FFF4; border-color: #22C55E; color: #14532D; }
.status-error   { background: #FFF0F0; border-color: #EF4444; color: #7F1D1D; }
.status-idle    { background: #F8F8F8; border-color: #CCC;    color: #666;    }

.metric-card {
    background: #FAFAFA; border: 1px solid #EEE; border-radius: 10px;
    padding: 16px 20px; text-align: center;
}
.metric-num  { font-size: 2rem; font-weight: 700; color: #FF6B00; }
.metric-label{ font-size: 0.8rem; color: #888; margin-top: 2px; }

.log-box {
    background: #0F0F0F; color: #A8FF78; font-family: monospace;
    font-size: 0.78rem; padding: 14px; border-radius: 8px;
    height: 260px; overflow-y: auto; white-space: pre-wrap;
}

.kol-pill {
    display: inline-block; background: #FF6B0015; color: #FF6B00;
    border: 1px solid #FF6B0040; border-radius: 20px;
    padding: 3px 12px; font-size: 0.8rem; margin: 3px 2px;
}
.risk-high   { background: #FFF0F0; color: #B91C1C; border-color: #FCA5A5; }
.risk-watch  { background: #FFFBEB; color: #92400E; border-color: #FCD34D; }
.risk-clean  { background: #F0FFF4; color: #14532D; border-color: #86EFAC; }

div[data-testid="stButton"] > button {
    background: linear-gradient(135deg, #FF6B00, #FF9A3C);
    color: white; border: none; border-radius: 8px;
    font-weight: 600; font-size: 1rem; padding: 10px 32px;
    width: 100%; transition: opacity 0.2s;
}
div[data-testid="stButton"] > button:hover { opacity: 0.88; }
</style>
""", unsafe_allow_html=True)

# ── State init ───────────────────────────────────────────────────────────────

for k, v in {
    "running": False, "log": [], "data": None,
    "excel_bytes": None, "excel_name": None, "error": None,
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ── Prompt ───────────────────────────────────────────────────────────────────

SYSTEM = """You are a senior digital intelligence analyst specialising in Southeast Asian 
sports media and FIFA World Cup 2026 content strategy. Use web search before answering.
Respond ONLY with a valid JSON object — no markdown, no prose, no code fences."""

def build_prompt(report_date):
    return f"""Run today's FIFA World Cup 2026 Viral Radar for Vietnam and Thailand.
Date: {report_date}. Platforms: TikTok, YouTube, Facebook, Google/Search.
Prioritise results from the last 7 days. Use web search.

Return ONLY this JSON structure (no markdown):
{{
  "report_date": "{report_date}",
  "executive_summary": {{
    "vn_top3": ["opp1","opp2","opp3"],
    "th_top3": ["opp1","opp2","opp3"],
    "biggest_risk": "string",
    "fastest_growing_theme": "string",
    "recommended_action_24h": "string"
  }},
  "viral_triggers": [{{"country":"","trigger":"","platform":"","why_viral":"","evidence":"","content_angle":"","priority":"High|Medium|Low"}}],
  "google_search_radar": [{{"country":"","search_topic":"","local_query":"","top_source":"","why_it_matters":"","suggested_headline":""}}],
  "tiktok_kols": [{{"country":"","handle":"","tier":"Nano|Micro|Mid-tier|Macro|Mega","follower_range":"","content_type":"","wc26_relevance":"","emerging_score":1,"gambling_status":"Clean / low risk|Watchlist|Confirmed visible|Exclude pending legal review|Not visually verified","recommended_action":"","is_top10":false}}],
  "emerging_kols": [{{"country":"","handle":"","tier":"","platform":"","why_emerging":"","best_content_angle":"","gambling_risk":"","outreach_priority":"High|Medium|Low"}}],
  "youtube_radar": [{{"country":"","channel":"","tier":"","video_topic":"","signal":"","wc26_angle":"","gambling_risk":"","action":""}}],
  "facebook_radar": [{{"country":"","page_group":"","type":"","topic":"","viral_signal":"","gambling_risk":"","action":""}}],
  "hashtags": [{{"category":"Global FIFA|Vietnam|Thailand|Entertainment crossover|Gambling risk - monitor only","hashtag":"","platform":"","use_case":"","risk_level":"Low|Medium|High"}}],
  "brand_safety_audit": [{{"country":"","account":"","platform":"","risk_status":"Safe to monitor|Safe to approach after visual review|Needs compliance review|Exclude from paid activity|Not enough evidence","what_to_check":"","evidence":"","recommendation":""}}],
  "top_opportunities": [{{"priority_rank":1,"country":"","opportunity":"","platform":"","suggested_content":"","kol_to_approach":"","risk_note":"","action_label":"Execute today|Monitor 24h|Visual-review|Watchlist"}}],
  "final_shortlist": {{
    "vn_top10_monitor":[],"th_top10_monitor":[],"vn_top5_emerging":[],"th_top5_emerging":[],
    "top5_gambling_review":[],"top10_hashtags_use":[],"top10_hashtags_monitor":[]
  }},
  "sources": [{{"claim":"","source":"","url":"","date":""}}]
}}
Include at least 15 TikTok KOLs (nano to mega, both countries). Mark is_top10=true for top 10.
Include 10 top_opportunities ordered by priority_rank. Keep Vietnamese/Thai hashtags in original script."""


# ── Runner ───────────────────────────────────────────────────────────────────

def run_radar_thread(api_key: str, report_date: str):
    def log(msg):
        ts = datetime.now().strftime("%H:%M:%S")
        st.session_state.log.append(f"[{ts}] {msg}")

    try:
        st.session_state.running = True
        st.session_state.error = None
        st.session_state.data = None
        st.session_state.excel_bytes = None
        log("Starting radar — calling Claude with web search...")

        client = anthropic.Anthropic(api_key=api_key)
        response = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=16000,
            system=SYSTEM,
            tools=[{"type": "web_search_20250305", "name": "web_search"}],
            messages=[{"role": "user", "content": build_prompt(report_date)}],
        )

        log("API call complete — parsing response...")
        full_text = "".join(b.text for b in response.content if hasattr(b, "text"))
        clean = full_text.strip()
        if clean.startswith("```"):
            clean = clean.split("\n", 1)[1].rsplit("```", 1)[0]

        data = json.loads(clean.strip())
        st.session_state.data = data
        log(f"JSON parsed — {len(data.get('tiktok_kols', []))} KOLs, "
            f"{len(data.get('top_opportunities', []))} opportunities")

        log("Building Excel report...")
        out_dir = Path("reports")
        out_dir.mkdir(exist_ok=True)
        excel_path = build_excel(data, report_date, out_dir)

        with open(excel_path, "rb") as f:
            st.session_state.excel_bytes = f.read()
        st.session_state.excel_name = excel_path.name
        log(f"✅ Done — {excel_path.name} ready to download")

    except json.JSONDecodeError as e:
        st.session_state.error = f"JSON parse error: {e}"
        log(f"❌ JSON parse error: {e}")
    except Exception as e:
        st.session_state.error = str(e)
        log(f"❌ Error: {e}")
    finally:
        st.session_state.running = False


# ── UI ────────────────────────────────────────────────────────────────────────

st.markdown('<div class="radar-title">⚽ WC26 Viral Radar</div>', unsafe_allow_html=True)
st.markdown('<div class="radar-sub">Vietnam & Thailand · FIFA World Cup 2026 · Daily Intelligence</div>',
            unsafe_allow_html=True)
st.markdown("---")

# Sidebar config
with st.sidebar:
    st.markdown("### ⚙️ Configuration")
    api_key = st.text_input(
        "Anthropic API Key",
        type="password",
        value=os.environ.get("ANTHROPIC_API_KEY", ""),
        help="Get yours at console.anthropic.com",
    )
    report_date = st.date_input("Report date", value=date.today())
    st.markdown("---")
    st.markdown("### 📋 About")
    st.markdown("""
Runs daily at **10am** via GitHub Actions, or manually here.

Each run:
- Searches live web for VN & TH signals
- Identifies top KOLs, hashtags & triggers
- Flags gambling/brand-safety risks
- Exports formatted Excel with top-10 highlights
    """)

# Main layout
col_run, col_status = st.columns([1, 3])

with col_run:
    run_clicked = st.button(
        "▶ Run Today's Radar",
        disabled=st.session_state.running,
    )

with col_status:
    if st.session_state.running:
        st.markdown('<div class="status-box status-running">⏳ Radar running — searching web and building report…</div>',
                    unsafe_allow_html=True)
    elif st.session_state.error:
        st.markdown(f'<div class="status-box status-error">❌ {st.session_state.error}</div>',
                    unsafe_allow_html=True)
    elif st.session_state.excel_bytes:
        st.markdown('<div class="status-box status-done">✅ Report ready — download below</div>',
                    unsafe_allow_html=True)
    else:
        st.markdown('<div class="status-box status-idle">Click "Run Today\'s Radar" to start</div>',
                    unsafe_allow_html=True)

if run_clicked:
    if not api_key:
        st.error("Please enter your Anthropic API key in the sidebar.")
    else:
        t = threading.Thread(
            target=run_radar_thread,
            args=(api_key, str(report_date)),
            daemon=True,
        )
        t.start()
        st.rerun()

# Auto-refresh while running
if st.session_state.running:
    time.sleep(2)
    st.rerun()

# Live log
if st.session_state.log:
    st.markdown("#### 📡 Live log")
    log_text = "\n".join(st.session_state.log[-30:])
    st.markdown(f'<div class="log-box">{log_text}</div>', unsafe_allow_html=True)

# Download button
if st.session_state.excel_bytes:
    st.download_button(
        label=f"⬇️  Download {st.session_state.excel_name}",
        data=st.session_state.excel_bytes,
        file_name=st.session_state.excel_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# Results preview
data = st.session_state.data
if data:
    st.markdown("---")
    st.markdown("#### 📊 Today's snapshot")

    es = data.get("executive_summary", {})
    kols = data.get("tiktok_kols", [])
    opps = data.get("top_opportunities", [])
    hashtags = [h for h in data.get("hashtags", []) if "Gambling" not in h.get("category", "")]

    m1, m2, m3, m4 = st.columns(4)
    for col, num, label in [
        (m1, len(kols), "TikTok KOLs found"),
        (m2, len([k for k in kols if k.get("is_top10")]), "Top 10 KOLs"),
        (m3, len(opps), "Opportunities"),
        (m4, len(hashtags), "Hashtags"),
    ]:
        col.markdown(f"""
        <div class="metric-card">
            <div class="metric-num">{num}</div>
            <div class="metric-label">{label}</div>
        </div>""", unsafe_allow_html=True)

    st.markdown("&nbsp;")
    tab1, tab2, tab3, tab4 = st.tabs(["🚀 Top opportunities", "👥 Top 10 KOLs", "#️⃣ Hashtags", "⚠️ Brand safety"])

    with tab1:
        for o in sorted(opps, key=lambda x: x.get("priority_rank", 99)):
            label_colours = {
                "Execute today": "🔴", "Monitor 24h": "🟡",
                "Visual-review": "🔵", "Watchlist": "⬜",
            }
            icon = label_colours.get(o.get("action_label", ""), "⬜")
            with st.expander(f"{icon} #{o.get('priority_rank')} — {o.get('opportunity')} ({o.get('country')})"):
                st.markdown(f"**Platform:** {o.get('platform')}")
                st.markdown(f"**Content:** {o.get('suggested_content')}")
                st.markdown(f"**KOL to approach:** {o.get('kol_to_approach')}")
                st.markdown(f"**Risk:** {o.get('risk_note')}")

    with tab2:
        top10 = [k for k in kols if k.get("is_top10")]
        for k in top10:
            risk_class = {
                "Clean / low risk": "risk-clean",
                "Watchlist": "risk-watch",
                "Confirmed visible": "risk-high",
                "Exclude pending legal review": "risk-high",
            }.get(k.get("gambling_status", ""), "")
            st.markdown(
                f'**{k.get("handle")}** — {k.get("tier")} · {k.get("country")} · '
                f'<span class="kol-pill {risk_class}">{k.get("gambling_status")}</span><br>'
                f'<small>{k.get("wc26_relevance")}</small>',
                unsafe_allow_html=True,
            )
            st.markdown("---")

    with tab3:
        use_tags = [h for h in hashtags if h.get("risk_level") == "Low"]
        st.markdown("**Use in campaigns:**")
        st.markdown(" ".join(f'<span class="kol-pill">{h["hashtag"]}</span>'
                             for h in use_tags), unsafe_allow_html=True)
        st.markdown("&nbsp;")
        risk_tags = [h for h in data.get("hashtags", []) if "Gambling" in h.get("category", "")]
        if risk_tags:
            st.markdown("**Monitor only — do NOT use in paid:**")
            st.markdown(" ".join(f'<span class="kol-pill risk-high">{h["hashtag"]}</span>'
                                 for h in risk_tags), unsafe_allow_html=True)

    with tab4:
        audit = data.get("brand_safety_audit", [])
        exclude = [a for a in audit if "Exclude" in a.get("risk_status", "")]
        review  = [a for a in audit if "compliance" in a.get("risk_status", "").lower()]
        safe    = [a for a in audit if "Safe" in a.get("risk_status", "")]

        if exclude:
            st.error(f"**Exclude from paid activity ({len(exclude)}):** " +
                     ", ".join(a["account"] for a in exclude))
        if review:
            st.warning(f"**Needs compliance review ({len(review)}):** " +
                       ", ".join(a["account"] for a in review))
        if safe:
            st.success(f"**Safe to approach ({len(safe)}):** " +
                       ", ".join(a["account"] for a in safe))
