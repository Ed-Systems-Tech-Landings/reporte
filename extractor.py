"""
Extractor: lee social_listening_galletas_bolivia.xlsx y genera data.json
con todas las agregaciones que consume report.html.

Uso:
    python extractor.py

Salida:
    data.json (en el mismo directorio)
"""
import json
import math
from pathlib import Path

import pandas as pd

EXCEL_PATH = Path(__file__).parent / "social_listening_galletas_bolivia.xlsx"
OUTPUT_PATH = Path(__file__).parent / "data.json"

CONTEXTS = {
    "galletas": {
        "label": "Búsqueda 'Galletas'",
        "posts_sheet": "01_Posts_Keyword_Galletas",
        "comments_sheet": "02_Comments_Keyword_Galletas",
    },
    "mabels": {
        "label": "Mabel's",
        "posts_sheet": "03_Posts_Mabels",
        "comments_sheet": "04_Comments_Mabels",
    },
    "dia": {
        "label": "Día",
        "posts_sheet": "05_Posts_Dia",
        "comments_sheet": "06_Comments_Dia",
    },
}


def safe_num(v, default=0):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return default
    return v


def vc_to_dict(series, top=None, dropna=True):
    """value_counts → dict ordenado, opcionalmente top-N."""
    s = series.value_counts(dropna=dropna)
    if top:
        s = s.head(top)
    out = {}
    for k, v in s.items():
        if pd.isna(k):
            k = "n/a"
        out[str(k)] = int(v)
    return out


def build_kpis(posts, comments):
    n_posts = len(posts)
    n_comments = len(comments)
    eng_total = int(posts["publicacion.engagement"].sum())
    likes_avg = float(posts["publicacion.likes"].mean())
    er_avg = float(posts["publicacion.engagement_rate"].mean())
    er_median = float(posts["publicacion.engagement_rate"].median())
    reach_total = int(posts["publicacion.reach_estimado"].sum())
    sentiment = posts["publicacion.sentiment"].value_counts(normalize=True).to_dict()
    pct_pos = float(sentiment.get("POSITIVE", 0))
    pct_neg = float(sentiment.get("NEGATIVE", 0))
    pct_neu = float(sentiment.get("NEUTRAL", 0))
    pct_viral = float((posts["publicacion.engagement_rate"] > 0.12).mean())
    pct_question = float(comments["comentario.has_question"].mean())
    pct_complaint = float(comments["comentario.complaint_flag"].mean())
    pct_competitor = float(comments["comentario.mentions_competitor"].mean())
    purchase_intent_avg = float(comments["comentario.purchase_intent_score"].mean())
    response_time_median = float(comments["comentario.response_time_hours"].median())

    return {
        "n_posts": n_posts,
        "n_comments": n_comments,
        "engagement_total": eng_total,
        "likes_avg": round(likes_avg, 1),
        "er_avg": round(er_avg, 4),
        "er_median": round(er_median, 4),
        "reach_total": reach_total,
        "pct_positive": round(pct_pos, 4),
        "pct_negative": round(pct_neg, 4),
        "pct_neutral": round(pct_neu, 4),
        "pct_viral": round(pct_viral, 4),
        "pct_question": round(pct_question, 4),
        "pct_complaint": round(pct_complaint, 4),
        "pct_competitor": round(pct_competitor, 4),
        "purchase_intent_avg": round(purchase_intent_avg, 1),
        "response_time_median": round(response_time_median, 1),
    }


def build_distributions(posts, comments):
    return {
        "platform": vc_to_dict(posts["publicacion.source"]),
        "media_type": vc_to_dict(posts["publicacion.media_type"]),
        "tier": vc_to_dict(posts["publicacion.followers_tier"]),
        "creator_type": vc_to_dict(posts["publicacion.ai_creator_type"]),
        "scene_type": vc_to_dict(posts["publicacion.ai_video_scene_type"]),
        "emotion": vc_to_dict(posts["publicacion.ai_dominant_emotion"]),
        "topic_main_posts": vc_to_dict(posts["publicacion.topic_main"], top=10),
        "topic_main_comments": vc_to_dict(comments["comentario.topic_main"], top=10),
        "sentiment_posts": vc_to_dict(posts["publicacion.sentiment"]),
        "sentiment_comments": vc_to_dict(comments["comentario.sentiment"]),
        "paid_partnership": vc_to_dict(posts["publicacion.is_paid_partnership"]),
        "audio_type": vc_to_dict(posts["publicacion.ai_audio_type"]),
        "cta": vc_to_dict(posts["publicacion.ai_call_to_action"], top=10),
        "language": vc_to_dict(comments["comentario.language"]),
        "gender": vc_to_dict(comments["comentario.gender"]),
        "day_of_week": vc_to_dict(posts["publicacion.day_of_week"]),
    }


def build_er_by_tier(posts):
    """ER mediano por tier."""
    g = posts.groupby("publicacion.followers_tier")["publicacion.engagement_rate"]
    return {
        tier: round(float(g.get_group(tier).median()), 4)
        for tier in g.groups.keys()
    }


def build_engagement_by_dim(posts, dim, top=None):
    """Agregado de engagement por una dimensión categórica."""
    g = posts.groupby(dim).agg(
        n=("publicacion.id", "count"),
        eng_total=("publicacion.engagement", "sum"),
        eng_mean=("publicacion.engagement", "mean"),
        er_mean=("publicacion.engagement_rate", "mean"),
    ).reset_index()
    g = g.sort_values("eng_mean", ascending=False)
    if top:
        g = g.head(top)
    out = []
    for _, r in g.iterrows():
        out.append({
            "key": str(r[dim]),
            "n": int(r["n"]),
            "eng_total": int(r["eng_total"]),
            "eng_mean": round(float(r["eng_mean"]), 1),
            "er_mean": round(float(r["er_mean"]), 4),
        })
    return out


def build_top_posts(posts, by="publicacion.engagement", n=10):
    cols = [
        "publicacion.username", "publicacion.source", "publicacion.media_type",
        "publicacion.likes", "publicacion.comments", "publicacion.engagement",
        "publicacion.engagement_rate", "publicacion.topic_main",
        "publicacion.ai_video_scene_type", "publicacion.ai_creator_type",
        "publicacion.followers_tier", "publicacion.post_url", "publicacion.text",
    ]
    top = posts.nlargest(n, by)[cols].copy()
    out = []
    for _, r in top.iterrows():
        text = r["publicacion.text"]
        if pd.isna(text):
            text = ""
        text = str(text)[:160]
        out.append({
            "username": str(r["publicacion.username"]),
            "source": str(r["publicacion.source"]),
            "media_type": str(r["publicacion.media_type"]),
            "likes": int(safe_num(r["publicacion.likes"])),
            "comments": int(safe_num(r["publicacion.comments"])),
            "engagement": int(safe_num(r["publicacion.engagement"])),
            "er": round(float(safe_num(r["publicacion.engagement_rate"])), 4),
            "topic": str(r["publicacion.topic_main"]) if not pd.isna(r["publicacion.topic_main"]) else "n/a",
            "scene": str(r["publicacion.ai_video_scene_type"]) if not pd.isna(r["publicacion.ai_video_scene_type"]) else "n/a",
            "creator_type": str(r["publicacion.ai_creator_type"]) if not pd.isna(r["publicacion.ai_creator_type"]) else "n/a",
            "tier": str(r["publicacion.followers_tier"]) if not pd.isna(r["publicacion.followers_tier"]) else "n/a",
            "post_url": str(r["publicacion.post_url"]) if not pd.isna(r["publicacion.post_url"]) else "",
            "text": text,
        })
    return out


def build_top_creators(posts, n=10):
    """Top creators por efficiency_score."""
    g = posts.groupby("publicacion.username").agg(
        posts=("publicacion.id", "count"),
        eng_total=("publicacion.engagement", "sum"),
        er_mean=("publicacion.engagement_rate", "mean"),
        eff_mean=("publicacion.efficiency_score", "mean"),
        zscore_mean=("publicacion.engagement_rate_tier_zscore", "mean"),
        followers=("publicacion.followers", "max"),
        tier=("publicacion.followers_tier", "first"),
        creator_type=("publicacion.ai_creator_type", "first"),
    ).reset_index()
    g = g.sort_values("eff_mean", ascending=False).head(n)
    out = []
    for _, r in g.iterrows():
        out.append({
            "username": str(r["publicacion.username"]),
            "posts": int(r["posts"]),
            "followers": int(safe_num(r["followers"])),
            "tier": str(r["tier"]),
            "creator_type": str(r["creator_type"]),
            "eng_total": int(r["eng_total"]),
            "er_mean": round(float(r["er_mean"]), 4),
            "eff_mean": round(float(r["eff_mean"]), 3),
            "zscore_mean": round(float(r["zscore_mean"]), 3),
        })
    return out


def build_complaints(comments, n=10):
    """Top comentarios con complaint_flag=True por likes."""
    cols = [
        "comentario.username", "comentario.text", "comentario.likes",
        "comentario.sentiment", "comentario.topic_main", "comentario.source",
        "comentario.purchase_intent_score", "comentario.mentions_competitor",
    ]
    df = comments[comments["comentario.complaint_flag"] == True].copy()
    df = df.nlargest(n, "comentario.likes")[cols]
    out = []
    for _, r in df.iterrows():
        text = r["comentario.text"] if not pd.isna(r["comentario.text"]) else ""
        out.append({
            "username": str(r["comentario.username"]),
            "text": str(text)[:240],
            "likes": int(safe_num(r["comentario.likes"])),
            "sentiment": str(r["comentario.sentiment"]) if not pd.isna(r["comentario.sentiment"]) else "n/a",
            "topic": str(r["comentario.topic_main"]) if not pd.isna(r["comentario.topic_main"]) else "n/a",
            "source": str(r["comentario.source"]),
            "purchase_intent": int(safe_num(r["comentario.purchase_intent_score"])),
            "mentions_competitor": bool(r["comentario.mentions_competitor"]),
        })
    return out


def build_high_intent(comments, n=10):
    """Top comentarios con purchase_intent_score más alto."""
    cols = [
        "comentario.username", "comentario.text", "comentario.likes",
        "comentario.sentiment", "comentario.topic_main", "comentario.source",
        "comentario.purchase_intent_score",
    ]
    df = comments.nlargest(n, "comentario.purchase_intent_score")[cols]
    out = []
    for _, r in df.iterrows():
        text = r["comentario.text"] if not pd.isna(r["comentario.text"]) else ""
        out.append({
            "username": str(r["comentario.username"]),
            "text": str(text)[:240],
            "likes": int(safe_num(r["comentario.likes"])),
            "sentiment": str(r["comentario.sentiment"]) if not pd.isna(r["comentario.sentiment"]) else "n/a",
            "topic": str(r["comentario.topic_main"]) if not pd.isna(r["comentario.topic_main"]) else "n/a",
            "source": str(r["comentario.source"]),
            "purchase_intent": int(safe_num(r["comentario.purchase_intent_score"])),
        })
    return out


def build_hourly_pattern(posts):
    """Engagement promedio por hora del día."""
    g = posts.groupby("publicacion.hour_of_day").agg(
        n=("publicacion.id", "count"),
        eng_mean=("publicacion.engagement", "mean"),
    ).reset_index()
    return [
        {"hour": int(r["publicacion.hour_of_day"]), "n": int(r["n"]), "eng_mean": round(float(r["eng_mean"]), 1)}
        for _, r in g.iterrows()
    ]


def build_dow_pattern(posts):
    """Engagement promedio por día de la semana."""
    order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    g = posts.groupby("publicacion.day_of_week").agg(
        n=("publicacion.id", "count"),
        eng_mean=("publicacion.engagement", "mean"),
    ).reset_index()
    g["__order"] = g["publicacion.day_of_week"].apply(lambda x: order.index(x) if x in order else 99)
    g = g.sort_values("__order")
    return [
        {"dow": str(r["publicacion.day_of_week"]), "n": int(r["n"]), "eng_mean": round(float(r["eng_mean"]), 1)}
        for _, r in g.iterrows()
    ]


def build_paid_vs_organic(posts):
    g = posts.groupby("publicacion.is_paid_partnership").agg(
        n=("publicacion.id", "count"),
        er_mean=("publicacion.engagement_rate", "mean"),
        eng_mean=("publicacion.engagement", "mean"),
    ).reset_index()
    out = {}
    for _, r in g.iterrows():
        key = "paid" if r["publicacion.is_paid_partnership"] else "organic"
        out[key] = {
            "n": int(r["n"]),
            "er_mean": round(float(r["er_mean"]), 4),
            "eng_mean": round(float(r["eng_mean"]), 1),
        }
    return out


def build_response_time_buckets(comments):
    """Histograma de response_time_hours."""
    buckets = [(0, 6), (6, 12), (12, 24), (24, 48), (48, 96), (96, 168), (168, 9999)]
    labels = ["<6h", "6-12h", "12-24h", "24-48h", "2-4d", "4-7d", ">7d"]
    s = comments["comentario.response_time_hours"].dropna()
    out = []
    for (lo, hi), lab in zip(buckets, labels):
        out.append({"bucket": lab, "n": int(((s >= lo) & (s < hi)).sum())})
    return out


def build_complaint_topics(comments):
    df = comments[comments["comentario.complaint_flag"] == True]
    return vc_to_dict(df["comentario.topic_main"], top=8)


def build_context(name, cfg, xl):
    posts = pd.read_excel(xl, sheet_name=cfg["posts_sheet"])
    comments = pd.read_excel(xl, sheet_name=cfg["comments_sheet"])
    return {
        "label": cfg["label"],
        "kpis": build_kpis(posts, comments),
        "distributions": build_distributions(posts, comments),
        "er_by_tier": build_er_by_tier(posts),
        "eng_by_scene": build_engagement_by_dim(posts, "publicacion.ai_video_scene_type"),
        "eng_by_emotion": build_engagement_by_dim(posts, "publicacion.ai_dominant_emotion"),
        "eng_by_creator_type": build_engagement_by_dim(posts, "publicacion.ai_creator_type"),
        "eng_by_media_type": build_engagement_by_dim(posts, "publicacion.media_type"),
        "eng_by_platform": build_engagement_by_dim(posts, "publicacion.source"),
        "top_posts": build_top_posts(posts),
        "top_creators": build_top_creators(posts),
        "complaints": build_complaints(comments),
        "high_intent": build_high_intent(comments),
        "hourly": build_hourly_pattern(posts),
        "dow": build_dow_pattern(posts),
        "paid_vs_organic": build_paid_vs_organic(posts),
        "response_time_buckets": build_response_time_buckets(comments),
        "complaint_topics": build_complaint_topics(comments),
    }


def main():
    print(f"Leyendo {EXCEL_PATH.name}...")
    xl = pd.ExcelFile(EXCEL_PATH)
    output = {
        "meta": {
            "source_file": EXCEL_PATH.name,
            "generated_at": pd.Timestamp.now().isoformat(),
            "note": "Datos ficticios — generados para validar pipeline de social listening.",
        },
        "contexts": {},
    }
    for name, cfg in CONTEXTS.items():
        print(f"  Procesando {name}...")
        output["contexts"][name] = build_context(name, cfg, xl)

    OUTPUT_PATH.write_text(
        json.dumps(output, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"OK -> {OUTPUT_PATH.name} ({OUTPUT_PATH.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
