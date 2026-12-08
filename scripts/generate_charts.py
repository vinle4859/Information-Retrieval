"""
Generate 7 publication-grade figures (300 DPI) for the SmartEdU Academic IR report.

All numerical plots read strictly from data/evaluation/benchmark_results.json.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import numpy as np
import seaborn as sns

COURSEWORK_DIR = Path(__file__).resolve().parent.parent
BENCHMARK_PATH = COURSEWORK_DIR / "data" / "evaluation" / "benchmark_results.json"
FIGURES_DIR = COURSEWORK_DIR / "figures"

NAVY = "#0F2942"
TEAL = "#0D9488"
AMBER = "#D97706"
SLATE = "#64748B"
CORAL = "#E11D48"
BLUE = "#2563EB"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Segoe UI", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
})


def fig1_system_architecture() -> None:
    fig, ax = plt.subplots(figsize=(11, 6.4), dpi=300)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.4)
    ax.axis("off")

    ax.text(5.0, 6.08, "SmartEdU Hybrid Academic Information Retrieval Architecture",
            ha="center", va="center", fontsize=14, fontweight="bold", color=NAVY)

    layers = [
        (4.95, 0.85, "#E0F2FE", NAVY, "5. Presentation & Query Routing Layer",
         ["FastAPI REST Portal", "Unified Hybrid Search UI", "Structured SIS & XML Explorer", "Side-by-Side Method Comparator"]),
        (3.75, 0.95, "#CCFBF1", TEAL, "4. Retrieval, Ranking & Fusion Layer",
         ["Parameterized SQL + XPath", "Boolean Inverted Index", "TF-IDF VSM & Okapi BM25", "MiniLM-L6-v2 + FAISS", "Reciprocal Rank Fusion (k=20)"]),
        (2.55, 0.90, "#F1F5F9", BLUE, "3. Indexing & Cross-Modal Entity-Linking Layer",
         ["PorterStemmer + Academic IDs", "Field-Boosted Inverted Index", "384-d L2 Vector Store", "Student/Course Entity Linker"]),
        (1.35, 0.90, "#FEF3C7", AMBER, "2. Multi-Format Ingestion & ML Classification Layer",
         ["PyMuPDF (.pdf)", "python-docx (.docx)", "RFC-5322 (.eml) & UTF-8 (.txt)", "Linear SVM Auto-Classifier (5-Fold CV)"]),
        (0.20, 0.85, "#FEE2E2", CORAL, "1. Polyglot Data Sources",
         ["SQLite SIS (120 Students, 480 Enrollments, 960 Attendance)", "XML Course Catalog (16 Courses)", "80 Unstructured Docs (PDF, DOCX, EML, TXT)"]),
    ]

    for y, h, bg, border, title, items in layers:
        rect = mpatches.FancyBboxPatch((0.35, y), 9.3, h, boxstyle="round,pad=0.06,rounding_size=0.12",
                                       facecolor=bg, edgecolor=border, linewidth=1.6)
        ax.add_patch(rect)
        ax.text(0.55, y + h - 0.18, title, fontsize=10.5, fontweight="bold", color=NAVY, va="center")
        n = len(items)
        box_w = (8.9 - 0.18 * (n - 1)) / n
        for i, item in enumerate(items):
            bx = 0.55 + i * (box_w + 0.18)
            sub = mpatches.FancyBboxPatch((bx, y + 0.10), box_w, h - 0.42,
                                          boxstyle="round,pad=0.03,rounding_size=0.08",
                                          facecolor="#FFFFFF", edgecolor=border, linewidth=0.9)
            ax.add_patch(sub)
            ax.text(bx + box_w / 2, y + 0.10 + (h - 0.42) / 2, item,
                    ha="center", va="center", fontsize=8.0, color="#1E293B", fontweight="semibold", wrap=True)

    for y_arrow in (4.93, 3.73, 2.53, 1.33):
        ax.annotate("", xy=(5.0, y_arrow), xytext=(5.0, y_arrow - 0.25),
                    arrowprops=dict(arrowstyle="<->", color=NAVY, lw=1.4))

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig1_system_architecture.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig2_data_pipeline() -> None:
    fig, ax = plt.subplots(figsize=(11, 5.2), dpi=300)
    ax.set_xlim(0, 11)
    ax.set_ylim(0, 5.2)
    ax.axis("off")
    ax.text(5.5, 4.88, "Structured vs. Unstructured Ingestion, Preprocessing & Entity-Linking Pipeline",
            ha="center", va="center", fontsize=13.5, fontweight="bold", color=NAVY)

    def box(x, y, w, h, title, subtitle, fc, ec):
        p = mpatches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.05,rounding_size=0.1",
                                    facecolor=fc, edgecolor=ec, linewidth=1.5)
        ax.add_patch(p)
        ax.text(x + w / 2, y + h * 0.65, title, ha="center", va="center", fontsize=9.5, fontweight="bold", color=NAVY)
        ax.text(x + w / 2, y + h * 0.28, subtitle, ha="center", va="center", fontsize=8.0, color="#334155")

    # Left: Sources
    box(0.3, 3.3, 2.3, 1.0, "SQLite SIS", "Students, Grades, Attendance", "#E0F2FE", BLUE)
    box(0.3, 1.9, 2.3, 1.0, "XML Catalog", "Hierarchical Course Syllabi", "#CCFBF1", TEAL)
    box(0.3, 0.5, 2.3, 1.0, "Unstructured Files", "PDF, DOCX, EML, TXT (80)", "#FEF3C7", AMBER)

    # Middle: Processing
    box(3.2, 3.3, 2.5, 1.0, "Parameterized SQL", "B-Tree Indexed Queries", "#FFFFFF", BLUE)
    box(3.2, 1.9, 2.5, 1.0, "lxml XPath Engine", "Tree & Predicate Extraction", "#FFFFFF", TEAL)
    box(3.2, 0.5, 2.5, 1.0, "Format Parsers + SVM", "PyMuPDF, python-docx, EML, TXT", "#FFFFFF", AMBER)

    # Right: Unified Layer
    box(6.3, 1.8, 2.2, 1.3, "Entity Linker", "Join student_id & course_code\nAttach live GPA & Standing", "#F1F5F9", NAVY)
    box(9.0, 2.9, 1.7, 1.2, "Lexical Indexes", "Boolean, TF-IDF, BM25\n(PorterStemmer)", "#E0F2FE", NAVY)
    box(9.0, 0.8, 1.7, 1.2, "FAISS Index", "384-d MiniLM\nCosine Vectors", "#CCFBF1", TEAL)

    arrows = [
        ((2.66, 3.8), (3.14, 3.8)), ((2.66, 2.4), (3.14, 2.4)), ((2.66, 1.0), (3.14, 1.0)),
        ((5.76, 3.8), (6.24, 2.7)), ((5.76, 2.4), (6.24, 2.45)), ((5.76, 1.0), (6.24, 2.2)),
        ((8.56, 2.7), (8.94, 3.4)), ((8.56, 2.1), (8.94, 1.4)),
    ]
    for a, b in arrows:
        ax.annotate("", xy=b, xytext=a, arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.4))

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig2_data_pipeline.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig3_retrieval_effectiveness(data: dict) -> None:
    models = ["boolean", "tfidf", "bm25", "semantic", "hybrid"]
    labels = ["Boolean", "TF-IDF", "Okapi BM25", "Semantic\n(MiniLM)", "Hybrid RRF\n(BM25+Sem)"]
    metrics = [("map", "MAP"), ("mrr", "MRR"), ("ndcg5", "NDCG@5"), ("p5", "Precision@5"), ("r10", "Recall@10")]
    colors = [SLATE, BLUE, AMBER, TEAL, NAVY]

    x = np.arange(len(models))
    width = 0.15
    fig, ax = plt.subplots(figsize=(10.5, 5.4), dpi=300)

    ub = data["unstructured_benchmark"]
    for i, (mkey, mlabel) in enumerate(metrics):
        vals = [ub[m][mkey] for m in models]
        bars = ax.bar(x + (i - 2) * width, vals, width, label=mlabel, color=colors[i], edgecolor="white")
        for bar, v in zip(bars, vals):
            ax.text(bar.get_x() + bar.get_width() / 2, v + 0.012, f"{v:.2f}",
                    ha="center", va="bottom", fontsize=7.2, fontweight="bold", color="#1E293B")

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9.5, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 1.12)
    ax.set_ylabel("Score (0.0 – 1.0)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("Retrieval Effectiveness Across Unstructured Academic Queries (U1–U12)",
                 fontsize=12.5, fontweight="bold", color=NAVY, pad=12)
    ax.legend(frameon=True, ncol=5, loc="upper center", bbox_to_anchor=(0.5, -0.13), fontsize=9)
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig3_retrieval_effectiveness.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig4_precision_recall_curves(data: dict) -> None:
    recall_levels = [i / 10.0 for i in range(11)]
    styles = [
        ("boolean", "Boolean Index", SLATE, ":"),
        ("tfidf", "TF-IDF VSM", BLUE, "-."),
        ("bm25", "Okapi BM25", AMBER, "--"),
        ("semantic", "Semantic (MiniLM+FAISS)", TEAL, "-"),
        ("hybrid", "Hybrid RRF (BM25+Semantic)", NAVY, "-"),
    ]
    fig, ax = plt.subplots(figsize=(8.8, 5.2), dpi=300)
    ub = data["unstructured_benchmark"]
    for key, label, col, ls in styles:
        lw = 2.8 if key == "hybrid" else 2.0
        ax.plot(recall_levels, ub[key]["pr_curve_11pt"], label=f"{label} (MAP={ub[key]['map']:.3f})",
                color=col, linestyle=ls, linewidth=lw, marker="o", markersize=4.5)

    ax.set_xlabel("Interpolated Recall Level", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Interpolated Precision", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_title("11-Point Interpolated Precision–Recall Curves (U1–U12)",
                 fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_xlim(0, 1.02)
    ax.set_ylim(0, 1.05)
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.legend(loc="lower left", frameon=True, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig4_precision_recall_curves.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig5_structured_vs_unstructured(data: dict) -> None:
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.8, 5.1), dpi=300)

    # Panel A: Ranked NDCG@5 across query subtypes + Structured exact-set F1 reference line
    sub = data["unstructured_by_subtype"]
    hyb = data["cross_modal_hybrid_benchmark"]
    str_b = data["structured_benchmark"]

    categories = ["Exact/Keyword\n(U1–U4)", "Topical\n(U5–U8)", "Paraphrased\n(U9–U12)", "Cross-Modal\n(H1–H8)"]
    bm25_vals = [sub["Exact/Keyword"]["bm25"]["ndcg5"], sub["Topical"]["bm25"]["ndcg5"], sub["Semantic/Paraphrased"]["bm25"]["ndcg5"], hyb["bm25"]["ndcg5"]]
    sem_vals = [sub["Exact/Keyword"]["semantic"]["ndcg5"], sub["Topical"]["semantic"]["ndcg5"], sub["Semantic/Paraphrased"]["semantic"]["ndcg5"], hyb["semantic"]["ndcg5"]]
    hyb_vals = [sub["Exact/Keyword"]["hybrid"]["ndcg5"], sub["Topical"]["hybrid"]["ndcg5"], sub["Semantic/Paraphrased"]["hybrid"]["ndcg5"], hyb["hybrid"]["ndcg5"]]

    x = np.arange(len(categories))
    w = 0.24
    b1 = ax1.bar(x - w, bm25_vals, w, label="Okapi BM25", color=AMBER)
    b2 = ax1.bar(x, sem_vals, w, label="Semantic (FAISS)", color=TEAL)
    b3 = ax1.bar(x + w, hyb_vals, w, label="Hybrid RRF", color=NAVY)
    for bars in (b1, b2, b3):
        for bar in bars:
            v = bar.get_height()
            if 0.94 <= v < 1.0:
                ax1.text(bar.get_x() + bar.get_width() / 2, v - 0.025, f"{v:.2f}",
                         ha="center", va="top", fontsize=6.8, fontweight="bold", color="#FFFFFF")
            else:
                ax1.text(bar.get_x() + bar.get_width() / 2, v + 0.016, f"{v:.2f}",
                         ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="#1E293B")
    ax1.axhline(str_b["f1"], color=CORAL, linestyle="--", linewidth=1.4,
                label=f"Structured SQL+XML Exact Set (F1 = {str_b['f1']:.2f})")
    ax1.set_xticks(x)
    ax1.set_xticklabels(categories, fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 1.20)
    ax1.set_ylabel("NDCG@5 (Ranked) / F1 Ref.", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_title("(a) Effectiveness Across Modalities & Query Subtypes", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(fontsize=7.8, loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=2, frameon=True)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Panel B: Mean vs P95 Latency
    lat_labels = ["Structured\nSQL+XML", "Boolean", "TF-IDF", "BM25", "Semantic\n(FAISS)", "Hybrid\nRRF"]
    ub = data["unstructured_benchmark"]
    means = [str_b["mean_latency_ms"], ub["boolean"]["mean_latency_ms"], ub["tfidf"]["mean_latency_ms"],
             ub["bm25"]["mean_latency_ms"], ub["semantic"]["mean_latency_ms"], ub["hybrid"]["mean_latency_ms"]]
    p95s = [str_b["p95_latency_ms"], ub["boolean"]["p95_latency_ms"], ub["tfidf"]["p95_latency_ms"],
            ub["bm25"]["p95_latency_ms"], ub["semantic"]["p95_latency_ms"], ub["hybrid"]["p95_latency_ms"]]

    x2 = np.arange(len(lat_labels))
    ax2.bar(x2 - 0.18, means, 0.35, label="Mean Latency (ms)", color=TEAL)
    ax2.bar(x2 + 0.18, p95s, 0.35, label="P95 Latency (ms)", color=NAVY)
    for i, (m, p) in enumerate(zip(means, p95s)):
        ax2.text(i - 0.18, m + 0.35, f"{m:.1f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=TEAL)
        ax2.text(i + 0.18, p + 0.35, f"{p:.1f}", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color=NAVY)
    ax2.set_xticks(x2)
    ax2.set_xticklabels(lat_labels, fontsize=8.3, fontweight="bold", color=NAVY)
    ax2.set_ylim(0, max(p95s) * 1.24)
    ax2.set_ylabel("Query Latency (ms)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_title("(b) Query Latency Comparison (Mean vs. P95)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.legend(fontsize=8, loc="upper left", frameon=True)
    ax2.grid(axis="y", linestyle="--", alpha=0.35)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig5_structured_vs_unstructured.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig6_scalability_latency(data: dict) -> None:
    sc = data["scalability_benchmark"]
    docs = [r["num_docs"] for r in sc]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.5), dpi=300)

    series = [
        ("boolean", "Boolean", SLATE),
        ("tfidf", "TF-IDF", BLUE),
        ("bm25", "BM25", AMBER),
        ("semantic", "Semantic (FAISS)", TEAL),
        ("hybrid", "Hybrid RRF", NAVY),
    ]
    for key, label, col in series:
        ax1.plot(docs, [r["build_time_s"][key] for r in sc], marker="o", linewidth=2, label=label, color=col)
        ax2.plot(docs, [r["query_latency_ms"][key] for r in sc], marker="s", linewidth=2, label=label, color=col)

    ax1.set_title("(a) Index Build Time vs. Corpus Scale (1x–10x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xlabel("Unstructured Corpus Size (Documents)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("Build Time (seconds)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.grid(True, linestyle="--", alpha=0.35)
    ax1.legend(fontsize=8)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.set_title("(b) Median Query Latency vs. Corpus Scale (1x–10x)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_xlabel("Unstructured Corpus Size (Documents)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("Median Query Latency (ms)", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.grid(True, linestyle="--", alpha=0.35)
    ax2.legend(fontsize=8)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig6_scalability_latency.png", dpi=300, bbox_inches="tight")
    plt.close()


def fig7_classifier_confusion(data: dict) -> None:
    clf = data["classifier_benchmark"]
    classes = clf["classes"]
    short_cls = [c.replace("Advising ", "").replace("Course ", "") for c in classes]
    nb = clf["models"]["Multinomial Naive Bayes"]
    svm = clf["models"]["Linear SVM"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.0, 4.6), dpi=300)

    x = np.arange(len(classes))
    w = 0.34
    nb_f1 = [nb["per_class"][c]["f1"] for c in classes]
    svm_f1 = [svm["per_class"][c]["f1"] for c in classes]
    b_nb = ax1.bar(x - w / 2, nb_f1, w, label=f"Multinomial NB (Macro-F1={nb['macro_f1']:.3f})", color=TEAL)
    b_svm = ax1.bar(x + w / 2, svm_f1, w, label=f"Linear SVM (Macro-F1={svm['macro_f1']:.3f})", color=NAVY)
    for bars in (b_nb, b_svm):
        for bar in bars:
            v = bar.get_height()
            ax1.text(bar.get_x() + bar.get_width() / 2, v + 0.015, f"{v:.3f}",
                     ha="center", va="bottom", fontsize=7.2, fontweight="bold", color="#1E293B")
    ax1.set_xticks(x)
    ax1.set_xticklabels(short_cls, fontsize=8.8, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 1.15)
    ax1.set_ylabel("5-Fold CV F1 Score", fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_title("(a) Per-Class F1: Naive Bayes vs. Linear SVM", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.legend(fontsize=8, loc="upper center", bbox_to_anchor=(0.5, -0.15), ncol=2, frameon=True)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    cm = np.array(svm["confusion_matrix"])
    sns.heatmap(cm, annot=True, fmt="d", cmap="Blues", xticklabels=short_cls, yticklabels=short_cls, ax=ax2, cbar=False)
    ax2.set_title("(b) Linear SVM Confusion Matrix (n=80, 5-Fold CV)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax2.set_xlabel("Predicted Category", fontsize=9.5, fontweight="bold", color=NAVY)
    ax2.set_ylabel("True Category", fontsize=9.5, fontweight="bold", color=NAVY)

    plt.tight_layout()
    plt.savefig(FIGURES_DIR / "fig7_classifier_confusion.png", dpi=300, bbox_inches="tight")
    plt.close()


def main() -> None:
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)
    data = json.loads(BENCHMARK_PATH.read_text(encoding="utf-8"))
    fig1_system_architecture()
    fig2_data_pipeline()
    fig3_retrieval_effectiveness(data)
    fig4_precision_recall_curves(data)
    fig5_structured_vs_unstructured(data)
    fig6_scalability_latency(data)
    fig7_classifier_confusion(data)
    print("Generated all 7 figures in", FIGURES_DIR)


if __name__ == "__main__":
    main()
