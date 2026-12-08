"""
Automated document classification for unstructured SmartEdU files.

Benchmarks Multinomial Naive Bayes vs. Linear Support Vector Machine (LinearSVC)
using 5-fold stratified cross-validation on TF-IDF features.
"""

from __future__ import annotations

from typing import Any, Sequence

import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics import (
    accuracy_score,
    classification_report,
    confusion_matrix,
    f1_score,
)
from sklearn.model_selection import StratifiedKFold, cross_val_predict
from sklearn.naive_bayes import MultinomialNB
from sklearn.pipeline import Pipeline
from sklearn.svm import LinearSVC

from .ingestion import UnifiedDocument
from .preprocessing import TextPreprocessor


class AcademicDocumentClassifier:
    """Supervised text classifier categorizing documents into 4 SmartEdU document types."""

    def __init__(self, preprocessor: TextPreprocessor | None = None) -> None:
        self.preprocessor = preprocessor or TextPreprocessor()
        self.classes_: list[str] = []
        self.best_pipeline: Pipeline | None = None

    def _make_nb_pipeline(self) -> Pipeline:
        return Pipeline([
            ("tfidf", TfidfVectorizer(ngram_range=(1, 2), sublinear_tf=True)),
            ("clf", MultinomialNB(alpha=0.5)),
        ])

    def _make_svm_pipeline(self) -> Pipeline:
        return Pipeline([
            ("tfidf", TfidfVectorizer(ngram_range=(1, 2), sublinear_tf=True)),
            ("clf", LinearSVC(C=1.0, random_state=42)),
        ])

    def evaluate_and_fit(self, documents: Sequence[UnifiedDocument]) -> dict[str, Any]:
        """Run 5-fold stratified CV for Naive Bayes and Linear SVM, then fit best model."""
        texts = [self.preprocessor.process_to_string(f"{d.title} {d.body}") for d in documents]
        labels = [d.doc_type for d in documents]
        self.classes_ = sorted(set(labels))

        cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
        results: dict[str, Any] = {"classes": self.classes_, "models": {}}

        best_name = ""
        best_macro_f1 = -1.0

        # Evaluate Linear SVM first so exact Macro-F1 ties deterministically select
        # LinearSVC, which is better suited to high-dimensional sparse TF-IDF features (Joachims, 1998).
        for name, factory in (
            ("Linear SVM", self._make_svm_pipeline),
            ("Multinomial Naive Bayes", self._make_nb_pipeline),
        ):
            pipe = factory()
            preds = cross_val_predict(pipe, texts, labels, cv=cv)
            acc = round(float(accuracy_score(labels, preds)), 4)
            macro_f1 = round(float(f1_score(labels, preds, average="macro")), 4)
            report = classification_report(
                labels, preds, labels=self.classes_, output_dict=True, zero_division=0
            )
            cm = confusion_matrix(labels, preds, labels=self.classes_).tolist()

            per_class = {
                cls: {
                    "precision": round(float(report[cls]["precision"]), 4),
                    "recall": round(float(report[cls]["recall"]), 4),
                    "f1": round(float(report[cls]["f1-score"]), 4),
                    "support": int(report[cls]["support"]),
                }
                for cls in self.classes_
            }

            results["models"][name] = {
                "accuracy": acc,
                "macro_f1": macro_f1,
                "per_class": per_class,
                "confusion_matrix": cm,
            }

            if macro_f1 > best_macro_f1:
                best_macro_f1 = macro_f1
                best_name = name

        results["best_model"] = best_name
        self.best_pipeline = (
            self._make_svm_pipeline() if best_name == "Linear SVM" else self._make_nb_pipeline()
        )
        self.best_pipeline.fit(texts, labels)
        return results

    @staticmethod
    def _strip_format_headers(body: str) -> str:
        """Remove template/format header lines for body-only classification ablation."""
        prefixes = (
            "document id:", "policy ref:", "student:", "course:",
            "coursework id:", "course evaluation id:", "advisor & course note id:",
            "linked student:", "department:", "student rating:",
            "subject:", "from:", "to:",
        )
        kept = [
            line for line in body.splitlines()
            if not line.strip().lower().startswith(prefixes)
        ]
        return "\n".join(kept).strip()

    def evaluate_body_only_ablation(self, documents: Sequence[UnifiedDocument]) -> dict[str, Any]:
        """Run 5-fold stratified CV on body-only text with titles and format headers stripped."""
        texts = [self.preprocessor.process_to_string(self._strip_format_headers(d.body)) for d in documents]
        labels = [d.doc_type for d in documents]
        cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
        models_out: dict[str, dict[str, float]] = {}
        for name, factory in (
            ("Linear SVM", self._make_svm_pipeline),
            ("Multinomial Naive Bayes", self._make_nb_pipeline),
        ):
            preds = cross_val_predict(factory(), texts, labels, cv=cv)
            models_out[name] = {
                "accuracy": round(float(accuracy_score(labels, preds)), 4),
                "macro_f1": round(float(f1_score(labels, preds, average="macro")), 4),
            }
        return {
            "description": "Body-only (title and format headers stripped)",
            "models": models_out,
        }

    def predict(self, text: str) -> str:
        """Predict the academic document category for raw text."""
        if self.best_pipeline is None:
            raise RuntimeError("Classifier must be fitted before calling predict().")
        processed = self.preprocessor.process_to_string(text)
        return str(self.best_pipeline.predict([processed])[0])
