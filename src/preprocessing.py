"""
Text preprocessing utilities for the SmartEdU IR System.

Uses regex tokenization preserving academic identifiers (e.g., STU-1014, CS301, SEC-402),
scikit-learn's built-in English stopword list, and NLTK PorterStemmer (100% offline).
"""

from __future__ import annotations

import re
from typing import Iterable

from nltk.stem import PorterStemmer
from sklearn.feature_extraction.text import ENGLISH_STOP_WORDS

ACADEMIC_TOKEN_RE = re.compile(r"[a-z]+-\d+|[a-z]+\d+|[a-z0-9]+")


class TextPreprocessor:
    """Offline-safe text normalizer, tokenizer, stopword filter, and stemmer."""

    def __init__(self, use_stemming: bool = True, remove_stopwords: bool = True) -> None:
        self.use_stemming = use_stemming
        self.remove_stopwords = remove_stopwords
        self.stemmer = PorterStemmer()
        self.stopwords = set(ENGLISH_STOP_WORDS)

    def tokenize_raw(self, text: str) -> list[str]:
        """Return lowercase tokens preserving hyphenated academic IDs and course codes."""
        if not text:
            return []
        return ACADEMIC_TOKEN_RE.findall(text.lower())

    def stem_token(self, token: str) -> str:
        """Stem a single token unless it is a structured alphanumeric ID."""
        if "-" in token or any(ch.isdigit() for ch in token):
            return token
        return self.stemmer.stem(token) if self.use_stemming else token

    def process(self, text: str) -> list[str]:
        """Tokenize, remove stopwords, and stem text for indexing and querying."""
        tokens = self.tokenize_raw(text)
        result: list[str] = []
        for tok in tokens:
            if self.remove_stopwords and tok in self.stopwords:
                continue
            result.append(self.stem_token(tok))
        return result

    def process_to_string(self, text: str) -> str:
        """Return space-joined normalized tokens for vectorizer pipelines."""
        return " ".join(self.process(text))

    def process_batch(self, texts: Iterable[str]) -> list[list[str]]:
        """Normalize an iterable of documents."""
        return [self.process(t) for t in texts]
