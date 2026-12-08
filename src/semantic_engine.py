"""
Dense semantic retrieval engine using sentence-transformers/all-MiniLM-L6-v2 and FAISS.

Loads the model strictly from local cache first (local_files_only=True) for offline
reproducibility, encodes documents into 384-dimensional L2-normalized vectors, and
indexes them in faiss.IndexFlatIP for exact cosine similarity search.
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Sequence

import faiss
import numpy as np
from sentence_transformers import SentenceTransformer

from .ingestion import UnifiedDocument

MODEL_NAME = "sentence-transformers/all-MiniLM-L6-v2"


class SemanticEngine:
    """Dense vector retrieval engine backed by MiniLM-L6-v2 and FAISS IndexFlatIP."""

    def __init__(
        self,
        model_name: str = MODEL_NAME,
        cache_dir: Path | str | None = None,
        chunk_words: int = 180,
        chunk_overlap: int = 40,
    ) -> None:
        self.model_name = model_name
        self.cache_dir = Path(cache_dir) if cache_dir else None
        self.chunk_words = chunk_words
        self.chunk_overlap = chunk_overlap
        self.model = self._load_model(model_name)
        self.doc_ids: list[str] = []
        self.chunk_doc_ids: list[str] = []
        self.index: faiss.IndexFlatIP | None = None
        self.dimension: int = 384

    @staticmethod
    def _load_model(model_name: str) -> SentenceTransformer:
        """Load SentenceTransformer from local HuggingFace cache first, then fallback."""
        try:
            return SentenceTransformer(model_name, local_files_only=True)
        except OSError:
            return SentenceTransformer(model_name)

    @staticmethod
    def _chunk_text(text: str, chunk_words: int = 180, overlap: int = 40) -> list[str]:
        """Split long text into overlapping word-window passages for 256-token encoders."""
        words = text.split()
        if len(words) <= chunk_words:
            return [text]
        step = max(1, chunk_words - overlap)
        chunks: list[str] = []
        for i in range(0, len(words), step):
            chunks.append(" ".join(words[i : i + chunk_words]))
            if i + chunk_words >= len(words):
                break
        return chunks

    def _corpus_fingerprint(self, documents: Sequence[UnifiedDocument]) -> str:
        hasher = hashlib.sha256()
        hasher.update(self.model_name.encode("utf-8"))
        hasher.update(f"chunk={self.chunk_words}:{self.chunk_overlap}".encode("utf-8"))
        for d in documents:
            hasher.update(d.doc_id.encode("utf-8"))
            hasher.update(d.searchable_text.encode("utf-8"))
        return hasher.hexdigest()[:16]

    def build(self, documents: Sequence[UnifiedDocument], use_cache: bool = True) -> None:
        """Encode passage chunks into L2-normalized 384-d embeddings and build FAISS index."""
        self.doc_ids = [d.doc_id for d in documents]
        self.chunk_doc_ids = []
        if not documents:
            self.index = None
            return

        fp = self._corpus_fingerprint(documents)
        if use_cache and self.cache_dir:
            self.cache_dir.mkdir(parents=True, exist_ok=True)
            idx_file = self.cache_dir / f"faiss_{fp}.index"
            ids_file = self.cache_dir / f"faiss_{fp}_ids.json"
            if idx_file.exists() and ids_file.exists():
                cached_meta = json.loads(ids_file.read_text(encoding="utf-8"))
                if isinstance(cached_meta, dict) and cached_meta.get("doc_ids") == self.doc_ids:
                    self.chunk_doc_ids = cached_meta.get("chunk_doc_ids", [])
                    self.index = faiss.read_index(str(idx_file))
                    self.dimension = self.index.d
                    return

        texts: list[str] = []
        for d in documents:
            for chunk in self._chunk_text(d.searchable_text, self.chunk_words, self.chunk_overlap):
                texts.append(chunk)
                self.chunk_doc_ids.append(d.doc_id)

        embeddings = self.model.encode(
            texts,
            batch_size=32,
            normalize_embeddings=True,
            show_progress_bar=False,
        )
        vecs = np.asarray(embeddings, dtype=np.float32)
        self.dimension = int(vecs.shape[1])
        index = faiss.IndexFlatIP(self.dimension)
        index.add(vecs)
        self.index = index

        if use_cache and self.cache_dir:
            faiss.write_index(index, str(self.cache_dir / f"faiss_{fp}.index"))
            (self.cache_dir / f"faiss_{fp}_ids.json").write_text(
                json.dumps({"doc_ids": self.doc_ids, "chunk_doc_ids": self.chunk_doc_ids}),
                encoding="utf-8",
            )

    def search(self, query: str, top_k: int = 10) -> list[tuple[str, float]]:
        """Encode query and return top-k documents via MaxP passage aggregation."""
        if self.index is None or not self.chunk_doc_ids or not query.strip():
            return []
        q_emb = self.model.encode(
            [query],
            normalize_embeddings=True,
            show_progress_bar=False,
        )
        q_vec = np.asarray(q_emb, dtype=np.float32)
        n_chunks = len(self.chunk_doc_ids)
        k_chunks = n_chunks if top_k >= len(self.doc_ids) else min(n_chunks, max(top_k * 4, top_k + 32))
        scores, indices = self.index.search(q_vec, k_chunks)

        best_by_doc: dict[str, float] = {}
        for idx, score in zip(indices[0], scores[0]):
            if idx < 0:
                continue
            doc_id = self.chunk_doc_ids[int(idx)]
            val = float(score)
            if doc_id not in best_by_doc or val > best_by_doc[doc_id]:
                best_by_doc[doc_id] = val

        ranked = sorted(best_by_doc.items(), key=lambda x: (-x[1], x[0]))
        return [(doc_id, round(score, 6)) for doc_id, score in ranked[:top_k]]
