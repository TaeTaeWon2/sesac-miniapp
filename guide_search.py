"""주말 과제용 큐텐재팬 사용 안내 문단 검색."""

import asyncio
import math
from dataclasses import dataclass

import asyncpg
from langchain_upstage import UpstageEmbeddings

DOCUMENT_SCOPE = "sesac-miniapp-qoo10-weekend-v3"
DOCUMENT_TYPE = "앱 사용 안내"
DOCUMENT_NAME = "qoo10_skincare_guide.txt"

_SEARCH_SQL = """
    SELECT page, content, embedding <=> $1::text::vector AS distance
    FROM public.chunks
    WHERE company = $2
        AND doc_type = $3
        AND langchain_metadata->>'document_name' = $4
        AND embedding IS NOT NULL
    ORDER BY distance, page
    LIMIT $5
"""


@dataclass(frozen=True)
class GuideChunk:
    paragraph_number: int
    text: str
    distance: float


async def _fetch_chunks(db_url: str, vector: str, limit: int) -> list[GuideChunk]:
    connection = await asyncpg.connect(
        db_url, ssl="require", statement_cache_size=0, timeout=12, command_timeout=20
    )
    try:
        await connection.execute("SET search_path TO pg_catalog, public, extensions")
        rows = await connection.fetch(
            _SEARCH_SQL, vector, DOCUMENT_SCOPE, DOCUMENT_TYPE, DOCUMENT_NAME, limit
        )
    finally:
        await connection.close()

    return [
        GuideChunk(paragraph_number=row["page"], text=row["content"], distance=row["distance"])
        for row in rows
    ]


def search_guide(
    question: str, *, db_url: str, api_key: str, limit: int = 3
) -> list[GuideChunk]:
    """질문과 가까운 문단부터 번호, 원문, 코사인 거리를 돌려줍니다."""
    question = question.strip()
    if not question:
        raise ValueError("검색할 질문을 입력해 주세요.")
    if not db_url.strip() or not api_key.strip():
        raise ValueError("검색에 필요한 DB 연결과 임베딩 설정을 확인해 주세요.")
    if limit < 1:
        raise ValueError("검색할 문단 수는 1 이상이어야 합니다.")

    embeddings = UpstageEmbeddings(
        model="solar-embedding-2",
        base_url="https://api.upstage.ai/v1",
        api_key=api_key,
        max_retries=0,
        request_timeout=25,
    )
    try:
        values = embeddings.embed_query(question)
    except Exception:
        raise RuntimeError("질문 임베딩에 실패했습니다.") from None

    if len(values) != 1024 or not all(math.isfinite(value) for value in values):
        raise RuntimeError("질문 임베딩이 올바른 1024차원 벡터가 아닙니다.")

    vector = "[" + ",".join(str(value) for value in values) + "]"
    db_url = db_url.strip().replace("postgresql+asyncpg://", "postgresql://", 1)
    try:
        return asyncio.run(_fetch_chunks(db_url, vector, limit))
    except (asyncpg.PostgresError, OSError, ValueError):
        raise RuntimeError("Supabase 문단 검색에 실패했습니다.") from None
