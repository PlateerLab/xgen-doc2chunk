"""Chunks and page/slide boundaries: page_end, respect_page_boundaries."""
import re

from xgen_doc2chunk.chunking.chunking import create_chunks

META = "<Document-Metadata>\n제목: 테스트\n</Document-Metadata>\n"
MARK = re.compile(r"\[Slide Number:\s*(\d+)\]")


def _deck(sizes):
    """Slides with the given body sizes (characters)."""
    parts = []
    for n, size in enumerate(sizes, 1):
        sentence = f"{n}번 슬라이드 내용입니다. "
        body = (sentence * (size // len(sentence) + 1))[:size]
        parts.append(f"[Slide Number: {n}]\n{body}")
    return META + "\n\n".join(parts)


def _body(chunk_text):
    return chunk_text.split("</Document-Metadata>")[-1].strip()


def _check_page_end(chunks):
    for c in chunks:
        assert c["page_end"] >= c["page_number"]
        marks = MARK.findall(_body(c["text"]))
        if marks:
            assert c["page_end"] == int(marks[-1])


def test_default_still_merges_small_slides():
    chunks = create_chunks(_deck([150] * 6), "pptx", chunk_size=500, chunk_overlap=50,
                           include_position_metadata=True)
    assert any(len(MARK.findall(c["text"])) >= 2 for c in chunks)
    assert any(c["page_end"] > c["page_number"] for c in chunks)
    _check_page_end(chunks)


def test_respect_page_boundaries_gives_one_slide_per_chunk():
    chunks = create_chunks(_deck([150] * 6), "pptx", chunk_size=500, chunk_overlap=50,
                           include_position_metadata=True, respect_page_boundaries=True)
    for c in chunks:
        body = _body(c["text"])
        assert len(MARK.findall(body)) == 1
        assert body.startswith("[Slide Number:")
        assert c["page_number"] == c["page_end"]
    assert [c["page_number"] for c in chunks] == [1, 2, 3, 4, 5, 6]


def test_large_slide_is_split_inside_the_slide():
    chunks = create_chunks(_deck([100, 4000, 100]), "pptx", chunk_size=500, chunk_overlap=50,
                           include_position_metadata=True, respect_page_boundaries=True)
    second = [c for c in chunks if c["page_number"] == 2]
    assert len(second) > 1
    for c in chunks:
        assert len(MARK.findall(_body(c["text"]))) <= 1
        assert c["page_number"] == c["page_end"]
    assert sorted({c["page_number"] for c in chunks}) == [1, 2, 3]


def test_small_last_slide_is_not_merged_into_the_previous_one():
    text = _deck([900, 10])
    merged = create_chunks(text, "pptx", chunk_size=500, chunk_overlap=0,
                           include_position_metadata=True)
    assert any(c["page_number"] == 1 and c["page_end"] == 2 for c in merged)

    kept = create_chunks(text, "pptx", chunk_size=500, chunk_overlap=0,
                         include_position_metadata=True, respect_page_boundaries=True)
    assert [(c["page_number"], c["page_end"]) for c in kept] == [(1, 1), (2, 2)]


def test_page_end_without_markers():
    chunks = create_chunks(META + "문장입니다. " * 400, "txt", chunk_size=500, chunk_overlap=50,
                           include_position_metadata=True, respect_page_boundaries=True)
    assert len(chunks) > 1
    assert all(c["page_number"] == c["page_end"] == 1 for c in chunks)


def test_chunk_text_passes_the_option(processor):
    text = _deck([150] * 4)
    chunks = processor.chunk_text(text, chunk_size=500, chunk_overlap=50, file_extension="pptx",
                                  include_position_metadata=True, respect_page_boundaries=True)
    assert [c["page_number"] for c in chunks] == [1, 2, 3, 4]
    plain = processor.chunk_text(text, chunk_size=500, chunk_overlap=50, file_extension="pptx")
    assert len(plain) < len(chunks)
