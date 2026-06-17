import io
import os
import struct
import zipfile
import zlib
from xml.etree import ElementTree as ET

import docx
import olefile
import streamlit as st
from dotenv import load_dotenv
from openai import OpenAI
from pypdf import PdfReader

# .env 파일에서 환경변수 불러오기
load_dotenv()

# ── 모델 설정 (필요시 여기만 수정) ─────────────────────────────────────────
CHAT_MODEL = "gpt-5.4-nano"        # 일반 대화용 모델
WEB_SEARCH_MODEL = "gpt-5.4-nano"  # 웹검색용 모델

# 문서에서 모델에 넣을 최대 글자 수 (너무 길면 앞부분만 사용)
MAX_DOC_CHARS = 6000

# 한글 문서 텍스트 추출 실패 시 안내
HANGUL_FAIL_MSG = (
    "해당 한글 문서는 텍스트 추출이 어렵습니다. "
    "PDF 또는 DOCX로 변환 후 다시 업로드해주세요."
)

# 웹검색 답변 형식 지시문
WEB_SEARCH_INSTRUCTIONS = """검색 결과를 바탕으로 아래 형식에 맞춰 간결하게 한국어로 답하세요.

**요약**
- 핵심 내용을 5줄 이내로 정리

**조사 결과**
- 항목을 bullet point로 정리하고, 각 항목 끝에 참고 링크를 [출처](URL) 형식으로 붙이세요.

**내 프로젝트에 적용할 수 있는 점**
- 실용적인 제안 2개만 (그 이상 쓰지 마세요)

전체적으로 군더더기 없이 짧게 작성하세요."""

# 문서 기반 답변 지시문
DOC_INSTRUCTIONS = (
    "당신은 아래 [문서 내용]만을 근거로 답하는 도우미입니다. "
    "문서에 있는 정보만 사용하고, 문서에 없는 내용은 추측하지 마세요. "
    "문서에서 확인할 수 없으면 '업로드된 문서에서 확인하기 어렵습니다'라고만 답하세요. "
    "한국어로 간결하게 답하세요."
)


# ── 문서 텍스트 추출 함수 ──────────────────────────────────────────────────
def extract_pdf(data: bytes) -> str:
    reader = PdfReader(io.BytesIO(data))
    return "\n".join((page.extract_text() or "") for page in reader.pages).strip()


def extract_docx(data: bytes) -> str:
    document = docx.Document(io.BytesIO(data))
    return "\n".join(p.text for p in document.paragraphs).strip()


def extract_hwpx(data: bytes) -> str:
    """HWPX는 zip 안의 Contents/section*.xml에서 텍스트(<...:t>)를 모아 추출한다."""
    texts = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = sorted(
            n for n in z.namelist()
            if n.startswith("Contents/section") and n.endswith(".xml")
        )
        for name in names:
            root = ET.fromstring(z.read(name))
            for el in root.iter():
                tag = el.tag.split("}")[-1]  # 네임스페이스 제거
                if tag == "p":
                    texts.append("\n")
                elif tag == "t" and el.text:
                    texts.append(el.text)
    return "".join(texts).strip()


def extract_hwp(data: bytes) -> str:
    """HWP(5.0)는 OLE 구조. BodyText 섹션을 읽어 문단 텍스트 레코드만 추출한다."""
    ole = olefile.OleFileIO(io.BytesIO(data))
    try:
        header = ole.openstream("FileHeader").read()
        is_compressed = bool(header[36] & 1)

        sections = []
        for entry in ole.listdir():
            if len(entry) > 1 and entry[0] == "BodyText" and entry[1].startswith("Section"):
                sections.append((int(entry[1][len("Section"):]), entry))
        sections.sort()

        out = []
        for _, entry in sections:
            raw = ole.openstream(entry).read()
            body = zlib.decompress(raw, -15) if is_compressed else raw
            i, n = 0, len(body)
            while i + 4 <= n:
                val = struct.unpack_from("<I", body, i)[0]
                rec_type = val & 0x3FF
                rec_len = (val >> 20) & 0xFFF
                i += 4
                if rec_len == 0xFFF:  # 확장 길이
                    rec_len = struct.unpack_from("<I", body, i)[0]
                    i += 4
                if rec_type == 67:  # HWPTAG_PARA_TEXT
                    chunk = body[i:i + rec_len].decode("utf-16-le", errors="ignore")
                    chunk = "".join(c for c in chunk if c in "\n\t" or ord(c) >= 32)
                    out.append(chunk)
                i += rec_len
        return "\n".join(out).strip()
    finally:
        ole.close()


def extract_text(uploaded_file) -> str:
    """확장자에 맞는 추출기를 호출한다. 실패 시 예외를 발생시킨다."""
    data = uploaded_file.getvalue()
    ext = uploaded_file.name.rsplit(".", 1)[-1].lower()
    if ext == "pdf":
        return extract_pdf(data)
    if ext == "docx":
        return extract_docx(data)
    if ext == "hwpx":
        return extract_hwpx(data)
    if ext == "hwp":
        return extract_hwp(data)
    raise ValueError(f"지원하지 않는 형식입니다: .{ext}")

st.set_page_config(page_title="나의 AI 챗봇", layout="centered")

# ── 최소한의 화면 정돈 (군더더기 숨김 + 여백) ──────────────────────────────
st.markdown(
    """
    <style>
    #MainMenu, footer, [data-testid="stToolbar"] { visibility: hidden; }
    .block-container { max-width: 720px; padding-top: 2.5rem; }
    .empty { text-align: center; color: #9aa3af; padding: 3.5rem 0; }
    /* 모던한 디테일: 둥근 모서리 */
    .stButton button { border-radius: 10px; }
    [data-testid="stChatInput"] textarea { border-radius: 12px; }
    [data-testid="stSidebar"] { padding-top: 0.5rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ── 헤더 (제목 + 새 대화 버튼) ─────────────────────────────────────────────
title_col, button_col = st.columns([4, 1], vertical_alignment="center")
with title_col:
    st.title("나의 AI 챗봇")
    st.caption("질문을 입력하면 AI가 답변합니다.")
with button_col:
    clear_chat = st.button("새 대화", use_container_width=True)

st.divider()

# ── 사이드바 (서비스 설명 + 기능) ──────────────────────────────────────────
with st.sidebar:
    st.markdown("### 나의 AI 챗봇")
    st.markdown(
        "OpenAI 모델을 기반으로 한 대화형 도우미입니다.  \n"
        "궁금한 점을 자유롭게 물어보세요."
    )
    st.divider()

    st.markdown("**기능**")
    use_web_search = st.checkbox("웹검색 사용하기")
    st.caption(
        "켜면 웹을 검색해 최신 정보와 출처를 함께 제공합니다.  \n"
        "끄면 모델 지식만으로 빠르게 답합니다."
    )

    use_doc = st.checkbox("문서 기반 답변 사용하기")
    st.caption("켜고 문서를 올리면, 그 문서 내용만 근거로 답합니다.")

    uploaded_file = st.file_uploader(
        "문서 업로드",
        type=["pdf", "docx", "hwp", "hwpx"],
        help="PDF, DOCX, HWP, HWPX 형식을 지원합니다.",
    )

    # 업로드된 파일에서 텍스트 추출 (같은 파일은 한 번만 추출)
    if uploaded_file is not None:
        cache_key = f"{uploaded_file.name}:{uploaded_file.size}"
        if st.session_state.get("doc_key") != cache_key:
            ext = uploaded_file.name.rsplit(".", 1)[-1].lower()
            st.session_state.doc_key = cache_key
            st.session_state.doc_name = uploaded_file.name
            st.session_state.doc_ext = ext
            try:
                text = extract_text(uploaded_file)
            except Exception:
                text = ""
            # HWP/HWPX는 추출이 비면 실패로 간주
            st.session_state.doc_failed = (not text) and ext in ("hwp", "hwpx")
            st.session_state.doc_text = text

        # 추출 결과 안내
        if st.session_state.get("doc_failed"):
            st.warning(HANGUL_FAIL_MSG)
        else:
            st.success(
                f"**{st.session_state.doc_name}**  \n"
                f"형식: {st.session_state.doc_ext.upper()}  ·  "
                f"추출된 글자 수: {len(st.session_state.doc_text):,}자"
            )
    else:
        # 업로드 취소 시 상태 비우기
        for key in ("doc_key", "doc_name", "doc_ext", "doc_text", "doc_failed"):
            st.session_state.pop(key, None)

    st.divider()
    st.caption("Tip. 질문을 구체적으로 적을수록 답변이 정확해집니다.")

# ── API Key 확인 ───────────────────────────────────────────────────────────
api_key = os.getenv("OPENAI_API_KEY")
if not api_key:
    st.error(
        "OPENAI_API_KEY를 찾을 수 없습니다. "
        "프로젝트 폴더의 .env 파일에 OPENAI_API_KEY가 올바르게 저장되어 있는지 확인해주세요."
    )
    st.stop()

client = OpenAI(api_key=api_key)

# ── 대화 기록 초기화 ───────────────────────────────────────────────────────
if "messages" not in st.session_state or clear_chat:
    st.session_state.messages = []

# ── 지금까지의 대화 표시 ───────────────────────────────────────────────────
if not st.session_state.messages:
    st.markdown(
        '<div class="empty">메시지를 입력해 대화를 시작하세요.</div>',
        unsafe_allow_html=True,
    )

for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])


# ── 사용자 입력 처리 ───────────────────────────────────────────────────────
if prompt := st.chat_input("메시지를 입력하세요"):
    # 사용자 메시지 저장 및 표시
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    # AI 답변 생성
    with st.chat_message("assistant"):
        try:
            doc_text = st.session_state.get("doc_text", "")

            if use_doc:
                # 문서 기반 모드
                if st.session_state.get("doc_failed"):
                    answer = HANGUL_FAIL_MSG
                    st.markdown(answer)
                elif not doc_text.strip():
                    answer = "먼저 문서를 업로드해주세요."
                    st.markdown(answer)
                else:
                    # 문서가 길면 앞부분만 사용
                    snippet = doc_text[:MAX_DOC_CHARS]
                    system_prompt = f"{DOC_INSTRUCTIONS}\n\n[문서 내용]\n{snippet}"
                    messages = [{"role": "system", "content": system_prompt}]
                    messages += st.session_state.messages
                    with st.spinner("문서를 참고하는 중..."):
                        stream = client.chat.completions.create(
                            model=CHAT_MODEL,
                            messages=messages,
                            stream=True,
                        )
                        answer = st.write_stream(stream)

            elif use_web_search:
                # 웹검색 모드: Responses API의 web_search 도구 사용
                with st.spinner("웹을 검색하는 중..."):
                    response = client.responses.create(
                        model=WEB_SEARCH_MODEL,
                        tools=[{"type": "web_search"}],
                        instructions=WEB_SEARCH_INSTRUCTIONS,
                        input=st.session_state.messages,
                    )
                answer = response.output_text
                st.markdown(answer)

            else:
                # 기존 챗봇 모드: 스트리밍으로 실시간 출력
                stream = client.chat.completions.create(
                    model=CHAT_MODEL,
                    messages=st.session_state.messages,
                    stream=True,
                )
                answer = st.write_stream(stream)

            st.session_state.messages.append({"role": "assistant", "content": answer})
        except Exception as e:
            st.error(
                "답변을 생성하는 중 문제가 발생했습니다. "
                "잠시 후 다시 시도해주세요."
            )
            # 개발자용 상세 오류 (펼쳐서 확인 가능)
            with st.expander("자세한 오류 내용 보기"):
                st.write(str(e))
