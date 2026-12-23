
import streamlit as st
from collections.abc import Mapping


DEFAULT_USAGE = {
    "input_tokens": 0,
    "output_tokens": 0,
    "total_tokens": 0,
}


def _safe_int(value):
    """Convert token values safely to integers."""
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def extract_token_usage(response):
    """
    Extract token usage from common LangChain response formats.

    Supports:
    - response.usage_metadata
    - response.response_metadata["token_usage"]
    - response.response_metadata["usage"]
    - response.llm_output["token_usage"]
    """

    usage_sources = []

    usage_metadata = getattr(response, "usage_metadata", None)
    response_metadata = (
        getattr(response, "response_metadata", {}) or {}
    )
    llm_output = getattr(response, "llm_output", None) or {}

    if isinstance(usage_metadata, Mapping):
        usage_sources.append(usage_metadata)

    if isinstance(response_metadata, Mapping):
        for key in ("token_usage", "usage"):
            candidate = response_metadata.get(key)
            if isinstance(candidate, Mapping):
                usage_sources.append(candidate)

    if isinstance(llm_output, Mapping):
        candidate = llm_output.get("token_usage")
        if isinstance(candidate, Mapping):
            usage_sources.append(candidate)

    input_tokens = 0
    output_tokens = 0
    total_tokens = 0

    # Use the first available non-zero value for each field.
    for usage in usage_sources:

        if not input_tokens:
            input_tokens = _safe_int(
                usage.get(
                    "input_tokens",
                    usage.get("prompt_tokens", 0)
                )
            )

        if not output_tokens:
            output_tokens = _safe_int(
                usage.get(
                    "output_tokens",
                    usage.get("completion_tokens", 0)
                )
            )

        if not total_tokens:
            total_tokens = _safe_int(
                usage.get("total_tokens", 0)
            )

    if not total_tokens:
        total_tokens = input_tokens + output_tokens

    return {
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "total_tokens": total_tokens,
    }


def initialize_token_usage():

    if "token_usage" not in st.session_state:
        st.session_state["token_usage"] = {
            "RelevanceIQ": DEFAULT_USAGE.copy(),
            "AI Recommendations": DEFAULT_USAGE.copy(),
        }

    # Preserve existing counters and initialize missing modules.
    for module in ("RelevanceIQ", "AI Recommendations"):
        st.session_state["token_usage"].setdefault(
            module,
            DEFAULT_USAGE.copy()
        )

        for key in DEFAULT_USAGE:
            st.session_state["token_usage"][module].setdefault(
                key, 0
            )


def record_token_usage(response, module):
    """
    Add the usage of one completed LLM call to the module total.
    Call this immediately after llm.invoke().
    """

    initialize_token_usage()

    if module not in st.session_state["token_usage"]:
        raise ValueError(
            f"Unknown token tracking module: {module}"
        )

    usage = extract_token_usage(response)

    module_usage = st.session_state["token_usage"][module]

    module_usage["input_tokens"] += usage["input_tokens"]
    module_usage["output_tokens"] += usage["output_tokens"]
    module_usage["total_tokens"] += usage["total_tokens"]


def render_token_usage(module):

    initialize_token_usage()

    usage = st.session_state["token_usage"].get(
        module,
        DEFAULT_USAGE
    )

    st.markdown(f"### {module} - Token Usage")

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            "Input Tokens",
            f"{usage['input_tokens']:,}"
        )

    with col2:
        st.metric(
            "Output Tokens",
            f"{usage['output_tokens']:,}"
        )

    with col3:
        st.metric(
            "Total Tokens",
            f"{usage['total_tokens']:,}"
        )
