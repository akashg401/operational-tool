"""Local, zero-API-cost intent routing with the official SmolLM2 ONNX model.

Only fixed public model files are fetched. Inference runs in-process on CPU;
commands stay in memory, and the only globally cached data is the public model.
The model never extracts passenger fields, runs a command, or calls a tool.
"""
from __future__ import annotations

import hashlib
import os
from pathlib import Path
import tempfile
import threading
import time
import urllib.request

MODEL_ID = "HuggingFaceTB/SmolLM2-135M-Instruct"
MODEL_REVISION = "12fd25f77366fa6b3b4b768ec3050bf629380bac"
MODEL_LICENSE = "Apache-2.0"
MODEL_FILES = {
    "tokenizer.json": (2104556, "9ca9acddb6525a194ec8ac7a87f24fbba7232a9a15ffa1af0c1224fcd888e47c"),
    "onnx/model_int8.onnx": (137147867, "a7c33f9ef85d06734cc9d1f943f7e2ba57c77e769df727f4d3e217d9f672b0cc"),
}
ROUTES = ("intake", "report_merger", "policy", "split", "merge", "unknown")
# The LLM compares how likely the input request is for each tool. Natural
# descriptions avoid the small model's positional bias on A/B/C choices.
_TOOL_DESCRIPTIONS = {
    "intake": "Preparing passenger or traveller details, insurance intake forms, dates, formatting portal Excel upload files",
    "report_merger": "Combining multiple policy reports or spreadsheets into one Excel workbook",
    "policy": "Downloading issued insurance documents from policy links stored in spreadsheets",
    "split": "Splitting one combined policy or invoice PDF into separate files",
    "merge": "Merging several individual PDF documents together into one PDF",
    "unknown": "Unrelated tasks, unclear instructions, general conversation, reading policy terms, answering questions about coverage and exclusions, calculating premium, making payments, or communicating with clients",
}
_MIN_MARGIN_NATS = 0.65
_MAX_COMMAND_CHARS = 1000
_MAX_COMMAND_TOKENS = 120
_MAX_PROMPT_TOKENS = 320
_LOCK = threading.RLock()
_model = None
_failed_at: float | None = None
_RETRY_SECONDS = 300


def model_status() -> str:
    """Cheap UI status. Does not load weights or initiate network access."""
    if _model is not None:
        return "available"
    if _failed_at is not None:
        return "unavailable"
    return "not loaded"


def _cache_dir() -> Path:
    # One cache for fixed public artifacts across sessions, never for commands.
    return Path(os.environ.get("TOOLKIT_LLM_CACHE", str(Path(tempfile.gettempdir()) / "operations_toolkit_models"))) / MODEL_REVISION


def _verified(path: Path, size: int, sha256: str) -> bool:
    if not path.is_file() or path.stat().st_size != size:
        return False
    digest = hashlib.sha256()
    with path.open("rb") as src:
        for chunk in iter(lambda: src.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest() == sha256


def _model_file(relative_path: str) -> Path:
    size, expected_sha = MODEL_FILES[relative_path]
    cache = _cache_dir()
    cache.mkdir(parents=True, exist_ok=True)
    output = cache / Path(relative_path).name
    if _verified(output, size, expected_sha):
        return output
    if output.exists():
        output.unlink()
    # Fixed URL, pinned revision, size and hash. No auth, model endpoint or user data.
    url = f"https://huggingface.co/{MODEL_ID}/resolve/{MODEL_REVISION}/{relative_path}?download=true"
    fd, partial_name = tempfile.mkstemp(prefix="download_", suffix=".part", dir=cache)
    partial = Path(partial_name)
    started = time.monotonic()
    try:
        with os.fdopen(fd, "wb") as out, urllib.request.urlopen(url, timeout=20) as response:
            count, digest = 0, hashlib.sha256()
            while True:
                chunk = response.read(1024 * 1024)
                if not chunk:
                    break
                count += len(chunk)
                if count > size or time.monotonic() - started > 180:
                    raise ValueError("Unexpected model download size or duration")
                digest.update(chunk)
                out.write(chunk)
        if count != size or digest.hexdigest() != expected_sha:
            raise ValueError("Public model file integrity check failed")
        partial.replace(output)
        return output
    finally:
        partial.unlink(missing_ok=True)


def _load():
    import numpy as np
    import onnxruntime as ort
    from tokenizers import Tokenizer

    # Avoid any optional runtime telemetry and constrain CPU consumption.
    if hasattr(ort, "disable_telemetry_events"):
        ort.disable_telemetry_events()
    tokenizer = Tokenizer.from_file(str(_model_file("tokenizer.json")))
    weights = _model_file("onnx/model_int8.onnx")
    options = ort.SessionOptions()
    options.intra_op_num_threads = 2
    options.inter_op_num_threads = 1
    options.execution_mode = ort.ExecutionMode.ORT_SEQUENTIAL
    options.enable_cpu_mem_arena = False
    options.enable_mem_pattern = False
    options.log_severity_level = 3
    session = ort.InferenceSession(str(weights), sess_options=options, providers=["CPUExecutionProvider"])
    outputs = [output.name for output in session.get_outputs()]
    if "logits" not in outputs:
        raise ValueError("Pinned model does not provide logits")
    return tokenizer, session, np


def _get_model():
    global _model, _failed_at
    if _model is not None:
        return _model
    if _failed_at is not None and time.monotonic() - _failed_at < _RETRY_SECONDS:
        return None
    try:
        _model = _load()
    except Exception:
        # Don't leak host configuration, paths, commands, or passenger information.
        _failed_at = time.monotonic()
        return None
    _failed_at = None
    return _model


def _command_ids(command: str, tokenizer) -> list[int]:
    # Treat a command purely as data. Strip role-control markers if pasted, and
    # refuse overlong commands rather than classify a request after truncation.
    text = command.strip().replace("<|", "< ").replace("|>", " >")
    text = " ".join(text.split())
    ids = tokenizer.encode(" " + text, add_special_tokens=False).ids
    return ids if 1 <= len(ids) <= _MAX_COMMAND_TOKENS else []


def _logits(model, input_ids: list[int]):
    tokenizer, session, np = model
    seq_len = len(input_ids)
    input_array = np.asarray([input_ids], dtype=np.int64)
    values = {
        "input_ids": input_array,
        "position_ids": np.arange(seq_len, dtype=np.int64)[None, :],
        "attention_mask": np.ones((1, seq_len), dtype=np.int64),
        "use_cache_branch": np.asarray([False], dtype=np.bool_),
        "cache_position": np.arange(seq_len, dtype=np.int64),
    }
    mapping = {}
    for info in session.get_inputs():
        if info.name in values:
            mapping[info.name] = values[info.name]
        elif info.name.startswith("past_key_values."):
            # SmolLM2-135M has three KV heads, dim 64, 30 layers. The first
            # forward pass has no past tokens and does not retain KV cache.
            if len(info.shape) != 4:
                raise ValueError("Unexpected KV cache shape")
            batch, heads, _, width = info.shape
            shape = (batch if isinstance(batch, int) else 1,
                     heads if isinstance(heads, int) else 3, 0,
                     width if isinstance(width, int) else 64)
            dtype = np.float16 if info.type == "tensor(float16)" else np.float32
            mapping[info.name] = np.empty(shape, dtype=dtype)
        else:
            raise ValueError("Unexpected input in pinned ONNX model")
    return session.run(["logits"], mapping)[0][0]


def _choose_route(scores: dict[str, float]) -> str:
    """Abstain on low-margin classifications or invalid score data."""
    if set(scores) != set(ROUTES):
        return "unknown"
    if not all(float("-inf") < value < float("inf") for value in scores.values()):
        return "unknown"
    ordered = sorted(scores, key=scores.get, reverse=True)
    winner, second = ordered[:2]
    if scores[winner] - scores[second] < _MIN_MARGIN_NATS:
        return "unknown"
    return winner


def _classify(model, command: str) -> str:
    """Constrained choice by class-conditional mean token log likelihood.

    For each of six fixed tool descriptions, score the probability of the same
    request tokens conditioned on that description. This invokes the actual
    causal LLM for each choice, not a regex or keyword lookup. Averaging over
    token log probabilities and rejecting small gaps avoids positional bias
    found in testing a direct A/B/C multiple-choice prompt.
    """
    tokenizer, _, np = model
    suffix = _command_ids(command, tokenizer)
    if not suffix:
        return "unknown"
    scores = {}
    for route, description in _TOOL_DESCRIPTIONS.items():
        prefix = tokenizer.encode(
            "Type of request: " + description + "\nExample request:",
            add_special_tokens=False,
        ).ids
        if len(prefix) + len(suffix) > _MAX_PROMPT_TOKENS:
            return "unknown"
        # Logit i predicts the next token. Keep only the positions that score
        # the user request to bound transient arrays; discard all activations
        # and logits before processing the next choice.
        all_logits = _logits(model, prefix + suffix)
        logits = all_logits[len(prefix) - 1:-1].astype(np.float64)
        del all_logits
        if not np.all(np.isfinite(logits)):
            return "unknown"
        maxima = logits.max(axis=-1)
        normalizers = np.log(np.exp(logits - maxima[:, None]).sum(axis=-1))
        observed = logits[np.arange(len(suffix)), suffix]
        scores[route] = float((observed - maxima - normalizers).mean())
    return _choose_route(scores)


def classify_local(command: str) -> str | None:
    """Return an allowed route, ``unknown`` (ask), or ``None`` (model unavailable).

    This is local inference, not a paid service. The UI may apply its existing
    deterministic fallback only when the model cannot be loaded/run.
    """
    if not isinstance(command, str) or not command.strip() or len(command) > _MAX_COMMAND_CHARS:
        return "unknown"
    global _model, _failed_at
    with _LOCK:
        model = _get_model()
        if model is None:
            return None
        try:
            return _classify(model, command)
        except Exception:
            # Incompatible runtime/model, resource pressure, etc. Avoid an
            # uncaught exception for the toolkit's user; deterministic fallback
            # is allowed while a retry is deferred to protect the free host.
            _model = None
            _failed_at = time.monotonic()
            return None
