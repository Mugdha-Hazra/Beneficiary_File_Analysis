import json
import math
import re
import urllib.request
from collections import Counter


class AuditRAGIndex:
    """Builds a lightweight local retrieval index from analyse_file() output."""

    def __init__(self, result, policy_docs=None):
        self.result = result
        self.docs = []
        self.df = Counter()
        self._build(policy_docs or [])

    def _tokenize(self, text):
        return re.findall(r"[a-z0-9]{2,}", text.lower())

    def _build(self, policy_docs):
        rows = self.result["rows"]
        headers = self.result["headers"]
        kyc_col = self.result["kyc_column"]
        summary = self.result["summary"]
        entities = self.result["entities"]

        issues_by_row = {}
        for kind, row_ref, val, details in self.result["issues"]:
            for part in str(row_ref).split(","):
                part = part.strip()
                if part.isdigit():
                    issues_by_row.setdefault(int(part), []).append(f"{kind}: {val} ({details})")

        summary_lines = [f"{k}: {v}" for k, v in summary.items()]
        self._add_doc("summary-main", "Summary", "Audit summary | " + " | ".join(summary_lines))

        if entities:
            total_rows = max(len(rows), 1)
            entity_lines = [
                f"{label}: {count} ({count / total_rows:.1%})"
                for label, count in entities.most_common()
            ]
            self._add_doc("entities-main", "Entities", "Entity categories | " + ", ".join(entity_lines))

        for row_num, row in enumerate(rows, 2):
            pairs = [f"{h}: {v}" for h, v in zip(headers, row) if str(v).strip()]
            kyc = kyc_col[row_num - 2] if row_num - 2 < len(kyc_col) else ""
            row_issues = issues_by_row.get(row_num, [])
            text = (
                f"Row {row_num} | "
                + " | ".join(pairs)
                + (f" | KYC detected: {kyc}" if kyc else "")
                + (f" | Flags: {'; '.join(row_issues)}" if row_issues else " | Flags: None")
            )
            self._add_doc(f"row-{row_num}", f"Row {row_num}", text)

        by_kind = {}
        for kind, row_ref, val, details in self.result["issues"]:
            by_kind.setdefault(kind, []).append(f"Row {row_ref}: {val} - {details}")
        for kind, items in by_kind.items():
            preview = "; ".join(items[:25])
            self._add_doc(f"issue-{kind}", f"Issue: {kind}", f"{kind} ({len(items)} entries): {preview}")

        for i, doc in enumerate(policy_docs):
            self._add_doc(f"policy-{i}", doc.get("title", "Policy"), doc["text"])

        n_docs = max(len(self.docs), 1)
        for doc in self.docs:
            tf = Counter(doc["tokens"])
            doc["weights"] = {
                tok: (1 + math.log(cnt)) * math.log((n_docs + 1) / (self.df[tok] + 1))
                for tok, cnt in tf.items()
            }
            doc["norm"] = math.sqrt(sum(w * w for w in doc["weights"].values())) or 1.0

    def _add_doc(self, doc_id, source, text):
        tokens = self._tokenize(text)
        for tok in set(tokens):
            self.df[tok] += 1
        self.docs.append({"id": doc_id, "source": source, "text": text, "tokens": tokens})

    def retrieve(self, query, k=6):
        q_tokens = self._tokenize(query)
        if not q_tokens or not self.docs:
            return []
        q_tf = Counter(q_tokens)
        n_docs = max(len(self.docs), 1)
        q_weights = {
            tok: (1 + math.log(cnt)) * math.log((n_docs + 1) / (self.df[tok] + 1))
            for tok, cnt in q_tf.items()
        }
        q_norm = math.sqrt(sum(w * w for w in q_weights.values())) or 1.0

        scored = []
        q_lower = query.lower()
        for doc in self.docs:
            dot = sum(w * doc["weights"].get(tok, 0.0) for tok, w in q_weights.items())
            score = dot / (q_norm * doc["norm"])
            if any(term in doc["text"].lower() for term in re.findall(r"[a-z0-9]{4,}", q_lower)):
                score += 0.15
            scored.append((score, doc))

        scored.sort(key=lambda x: x[0], reverse=True)
        return [doc for score, doc in scored[:k] if score > 0]


def is_ollama_available(timeout=1.5):
    try:
        req = urllib.request.Request("http://localhost:11434/api/tags", method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status == 200
    except Exception:
        return False


def _casual_reply(question, result):
    """Natural ChatGPT-style responses for greetings, small talk, and app instructions."""
    q = " ".join(question.lower().split())

    def has(*words):
        return any(re.search(r"\b" + w, q) for w in words)

    if re.fullmatch(r"(hi|hey|hello|heyy+|yo|namaste|sup|good morning|good evening)[!.?]*", q):
        if result:
            return (
                f"Hey! I've got **{result['summary'].get('File name', 'your file')}** loaded "
                f"({len(result['rows']):,} records, {len(result['issues']):,} issue entries). "
                "Ask me anything about it—like duplicates, KYC notes, specific rows, or a summary."
            )
        return "Hey! Select a data file and click **Analyse file** on the left, then ask me anything about it."

    if has("thank", "thanks", "ty"):
        return "Anytime! Let me know if you want to check another row or export a report."

    if has("help", "what can you do"):
        return (
            "I can help you inspect your audit file naturally—try asking about:\n"
            "- **Summary / overview** of counts and flagged issues\n"
            "- **KYC notes**, **duplicates**, **invalid reg numbers**, or **blank fields**\n"
            "- **Specific rows or IDs** (e.g., `AB123456789` or `Row 12`)\n"
            "- **App actions** like how to clean names or export Excel/CSV reports."
        )

    if has("how to clean", "clean data", "remove kyc", "fix names"):
        return (
            "Click **Save cleaned data** in the sidebar. It exports a CSV with a `Suggested clean name` "
            "column (extra spaces and KYC tags stripped) while keeping your original beneficiary names untouched."
        )

    if has("how to export", "export report", "save report", "download"):
        return (
            "Use **Export Excel report** for the full multi-sheet workbook, **Save KYC follow-up list** "
            "for KYC-flagged rows, or **Save this list** on the Issues tab for your current filter."
        )
    return None


def _structured_reply(question, result):
    """Exact counts and breakdowns computed directly from result."""
    if not result:
        return None
    q = " ".join(question.lower().split())

    def has(*words):
        return any(re.search(r"\b" + w, q) for w in words)

    counts = Counter(i[0] for i in result["issues"])
    rows = result["rows"]

    if has("summary", "overview", "total records", "how many issues"):
        lines = [f"Here's the quick audit snapshot for **{result['summary'].get('File name', 'your file')}**:"]
        lines.append(f"- Total records: **{len(rows):,}** | Issue entries: **{len(result['issues']):,}**")
        for kind, cnt in counts.most_common():
            lines.append(f"- {kind}: **{cnt:,}**")
        return "\n".join(lines)

    if has("kyc"):
        kyc_rows = counts.get("KYC note in name", 0)
        terms = ", ".join(f"{k} ({v})" for k, v in result["kyc"].most_common()) or "none"
        return f"There are **{kyc_rows:,}** rows flagged with KYC notes in the name. Detected phrases: {terms}."

    if has("entity", "entities", "category", "categories", "top"):
        top = result["entities"].most_common(5)
        if not top:
            return "No entity categories were found in this file."
        bullets = "\n".join(f"- {e}: **{c:,}**" for e, c in top)
        return f"Top entity categories ({len(result['entities'])} total):\n{bullets}"

    if has("duplicate", "duplicates", "repeated"):
        dups = [i for i in result["issues"] if i[0] == "Duplicate registration number"]
        if not dups:
            return "No duplicate registration numbers were detected."
        bullets = "\n".join(f"- `{val}` at rows {refs} ({details})" for _, refs, val, details in dups[:8])
        return f"Found **{len(dups)}** duplicate registration number(s):\n{bullets}"

    return None


def generate_ollama_answer(question, result, chunks, history=None, model="llama3.2", timeout=25):
    context = "\n".join(f"[{c['source']}] {c['text']}" for c in chunks)
    summary = result["summary"] if result else {}
    messages = [
        {
            "role": "system",
            "content": (
                "You are Putu, a friendly, concise audit assistant inside a desktop app. "
                "Answer naturally like ChatGPT. For file questions, ground every claim and row number "
                "in the provided summary and retrieved records. For general chat or greetings, respond "
                "normally and briefly offer how you can help with the audit file."
            ),
        }
    ]
    for turn in (history or [])[-6:]:
        messages.append({"role": turn["role"], "content": turn["content"]})

    user_prompt = question
    if result:
        user_prompt = (
            f"Question: {question}\n\n"
            f"Audit summary: {json.dumps(summary)}\n"
            f"Retrieved records:\n{context or 'None'}"
        )
    messages.append({"role": "user", "content": user_prompt})

    payload = json.dumps({"model": model, "messages": messages, "stream": False}).encode("utf-8")
    req = urllib.request.Request(
        "http://localhost:11434/api/chat",
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = json.loads(resp.read().decode("utf-8"))
        return (data.get("message") or {}).get("content", "").strip()


def answer_with_rag(question, result, rag_index, history=None, use_ollama=True, model="llama3.2"):
    casual = _casual_reply(question, result)
    if casual:
        return casual

    chunks = rag_index.retrieve(question, k=6) if (result and rag_index) else []

    if use_ollama:
        try:
            reply = generate_ollama_answer(question, result, chunks, history=history, model=model)
            if reply:
                if chunks and result:
                    sources = ", ".join(dict.fromkeys(c["source"] for c in chunks[:3]))
                    return f"{reply}\n\nSources: {sources}"
                return reply
        except Exception:
            pass

    structured = _structured_reply(question, result)
    if structured:
        return structured

    if not result or not rag_index:
        return "I don't have a file analysed yet—pick one on the left and click **Analyse file**."

    if not chunks:
        return (
            f"I didn't find any rows matching `{question}` in **{result['summary'].get('File name', 'this file')}**. "
            "Try a registration number, beneficiary name, or ask for `Summary`."
        )

    lines = [f"Here are the closest matches for `{question}` (offline retrieval—Ollama isn't connected):"]
    for c in chunks[:3]:
        snippet = c["text"]
        if len(snippet) > 200:
            snippet = snippet[:197] + "..."
        lines.append(f"- **{c['source']}**: {snippet}")
    return "\n".join(lines)
