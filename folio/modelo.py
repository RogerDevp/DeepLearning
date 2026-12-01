"""Modelos de lenguaje condicionales multitarea (LSTM y Transformer):
1) Redacción autorregresiva del petitorio jurídico.
2) Clasificación neuronal de categoría para el detector de coherencia.
"""
import json
import math
import os
import re
import tempfile
import unicodedata
from collections import Counter

import torch
from torch import nn
from torch.nn.utils.rnn import pad_sequence

from corpus import CATALOG, DATA, TYPES, records

torch.set_num_threads(max(1, min(4, os.cpu_count() or 2)))
KINDS = ("lstm", "transformer")
DIM = 96
MAX_LEN = 256

STOPWORDS_ES = {
    "a", "al", "ante", "bajo", "con", "contra", "de", "del", "desde", "el", "ella", "ellas", "ellos",
    "en", "entre", "es", "esa", "ese", "esta", "este", "hacia", "hasta", "la", "las", "le", "les",
    "lo", "los", "me", "mi", "mis", "ni", "nos", "o", "para", "por", "que", "se", "si", "sin",
    "sobre", "su", "sus", "te", "tu", "un", "una", "unas", "uno", "unos", "y", "yo",
}


def strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFD", text.lower())
    return "".join(c for c in nfkd if unicodedata.category(c) != "Mn")


def stem_es(word: str) -> str:
    """Normalización morfológica ligera del español para reducir vocabulario disperso en el prefijo."""
    if len(word) <= 4 or word.isdigit():
        return word
    for suf in (
        "amientos", "amiento", "aciones", "acion", "iciones", "icion", "idades", "idad",
        "encias", "encia", "antes", "entes", "mente", "ados", "adas", "idos", "idas",
        "ando", "iendo", "ar", "er", "ir", "es", "os", "as", "s",
    ):
        if word.endswith(suf) and len(word) - len(suf) >= 4:
            return word[: -len(suf)]
    return word


def tokens(text: str) -> list[str]:
    return re.findall(r"\{objeto\}|\w+|[^\w\s]", text.lower())


def prefix_tokens(motivo: str) -> list[str]:
    """Extrae palabras de contenido normalizadas y lematizadas ligeramente del motivo."""
    words = re.findall(r"[a-z0-9]+", strip_accents(motivo))
    content = [stem_es(w) for w in words if w not in STOPWORDS_ES and len(w) > 1]
    if not content:
        content = [stem_es(w) for w in words]
    return content[:32]


def type_token(tipo: str) -> str:
    return f"<tipo:{tipo}>"


def map_prefix_for_inference(motivo: str, vocab: dict[str, int]) -> list[str]:
    """Proyecta tokens fuera de vocabulario a la raíz más cercana conocida en el vocabulario."""
    raw = prefix_tokens(motivo)
    vocab_words = [w for w in vocab if w.isalpha() and len(w) >= 4]
    mapped = []
    for w in raw:
        if w in vocab:
            mapped.append(w)
            continue
        if len(w) >= 4:
            best, best_score = None, 0.0
            for cand in vocab_words:
                if cand[:3] == w[:3]:
                    common = 0
                    for a, b in zip(w, cand):
                        if a == b:
                            common += 1
                        else:
                            break
                    score = common / max(len(w), len(cand))
                    if common >= 4 and score > best_score:
                        best_score = score
                        best = cand
            if best and best_score >= 0.55:
                mapped.append(best)
                continue
        mapped.append(w)
    return mapped


class Red(nn.Module):
    """Red neuronal multitarea (LSTM o Transformer):
    - forward(): decodificación condicional autorregresiva del petitorio.
    - classify(): clasificación de la categoría jurídica a partir del texto del usuario (sin ver <tipo>).
    """

    def __init__(self, size: int, kind: str, dim: int = DIM, num_classes: int = len(TYPES)):
        super().__init__()
        self.kind = kind
        self.dim = dim
        self.num_classes = num_classes
        self.embedding = nn.Embedding(size, dim, padding_idx=0)
        self.ctx_proj = nn.Sequential(nn.Linear(dim * 2, dim), nn.GELU(), nn.LayerNorm(dim))
        self.drop = nn.Dropout(0.1)
        if kind == "lstm":
            self.net = nn.LSTM(dim, dim, num_layers=1, batch_first=True)
        else:
            self.pos = nn.Embedding(MAX_LEN, dim)
            layer = nn.TransformerEncoderLayer(
                d_model=dim,
                nhead=4,
                dim_feedforward=dim * 2,
                dropout=0.1,
                batch_first=True,
                norm_first=True,
            )
            self.net = nn.TransformerEncoder(layer, num_layers=2, enable_nested_tensor=False)
        self.norm = nn.LayerNorm(dim)
        self.out = nn.Linear(dim, size)
        # Cabeza neuronal de clasificación de categoría (para detector de coherencia)
        self.cls_norm = nn.LayerNorm(dim)
        self.cls_head = nn.Linear(dim, num_classes)

    def forward(self, ids: torch.Tensor, sep_idx: torch.Tensor | None = None) -> torch.Tensor:
        x = self.embedding(ids)
        B, T, _ = x.shape

        if sep_idx is None:
            sep_idx = (ids == 2).float().argmax(dim=1)
        positions = torch.arange(T, device=ids.device).unsqueeze(0)
        mot_mask = ((positions >= 1) & (positions < sep_idx.unsqueeze(1)) & (ids != 0)).unsqueeze(-1).float()
        mot_mean = (x * mot_mask).sum(dim=1) / mot_mask.sum(dim=1).clamp(min=1.0)
        type_emb = x[:, 0, :]
        ctx = self.ctx_proj(torch.cat([type_emb, mot_mean], dim=-1))

        dec_mask = (positions >= sep_idx.unsqueeze(1)).unsqueeze(-1).float()
        x = x + self.drop(ctx.unsqueeze(1)) * dec_mask

        if self.kind == "lstm":
            x, _ = self.net(x)
        else:
            pos = torch.arange(T, device=ids.device)
            causal_mask = torch.triu(torch.ones(T, T, device=ids.device, dtype=torch.bool), diagonal=1)
            pad_mask = ids == 0
            x = self.net(x + self.pos(pos), mask=causal_mask, src_key_padding_mask=pad_mask)
        return self.out(self.norm(x))

    def classify(self, mot_ids: torch.Tensor) -> torch.Tensor:
        """Clasifica la categoría jurídica usando únicamente los tokens del motivo (sin <tipo>)."""
        x = self.embedding(mot_ids)
        T = mot_ids.size(1)
        mask = (mot_ids != 0).unsqueeze(-1).float()
        if self.kind == "lstm":
            h, _ = self.net(x)
        else:
            pos = torch.arange(T, device=mot_ids.device)
            h = self.net(x + self.pos(pos), src_key_padding_mask=(mot_ids == 0))
        pooled = (h * mask).sum(dim=1) / mask.sum(dim=1).clamp(min=1.0)
        return self.cls_head(self.cls_norm(self.drop(pooled)))


def batch(rows, vocab, class_to_idx, word_dropout: float = 0.0):
    inputs, labels, seps, mot_seqs, cls_targets = [], [], [], [], []
    for r in rows:
        mot = prefix_tokens(r["motivo"])
        if word_dropout > 0.0 and len(mot) > 2:
            kept = [w for w in mot if torch.rand(1).item() > word_dropout]
            if kept:
                mot = kept
        prefix = [type_token(r["tipo"]), *mot, "<sep>"]
        target = [*tokens(r["texto"]), "<fin>"]
        ids = [vocab.get(t, 1) for t in (prefix + target)[:MAX_LEN]]
        inputs.append(torch.tensor(ids[:-1], dtype=torch.long))
        labels.append(torch.tensor([-100] * (len(prefix) - 1) + ids[len(prefix) :], dtype=torch.long))
        seps.append(len(prefix) - 1)
        m_ids = [vocab.get(t, 1) for t in (mot or ["<unk>"])[:48]]
        mot_seqs.append(torch.tensor(m_ids, dtype=torch.long))
        cls_targets.append(class_to_idx[r["tipo"]])
    return (
        pad_sequence(inputs, batch_first=True, padding_value=0),
        pad_sequence(labels, batch_first=True, padding_value=-100),
        torch.tensor(seps, dtype=torch.long),
        pad_sequence(mot_seqs, batch_first=True, padding_value=0),
        torch.tensor(cls_targets, dtype=torch.long),
    )


def losses(model, rows, vocab, class_to_idx, word_dropout: float = 0.0):
    x, y, seps, m_ids, cls_y = batch(rows, vocab, class_to_idx, word_dropout=word_dropout)
    logits = model(x, seps)
    lm_loss = nn.functional.cross_entropy(logits.transpose(1, 2), y, reduction="none", ignore_index=-100)
    lm_per_row = lm_loss.sum(1) / (y != -100).sum(1).clamp(min=1)
    cls_logits = model.classify(m_ids)
    cls_loss = nn.functional.cross_entropy(cls_logits, cls_y, reduction="none", label_smoothing=0.1)
    return lm_per_row, cls_loss


@torch.inference_mode()
def predict_type(model, vocab, classes: list[str], motivo: str, facts: str = "", use_fuzzy: bool = True):
    """Predice la distribución de probabilidad de categorías jurídicas mediante la red neuronal."""
    tok_fn = (lambda t: map_prefix_for_inference(t, vocab)) if use_fuzzy else prefix_tokens
    mot_toks = tok_fn(motivo)
    known_mot = [w for w in mot_toks if w in vocab]
    # Si el motivo tiene muy pocas palabras conocidas, complementar con los hechos del caso
    if len(known_mot) < 2 and facts:
        extra = [w for w in tok_fn(facts[:280]) if w in vocab]
        mot_toks = (mot_toks + extra)[:36]
        known_mot = [w for w in mot_toks if w in vocab]
    if not known_mot:
        return None, 0.0, {}
    ids = torch.tensor([[vocab.get(w, 1) for w in mot_toks[:48]]], dtype=torch.long)
    probs = torch.softmax(model.classify(ids)[0], dim=-1)
    prob_map = {cls: float(probs[i].item()) for i, cls in enumerate(classes)}
    best_idx = int(probs.argmax().item())
    return classes[best_idx], float(probs[best_idx].item()), prob_map


@torch.inference_mode()
def detect_mismatch(model, vocab, classes: list[str], tipo: str, motivo: str, facts: str = "", engine_label: str = "Red neuronal"):
    """Detector de coherencia 100% neuronal: compara la categoría elegida contra la predicción de la red."""
    best_k, best_prob, prob_map = predict_type(model, vocab, classes, motivo, facts, use_fuzzy=True)
    if not best_k or best_k == tipo:
        return None, None, 0.0
    selected_prob = prob_map.get(tipo, 0.0)
    # Emitir advertencia cuando la red está segura de otra categoría y descarta la seleccionada
    if best_prob >= 0.55 and selected_prob <= 0.18:
        pct = round(best_prob * 100)
        msg = (
            f"La red ({engine_label} · {pct}% de confianza) detecta que tu finalidad corresponde a "
            f"«{CATALOG[best_k]['titulo']}» y no a «{CATALOG[tipo]['titulo']}»."
        )
        return best_k, msg, round(best_prob, 3)
    return None, None, round(best_prob, 3)


@torch.inference_mode()
def decode(model, vocab, tipo: str, motivo: str, use_fuzzy: bool = False):
    """Decodificación autorregresiva voraz hasta <fin>, condicionada por tipo y finalidad."""
    mot_toks = map_prefix_for_inference(motivo, vocab) if use_fuzzy else prefix_tokens(motivo)
    prefix = [type_token(tipo), *mot_toks, "<sep>"]
    ids = [vocab.get(token, 1) for token in prefix]
    sep_pos = torch.tensor([len(prefix) - 1], dtype=torch.long)
    words = {idx: word for word, idx in vocab.items()}
    result = []
    for _ in range(132):
        if len(ids) >= MAX_LEN:
            break
        logits = model(torch.tensor([ids], dtype=torch.long), sep_pos)[0, -1]
        logits[:3] = -torch.inf
        idx = logits.argmax().item()
        word = words[idx]
        if word == "<fin>":
            return result
        if word.startswith("<tipo:"):
            continue
        ids.append(idx)
        result.append(word)
    return result


LEGAL_PROPER_CASE = [
    (r"\bsunarp\b", "SUNARP"),
    (r"\breniec\b", "RENIEC"),
    (r"\bsinoe\b", "SINOE"),
    (r"\bdeprove\b", "DEPROVE"),
    (r"\bpnp\b", "PNP"),
    (r"\bsbs\b", "SBS"),
    (r"\btupa\b", "TUPA"),
    (r"\btuo\b", "TUO"),
    (r"\bcts\b", "CTS"),
    (r"\bciv\b", "CIV"),
    (r"\bicap\b", "ICAP"),
    (r"\bcódigo civil\b", "Código Civil"),
    (r"\bcódigo procesal civil\b", "Código Procesal Civil"),
    (r"\bnuevo código procesal penal\b", "Nuevo Código Procesal Penal"),
    (r"\bcódigo penal\b", "Código Penal"),
    (r"\bcódigo de los niños y adolescentes\b", "Código de los Niños y Adolescentes"),
    (r"\bley orgánica del ministerio público\b", "Ley Orgánica del Ministerio Público"),
    (r"\breglamento de fiscalías de prevención del delito\b", "Reglamento de Fiscalías de Prevención del Delito"),
    (r"\bnueva ley procesal del trabajo\b", "Nueva Ley Procesal del Trabajo"),
    (r"\bley de títulos valores\b", "Ley de Títulos Valores"),
    (r"\bconstitución\b", "Constitución"),
    (r"\bley (\d+)", r"Ley N.° \1"),
    (r"\b345 - a\b", "345-A"),
    (r"\b690 - d\b", "690-D"),
]


def sentence(words: list[str]) -> str:
    text = re.sub(r" +([.,;:!?])", r"\1", " ".join(words))
    text = re.sub(r"(\w) - (\w)", r"\1-\2", text)
    for pattern, repl in LEGAL_PROPER_CASE:
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)
    return text[:1].upper() + text[1:] if text else ""


def token_overlap(pred: list[str], target: list[str]) -> float:
    if not target:
        return 0.0
    matches = sum(a == b for a, b in zip(pred, target))
    return matches / max(len(pred), len(target))


def train():
    rows = records()
    trainset, val, test = ([r for r in rows if r["division"] == s] for s in ("train", "val", "test"))
    classes = list(TYPES.keys())
    class_to_idx = {c: i for i, c in enumerate(classes)}

    vocab = {s: i for i, s in enumerate(["<pad>", "<unk>", "<sep>", "<fin>"])}
    options = {}
    for r in trainset:
        for word in [type_token(r["tipo"]), *prefix_tokens(r["motivo"]), *tokens(r["texto"])]:
            vocab.setdefault(word, len(vocab))
        options.setdefault(r["tipo"], Counter())[r["texto"]] += 1
    options = {k: [t for t, _ in c.most_common()] for k, c in options.items()}

    models = {}
    results = {}
    max_epochs = 110
    patience = 22
    cls_weight = 0.25
    val_cls_weight = 0.06

    for kind in KINDS:
        torch.manual_seed(319)
        model = Red(len(vocab), kind, dim=DIM, num_classes=len(classes))
        lr = 0.005 if kind == "lstm" else 0.0035
        opt = torch.optim.AdamW(model.parameters(), lr=lr, weight_decay=0.01)
        sched = torch.optim.lr_scheduler.CosineAnnealingLR(opt, T_max=max_epochs, eta_min=0.0003)
        best = math.inf
        best_epoch = 0
        history = []

        for epoch in range(max_epochs):
            model.train()
            for inds in torch.randperm(len(trainset)).split(16):
                lm_l, cls_l = losses(model, [trainset[i] for i in inds], vocab, class_to_idx, word_dropout=0.18)
                loss = lm_l.mean() + cls_weight * cls_l.mean()
                opt.zero_grad()
                loss.backward()
                nn.utils.clip_grad_norm_(model.parameters(), 1.0)
                opt.step()
            sched.step()
            model.eval()
            with torch.no_grad():
                tr_lm, tr_cls = losses(model, trainset, vocab, class_to_idx)
                va_lm, va_cls = losses(model, val, vocab, class_to_idx)
                tr_score = (tr_lm.mean() + val_cls_weight * tr_cls.mean()).item()
                va_score = (va_lm.mean() + val_cls_weight * va_cls.mean()).item()
                history.append([round(tr_score, 4), round(va_score, 4)])
            if va_score < best - 1e-4:
                best = va_score
                best_epoch = epoch
                models[kind] = {k: v.detach().clone() for k, v in model.state_dict().items()}
            if epoch - best_epoch >= patience:
                break

        model.load_state_dict(models[kind])
        model.eval()
        hits = 0
        cls_hits = 0
        tok_scores = []
        for r in test:
            pred = decode(model, vocab, r["tipo"], r["motivo"], use_fuzzy=False)
            gold = tokens(r["texto"])
            if pred == gold:
                hits += 1
            tok_scores.append(token_overlap(pred, gold))
            pred_cls, _, _ = predict_type(model, vocab, classes, r["motivo"], use_fuzzy=False)
            if pred_cls == r["tipo"]:
                cls_hits += 1
        results[kind] = dict(
            aciertos=hits,
            precision_tokens=round(100.0 * sum(tok_scores) / max(1, len(tok_scores)), 1),
            aciertos_categoria=cls_hits,
            precision_categoria=round(100.0 * cls_hits / max(1, len(test)), 1),
            epoca=best_epoch + 1,
            perdidas=history,
        )

    baseline_hits = sum(options.get(r["tipo"], [""])[0] == r["texto"] for r in test)
    report = dict(
        entrenamiento=len(trainset),
        validacion=len(val),
        prueba=len(test),
        categorias=len(options),
        vocabulario=len(vocab),
        plantilla=baseline_hits,
        modelos=results,
    )
    with tempfile.NamedTemporaryFile(dir=DATA, delete=False) as f:
        torch.save(dict(vocab=vocab, dim=DIM, classes=classes, options=options, models=models, report=report), f)
    os.replace(f.name, DATA / "modelos.pt")
    print(
        json.dumps(
            {
                k: {
                    "aciertos": v["aciertos"],
                    "total": len(test),
                    "tok%": v["precision_tokens"],
                    "cls": f"{v['aciertos_categoria']}/{len(test)} ({v['precision_categoria']}%)",
                    "epoca": v["epoca"],
                    "val_loss": v["perdidas"][v["epoca"] - 1][1],
                }
                for k, v in results.items()
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    train()
