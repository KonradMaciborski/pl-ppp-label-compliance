# Name normalisation shared by the name-list draft and the checker (decision 2026-12-19: normalisation and hand-made
# lists, no EPPO codes, no stemming).
# normalise(): lower case, Unicode NFC, "–"/"—" as "-", white space collapsed, trailing punctuation removed.
# split_names(): a label's crop or target field -> list of (name, qualifiers). Text in parentheses is a qualifier
# (a condition of the use), not part of the name. Lists are split on "," ";" " i " " oraz " " lub " "/"; a fragment that
# is only an adjective of season or type ("jary" in "rzepak ozimy i jary") takes the words of the previous name
# that are not such adjectives ("kapusta głowiasta biała, czerwona" -> "kapusta głowiasta czerwona").
# tokens_match(): two words match if they share a prefix of at least max(3, shorter length - 2) letters; used only to
# PROPOSE candidates for the hand-made lists, never to decide a match.
import re, unicodedata

ADJ = {"ozimy", "ozima", "ozime", "ozimi", "jary", "jara", "jare", "jarego", "ozimego", "twarda", "zwyczajna", "cukrowy",
       "pastewny", "ćwikłowy", "biała", "czerwona", "czarna", "szparagowa", "korzeniowy", "naciowy", "naciowa"}


def normalise(s):
    s = unicodedata.normalize("NFC", str(s or "")).lower().replace("–", "-").replace("—", "-").replace("­", "")
    return re.sub(r"\s+", " ", s).strip(" .;:,-")


def split_names(field):
    s = normalise(field); quals = re.findall(r"\(([^)]*)\)", s); s = re.sub(r"\([^)]*\)", " ", s)
    out = []
    for frag in re.split(r",|;|/| i | oraz | lub ", s):
        frag = normalise(frag)
        if not frag: continue
        words = frag.split()
        if out and all(w in ADJ for w in words): frag = " ".join([w for w in out[-1].split() if w not in ADJ] + words)
        out.append(frag)
    return [(n, quals) for n in out]


def tokens_match(a, b):
    k = 0
    while k < min(len(a), len(b)) and a[k] == b[k]: k += 1
    return k >= max(3, min(len(a), len(b)) - 2)


def covers_tokens(query, name):  # every word of the query matches some word of the name
    qn = normalise(query).split(); nn = normalise(name).split()
    return all(any(tokens_match(q, n) for n in nn) for q in qn if len(q) > 2)
