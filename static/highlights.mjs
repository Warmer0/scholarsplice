function compactCharacter(char) {
  const normalized = char.normalize("NFKC").toLowerCase();
  if (!normalized || /[\s\p{P}\p{S}]/u.test(normalized)) return "";
  return normalized;
}

function resolveOneHighlight(text, candidate) {
  const raw = String(candidate ?? "").trim();
  if (!raw) return null;
  if (text.includes(raw)) return raw;

  const textChars = [...text];
  let compactText = "";
  const compactToOriginal = [];
  for (let index = 0; index < textChars.length; index += 1) {
    const normalized = [...textChars[index].normalize("NFKC").toLowerCase()]
      .map(compactCharacter)
      .join("");
    for (const part of normalized) {
      compactText += part;
      for (let unit = 0; unit < part.length; unit++) compactToOriginal.push(index);
    }
  }
  const compactCandidate = [...raw]
    .map((char) => [...char.normalize("NFKC").toLowerCase()]
      .map(compactCharacter)
      .join(""))
    .join("");
  if (compactCandidate.length < 2) return null;
  const position = compactText.indexOf(compactCandidate);
  if (position < 0) return null;
  const start = compactToOriginal[position];
  const end = compactToOriginal[position + compactCandidate.length - 1];
  return textChars.slice(start, end + 1).join("");
}

export function resolveHighlights(text, requestedHighlights) {
  const source = String(text ?? "");
  const requested = Array.isArray(requestedHighlights)
    ? requestedHighlights.map(String).filter((value) => value.trim())
    : [];
  const resolved = [];
  let unresolvedCount = 0;
  for (const candidate of requested) {
    const match = resolveOneHighlight(source, candidate);
    if (match) {
      if (!resolved.includes(match)) resolved.push(match);
    } else {
      unresolvedCount += 1;
    }
  }
  if (unresolvedCount > 0 && source.trim()) {
    const wholeField = source.trim();
    return [wholeField];
  }
  return resolved;
}

