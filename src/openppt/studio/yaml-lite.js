/**
 * Zero-dependency YAML 1.2 subset parser and serializer tailored for PPTD v2.
 * Supports block mappings, sequences, compact sequence-of-mappings (`- key: val`),
 * flow arrays/objects (`[a, b]`, `{k: v}`), literal/folded block scalars (`|`, `>`),
 * quoted strings, comments, numbers, booleans, and null.
 */

function stripComment(line) {
  let inSingle = false;
  let inDouble = false;
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i];
    if (inSingle) {
      if (ch === "'" && line[i + 1] === "'") {
        i += 1;
      } else if (ch === "'") {
        inSingle = false;
      }
      continue;
    }
    if (inDouble) {
      if (ch === "\\") {
        i += 1;
      } else if (ch === '"') {
        inDouble = false;
      }
      continue;
    }
    if (ch === "'") {
      inSingle = true;
    } else if (ch === '"') {
      inDouble = true;
    } else if (ch === "#" && (i === 0 || /\s/.test(line[i - 1]))) {
      return line.slice(0, i).trimEnd();
    }
  }
  return line;
}

function unescapeDoubleQuoted(raw) {
  let out = "";
  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (ch !== "\\") {
      out += ch;
      continue;
    }
    const next = raw[i + 1];
    i += 1;
    if (next === "n") out += "\n";
    else if (next === "r") out += "\r";
    else if (next === "t") out += "\t";
    else if (next === '"') out += '"';
    else if (next === "\\") out += "\\";
    else if (next === "/") out += "/";
    else if (next === "u" && i + 4 < raw.length) {
      const hex = raw.slice(i + 1, i + 5);
      if (/^[0-9a-fA-F]{4}$/.test(hex)) {
        out += String.fromCharCode(Number.parseInt(hex, 16));
        i += 4;
      } else {
        out += "\\u";
      }
    } else if (next !== undefined) {
      out += next;
    }
  }
  return out;
}

function findUnquotedColon(text) {
  let inSingle = false;
  let inDouble = false;
  let depth = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (inSingle) {
      if (ch === "'" && text[i + 1] === "'") i += 1;
      else if (ch === "'") inSingle = false;
      continue;
    }
    if (inDouble) {
      if (ch === "\\") i += 1;
      else if (ch === '"') inDouble = false;
      continue;
    }
    if (ch === "'") inSingle = true;
    else if (ch === '"') inDouble = true;
    else if (ch === "[" || ch === "{") depth += 1;
    else if (ch === "]" || ch === "}") depth = Math.max(0, depth - 1);
    else if (ch === ":" && depth === 0) {
      const next = text[i + 1];
      if (next === undefined || next === " " || next === "\t") {
        return i;
      }
    }
  }
  return -1;
}

function splitFlowItems(inner) {
  const items = [];
  let start = 0;
  let inSingle = false;
  let inDouble = false;
  let depth = 0;
  for (let i = 0; i < inner.length; i += 1) {
    const ch = inner[i];
    if (inSingle) {
      if (ch === "'" && inner[i + 1] === "'") i += 1;
      else if (ch === "'") inSingle = false;
      continue;
    }
    if (inDouble) {
      if (ch === "\\") i += 1;
      else if (ch === '"') inDouble = false;
      continue;
    }
    if (ch === "'") inSingle = true;
    else if (ch === '"') inDouble = true;
    else if (ch === "[" || ch === "{") depth += 1;
    else if (ch === "]" || ch === "}") depth = Math.max(0, depth - 1);
    else if (ch === "," && depth === 0) {
      items.push(inner.slice(start, i).trim());
      start = i + 1;
    }
  }
  const tail = inner.slice(start).trim();
  if (tail) items.push(tail);
  return items;
}

function parseScalar(raw) {
  const s = raw.trim();
  if (s === "" || s === "null" || s === "~" || s === "Null" || s === "NULL") return null;
  if (s === "true" || s === "True" || s === "TRUE") return true;
  if (s === "false" || s === "False" || s === "FALSE") return false;

  if (s.startsWith('"') && s.endsWith('"') && s.length >= 2) {
    return unescapeDoubleQuoted(s.slice(1, -1));
  }
  if (s.startsWith("'") && s.endsWith("'") && s.length >= 2) {
    return s.slice(1, -1).replaceAll("''", "'");
  }
  if (s.startsWith("[") && s.endsWith("]")) {
    const inner = s.slice(1, -1).trim();
    if (!inner) return [];
    return splitFlowItems(inner).map((item) => parseScalar(item));
  }
  if (s.startsWith("{") && s.endsWith("}")) {
    const inner = s.slice(1, -1).trim();
    if (!inner) return {};
    const obj = {};
    for (const entry of splitFlowItems(inner)) {
      const idx = findUnquotedColon(entry);
      if (idx === -1) continue;
      const k = parseKey(entry.slice(0, idx));
      const v = parseScalar(entry.slice(idx + 1));
      obj[k] = v;
    }
    return obj;
  }
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(s)) {
    const num = Number(s);
    if (!Number.isNaN(num)) return num;
  }
  return s;
}

function parseKey(raw) {
  const s = raw.trim();
  if (s.startsWith('"') && s.endsWith('"') && s.length >= 2) {
    return unescapeDoubleQuoted(s.slice(1, -1));
  }
  if (s.startsWith("'") && s.endsWith("'") && s.length >= 2) {
    return s.slice(1, -1).replaceAll("''", "'");
  }
  return s;
}

function countFlowBalance(text) {
  let inSingle = false;
  let inDouble = false;
  let balance = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (inSingle) {
      if (ch === "'" && text[i + 1] === "'") i += 1;
      else if (ch === "'") inSingle = false;
      continue;
    }
    if (inDouble) {
      if (ch === "\\") i += 1;
      else if (ch === '"') inDouble = false;
      continue;
    }
    if (ch === "'") inSingle = true;
    else if (ch === '"') inDouble = true;
    else if (ch === "[" || ch === "{") balance += 1;
    else if (ch === "]" || ch === "}") balance -= 1;
  }
  return balance;
}

function readMultilineFlow(lines, startIdx, initialText) {
  let combined = initialText;
  let balance = countFlowBalance(combined);
  let idx = startIdx;
  while (balance > 0 && idx + 1 < lines.length) {
    idx += 1;
    const cleaned = stripComment(lines[idx].raw).trim();
    combined += " " + cleaned;
    balance = countFlowBalance(combined);
  }
  return { text: combined, nextIdx: idx + 1 };
}

function readBlockScalar(rawLines, startIdx, parentIndent, header) {
  const folded = header.startsWith(">");
  const chomp = header.includes("-") ? "strip" : header.includes("+") ? "keep" : "clip";
  const collected = [];
  let blockIndent = null;
  let idx = startIdx;

  while (idx < rawLines.length) {
    const raw = rawLines[idx];
    const trimmed = raw.trim();
    const indent = raw.match(/^\s*/)[0].length;
    if (trimmed === "") {
      collected.push("");
      idx += 1;
      continue;
    }
    if (blockIndent === null) {
      if (indent <= parentIndent) break;
      blockIndent = indent;
    } else if (indent < blockIndent) {
      break;
    }
    collected.push(raw.slice(blockIndent));
    idx += 1;
  }

  let trailingNewlines = 0;
  while (collected.length > 0 && collected[collected.length - 1] === "") {
    collected.pop();
    trailingNewlines += 1;
  }

  let text;
  if (!folded) {
    text = collected.join("\n");
  } else {
    const parts = [];
    for (let i = 0; i < collected.length; i += 1) {
      const line = collected[i];
      if (line === "") {
        parts.push("\n");
      } else if (i > 0 && collected[i - 1] !== "") {
        parts.push(" " + line);
      } else {
        parts.push(line);
      }
    }
    text = parts.join("");
  }

  if (chomp === "clip" && collected.length > 0) text += "\n";
  else if (chomp === "keep") text += "\n".repeat(trailingNewlines + (collected.length > 0 ? 1 : 0));

  return { value: text, nextIdx: idx };
}

export function parseYaml(source) {
  const trimmed = String(source ?? "").trim();
  if (!trimmed) return null;
  if (trimmed.startsWith("{") || trimmed.startsWith("[")) {
    try {
      return JSON.parse(trimmed);
    } catch {
      // Fall through to YAML parser
    }
  }

  const rawLines = String(source).replaceAll("\r\n", "\n").split("\n");
  const lines = rawLines.map((raw, lineNo) => {
    const cleaned = stripComment(raw);
    const trimmedLine = cleaned.trim();
    const indent = cleaned.match(/^\s*/)[0].length;
    return { raw, cleaned, trimmed: trimmedLine, indent, lineNo };
  });

  function skipEmpty(idx) {
    while (idx < lines.length) {
      const t = lines[idx].trimmed;
      if (t === "" || t === "---" || t === "...") idx += 1;
      else break;
    }
    return idx;
  }

  function parseNode(startIdx, minIndent) {
    let idx = skipEmpty(startIdx);
    if (idx >= lines.length || lines[idx].indent < minIndent) {
      return { value: null, nextIdx: idx };
    }
    const first = lines[idx];
    if (first.trimmed === "-" || first.trimmed.startsWith("- ")) {
      return parseSequence(idx, first.indent);
    }
    if (findUnquotedColon(first.trimmed) !== -1) {
      return parseMapping(idx, first.indent);
    }
    if (first.trimmed.startsWith("[") || first.trimmed.startsWith("{")) {
      const flow = readMultilineFlow(lines, idx, first.trimmed);
      return { value: parseScalar(flow.text), nextIdx: flow.nextIdx };
    }
    return { value: parseScalar(first.trimmed), nextIdx: idx + 1 };
  }

  function parseSequence(startIdx, seqIndent) {
    const arr = [];
    let idx = startIdx;

    while (idx < lines.length) {
      idx = skipEmpty(idx);
      if (idx >= lines.length) break;
      const line = lines[idx];
      if (line.indent < seqIndent) break;
      if (line.indent > seqIndent) break;
      if (!(line.trimmed === "-" || line.trimmed.startsWith("- "))) break;

      const rest = line.trimmed.length > 1 ? line.trimmed.slice(2).trimStart() : "";
      if (rest === "") {
        const child = parseNode(idx + 1, seqIndent + 1);
        arr.push(child.value);
        idx = child.nextIdx;
        continue;
      }

      // Check block scalar on sequence item (`- |` or `- >`)
      if (/^[|>][+-]?\d*$/.test(rest)) {
        const scalar = readBlockScalar(rawLines, idx + 1, seqIndent, rest);
        arr.push(scalar.value);
        idx = scalar.nextIdx;
        continue;
      }

      // Check flow collection on sequence item (`- [a, b]` or `- {a: 1}`)
      if (rest.startsWith("[") || rest.startsWith("{")) {
        const flow = readMultilineFlow(lines, idx, rest);
        arr.push(parseScalar(flow.text));
        idx = flow.nextIdx;
        continue;
      }

      // Compact mapping inside sequence (`- key: value`)
      const colonIdx = findUnquotedColon(rest);
      if (colonIdx !== -1) {
        const itemIndent = seqIndent + 2;
        const obj = {};
        const key = parseKey(rest.slice(0, colonIdx));
        const valRaw = rest.slice(colonIdx + 1).trim();

        let nextIdx = idx + 1;
        if (valRaw === "") {
          const nested = parseNode(nextIdx, itemIndent + 1);
          obj[key] = nested.value;
          nextIdx = nested.nextIdx;
        } else if (/^[|>][+-]?\d*$/.test(valRaw)) {
          const scalar = readBlockScalar(rawLines, nextIdx, itemIndent, valRaw);
          obj[key] = scalar.value;
          nextIdx = scalar.nextIdx;
        } else if (valRaw.startsWith("[") || valRaw.startsWith("{")) {
          const flow = readMultilineFlow(lines, idx, valRaw);
          obj[key] = parseScalar(flow.text);
          nextIdx = flow.nextIdx;
        } else {
          obj[key] = parseScalar(valRaw);
        }

        // Parse sibling keys belonging to this same sequence item mapping
        nextIdx = skipEmpty(nextIdx);
        if (nextIdx < lines.length && lines[nextIdx].indent >= itemIndent) {
          const siblingIndent = lines[nextIdx].indent;
          if (findUnquotedColon(lines[nextIdx].trimmed) !== -1) {
            const more = parseMapping(nextIdx, siblingIndent);
            Object.assign(obj, more.value);
            nextIdx = more.nextIdx;
          }
        }
        arr.push(obj);
        idx = nextIdx;
        continue;
      }

      arr.push(parseScalar(rest));
      idx += 1;
    }

    return { value: arr, nextIdx: idx };
  }

  function parseMapping(startIdx, mapIndent) {
    const obj = {};
    let idx = startIdx;

    while (idx < lines.length) {
      idx = skipEmpty(idx);
      if (idx >= lines.length) break;
      const line = lines[idx];
      if (line.indent < mapIndent) break;
      if (line.indent > mapIndent) break;
      if (line.trimmed === "-" || line.trimmed.startsWith("- ")) break;

      const colonIdx = findUnquotedColon(line.trimmed);
      if (colonIdx === -1) break;

      const key = parseKey(line.trimmed.slice(0, colonIdx));
      const valRaw = line.trimmed.slice(colonIdx + 1).trim();

      if (valRaw === "") {
        const peekIdx = skipEmpty(idx + 1);
        if (
          peekIdx < lines.length &&
          lines[peekIdx].indent === mapIndent &&
          (lines[peekIdx].trimmed === "-" || lines[peekIdx].trimmed.startsWith("- "))
        ) {
          // Sequence aligned at same indent as mapping key (valid YAML)
          const seq = parseSequence(peekIdx, mapIndent);
          obj[key] = seq.value;
          idx = seq.nextIdx;
        } else {
          const child = parseNode(idx + 1, mapIndent + 1);
          obj[key] = child.value;
          idx = child.nextIdx;
        }
        continue;
      }

      if (/^[|>][+-]?\d*$/.test(valRaw)) {
        const scalar = readBlockScalar(rawLines, idx + 1, mapIndent, valRaw);
        obj[key] = scalar.value;
        idx = scalar.nextIdx;
        continue;
      }

      if (valRaw.startsWith("[") || valRaw.startsWith("{")) {
        const flow = readMultilineFlow(lines, idx, valRaw);
        obj[key] = parseScalar(flow.text);
        idx = flow.nextIdx;
        continue;
      }

      obj[key] = parseScalar(valRaw);
      idx += 1;
    }

    return { value: obj, nextIdx: idx };
  }

  return parseNode(0, 0).value;
}

function formatScalar(val) {
  if (val === null || val === undefined) return "null";
  if (typeof val === "boolean") return val ? "true" : "false";
  if (typeof val === "number") return Number.isFinite(val) ? String(val) : "0";
  const s = String(val);
  if (s === "") return '""';
  if (
    /^(?:true|false|null|~)$/i.test(s) ||
    /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(s) ||
    /[:#\[\]{},&*!|>'"%@`?\n\r]/.test(s) ||
    s.startsWith(" ") ||
    s.endsWith(" ") ||
    s.startsWith("-")
  ) {
    return JSON.stringify(s);
  }
  return s;
}

function isSimplePrimitiveArray(arr) {
  return (
    arr.length <= 12 &&
    arr.every(
      (item) =>
        item === null ||
        typeof item === "number" ||
        typeof item === "boolean" ||
        (typeof item === "string" && !item.includes("\n") && item.length <= 32),
    )
  );
}

export function dumpYaml(value, indent = 0) {
  const pad = " ".repeat(indent);

  if (value === null || value === undefined) return "null";
  if (typeof value !== "object") {
    if (typeof value === "string" && value.includes("\n")) {
      const lines = value.replace(/\n$/, "").split("\n");
      const chomp = value.endsWith("\n") ? "|" : "|-";
      return `${chomp}\n${lines.map((l) => `${" ".repeat(indent + 2)}${l}`).join("\n")}`;
    }
    return formatScalar(value);
  }

  if (Array.isArray(value)) {
    if (value.length === 0) return "[]";
    if (isSimplePrimitiveArray(value)) {
      return `[${value.map((v) => formatScalar(v)).join(", ")}]`;
    }
    return value
      .map((item) => {
        if (item !== null && typeof item === "object" && !Array.isArray(item)) {
          const keys = Object.keys(item);
          if (keys.length === 0) return `${pad}- {}`;
          const [firstKey, ...restKeys] = keys;
          const firstVal = item[firstKey];
          const firstLine = formatKeyValue(firstKey, firstVal, indent + 2);
          const lines = [`${pad}- ${firstLine.trimStart()}`];
          for (const key of restKeys) {
            lines.push(formatKeyValue(key, item[key], indent + 2));
          }
          return lines.join("\n");
        }
        const rendered = dumpYaml(item, indent + 2);
        if (rendered.includes("\n")) {
          return `${pad}-\n${rendered}`;
        }
        return `${pad}- ${rendered}`;
      })
      .join("\n");
  }

  const keys = Object.keys(value);
  if (keys.length === 0) return "{}";
  return keys.map((k) => formatKeyValue(k, value[k], indent)).join("\n");
}

function formatKeyValue(key, val, indent) {
  const pad = " ".repeat(indent);
  const safeKey = /[^a-zA-Z0-9_.-]/.test(key) ? JSON.stringify(key) : key;

  if (val === null || val === undefined || typeof val !== "object") {
    if (typeof val === "string" && val.includes("\n")) {
      return `${pad}${safeKey}: ${dumpYaml(val, indent)}`;
    }
    return `${pad}${safeKey}: ${formatScalar(val)}`;
  }

  if (Array.isArray(val)) {
    if (val.length === 0) return `${pad}${safeKey}: []`;
    if (isSimplePrimitiveArray(val)) {
      return `${pad}${safeKey}: [${val.map((v) => formatScalar(v)).join(", ")}]`;
    }
    return `${pad}${safeKey}:\n${dumpYaml(val, indent + 2)}`;
  }

  if (Object.keys(val).length === 0) return `${pad}${safeKey}: {}`;
  return `${pad}${safeKey}:\n${dumpYaml(val, indent + 2)}`;
}
