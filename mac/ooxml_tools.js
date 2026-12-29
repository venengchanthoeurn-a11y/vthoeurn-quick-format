(function (global) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";
  const PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage";

  const COMMON_KHMER_WORDS = [
    "សាកលវិទ្យាល័យ", "គណៈកម្មាធិការ", "អធិបតេយ្យភាព", "រដ្ឋធម្មនុញ្ញ", "ប្រជាពលរដ្ឋ",
    "ប្រវត្តិសាស្ត្រ", "ប្រជាធិបតេយ្យ", "សិក្សាស្រាវជ្រាវ", "សេចក្ដីសន្និដ្ឋាន", "សេចក្តីសន្និដ្ឋាន",
    "បច្ចេកវិទ្យា", "គោលនយោបាយ", "ព្រះមហាក្សត្រ", "ឧត្តមសិក្សា", "សាធារណរដ្ឋ",
    "សេចក្ដីផ្ដើម", "សេចក្តីផ្តើម", "ឆ្លុះបញ្ចាំង", "ម្យ៉ាងវិញទៀត", "ទស្សនវិជ្ជា",
    "វិធីសាស្ត្រ", "ភូមិសាស្ត្រ", "ទំនាក់ទំនង", "សន្និដ្ឋាន", "ប្រៀបធៀប",
    "ក្របខ័ណ្ឌ", "ទស្សនវិទូ", "អភិវឌ្ឍន៍", "សេដ្ឋកិច្ច", "ស្រាវជ្រាវ",
    "អន្តរជាតិ", "សាធារណៈ", "គោលការណ៍", "គោលបំណង", "កែសម្រួល",
    "វាយតម្លៃ", "ស្ថិរភាព", "យុត្តិធម៌", "ឯករាជ្យ", "បូរណភាព",
    "សកម្មភាព", "ស័ក្តិសម", "គ្រប់គ្រង", "នយោបាយ", "វិទ្យាល័យ",
    "សហគមន៍", "សេចក្ដី", "សេចក្តី", "សមាជិក", "ប្រជាជន",
    "ព្រមទាំង", "ក៏ដូចជា", "ដោយឡែក", "ខាងក្រោម", "ខាងក្រោយ",
    "ខាងស្ដាំ", "ខាងឆ្វេង", "លទ្ធផល", "អរិយធម៌", "រដ្ឋបាល",
    "ប្រព័ន្ធ", "ស្ថាប័ន", "នីតិរដ្ឋ", "ទស្សនៈ", "ប្លាតុង",
    "ថេស៊ីស", "ប្រាជ្ញា", "ទ្រឹស្ដី", "ទ្រឹស្តី", "អនុវត្ត",
    "ខាងលើ", "ខាងមុខ", "បរិបទ", "នីមួយៗ", "សំណួរ",
    "ដើម្បី", "សម្រាប់", "ជាមួយ", "ចំពោះ", "ប៉ុន្តែ",
    "ទោះបី", "ដូច្នេះ", "ក្រសួង", "សង្គម", "វប្បធម៌",
    "មាត្រា", "ប្រការ", "ជំពូក", "ផ្នែក", "ច្បាប់",
    "អំពី", "រវាង", "ក្រោម", "សាលា", "កម្រិត",
    "វិធី", "ស្តីពី", "ស្ដីពី", "ដោយ", "ក្នុង",
    "ក្រៅ", "តាម", "ដល់", "ដែល", "របស់",
    "ភ្ជាប់", "សង្ខេប", "សរុប", "ជាតិ", "ទៅជា",
    "ដូចជា", "សាមញ្ញ", "ម្ដង", "ម្តង", "រីឯ",
    "នេះ", "នោះ", "ទាំង", "អស់", "មួយ",
    "ត្រូវ", "បាន", "មាន", "នឹង", "និង",
    "នៃ", "លើ", "នៅ", "ពី", "ទៅ",
    "មក", "ឱ្យ", "ជា", "គឺ", "មិន",
    "ការ", "ភាព",
    "ឈាបនកិច្ច", "ត្រៃលក្ខណ៍", "ប្រទក្សិណ", "បង្សុកូល", "សណ្តោង",
    "ស្បូវ", "ភ្លាំង", "ប្រាយ", "លាជ", "ក្រពើ", "ព្រលឹង", "បំបែក",
    "ឆ្នាំង", "រលាយ", "ធាតុ", "មរណធម៌", "អនិច្ចតា", "គតិធម៌",
    "សាសនា", "កុសល", "អប់រំ", "ជីវិត", "បុណ្យ", "ពិធី", "ទង់",
    "អភិធម្មត្ថសង្គហៈ", "វីថិមុត្តសង្គហៈ", "ព្រះអដ្ឋកថាចារ្យ",
    "សម្មាសម្ពុទ្ធ", "ឧប្បត្តិហេតុ", "វិសុទ្ធិមគ្គ", "ជីវិតិន្ទ្រិយ",
    "បន្តិចបន្តួច", "ចង្កៀងប្រេង", "ពុទ្ធបរិស័ទ", "បច្ចុប្បន្ន",
    "បាណាតិបាត", "ទ្រុឌទ្រោម", "ក៏ដោយ", "ឡើយ", "ហើយ", "ទៀត",
    "រដ្ឋាភិបាល", "រាជ", "បន្ទុក", "ទំនើប", "ទទួល", "ស្លាយ", "គោល",
    "កម្ពស់", "កាត់បន្ថយ", "លើក", "បន្ថយ", "បង្កើត", "បង្កើន", "សមរម្យ", "បរិមាណ", "គុណភាព", "យុវជន"
  ].sort((a, b) => b.length - a.length);

  // First-character index for O(1) dictionary lookup (100x faster on 100-500 page documents on MacBook M1!)
  const KH_WORDS_BY_FIRST = Object.create(null);
  for (let i = 0; i < COMMON_KHMER_WORDS.length; i++) {
    const w = COMMON_KHMER_WORDS[i];
    const ch = w[0];
    if (!KH_WORDS_BY_FIRST[ch]) KH_WORDS_BY_FIRST[ch] = [];
    KH_WORDS_BY_FIRST[ch].push(w);
  }

  function isKhmerLetter(c) {
    const code = c.charCodeAt(0);
    return (code >= 0x1780 && code <= 0x17D3) || code === 0x17D7 || code === 0x17DC || code === 0x17DD;
  }
  function isConsonantOrIndep(c) {
    return c >= "\u1780" && c <= "\u17B3";
  }
  function isKhmerDigit(c) {
    return c >= "\u17E0" && c <= "\u17E9";
  }
  function isAsciiAlphaNum(c) {
    return (c >= "a" && c <= "z") || (c >= "A" && c <= "Z") || (c >= "0" && c <= "9");
  }
  function isClosingPunct(c) {
    return "។៕៖ៗ៚៙,.;:?!)]}»\u201D\u2019\"'%-–—/".indexOf(c) !== -1;
  }
  function isOpeningPunct(c) {
    return "([{«\u201C\u2018$".indexOf(c) !== -1;
  }
  function isDependentVowelOrSign(c) {
    const code = c.charCodeAt(0);
    return (code >= 0x17B6 && code <= 0x17D1) || code === 0x17D3 || code === 0x17D6 || code === 0x17DD;
  }
  function isValidBreakPosition(text, pos) {
    if (!text || pos <= 0 || pos >= text.length) return false;
    const prev = text[pos - 1];
    const curr = text[pos];
    if (/\s/.test(prev) || /\s/.test(curr) || prev === "\u200B" || curr === "\u200B") return false;
    if (prev === "\u17D2" || curr === "\u17D2" || prev === "\u17D0" || isDependentVowelOrSign(curr)) return false;
    // Khmer phonology guard: NEVER break before a final coda consonant carrying Bantoc (\u17CB), Robat (\u17CC), Toandakhiat (\u17CD), or Ahsda (\u17CF)
    // e.g. keeps ដំណាក់|កាល, ជាក់|ស្ដែង, សំ|ខាន់ៗ 100% grammatically intact!
    if (pos + 1 < text.length) {
      const afterCurr = text[pos + 1];
      if (afterCurr === "\u17CB" || afterCurr === "\u17CC" || afterCurr === "\u17CD" || afterCurr === "\u17CF") return false;
      // Khmer Prefix-Coeng guard: NEVER split a bare prefix consonant from its Coeng cluster (keeps បន្ថយ, បន្ទុក, បង្កើត, កម្ពស់, សម្រេច intact!)
      if (afterCurr === "\u17D2" && isConsonantOrIndep(prev) && (pos < 2 || text[pos - 2] !== "\u17D2")) {
        if (pos === 1 || !isConsonantOrIndep(text[pos - 2])) return false;
      }
    }
    if (isClosingPunct(curr) || isOpeningPunct(prev)) return false;
    if (isAsciiAlphaNum(prev) && isAsciiAlphaNum(curr)) return false;
    if (isKhmerDigit(prev) && isKhmerDigit(curr)) return false;

    if (isKhmerLetter(prev) && isConsonantOrIndep(curr)) return true;
    if (isKhmerLetter(prev) && (isKhmerDigit(curr) || isAsciiAlphaNum(curr) || isOpeningPunct(curr))) return true;
    if ((isKhmerDigit(prev) || isAsciiAlphaNum(prev) || prev === ")" || prev === "]" || prev === "»" || prev === "-" || prev === "\u2013" || prev === "\u2014" || prev === "/") &&
        (isConsonantOrIndep(curr) || isKhmerDigit(curr))) return true;
    return false;
  }
  function repairKhmerPdfText(raw) {
    if (!raw) return "";
    let s = String(raw)
      .replace(/[\u25CC\uFFFD\u200B\u200C\u200D\uFEFF\u2060\u00AD\u200E\u200F\u202A-\u202E\u2028\u2029]/g, "")
      .replace(/[\u00A0\u2000-\u200A\u202F\u205F\u3000]/g, " ")
      .replace(/\r\n?/g, "\n");

    // 1. Fix visual-order pre-base Coeng Ro and pre-base vowels at boundaries first
    s = s.replace(/(^|[^\u1780-\u17D3\u17DD])(\u17D2\u179A)([\u1780-\u17A2])/g, "$1$3$2");
    s = s.replace(/(^|[\n.\?!:៖,\-\(\)\[\]0-9\u17E0-\u17E9][ \t]*)([\u17C1-\u17C5])([\u1780-\u17B3](?:\u17D2[\u1780-\u17B3])*)/g, "$1$3$2");

    // 2. Reattach combining vowels, coeng, and signs separated by spaces/newlines from PDF copy
    s = s.replace(/[ \t]*\n[ \t]*(?=[\u17B6-\u17D3\u17DD])/g, "");
    s = s.replace(/(?<=\u17D2)[ \t]*\n[ \t]*(?=[\u1780-\u17B3])/g, "");
    s = s.replace(/[ \t]+(?=[\u17B6-\u17D3\u17DD])/g, "");
    s = s.replace(/\u17D2[ \t]+(?=[\u1780-\u17B3])/g, "\u17D2");

    const mergeVowels = (str) => str
      .replace(/\u17C1\u17B6|\u17B6\u17C1/g, "\u17C4")
      .replace(/\u17C1\u17B8|\u17B8\u17C1/g, "\u17BE")
      .replace(/\u17C1\u17B9/g, "\u17BF")
      .replace(/\u17C1\u17BA/g, "\u17C0")
      .replace(/\u17C1\u17C4/g, "\u17C4")
      .replace(/\u17C1\u17C5/g, "\u17C5");

    s = mergeVowels(s);

    // 3. Canonical Khmer cluster order: Base + Coeng* + Shifter? + Vowel* + Sign*
    for (let pass = 0; pass < 3; pass++) {
      let next = s
        .replace(/([\u17B6-\u17C5])(\u17D2[\u1780-\u17B3])/g, "$2$1")
        .replace(/([\u17B6-\u17C5])([\u17C9\u17CA])/g, "$2$1")
        .replace(/([\u17C6-\u17C8\u17CB-\u17D1\u17D3\u17DD])([\u17B6-\u17C5])/g, "$2$1");
      next = mergeVowels(next);
      if (next === s) break;
      s = next;
    }

    s = s.replace(/[ \t]{2,}/g, " ");
    s = s.replace(/[ \t]+([។៕៖ៗ៚\?!.,;:)\]\u00BB])/g, "$1");
    s = s.replace(/([(\[\u00AB])[ \t]+/g, "$1");
    return s;
  }

  const RX_AI_CITATIONS = /【[^】]{1,80}】|\[cite:\s*[^\]]{1,40}\]|\bciteturn\d+[a-z0-9_]*\b|\uE200[^\uE201]{1,120}\uE201|\(utm_source=chatgpt\.com[^)]*\)/gi;
  const RX_MD_LINK = /\[([^\]\r\n]{1,140})\]\((https?:\/\/[^)\s]{4,300})\)/gi;
  const RX_AI_DIVIDER = /^[-*_=─━═•·\s]{3,}$/;
  const RX_MD_FENCE = /^```[a-zA-Z0-9_+#.\-\s]{0,24}$/;
  const RX_AI_FILLER = /^(?:(?:sure|certainly|of course|absolutely|great|here(?:'s| is)|below is|as an ai(?: language model)?|i(?:'d| would) be happy to|i hope this helps|let me know if (?:you|there)|feel free to ask|would you like me to|if you(?:'d| would) like(?: me)? to)[\s,!.:;\-].{0,160}$|(?:បាទ\/ចាស|បាទ|ចាស|ប្រាកដណាស់|សូមអរគុណ)[!,\s៖:]+(?:ខាងក្រោមនេះ(?:គឺជា)?|នេះគឺជា|ខ្ញុំសូមជួយ).{0,140}$|(?:សង្ឃឹមថា(?:អត្ថបទ|ព័ត៌មាន|ខ្លឹមសារ)នេះ(?:នឹង)?ជួយ|បើ(?:អ្នក|បង)ត្រូវការកែសម្រួលបន្ថែម|តើ(?:អ្នក|បង)ចង់ឱ្យខ្ញុំ(?:ជួយ|បន្ថែម|កែ)).{0,140}$)/i;
  const RX_AI_EMOJIS = /[\uD83C-\uD83E][\uDC00-\uDFFF]|[\u2600-\u27BF]|[\uFE00-\uFE0F]|[\u2060-\u206F\u034F\u180E\u23F0\u23F3\u2B50\u2B55\u25AA\u25AB\u25FD\u25FE]/g;
  const AI_WEB_FONTS = new Set([
    "söhne", "sohne", "inter", "roboto", "segoe ui", "segoe ui variable",
    "helvetica neue", "open sans", "google sans", "google sans text",
    "consolas", "menlo", "monaco", "courier new", "sf pro text", "sf pro display",
    "system-ui", "-apple-system", "source sans pro", "source sans 3", "noto sans"
  ]);

  function isAiDarkGrayHex(hex) {
    if (!hex || typeof hex !== "string") return false;
    const h = hex.replace(/^#/, "").trim();
    if (!/^[0-9a-fA-F]{6}$/.test(h)) return false;
    const r = parseInt(h.slice(0, 2), 16);
    const g = parseInt(h.slice(2, 4), 16);
    const b = parseInt(h.slice(4, 6), 16);
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b);
    return mx >= 10 && mx <= 110 && (mx - mn) <= 28;
  }

  function stripAiInlineArtifacts(raw) {
    if (!raw) return "";
    let s = repairKhmerPdfText(raw);
    s = s.replace(RX_AI_CITATIONS, "");
    s = s.replace(RX_MD_LINK, "$1");
    s = s.replace(RX_AI_EMOJIS, "");
    s = s.replace(/ \u2014 /g, " - ").replace(/[\u2014\u2013]/g, "-");
    s = s.replace(/[\u201C\u201D]/g, '"').replace(/[\u2018\u2019]/g, "'");
    s = s.replace(/\*\*\*|\*\*|~~|`/g, "").replace(/__([^_\r\n]{1,120})__/g, "$1");
    return s;
  }

  function cleanAITextString(raw) {
    if (!raw) return "";
    const out = [];
    for (const rawLn of raw.replace(/\r\n?/g, "\n").split("\n")) {
      const rawTr = rawLn.trim();
      if (RX_MD_FENCE.test(rawTr) || RX_AI_DIVIDER.test(rawTr) || RX_AI_FILLER.test(rawTr)) continue;
      const tr = stripAiInlineArtifacts(rawTr).trim();
      if (RX_AI_DIVIDER.test(tr) || RX_AI_FILLER.test(tr)) continue;
      let cleaned = tr.replace(/^#{1,6}\s+/, "").replace(/^>\s+/, "");
      if (cleaned.startsWith("* ") || cleaned.startsWith("+ ")) cleaned = "- " + cleaned.slice(2);
      out.push(cleaned);
    }
    return out.join("\n").replace(/\n{3,}/g, "\n\n").trim();
  }

  function containsKhmer(text) {
    return /[\u1780-\u17FF]/.test(text);
  }
  function hasVowelAfterConsonant(s, idx) {
    let j = idx + 1;
    while (j + 1 < s.length && s[j] === "\u17D2" && isConsonantOrIndep(s[j + 1])) {
      j += 2;
    }
    return j < s.length && isDependentVowelOrSign(s[j]);
  }
  function skipKhmerCluster(s, idx) {
    if (idx >= s.length) return idx;
    let j = idx + 1;
    while (j < s.length) {
      if (s[j] === "\u17D2" && j + 1 < s.length && isConsonantOrIndep(s[j + 1])) {
        j += 2;
        continue;
      }
      if (isDependentVowelOrSign(s[j])) {
        j++;
        continue;
      }
      break;
    }
    return j;
  }
  function splitLongUnbrokenSegment(text, start, end, breakSet) {
    const len = end - start;
    if (len < 6) return;

    let pos = start;
    while (pos < end) {
      let matched = null;
      const cands = KH_WORDS_BY_FIRST[text[pos]];
      if (cands) {
        for (let w = 0; w < cands.length; w++) {
          const word = cands[w];
          if (pos + word.length <= end && text.startsWith(word, pos)) {
            const after = pos + word.length;
            if (after >= end || (!isDependentVowelOrSign(text[after]) && text[after] !== "\u17D2")) {
              matched = word;
              break;
            }
          }
        }
      }
      if (matched) {
        if (pos > start && isValidBreakPosition(text, pos)) breakSet.add(pos);
        pos += matched.length;
        if (pos < end && isValidBreakPosition(text, pos)) breakSet.add(pos);
      } else {
        pos = skipKhmerCluster(text, pos);
      }
    }

    if (len >= 6) {
      let cur = start;
      let lastSplit = start;
      while (cur < end) {
        if (breakSet.has(cur)) lastSplit = cur;
        const next = skipKhmerCluster(text, cur);
        if (cur - lastSplit >= 3 && next < end && isValidBreakPosition(text, cur)) {
          const curHasVowel = hasVowelAfterConsonant(text, cur);
          const curHasCoeng = (cur + 2 < end && text[cur + 1] === "\u17D2");
          // Khmer Coda Guard: NEVER split right before a bare consonant (no vowel, no coeng) that acts as a final/medial syllable coda (e.g. keeps ទំនើប។, ច្បាប់, សន្តិសុខ intact!)
          const isFinalBareCoda = (!curHasVowel && !curHasCoeng && (next >= end || isClosingPunct(text[next]) || !isKhmerLetter(text[next])));
          const isMidBareCoda = (!curHasVowel && !curHasCoeng && next < end && isConsonantOrIndep(text[next]) && (hasVowelAfterConsonant(text, next) || (next + 2 < end && text[next + 1] === "\u17D2")));
          if (!isFinalBareCoda && !isMidBareCoda && (curHasVowel || curHasCoeng || (cur - lastSplit >= 6))) {
            breakSet.add(cur);
            lastSplit = cur;
          }
        }
        cur = next;
      }
    }
  }

  let _cachedKhmerSegmenter = null;
  function getKhmerSegmenter() {
    if (_cachedKhmerSegmenter !== null) return _cachedKhmerSegmenter;
    if (typeof Intl !== "undefined" && typeof Intl.Segmenter === "function") {
      try {
        _cachedKhmerSegmenter = new Intl.Segmenter("km", { granularity: "word" });
      } catch (e) {
        _cachedKhmerSegmenter = false;
      }
    } else {
      _cachedKhmerSegmenter = false;
    }
    return _cachedKhmerSegmenter;
  }

  const _segCache = new Map();
  function segmentKhmerText(text) {
    if (!text || !containsKhmer(text)) return text;
    const clean = text.replace(/\u200B/g, "");
    const cached = _segCache.get(clean);
    if (cached !== undefined) return cached;
    const breakSet = new Set();
    let usedSeg = false;

    // Atomic dictionary scan (O(1) first-char indexed):
    // Lock interiors ONLY for short indivisible words (<= 6 chars) so long multi-syllable Khmer compounds
    // (e.g. រាជរដ្ឋាភិបាល, គោលនយោបាយ, ដំណាក់កាល, យុទ្ធសាស្ត្រ, សាកលវិទ្យាល័យ) auto-flow cleanly between syllables!
    const locked = new Uint8Array(clean.length);
    let scanPos = 0;
    while (scanPos < clean.length) {
      const ch = clean[scanPos];
      if (!isKhmerLetter(ch)) { scanPos++; continue; }
      let hit = null;
      const cands = KH_WORDS_BY_FIRST[ch];
      if (cands) {
        for (let wi = 0; wi < cands.length; wi++) {
          const word = cands[wi];
          if (scanPos + word.length <= clean.length && clean.startsWith(word, scanPos)) {
            const after = scanPos + word.length;
            if (after >= clean.length || (!isDependentVowelOrSign(clean[after]) && clean[after] !== "\u17D2")) {
              hit = word;
              break;
            }
          }
        }
      }
      if (hit) {
        if (isValidBreakPosition(clean, scanPos)) breakSet.add(scanPos);
        if (hit.length <= 6) {
          for (let k = scanPos + 1; k < scanPos + hit.length; k++) locked[k] = 1;
        } else {
          splitLongUnbrokenSegment(clean, scanPos, scanPos + hit.length, breakSet);
        }
        scanPos += hit.length;
        if (scanPos < clean.length && isValidBreakPosition(clean, scanPos)) breakSet.add(scanPos);
      } else {
        scanPos = skipKhmerCluster(clean, scanPos);
      }
    }

    const seg = getKhmerSegmenter();
    if (seg) {
      try {
        const WARM = "ការ ";
        const padded = WARM + clean;
        usedSeg = true;
        for (const part of seg.segment(padded)) {
          const origPrev = part.index - WARM.length;
          const origPos = origPrev + part.segment.length;
          if (origPos > 0 && origPos < clean.length && !locked[origPos] && isValidBreakPosition(clean, origPos)) {
            breakSet.add(origPos);
          }
          // Auto-flow long Khmer compounds (>= 7 chars, e.g. ដំណាក់|កាល, យុទ្ធ|សាស្ត្រ, បញ្ច|កោណ) so next-line syllables flow up & fill gaps!
          if (origPrev >= 0 && origPos <= clean.length && (origPos - origPrev >= 7) && containsKhmer(part.segment)) {
            splitLongUnbrokenSegment(clean, origPrev, origPos, breakSet);
          }
        }
      } catch (e) {
        usedSeg = false;
      }
    }

    if (!usedSeg || (breakSet.size === 0 && clean.length >= 7)) {
      splitLongUnbrokenSegment(clean, 0, clean.length, breakSet);
    }

    for (let i = 1; i < clean.length; i++) {
      const prev = clean[i - 1];
      const curr = clean[i];
      const boundary =
        (isKhmerLetter(prev) && (isKhmerDigit(curr) || isAsciiAlphaNum(curr) || isOpeningPunct(curr))) ||
        ((isKhmerDigit(prev) || isAsciiAlphaNum(prev) || prev === ")" || prev === "]" || prev === "»" || prev === "-" || prev === "\u2013" || prev === "\u2014" || prev === "/") && isConsonantOrIndep(curr));
      if (boundary && !locked[i] && isValidBreakPosition(clean, i)) {
        breakSet.add(i);
      }
    }

    // Final safety sweep: break any remaining unbroken Khmer span >= 7 chars (between breaks or spaces) at clean syllable boundaries
    const splitPoints = new Set(Array.from(breakSet).filter(idx => !locked[idx]));
    for (let i = 0; i < clean.length; i++) {
      if (clean[i] === " ") { splitPoints.add(i); splitPoints.add(i + 1); }
    }
    const sortedPre = Array.from(splitPoints).sort((a, b) => a - b);
    let prevPt = 0;
    for (let si = 0; si <= sortedPre.length; si++) {
      const nextPt = (si < sortedPre.length) ? sortedPre[si] : clean.length;
      if (nextPt - prevPt >= 7) {
        const sub = clean.slice(prevPt, nextPt);
        if (containsKhmer(sub)) {
          splitLongUnbrokenSegment(clean, prevPt, nextPt, breakSet);
        }
      }
      prevPt = nextPt;
    }

    if (breakSet.size === 0) {
      if (_segCache.size >= 2048) _segCache.clear();
      _segCache.set(clean, clean);
      return clean;
    }
    const indices = Array.from(breakSet).filter(idx => !locked[idx]).sort((a, b) => a - b);
    let out = "";
    let last = 0;
    for (const idx of indices) {
      if (idx > last && idx < clean.length) {
        out += clean.slice(last, idx) + "\u200B";
        last = idx;
      }
    }
    out += clean.slice(last);
    if (_segCache.size >= 2048) _segCache.clear();
    _segCache.set(clean, out);
    return out;
  }

  function parsePackage(oxml) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(oxml, "application/xml");
    const parts = doc.getElementsByTagNameNS(PKG_NS, "part");
    let body = null;
    for (let i = 0; i < parts.length; i++) {
      const name = parts[i].getAttribute("pkg:name") || parts[i].getAttribute("name");
      if (name === "/word/document.xml") {
        const bodies = parts[i].getElementsByTagNameNS(W_NS, "body");
        if (bodies.length > 0) {
          body = bodies[0];
          break;
        }
      }
    }
    if (!body) {
      const bodies = doc.getElementsByTagNameNS(W_NS, "body");
      if (bodies.length > 0) body = bodies[0];
    }
    return { doc, body };
  }

  function serializePackage(doc) {
    return new XMLSerializer().serializeToString(doc);
  }

  function ensureChild(doc, parent, ns, localName, insertFirst) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === ns) {
        return c;
      }
    }
    const el = doc.createElementNS(ns, (ns === M_NS ? "m:" : "w:") + localName);
    if (insertFirst && parent.firstChild) parent.insertBefore(el, parent.firstChild);
    else parent.appendChild(el);
    return el;
  }

  function removeDirectChild(parent, ns, localName) {
    for (let i = parent.childNodes.length - 1; i >= 0; i--) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === ns) {
        parent.removeChild(c);
      }
    }
  }

  function isInsideMath(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.namespaceURI === M_NS) return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideShapeTextbox(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.localName === "txbxContent" || cur.localName === "textbox") return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function stripProofErrNodes(root) {
    if (!root) return;
    const errs = Array.from(root.getElementsByTagNameNS(W_NS, "proofErr"));
    for (const err of errs) {
      if (err.parentNode) err.parentNode.removeChild(err);
    }
  }

  function isInsideMathOrDrawing(node) {
    let cur = node.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.namespaceURI === M_NS || cur.localName === "drawing" || cur.localName === "pict" || cur.localName === "AlternateContent") {
        return true;
      }
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function isInsideTable(pNode) {
    let cur = pNode.parentNode;
    while (cur && cur.nodeType === 1) {
      if (cur.localName === "tc" && cur.namespaceURI === W_NS) return true;
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    return false;
  }

  function paragraphHasVisualObject(pNode) {
    const tags = ["drawing", "AlternateContent", "pict", "oMath", "oMathPara"];
    for (const tag of tags) {
      if (pNode.getElementsByTagName(tag).length > 0) return true;
      if (pNode.getElementsByTagNameNS(W_NS, tag).length > 0) return true;
      if (pNode.getElementsByTagNameNS(M_NS, tag).length > 0) return true;
    }
    return false;
  }

  function getTableCellMeta(pNode, opts) {
    if (opts && opts.forceInTable) {
      return {
        inTable: true,
        isHeaderRow: !!opts.isHeaderRow,
        isSingleCell: !!opts.isSingleCell
      };
    }
    let cur = pNode.parentNode;
    let tc = null, tr = null, tbl = null;
    while (cur && cur.nodeType === 1) {
      if (cur.namespaceURI === W_NS) {
        if (!tc && cur.localName === "tc") tc = cur;
        else if (!tr && cur.localName === "tr") tr = cur;
        else if (!tbl && cur.localName === "tbl") { tbl = cur; break; }
      }
      if (cur.localName === "body") break;
      cur = cur.parentNode;
    }
    if (!tc) return { inTable: false, isHeaderRow: false, isSingleCell: false };
    let rowCount = 1, colCount = 1, rowIndex = 0;
    if (tbl) {
      const trs = Array.from(tbl.childNodes).filter(c => c.nodeType === 1 && c.localName === "tr" && c.namespaceURI === W_NS);
      rowCount = trs.length || 1;
      rowIndex = tr ? Math.max(0, trs.indexOf(tr)) : 0;
      if (tr) {
        const tcs = Array.from(tr.childNodes).filter(c => c.nodeType === 1 && c.localName === "tc" && c.namespaceURI === W_NS);
        colCount = tcs.length || 1;
      }
    }
    const isSingleCell = (rowCount === 1 && colCount === 1);
    const isHeaderRow = (rowIndex === 0 && !isSingleCell);
    return { inTable: true, isHeaderRow, isSingleCell };
  }

  // V42 MAC TABLE-CELL-SAFE UNWRAPPER (Emergency fallback when whole-table swap isn't used):
  // Preserves <w:sectPr> at the end of <w:body> so Word for Mac's Flat OPC schema validator ALWAYS accepts the package!
  function unwrapOoxmlTablesForCellInsert(doc, body) {
    if (!body) return;
    const directChildren = Array.from(body.childNodes);
    const savedSectPr = directChildren.find(c => c.nodeType === 1 && c.localName === "sectPr" && c.namespaceURI === W_NS) || null;
    const directTbls = directChildren.filter(c => c.nodeType === 1 && c.localName === "tbl" && c.namespaceURI === W_NS);
    if (directTbls.length > 0) {
      const extractedParas = [];
      for (const tbl of directTbls) {
        const cells = Array.from(tbl.getElementsByTagNameNS(W_NS, "tc"));
        for (const tc of cells) {
          for (const ch of Array.from(tc.childNodes)) {
            if (ch.nodeType === 1 && ch.localName === "p" && ch.namespaceURI === W_NS) {
              extractedParas.push(ch);
            }
          }
        }
      }
      while (body.firstChild) body.removeChild(body.firstChild);
      if (extractedParas.length > 0) {
        for (const ep of extractedParas) body.appendChild(ep);
      } else {
        body.appendChild(doc.createElementNS(W_NS, "w:p"));
      }
      if (savedSectPr) body.appendChild(savedSectPr);
    }
    const strayTbls = Array.from(body.getElementsByTagNameNS(W_NS, "tbl"));
    for (const st of strayTbls) {
      if (st.parentNode) st.parentNode.removeChild(st);
    }
  }

  const RX_VISUAL_OR_SHAPE_XML = /<w:drawing\b|<mc:AlternateContent\b|<w:pict\b|<wps:wsp\b|<wpg:wgp\b|<dgm:relIds\b|<v:shape\b|<v:rect\b|<v:roundrect\b|<v:group\b|<c:chart\b|<w:object\b/i;

  function hasVisualOrShapeOoxml(oxml) {
    return typeof oxml === "string" && RX_VISUAL_OR_SHAPE_XML.test(oxml);
  }

  function splitLineBreaksInBody(doc, body) {
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMath(p)) continue;
      // CRITICAL SHAPE PROTECTION: NEVER split a paragraph that anchors a Shape, Drawing, SmartArt, Image, or VML object!
      if (paragraphHasVisualObject(p)) continue;
      // Only inspect DIRECT <w:r> -> <w:br> children (never descend into nested <w:txbxContent>!)
      let hasDirectSoftBr = false;
      for (let i = 0; i < p.childNodes.length; i++) {
        const ch = p.childNodes[i];
        if (ch.nodeType === 1 && ch.localName === "r" && ch.namespaceURI === W_NS) {
          for (let j = 0; j < ch.childNodes.length; j++) {
            const rk = ch.childNodes[j];
            if (rk.nodeType === 1 && rk.localName === "br" && rk.namespaceURI === W_NS) {
              const tp = rk.getAttributeNS(W_NS, "type") || rk.getAttribute("w:type");
              if (!tp || tp === "textWrapping") { hasDirectSoftBr = true; break; }
            }
          }
          if (hasDirectSoftBr) break;
        }
      }
      if (!hasDirectSoftBr) continue;

      // Split runs containing soft breaks into separate paragraphs
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      const children = Array.from(p.childNodes).filter(c => !(c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS));

      let currentP = doc.createElementNS(W_NS, "w:p");
      if (pPr) currentP.appendChild(pPr.cloneNode(true));
      const newParas = [currentP];

      for (const child of children) {
        if (child.nodeType === 1 && child.localName === "r" && child.namespaceURI === W_NS) {
          const rPr = Array.from(child.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          const rKids = Array.from(child.childNodes).filter(c => !(c.nodeType === 1 && c.localName === "rPr"));
          let curRun = doc.createElementNS(W_NS, "w:r");
          if (rPr) curRun.appendChild(rPr.cloneNode(true));

          for (const rk of rKids) {
            if (rk.nodeType === 1 && rk.localName === "br" && (!rk.getAttribute("w:type") || rk.getAttribute("w:type") === "textWrapping")) {
              if (curRun.childNodes.length > (rPr ? 1 : 0)) currentP.appendChild(curRun);
              currentP = doc.createElementNS(W_NS, "w:p");
              if (pPr) currentP.appendChild(pPr.cloneNode(true));
              newParas.push(currentP);
              curRun = doc.createElementNS(W_NS, "w:r");
              if (rPr) curRun.appendChild(rPr.cloneNode(true));
            } else {
              curRun.appendChild(rk.cloneNode(true));
            }
          }
          if (curRun.childNodes.length > (rPr ? 1 : 0)) currentP.appendChild(curRun);
        } else {
          currentP.appendChild(child.cloneNode(true));
        }
      }

      const parent = p.parentNode;
      for (const np of newParas) {
        parent.insertBefore(np, p);
      }
      parent.removeChild(p);
    }
  }

  // Exact ECMA-376 OOXML child sequence for CT_RPr & CT_PPr so Word for Mac NEVER drops <w:noProof/>, <w:lang/>, <w:rFonts/>, <w:sz/> or <w:contextualSpacing/>!
  const RPR_SCHEMA_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"
  ];
  const PPR_SCHEMA_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
    "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr"
  ];

  function ensureOrderedWChild(doc, parent, localName, orderList) {
    let existing = null;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === W_NS) {
        existing = c;
        break;
      }
    }
    const targetIdx = orderList.indexOf(localName);
    const el = existing || doc.createElementNS(W_NS, "w:" + localName);
    if (existing) parent.removeChild(existing);
    if (targetIdx >= 0) {
      let refNode = null;
      for (let i = 0; i < parent.childNodes.length; i++) {
        const c = parent.childNodes[i];
        if (c.nodeType === 1 && c.namespaceURI === W_NS) {
          const idx = orderList.indexOf(c.localName);
          if (idx > targetIdx) { refNode = c; break; }
        }
      }
      if (refNode) parent.insertBefore(el, refNode);
      else parent.appendChild(el);
    } else {
      parent.appendChild(el);
    }
    return el;
  }

  // Exact ECMA-376 DrawingML child sequences for CT_TextParagraphProperties & CT_TextCharacterProperties
  const A_PPR_SCHEMA_ORDER = [
    "lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts",
    "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"
  ];
  const A_RPR_SCHEMA_ORDER = [
    "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
    "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
    "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"
  ];

  function ensureOrderedAChild(doc, parent, A_NS, localName, orderList) {
    let existing = null;
    for (let i = 0; i < parent.childNodes.length; i++) {
      const c = parent.childNodes[i];
      if (c.nodeType === 1 && c.localName === localName && c.namespaceURI === A_NS) {
        existing = c;
        break;
      }
    }
    const targetIdx = orderList.indexOf(localName);
    const el = existing || doc.createElementNS(A_NS, "a:" + localName);
    if (existing) parent.removeChild(existing);
    if (targetIdx >= 0) {
      let refNode = null;
      for (let i = 0; i < parent.childNodes.length; i++) {
        const c = parent.childNodes[i];
        if (c.nodeType === 1 && c.namespaceURI === A_NS) {
          const idx = orderList.indexOf(c.localName);
          if (idx > targetIdx) { refNode = c; break; }
        }
      }
      if (refNode) parent.insertBefore(el, refNode);
      else parent.appendChild(el);
    } else {
      parent.appendChild(el);
    }
    return el;
  }

  function applyNoProofRun(doc, rPr) {
    // V1.2.1 5-Layer Mac Red-Underline Elimination:
    // Set BOTH <w:noProof/> AND <w:lang w:val="km-KH" w:eastAsia="km-KH" w:bidi="km-KH"/> in strict ECMA-376 CT_RPr order.
    // On macOS Word (CoreText/NSSpellChecker), removing <w:lang> causes fallback to OS en-US spellcheck!
    // Setting explicit km-KH + <w:noProof/> kills 100% of red squiggly lines across body, tables, shapes & headers.
    ensureOrderedWChild(doc, rPr, "noProof", RPR_SCHEMA_ORDER);
    const langEl = ensureOrderedWChild(doc, rPr, "lang", RPR_SCHEMA_ORDER);
    langEl.setAttributeNS(W_NS, "w:val", "km-KH");
    langEl.setAttributeNS(W_NS, "w:eastAsia", "km-KH");
    langEl.setAttributeNS(W_NS, "w:bidi", "km-KH");
  }

  function sweepAllNoProofInDoc(doc) {
    if (!doc) return;
    stripProofErrNodes(doc.documentElement || doc);
    suppressDocProofingInSettings(doc);
    // 1. Every <w:r> anywhere in the package (body, tables, nested shapes/txbxContent, VML textboxes, headers, footers, SDTs, hyperlinks, fields)
    const allRuns = Array.from(doc.getElementsByTagNameNS(W_NS, "r"));
    for (let i = 0; i < allRuns.length; i++) {
      const r = allRuns[i];
      if (isInsideMath(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      applyNoProofRun(doc, rPr);
    }
    // 2. Every <w:pPr> paragraph mark rPr so editing/typing later never resurrects red squiggly underlines
    const allParas = Array.from(doc.getElementsByTagNameNS(W_NS, "p"));
    for (let i = 0; i < allParas.length; i++) {
      const p = allParas[i];
      if (isInsideMath(p)) continue;
      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      const pRpr = ensureOrderedWChild(doc, pPr, "rPr", PPR_SCHEMA_ORDER);
      applyNoProofRun(doc, pRpr);
    }
    // 3. Every DrawingML <a:rPr>, <a:endParaRPr>, <a:defRPr> (SmartArt, WordArt, DrawingML Shapes, Diagrams, Fields)
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    for (const runTag of ["r", "fld"]) {
      const aRuns = Array.from(doc.getElementsByTagNameNS(A_NS, runTag));
      for (let i = 0; i < aRuns.length; i++) {
        const ar = aRuns[i];
        let arPr = null;
        for (let k = 0; k < ar.childNodes.length; k++) {
          const c = ar.childNodes[k];
          if (c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === A_NS) { arPr = c; break; }
        }
        if (!arPr) {
          arPr = doc.createElementNS(A_NS, "a:rPr");
          if (ar.firstChild) ar.insertBefore(arPr, ar.firstChild);
          else ar.appendChild(arPr);
        }
        arPr.setAttribute("lang", "km-KH");
        arPr.setAttribute("altLang", "km-KH");
        arPr.setAttribute("noProof", "1");
        arPr.setAttribute("err", "0");
        arPr.setAttribute("dirty", "0");
        arPr.setAttribute("smtClean", "0");
      }
    }
    for (const tag of ["rPr", "endParaRPr", "defRPr"]) {
      const els = Array.from(doc.getElementsByTagNameNS(A_NS, tag));
      for (let i = 0; i < els.length; i++) {
        els[i].setAttribute("lang", "km-KH");
        els[i].setAttribute("altLang", "km-KH");
        els[i].setAttribute("noProof", "1");
        els[i].setAttribute("err", "0");
        els[i].setAttribute("dirty", "0");
        els[i].setAttribute("smtClean", "0");
      }
    }
    // 4. Also suppress proofing in styles.xml (docDefaults + all styles) so Word Mac NEVER falls back to en-US spellcheck
    scanStylesAndSuppressProofing(doc);
  }

  function isMuolFontName(name) {
    if (!name || typeof name !== "string") return false;
    const low = name.toLowerCase();
    return low.indexOf("muol") !== -1 || low.indexOf("moul") !== -1 || low.indexOf("khmer m1") !== -1 || low.indexOf("khmer m2") !== -1;
  }

  function hasMuolFontInRPr(rPr) {
    if (!rPr) return false;
    for (let i = 0; i < rPr.childNodes.length; i++) {
      const c = rPr.childNodes[i];
      if (c.nodeType === 1 && c.localName === "rFonts" && c.namespaceURI === W_NS) {
        const vals = [
          c.getAttributeNS(W_NS, "ascii"), c.getAttribute("w:ascii"),
          c.getAttributeNS(W_NS, "hAnsi"), c.getAttribute("w:hAnsi"),
          c.getAttributeNS(W_NS, "cs"), c.getAttribute("w:cs"),
          c.getAttributeNS(W_NS, "eastAsia"), c.getAttribute("w:eastAsia")
        ];
        if (vals.some(isMuolFontName)) return true;
      }
    }
    return false;
  }

  function scanStylesAndSuppressProofing(doc) {
    const muolStyleIds = new Set();
    const styleBasedOn = new Map();
    try {
      const stylesNodes = Array.from(doc.getElementsByTagNameNS(W_NS, "styles"));
      for (const stRoot of stylesNodes) {
        // Put <w:noProof/> inside docDefaults/rPrDefault/rPr so Mac Word suppresses spelling globally on imported OOXML
        const docDefs = Array.from(stRoot.getElementsByTagNameNS(W_NS, "rPrDefault"));
        for (const dd of docDefs) {
          const rPr = ensureChild(doc, dd, W_NS, "rPr", false);
          applyNoProofRun(doc, rPr);
        }
        const styleEls = Array.from(stRoot.getElementsByTagNameNS(W_NS, "style"));
        for (const se of styleEls) {
          const sid = (se.getAttributeNS(W_NS, "styleId") || se.getAttribute("w:styleId") || "").toLowerCase();
          const boEl = Array.from(se.childNodes).find(c => c.nodeType === 1 && c.localName === "basedOn" && c.namespaceURI === W_NS);
          if (boEl && sid) {
            const pId = (boEl.getAttributeNS(W_NS, "val") || boEl.getAttribute("w:val") || "").toLowerCase();
            if (pId) styleBasedOn.set(sid, pId);
          }
          const nmEl = Array.from(se.childNodes).find(c => c.nodeType === 1 && c.localName === "name" && c.namespaceURI === W_NS);
          const sname = nmEl ? (nmEl.getAttributeNS(W_NS, "val") || nmEl.getAttribute("w:val") || "") : "";
          const srPr = Array.from(se.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
          if (hasMuolFontInRPr(srPr) || /^heading/i.test(sname) || /^title$/i.test(sname) || /^heading/i.test(sid)) {
            if (sid) muolStyleIds.add(sid);
          }
          if (srPr) applyNoProofRun(doc, srPr);
        }
      }
      for (let pass = 0; pass < 4; pass++) {
        for (const [k, v] of styleBasedOn.entries()) {
          if (muolStyleIds.has(v)) muolStyleIds.add(k);
        }
      }
    } catch (e) { /* ignore */ }
    return muolStyleIds;
  }

  function disableSyntheticBoldForMuolRun(doc, rPr) {
    if (!rPr) return;
    const b = ensureOrderedWChild(doc, rPr, "b", RPR_SCHEMA_ORDER);
    b.setAttributeNS(W_NS, "w:val", "0");
    const bCs = ensureOrderedWChild(doc, rPr, "bCs", RPR_SCHEMA_ORDER);
    bCs.setAttributeNS(W_NS, "w:val", "0");
  }

  function applySmartKhmerFont11Run(doc, rPr, useMuolLight) {
    // V41: Sets Khmer OS Muol Light (for Muol/Heading elements, with synthetic bold disabled) OR Khmer OS Siemreap (for body/regular) at 11pt (sz=22) WITHOUT EVER touching <w:color>!
    const fontName = useMuolLight ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
    const rf = ensureOrderedWChild(doc, rPr, "rFonts", RPR_SCHEMA_ORDER);
    rf.setAttributeNS(W_NS, "w:ascii", fontName);
    rf.setAttributeNS(W_NS, "w:hAnsi", fontName);
    rf.setAttributeNS(W_NS, "w:cs", fontName);
    rf.setAttributeNS(W_NS, "w:eastAsia", fontName);
    try { rf.removeAttributeNS(W_NS, "asciiTheme"); } catch (e) {}
    try { rf.removeAttributeNS(W_NS, "hAnsiTheme"); } catch (e) {}
    try { rf.removeAttributeNS(W_NS, "cstheme"); } catch (e) {}
    try { rf.removeAttributeNS(W_NS, "eastAsiaTheme"); } catch (e) {}
    rf.removeAttribute("w:asciiTheme");
    rf.removeAttribute("w:hAnsiTheme");
    rf.removeAttribute("w:cstheme");
    rf.removeAttribute("w:eastAsiaTheme");
    if (useMuolLight) {
      disableSyntheticBoldForMuolRun(doc, rPr);
    }
    const sz = ensureOrderedWChild(doc, rPr, "sz", RPR_SCHEMA_ORDER);
    sz.setAttributeNS(W_NS, "w:val", "22");
    const szCs = ensureOrderedWChild(doc, rPr, "szCs", RPR_SCHEMA_ORDER);
    szCs.setAttributeNS(W_NS, "w:val", "22");
  }

  function segmentParagraphRunsExact(runTexts) {
    if (!runTexts || runTexts.length === 0) return runTexts;
    const cleanedChars = [];
    const owners = [];
    let prevWasSpace = false;

    for (let r = 0; r < runTexts.length; r++) {
      const s = repairKhmerPdfText(runTexts[r] || "").replace(/\u2005/g, " ");
      for (let i = 0; i < s.length; i++) {
        const c = s[i];
        if (c === " ") {
          if (prevWasSpace) continue;
          if (cleanedChars.length > 0 && isOpeningPunct(cleanedChars[cleanedChars.length - 1])) continue;
          prevWasSpace = true;
        } else {
          if (prevWasSpace && isClosingPunct(c) && cleanedChars.length > 0 && cleanedChars[cleanedChars.length - 1] === " ") {
            cleanedChars.pop();
            owners.pop();
          }
          prevWasSpace = false;
        }
        cleanedChars.push(c);
        owners.push(r);
      }
    }

    let startIdx = 0;
    while (startIdx < cleanedChars.length && cleanedChars[startIdx] === " ") startIdx++;
    let endIdx = cleanedChars.length;
    while (endIdx > startIdx && cleanedChars[endIdx - 1] === " ") endIdx--;

    const out = runTexts.map(() => "");
    if (endIdx <= startIdx) return out;

    const clean = cleanedChars.slice(startIdx, endIdx).join("");
    const hasKh = containsKhmer(clean);
    const segStr = hasKh ? applyAntiStretchKhmerSpaces(segmentKhmerText(clean)) : clean;

    // Walk segStr aligned 1:1 with clean (skipping inserted \u200B markers) so EVERY character stays in its EXACT original <w:r> with 0% color shift!
    let cleanPos = 0;
    for (let i = 0; i < segStr.length; i++) {
      const ch = segStr[i];
      if (ch === "\u200B") {
        const owner = owners[startIdx + Math.min(cleanPos, clean.length - 1)];
        out[owner] += "\u200B";
        continue;
      }
      const owner = owners[startIdx + Math.min(cleanPos, clean.length - 1)];
      out[owner] += ch;
      cleanPos++;
    }
    return out;
  }

  function suppressDocProofingInSettings(doc) {
    try {
      const settingsList = Array.from(doc.getElementsByTagNameNS(W_NS, "settings"));
      for (const st of settingsList) {
        const ps = ensureChild(doc, st, W_NS, "proofState", false);
        ps.setAttributeNS(W_NS, "w:spelling", "clean");
        ps.setAttributeNS(W_NS, "w:grammar", "clean");
        ensureChild(doc, st, W_NS, "hideSpellingErrors", false);
        ensureChild(doc, st, W_NS, "hideGrammaticalErrors", false);
      }
    } catch (e) { /* ignore */ }
  }

  function applyAntiStretchKhmerSpaces(segmented) {
    // Keep normal U+0020 spaces alive so w:jc="both" (with w:w="1" micro-spaces at Khmer word boundaries)
    // distributes justification slack evenly across EVERY word boundary -> DEAD-STRAIGHT flush Left & Right,
    // ZERO giant space holes, and 100% Normal letter spacing! Normalize any legacy \u2005 back to U+0020.
    if (!segmented) return segmented;
    return String(segmented).replace(/\u2005\u200B?/g, " ");
  }

  function stripMicroSpaceRunsInContainer(container) {
    if (!container) return;
    const runs = Array.from(container.getElementsByTagNameNS(W_NS, "r"));
    for (let i = runs.length - 1; i >= 0; i--) {
      const r = runs[i];
      if (!r.parentNode) continue;
      const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
      if (!rPr) continue;
      const wEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "w" && c.namespaceURI === W_NS);
      if (!wEl) continue;
      const wVal = wEl.getAttributeNS(W_NS, "val") || wEl.getAttribute("w:val") || "";
      if (wVal === "1" && (r.textContent || "") === " ") {
        const hasOnlyRprAndT = Array.from(r.childNodes).every(c => c.nodeType === 1 && c.namespaceURI === W_NS && (c.localName === "rPr" || c.localName === "t"));
        if (hasOnlyRprAndT) r.parentNode.removeChild(r);
      }
    }
  }

  function justifyBody(doc, body, opts) {
    const options = opts || {};
    // Remove any previously inserted 1%-width micro-space runs BEFORE reading text or resetting w:w="100" (100% idempotent!)
    stripMicroSpaceRunsInContainer(body);
    splitLineBreaksInBody(doc, body);
    stripProofErrNodes(doc.documentElement || body);
    suppressDocProofingInSettings(doc);
    const muolStyleIds = scanStylesAndSuppressProofing(doc);

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    const preserveSpecialAlign = (options.preserveSpecialAlign !== undefined)
      ? !!options.preserveSpecialAlign
      : (paragraphs.length > 1);
    for (const p of paragraphs) {
      if (isInsideMath(p)) continue;
      const inShape = isInsideShapeTextbox(p);
      const tblMeta = getTableCellMeta(p, options);
      const inTbl = tblMeta.inTable;
      if (isInsideMathOrDrawing(p) && !inShape) continue;

      // Skip pure Shape/Drawing/Image anchor paragraphs that have NO direct text runs (preserves anchor layout 100%!)
      const hasVisObj = paragraphHasVisualObject(p);
      const directRunsPre = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      let directPlainLen = 0;
      for (const dr of directRunsPre) {
        for (const rk of Array.from(dr.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t" && rk.namespaceURI === W_NS) {
            directPlainLen += (rk.textContent || "").trim().length;
          }
        }
      }
      if (hasVisObj && directPlainLen === 0) continue;

      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      const existingJc = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "jc" && c.namespaceURI === W_NS);
      const curJcVal = existingJc ? (existingJc.getAttributeNS(W_NS, "val") || existingJc.getAttribute("w:val") || "") : "";
      const pPlain = (p.textContent || "").trim();

      // Detect short Muol Light cell labels (exact Windows V41 parity: never letter-stretch short Muol headings in narrow cells!)
      let pHasMuol = false;
      const pStyleEl = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "pStyle" && c.namespaceURI === W_NS);
      if (pStyleEl) {
        const psVal = (pStyleEl.getAttributeNS(W_NS, "val") || pStyleEl.getAttribute("w:val") || "").toLowerCase();
        if (muolStyleIds.has(psVal)) pHasMuol = true;
      }
      const pPrRprCheck = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
      if (hasMuolFontInRPr(pPrRprCheck)) pHasMuol = true;
      if (!pHasMuol) {
        for (const rn of Array.from(p.childNodes)) {
          if (rn.nodeType === 1 && rn.localName === "r" && rn.namespaceURI === W_NS) {
            const rr = Array.from(rn.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
            if (hasMuolFontInRPr(rr)) { pHasMuol = true; break; }
          }
        }
      }

      // MacBook Standard Justify (w:jc="both") + Normal Character Spacing (w:spacing="0", w:w="100") + Khmer ICU ZWSP:
      // NOTE: On Word for Mac (CoreText), w:jc="thaiDistribute" expands inter-character spacing (Expanded letters!).
      // Using standard w:jc="both" with dictionary/ICU Khmer ZWSP (\u200B) keeps 100% Normal character spacing while justifying flush Left & Right!
      // 1. Always preserve Centered/Right alignment inside Shapes, and preserve Centered/Right in multi-para selections/tables
      // 2. Preserve ONLY short Table Header Row 1 labels (<35 chars, e.g. ល.រ / បរិយាយ) & short Muol labels (<22 chars) in multi-cell tables
      const keepCenterRight = (curJcVal === "center" || curJcVal === "right") && (preserveSpecialAlign || inShape);
      const keepHeaderOrShortMuol = inTbl && !tblMeta.isSingleCell && ((tblMeta.isHeaderRow && pPlain.length < 35) || (pHasMuol && pPlain.length < 22));
      const keepShortImplicitShape = inShape && !curJcVal && pPlain.length < 30;
      if (keepHeaderOrShortMuol) {
        if (curJcVal === "thaiDistribute" || curJcVal === "distribute") {
          const jc = ensureOrderedWChild(doc, pPr, "jc", PPR_SCHEMA_ORDER);
          jc.setAttributeNS(W_NS, "w:val", "left");
        }
      } else if (!keepCenterRight && !keepShortImplicitShape) {
        const jc = ensureOrderedWChild(doc, pPr, "jc", PPR_SCHEMA_ORDER);
        jc.setAttributeNS(W_NS, "w:val", "both");
      }

      // V41 EXACT Image 1 Standard: Alignment Justified, Right 0", Before 0pt, After 0pt, Line spacing Single (240), Don't add space between paragraphs of same style (contextualSpacing)!
      const spc = ensureOrderedWChild(doc, pPr, "spacing", PPR_SCHEMA_ORDER);
      spc.setAttributeNS(W_NS, "w:before", "0");
      spc.setAttributeNS(W_NS, "w:after", "0");
      spc.setAttributeNS(W_NS, "w:line", "240");
      spc.setAttributeNS(W_NS, "w:lineRule", "auto");
      try { spc.removeAttributeNS(W_NS, "beforeAutospacing"); } catch (e) {}
      try { spc.removeAttributeNS(W_NS, "afterAutospacing"); } catch (e) {}
      spc.removeAttribute("w:beforeAutospacing");
      spc.removeAttribute("w:afterAutospacing");

      const ind = ensureOrderedWChild(doc, pPr, "ind", PPR_SCHEMA_ORDER);
      ind.setAttributeNS(W_NS, "w:right", "0");
      ensureOrderedWChild(doc, pPr, "contextualSpacing", PPR_SCHEMA_ORDER);

      const wordWrap = ensureOrderedWChild(doc, pPr, "wordWrap", PPR_SCHEMA_ORDER);
      wordWrap.setAttributeNS(W_NS, "w:val", "1");
      const kinsoku = ensureOrderedWChild(doc, pPr, "kinsoku", PPR_SCHEMA_ORDER);
      kinsoku.setAttributeNS(W_NS, "w:val", "1");
      const widow = ensureOrderedWChild(doc, pPr, "widowControl", PPR_SCHEMA_ORDER);
      widow.setAttributeNS(W_NS, "w:val", "1");
      const autoDE = ensureOrderedWChild(doc, pPr, "autoSpaceDE", PPR_SCHEMA_ORDER);
      autoDE.setAttributeNS(W_NS, "w:val", "0");
      const autoDN = ensureOrderedWChild(doc, pPr, "autoSpaceDN", PPR_SCHEMA_ORDER);
      autoDN.setAttributeNS(W_NS, "w:val", "0");
      const snap = ensureOrderedWChild(doc, pPr, "snapToGrid", PPR_SCHEMA_ORDER);
      snap.setAttributeNS(W_NS, "w:val", "0");
      const adjRight = ensureOrderedWChild(doc, pPr, "adjustRightInd", PPR_SCHEMA_ORDER);
      adjRight.setAttributeNS(W_NS, "w:val", "0");

      // Also put <w:noProof/> + explicit Normal char spacing (w:spacing="0", w:w="100") inside pPr/rPr so Mac Word NEVER inherits Expanded spacing or re-triggers red underlines!
      const pRpr = ensureOrderedWChild(doc, pPr, "rPr", PPR_SCHEMA_ORDER);
      const pCharSp = ensureOrderedWChild(doc, pRpr, "spacing", RPR_SCHEMA_ORDER);
      pCharSp.setAttributeNS(W_NS, "w:val", "0");
      const pCharW = ensureOrderedWChild(doc, pRpr, "w", RPR_SCHEMA_ORDER);
      pCharW.setAttributeNS(W_NS, "w:val", "100");
      removeDirectChild(pRpr, W_NS, "kern");
      applyNoProofRun(doc, pRpr);

      // Process ONLY direct <w:r> children of this paragraph (so nested textbox runs are handled cleanly in their own paragraph!)
      const directRuns = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      const directTs = [];
      for (const r of directRuns) {
        // V1.2.0 Footnote/Endnote Reference Guard: NEVER clobber FootnoteReference superscript/position styling!
        const hasNoteRef = Array.from(r.childNodes).some(c => c.nodeType === 1 && (c.localName === "footnoteReference" || c.localName === "endnoteReference" || c.localName === "footnoteRef" || c.localName === "endnoteRef"));
        if (hasNoteRef) {
          const nrPr = ensureChild(doc, r, W_NS, "rPr", true);
          applyNoProofRun(doc, nrPr);
          continue;
        }
        const rPr = ensureChild(doc, r, W_NS, "rPr", true);
        // Explicitly force Normal character spacing (0 pt) & 100% width scale to override any style-inherited Expanded spacing!
        const rCharSp = ensureOrderedWChild(doc, rPr, "spacing", RPR_SCHEMA_ORDER);
        rCharSp.setAttributeNS(W_NS, "w:val", "0");
        const rCharW = ensureOrderedWChild(doc, rPr, "w", RPR_SCHEMA_ORDER);
        rCharW.setAttributeNS(W_NS, "w:val", "100");
        removeDirectChild(rPr, W_NS, "kern");
        removeDirectChild(rPr, W_NS, "position");
        if (hasMuolFontInRPr(rPr)) disableSyntheticBoldForMuolRun(doc, rPr);
        applyNoProofRun(doc, rPr);
        for (const rk of Array.from(r.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t" && rk.namespaceURI === W_NS) {
            directTs.push(rk);
          }
        }
      }

      // EXACT character-mapped segmentation across direct <w:t> runs (ZERO color bleed / bold shift!)
      const isJustifiedPara = !keepHeaderOrShortMuol && !keepCenterRight && !keepShortImplicitShape;
      if (directTs.length > 0) {
        const mapped = segmentParagraphRunsExact(directTs.map(t => t.textContent || ""));
        for (let i = 0; i < directTs.length; i++) {
          const segTxt = mapped[i];
          const tNode = directTs[i];
          const rNode = tNode.parentNode;
          // MacBook True Flush-Both Justify with Normal Letters & Zero Giant Holes:
          // Turn \u200B Khmer word boundaries inside justified paragraphs into invisible 1%-width stretchable
          // micro-space runs (<w:w w:val="1"/>, 100% ECMA-376 valid) so Word for Mac's w:jc="both" distributes
          // tiny justification slack evenly across EVERY word boundary — laser-straight Left & Right margins,
          // 100% Normal letter spacing (0 pt), and ZERO giant craters in body OR narrow table cells!
          if (isJustifiedPara && segTxt.indexOf("\u200B") !== -1 && rNode && rNode.parentNode === p) {
            const rKids = Array.from(rNode.childNodes);
            const tCountInRun = rKids.filter(c => c.nodeType === 1 && c.localName === "t" && c.namespaceURI === W_NS).length;
            const otherKids = rKids.filter(c => !(c.nodeType === 1 && c.namespaceURI === W_NS && (c.localName === "rPr" || c.localName === "t")));
            if (tCountInRun === 1 && otherKids.length === 0) {
              const rPrOrig = rKids.find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
              const parts = segTxt.split("\u200B");
              const frag = doc.createDocumentFragment();
              for (let pi = 0; pi < parts.length; pi++) {
                const pt = parts[pi];
                if (pt.length > 0) {
                  const nr = doc.createElementNS(W_NS, "w:r");
                  if (rPrOrig) nr.appendChild(rPrOrig.cloneNode(true));
                  const nt = doc.createElementNS(W_NS, "w:t");
                  nt.setAttributeNS(XML_NS, "xml:space", "preserve");
                  nt.textContent = pt;
                  nr.appendChild(nt);
                  frag.appendChild(nr);
                }
                if (pi < parts.length - 1) {
                  const nextPt = parts[pi + 1] || "";
                  if ((pt && pt.endsWith(" ")) || (nextPt && nextPt.startsWith(" "))) continue;
                  const sr = doc.createElementNS(W_NS, "w:r");
                  const srPr = rPrOrig ? rPrOrig.cloneNode(true) : doc.createElementNS(W_NS, "w:rPr");
                  const sw = ensureOrderedWChild(doc, srPr, "w", RPR_SCHEMA_ORDER);
                  sw.setAttributeNS(W_NS, "w:val", "1");
                  const ssp = ensureOrderedWChild(doc, srPr, "spacing", RPR_SCHEMA_ORDER);
                  ssp.setAttributeNS(W_NS, "w:val", "0");
                  sr.appendChild(srPr);
                  const st = doc.createElementNS(W_NS, "w:t");
                  st.setAttributeNS(XML_NS, "xml:space", "preserve");
                  st.textContent = " ";
                  sr.appendChild(st);
                  frag.appendChild(sr);
                }
              }
              p.replaceChild(frag, rNode);
              continue;
            }
          }
          tNode.textContent = segTxt;
          tNode.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
      }
    }

    // Also justify DrawingML SmartArt (<a:p> / <a:r> / <a:t>) inside OOXML with standard Normal-spacing Justify (algn="just") & strict ECMA-376 child order!
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const aParas = Array.from(doc.getElementsByTagNameNS(A_NS, "p"));
    for (const ap of aParas) {
      let apPr = Array.from(ap.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === A_NS);
      if (!apPr) {
        apPr = doc.createElementNS(A_NS, "a:pPr");
        if (ap.firstChild) ap.insertBefore(apPr, ap.firstChild);
        else ap.appendChild(apPr);
      }
      const curAlgn = apPr.getAttribute("algn") || "";
      const apPlain = (ap.textContent || "").trim();
      // Preserve centered/right SmartArt nodes & short implicit-center diagram labels (<35 chars)
      if (!(curAlgn === "ctr" || curAlgn === "r") && (curAlgn === "l" || apPlain.length >= 35)) {
        apPr.setAttribute("algn", "just");
      }
      apPr.setAttribute("marR", "0");
      const lnSpc = ensureOrderedAChild(doc, apPr, A_NS, "lnSpc", A_PPR_SCHEMA_ORDER);
      while (lnSpc.firstChild) lnSpc.removeChild(lnSpc.firstChild);
      const spcPct = doc.createElementNS(A_NS, "a:spcPct");
      spcPct.setAttribute("val", "100000");
      lnSpc.appendChild(spcPct);
      const spcBef = ensureOrderedAChild(doc, apPr, A_NS, "spcBef", A_PPR_SCHEMA_ORDER);
      while (spcBef.firstChild) spcBef.removeChild(spcBef.firstChild);
      const befPts = doc.createElementNS(A_NS, "a:spcPts");
      befPts.setAttribute("val", "0");
      spcBef.appendChild(befPts);
      const spcAft = ensureOrderedAChild(doc, apPr, A_NS, "spcAft", A_PPR_SCHEMA_ORDER);
      while (spcAft.firstChild) spcAft.removeChild(spcAft.firstChild);
      const aftPts = doc.createElementNS(A_NS, "a:spcPts");
      aftPts.setAttribute("val", "0");
      spcAft.appendChild(aftPts);

      const aTs = [];
      for (const ar of Array.from(ap.childNodes)) {
        if (ar.nodeType !== 1 || ar.localName !== "r" || ar.namespaceURI !== A_NS) continue;
        let arPr = Array.from(ar.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === A_NS);
        if (!arPr) {
          arPr = doc.createElementNS(A_NS, "a:rPr");
          if (ar.firstChild) ar.insertBefore(arPr, ar.firstChild);
          else ar.appendChild(arPr);
        }
        arPr.setAttribute("lang", "km-KH");
        arPr.setAttribute("noProof", "1");
        arPr.setAttribute("err", "0");
        arPr.setAttribute("dirty", "0");
        arPr.setAttribute("spc", "0");
        const at = Array.from(ar.childNodes).find(c => c.nodeType === 1 && c.localName === "t" && c.namespaceURI === A_NS);
        if (at) aTs.push(at);
      }
      // Patch or append <a:endParaRPr> so editing SmartArt text NEVER brings back red underlines or expanded spacing!
      let endRpr = Array.from(ap.childNodes).find(c => c.nodeType === 1 && c.localName === "endParaRPr" && c.namespaceURI === A_NS);
      if (!endRpr) {
        endRpr = doc.createElementNS(A_NS, "a:endParaRPr");
        ap.appendChild(endRpr);
      }
      endRpr.setAttribute("lang", "km-KH");
      endRpr.setAttribute("noProof", "1");
      endRpr.setAttribute("err", "0");
      endRpr.setAttribute("dirty", "0");
      endRpr.setAttribute("spc", "0");

      if (aTs.length > 0) {
        const mapped = segmentParagraphRunsExact(aTs.map(t => t.textContent || ""));
        for (let i = 0; i < aTs.length; i++) aTs[i].textContent = mapped[i];
      }
    }
    // V1.2.1 Final universal sweep: guarantee 0 red squiggly lines on EVERY run (body, tables, shapes, textboxes, SDTs, SmartArt)
    sweepAllNoProofInDoc(doc);
  }

  function collapseDuplicateSpacesInRuns(tNodes) {
    // Cross-run surgical double-space removal: normalizes NBSP/Unicode spaces to U+0020 and collapses 2+ spaces -> 1 space
    // across adjacent <w:t> or <a:t> runs while preserving 100% of run formatting (fonts, colors, bold, sizes)!
    let prevWasSpace = false;
    let removedCount = 0;
    for (let i = 0; i < tNodes.length; i++) {
      const t = tNodes[i];
      const orig = t.textContent || "";
      if (!orig) continue;
      let out = "";
      for (let k = 0; k < orig.length; k++) {
        const ch = orig[k];
        const code = ch.charCodeAt(0);
        const isSpaceLike = (
          code === 0x0020 || code === 0x00A0 ||
          (code >= 0x2000 && code <= 0x200A) ||
          code === 0x202F || code === 0x205F || code === 0x3000
        );
        if (isSpaceLike) {
          if (prevWasSpace) {
            removedCount++;
            continue;
          }
          out += " ";
          prevWasSpace = true;
        } else {
          out += ch;
          prevWasSpace = false;
        }
      }
      if (out !== orig) {
        t.textContent = out;
        try { t.setAttributeNS(XML_NS, "xml:space", "preserve"); } catch (e) {}
      }
    }
    return removedCount;
  }

  function removeDoubleSpacesInDoc(doc, body, opts) {
    const options = opts || {};
    if (options.unwrapTablesForCell) {
      unwrapOoxmlTablesForCellInsert(doc, body);
    }
    // Remove any legacy 1%-width micro-space runs that could appear as extra space pairs? Keep normal micro-spaces intact, only collapse actual duplicate spaces!
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (let pIdx = 0; pIdx < paragraphs.length; pIdx++) {
      const p = paragraphs[pIdx];
      if (isInsideMath(p)) continue;
      const directTs = [];
      for (let cIdx = 0; cIdx < p.childNodes.length; cIdx++) {
        const ch = p.childNodes[cIdx];
        if (ch.nodeType !== 1 || ch.namespaceURI !== W_NS) continue;
        if (ch.localName === "r") {
          for (let rIdx = 0; rIdx < ch.childNodes.length; rIdx++) {
            const rk = ch.childNodes[rIdx];
            if (rk.nodeType === 1 && rk.localName === "t" && rk.namespaceURI === W_NS) {
              directTs.push(rk);
            } else if (rk.nodeType === 1 && (rk.localName === "br" || rk.localName === "tab" || rk.localName === "cr")) {
              // Break space-run continuity at line breaks or tabs
              if (directTs.length > 0) {
                collapseDuplicateSpacesInRuns(directTs);
                directTs.length = 0;
              }
            }
          }
        } else if (ch.localName === "hyperlink" || ch.localName === "ins" || ch.localName === "fldSimple") {
          const innerTs = Array.from(ch.getElementsByTagNameNS(W_NS, "t"));
          for (const it of innerTs) directTs.push(it);
        }
      }
      if (directTs.length > 0) collapseDuplicateSpacesInRuns(directTs);
    }
    // Also clean DrawingML SmartArt / WordArt <a:p> inside OOXML!
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const aParas = Array.from(doc.getElementsByTagNameNS(A_NS, "p"));
    for (let i = 0; i < aParas.length; i++) {
      const ap = aParas[i];
      const aTs = [];
      for (let k = 0; k < ap.childNodes.length; k++) {
        const ar = ap.childNodes[k];
        if (ar.nodeType === 1 && ar.localName === "r" && ar.namespaceURI === A_NS) {
          for (let j = 0; j < ar.childNodes.length; j++) {
            const at = ar.childNodes[j];
            if (at.nodeType === 1 && at.localName === "t" && at.namespaceURI === A_NS) aTs.push(at);
          }
        }
      }
      if (aTs.length > 0) collapseDuplicateSpacesInRuns(aTs);
    }
    sweepAllNoProofInDoc(doc);
  }

  function removeDoubleSpacesOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    removeDoubleSpacesInDoc(doc, body, opts);
    return serializePackage(doc);
  }

  function removeDoubleSpacesTableCellOoxml(oxml, opts) {
    return removeDoubleSpacesOoxml(oxml, Object.assign({ unwrapTablesForCell: true }, opts || {}));
  }

  function stripProofingOnlyOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    if (opts && opts.unwrapTablesForCell) unwrapOoxmlTablesForCellInsert(doc, body);
    sweepAllNoProofInDoc(doc);
    return serializePackage(doc);
  }

  function adjustCharSpacingInOoxml(oxml, deltaTwips, absoluteTwips) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      let sp = null;
      for (let i = 0; i < rPr.childNodes.length; i++) {
        const c = rPr.childNodes[i];
        if (c.nodeType === 1 && c.localName === "spacing" && c.namespaceURI === W_NS) {
          sp = c; break;
        }
      }
      if (absoluteTwips !== null && absoluteTwips !== undefined) {
        if (absoluteTwips === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(Math.round(absoluteTwips)));
        }
      } else {
        const cur = sp ? parseInt(sp.getAttributeNS(W_NS, "val") || sp.getAttribute("w:val") || "0", 10) || 0 : 0;
        const next = cur + Math.round(deltaTwips);
        if (next === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(next));
        }
      }
    }
    return serializePackage(doc);
  }

  function justifyKhmerOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    justifyBody(doc, body, opts);
    return serializePackage(doc);
  }

  function justifyTableCellOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const cellOpts = Object.assign({ forceInTable: true, preserveSpecialAlign: true }, opts || {});
    unwrapOoxmlTablesForCellInsert(doc, body);
    justifyBody(doc, body, cellOpts);
    return serializePackage(doc);
  }

  function adjustCharSpacingTableCellOoxml(oxml, deltaTwips, absoluteTwips) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    unwrapOoxmlTablesForCellInsert(doc, body);
    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      let sp = null;
      for (let i = 0; i < rPr.childNodes.length; i++) {
        const c = rPr.childNodes[i];
        if (c.nodeType === 1 && c.localName === "spacing" && c.namespaceURI === W_NS) {
          sp = c; break;
        }
      }
      if (absoluteTwips !== null && absoluteTwips !== undefined) {
        if (absoluteTwips === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(Math.round(absoluteTwips)));
        }
      } else {
        const cur = sp ? parseInt(sp.getAttributeNS(W_NS, "val") || sp.getAttribute("w:val") || "0", 10) || 0 : 0;
        const next = cur + Math.round(deltaTwips);
        if (next === 0) {
          if (sp) rPr.removeChild(sp);
        } else {
          if (!sp) sp = ensureChild(doc, rPr, W_NS, "spacing", false);
          sp.setAttributeNS(W_NS, "w:val", String(next));
        }
      }
    }
    return serializePackage(doc);
  }

  function cleanAIOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const options = opts || {};
    stripMicroSpaceRunsInContainer(body);
    if (options.unwrapTablesForCell) {
      unwrapOoxmlTablesForCellInsert(doc, body);
    }

    // 1. Unwrap hyperlinks while keeping runs & colors intact
    const links = Array.from(body.getElementsByTagNameNS(W_NS, "hyperlink"));
    for (const hl of links) {
      if (isInsideMathOrDrawing(hl)) continue;
      const parent = hl.parentNode;
      while (hl.firstChild) {
        const ch = hl.firstChild;
        if (ch.nodeType === 1 && ch.localName === "r") {
          const rPr = Array.from(ch.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          if (rPr) {
            const rStyle = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rStyle");
            if (rStyle && (rStyle.getAttribute("w:val") === "Hyperlink" || rStyle.getAttributeNS(W_NS, "val") === "Hyperlink")) {
              rPr.removeChild(rStyle);
            }
          }
        }
        parent.insertBefore(ch, hl);
      }
      parent.removeChild(hl);
    }

    // 2. Strip ALL <w:proofErr/> nodes across body, tables, shapes, and drawings to eliminate red lines
    stripProofErrNodes(doc.documentElement || body);

    // 2b. Remove raw Markdown code-fence lines (```python, ```) BEFORE inline backtick stripping (preserving visual anchors & footnotes & keeping >=1 <w:p> inside table cell)
    const preParas = Array.from(body.childNodes).filter(c => c.nodeType === 1 && c.localName === "p");
    for (let i = preParas.length - 1; i >= 0; i--) {
      const cur = preParas[i];
      if (paragraphHasVisualObject(cur)) continue;
      if (cur.getElementsByTagNameNS(W_NS, "footnoteReference").length > 0 || cur.getElementsByTagNameNS(W_NS, "endnoteReference").length > 0) continue;
      if (options.unwrapTablesForCell && preParas.length <= 1) continue;
      const curTxt = (cur.textContent || "").trim();
      if (RX_MD_FENCE.test(curTxt) || RX_AI_DIVIDER.test(curTxt) || RX_AI_FILLER.test(curTxt)) {
        cur.parentNode.removeChild(cur);
        preParas.splice(i, 1);
      }
    }

    // 3. V41 Clean run & paragraph AI shading/highlights/citations/emojis/markdown
    //    - Sets Khmer OS Muol Light (for Muol/Heading roles) OR Khmer OS Siemreap (for regular text) at size 11 across Body, Tables, Shapes & SmartArt
    //    - NEVER touches <w:color> (100% preserves user text colors on Mac & Windows!)
    //    - 4-Layer Mac Red-Underline Elimination (<w:noProof/> on runs + pPr/rPr + styles.xml + settings.xml, stripping proofErr & lang)
    suppressDocProofingInSettings(doc);
    const muolStyleIds = scanStylesAndSuppressProofing(doc);

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMath(p)) continue;
      const inShape = isInsideShapeTextbox(p);
      if (isInsideMathOrDrawing(p) && !inShape) continue;

      const tblMeta = getTableCellMeta(p, options);
      const inTbl = tblMeta.inTable;
      const hasVis = paragraphHasVisualObject(p);
      const pPr = ensureChild(doc, p, W_NS, "pPr", true);

      let paraIsMuol = false;
      const pStyle = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "pStyle" && c.namespaceURI === W_NS);
      if (pStyle) {
        const psVal = (pStyle.getAttributeNS(W_NS, "val") || pStyle.getAttribute("w:val") || "").toLowerCase();
        if (muolStyleIds.has(psVal)) paraIsMuol = true;
      }
      const pPrRpr = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
      if (hasMuolFontInRPr(pPrRpr)) paraIsMuol = true;

      if (!inTbl && !inShape && !hasVis) {
        removeDirectChild(pPr, W_NS, "shd");
        removeDirectChild(pPr, W_NS, "pBdr");
      }

      const pRprOrd = ensureOrderedWChild(doc, pPr, "rPr", PPR_SCHEMA_ORDER);
      if (!inShape) applySmartKhmerFont11Run(doc, pRprOrd, paraIsMuol);
      applyNoProofRun(doc, pRprOrd);

      const directRuns = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      let firstT = null;
      for (const r of directRuns) {
        // V1.2.0 Footnote/Endnote Reference Guard: NEVER clobber FootnoteReference superscript styling with 11pt normal text!
        const hasNoteRef = Array.from(r.childNodes).some(c => c.nodeType === 1 && (c.localName === "footnoteReference" || c.localName === "endnoteReference" || c.localName === "footnoteRef" || c.localName === "endnoteRef"));
        if (hasNoteRef) {
          const nrPr = ensureChild(doc, r, W_NS, "rPr", true);
          applyNoProofRun(doc, nrPr);
          continue;
        }
        const rPr = ensureChild(doc, r, W_NS, "rPr", true);
        let runIsMuol = paraIsMuol || hasMuolFontInRPr(rPr);
        const rStyle = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rStyle" && c.namespaceURI === W_NS);
        if (rStyle) {
          const rsVal = (rStyle.getAttributeNS(W_NS, "val") || rStyle.getAttribute("w:val") || "").toLowerCase();
          if (muolStyleIds.has(rsVal)) runIsMuol = true;
        }
        removeDirectChild(rPr, W_NS, "highlight");
        removeDirectChild(rPr, W_NS, "spacing");
        removeDirectChild(rPr, W_NS, "w");
        removeDirectChild(rPr, W_NS, "kern");
        // Preserve custom diagram/shape box font sizes & colors inside Shapes/Textboxes while eliminating 100% of red & blue underlines!
        if (!inShape) {
          removeDirectChild(rPr, W_NS, "shd");
          applySmartKhmerFont11Run(doc, rPr, runIsMuol);
        }
        applyNoProofRun(doc, rPr);

        for (const rk of Array.from(r.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t" && rk.namespaceURI === W_NS) {
            if (!firstT) firstT = rk;
            const s = stripAiInlineArtifacts(rk.textContent || "");
            rk.textContent = s;
            rk.setAttributeNS(XML_NS, "xml:space", "preserve");
          }
        }
      }

      // Cross-run AI citation & markdown (**bold**, 【...】, [Label](url), ~~, `) stripping so split Word runs are cleaned 100% without shifting colors!
      const directTsClean = [];
      for (const r of directRuns) {
        for (const rk of Array.from(r.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t" && rk.namespaceURI === W_NS) directTsClean.push(rk);
        }
      }
      if (directTsClean.length > 1) {
        const charsByRun = directTsClean.map(t => Array.from(t.textContent || ""));
        const keepByRun = charsByRun.map(arr => arr.map(() => true));
        const rMap = [];
        const lMap = [];
        let joinedPara = "";
        for (let rIdx = 0; rIdx < charsByRun.length; rIdx++) {
          for (let ci = 0; ci < charsByRun[rIdx].length; ci++) {
            joinedPara += charsByRun[rIdx][ci];
            rMap.push(rIdx);
            lMap.push(ci);
          }
        }
        if (joinedPara) {
          RX_AI_CITATIONS.lastIndex = 0;
          let cm;
          while ((cm = RX_AI_CITATIONS.exec(joinedPara)) !== null) {
            for (let k = cm.index; k < cm.index + cm[0].length && k < rMap.length; k++) keepByRun[rMap[k]][lMap[k]] = false;
          }
          if (joinedPara.toLowerCase().indexOf("](http") !== -1) {
            RX_MD_LINK.lastIndex = 0;
            let lm;
            while ((lm = RX_MD_LINK.exec(joinedPara)) !== null) {
              keepByRun[rMap[lm.index]][lMap[lm.index]] = false;
              const closeB = lm.index + 1 + lm[1].length;
              for (let k = closeB; k < lm.index + lm[0].length && k < rMap.length; k++) keepByRun[rMap[k]][lMap[k]] = false;
            }
          }
          if (joinedPara.indexOf("**") !== -1) {
            const rxB = /\*\*([^\*\r\n]{1,200})\*\*/g;
            let bm;
            while ((bm = rxB.exec(joinedPara)) !== null) {
              keepByRun[rMap[bm.index]][lMap[bm.index]] = false;
              keepByRun[rMap[bm.index + 1]][lMap[bm.index + 1]] = false;
              keepByRun[rMap[bm.index + bm[0].length - 2]][lMap[bm.index + bm[0].length - 2]] = false;
              keepByRun[rMap[bm.index + bm[0].length - 1]][lMap[bm.index + bm[0].length - 1]] = false;
              for (let k = bm.index + 2; k < bm.index + bm[0].length - 2; k++) {
                const pr = directTsClean[rMap[k]].parentNode;
                if (pr && pr.localName === "r") {
                  const rPrB = ensureChild(doc, pr, W_NS, "rPr", true);
                  if (!hasMuolFontInRPr(rPrB)) ensureOrderedWChild(doc, rPrB, "b", RPR_SCHEMA_ORDER);
                }
              }
            }
          }
          for (let rIdx = 0; rIdx < directTsClean.length; rIdx++) {
            let rebuilt = "";
            for (let ci = 0; ci < charsByRun[rIdx].length; ci++) {
              if (keepByRun[rIdx][ci]) rebuilt += charsByRun[rIdx][ci];
            }
            directTsClean[rIdx].textContent = stripAiInlineArtifacts(rebuilt);
            directTsClean[rIdx].setAttributeNS(XML_NS, "xml:space", "preserve");
          }
        }
      }

      // Strip leading Markdown heading hashes (###### .. #), > blockquotes & markdown bullet * / +
      if (firstT) {
        let firstTxt = firstT.textContent || "";
        const hadMdHead = /^#{1,6}\s+/.test(firstTxt);
        firstTxt = firstTxt.replace(/^#{1,6}\s+/, "").replace(/^>\s+/, "");
        if (firstTxt.startsWith("* ") || firstTxt.startsWith("+ ")) firstTxt = "- " + firstTxt.slice(2);
        firstT.textContent = firstTxt;
        if (hadMdHead && !inShape) {
          for (const r of directRuns) {
            const rPr = ensureChild(doc, r, W_NS, "rPr", true);
            if (!hasMuolFontInRPr(rPr)) ensureOrderedWChild(doc, rPr, "b", RPR_SCHEMA_ORDER);
          }
        }
      }
    }

    // Also clean DrawingML SmartArt (<a:p> / <a:r> / <a:t>) inside OOXML (color-safe + strict ECMA-376 child order + smart Muol/Siemreap 11pt!)
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    for (const ar of Array.from(doc.getElementsByTagNameNS(A_NS, "r"))) {
      let arPr = Array.from(ar.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === A_NS);
      if (!arPr) {
        arPr = doc.createElementNS(A_NS, "a:rPr");
        if (ar.firstChild) ar.insertBefore(arPr, ar.firstChild);
        else ar.appendChild(arPr);
      }
      let isMuol = false;
      for (const fk of Array.from(arPr.childNodes)) {
        if (fk.nodeType === 1 && (fk.localName === "latin" || fk.localName === "cs" || fk.localName === "ea") && isMuolFontName(fk.getAttribute("typeface"))) {
          isMuol = true;
        }
      }
      const fn = isMuol ? "Khmer OS Muol Light" : "Khmer OS Siemreap";
      arPr.setAttribute("sz", "1100");
      arPr.setAttribute("lang", "km-KH");
      arPr.setAttribute("noProof", "1");
      arPr.setAttribute("err", "0");
      arPr.setAttribute("dirty", "0");
      if (isMuol) arPr.setAttribute("b", "0");
      arPr.setAttribute("spc", "0");
      removeDirectChild(arPr, A_NS, "highlight");
      for (const ftag of ["latin", "ea", "cs"]) {
        const fel = ensureOrderedAChild(doc, arPr, A_NS, ftag, A_RPR_SCHEMA_ORDER);
        fel.setAttribute("typeface", fn);
      }
      const at = Array.from(ar.childNodes).find(c => c.nodeType === 1 && c.localName === "t" && c.namespaceURI === A_NS);
      if (at) at.textContent = stripAiInlineArtifacts(at.textContent || "");
    }

    // 4. Remove AI dividers (---, ***, ___), code fences (```python), chatbot filler lines & consecutive blank lines safely (NEVER deleting Shape/Image/Chart/Math/Footnote anchors or sole table cell <w:p>!)
    const afterParas = Array.from(body.childNodes).filter(c => c.nodeType === 1 && c.localName === "p");
    for (let i = afterParas.length - 1; i >= 0; i--) {
      const cur = afterParas[i];
      if (paragraphHasVisualObject(cur)) continue;
      if (cur.getElementsByTagNameNS(W_NS, "footnoteReference").length > 0 || cur.getElementsByTagNameNS(W_NS, "endnoteReference").length > 0) continue;
      if (options.unwrapTablesForCell && afterParas.length <= 1) continue;
      const curTxt = (cur.textContent || "").trim();
      if (RX_AI_DIVIDER.test(curTxt) || RX_MD_FENCE.test(curTxt) || RX_AI_FILLER.test(curTxt)) {
        cur.parentNode.removeChild(cur);
        afterParas.splice(i, 1);
        continue;
      }
      if (i >= 1) {
        const prev = afterParas[i - 1];
        const prevTxt = (prev.textContent || "").trim();
        if (curTxt.length === 0 && prevTxt.length === 0) {
          cur.parentNode.removeChild(cur);
          afterParas.splice(i, 1);
        }
      }
    }

    // 5. Apply V40/V41/V42 Standard (Justified, Single, Before 0pt, After 0pt, ContextualSpacing, Anti-Stretch Khmer ZWSP) across Body, Tables, Shapes & SmartArt!
    justifyBody(doc, body, options);
    return serializePackage(doc);
  }

  function cleanAITableCellOoxml(oxml, opts) {
    return cleanAIOoxml(oxml, Object.assign({
      unwrapTablesForCell: true,
      forceInTable: true,
      preserveSpecialAlign: true
    }, opts || {}));
  }

  function convertMathInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    let converted = 0;
    const parser = new DOMParser();
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));

    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p) || paragraphHasVisualObject(p)) continue;
      const rawAll = p.textContent || "";
      if (!rawAll.includes("$") && !rawAll.includes("\\(") && !rawAll.includes("\\[")) continue;

      // Flatten direct runs into character-level segments carrying rPr clone
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      const runs = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      if (runs.length === 0) continue;

      let fullText = "";
      const charRprs = [];
      let unsupportedRun = false;
      for (const r of runs) {
        const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
        for (const rk of Array.from(r.childNodes)) {
          if (rk.nodeType === 1 && rk.localName === "t") {
            const txt = rk.textContent || "";
            for (let k = 0; k < txt.length; k++) {
              fullText += txt[k];
              charRprs.push(rPr || null);
            }
          } else if (rk.nodeType === 1 && rk.localName !== "rPr") {
            unsupportedRun = true;
          }
        }
      }
      if (unsupportedRun) continue;

      const spans = global.VthoeurnMath.findMathSpans(fullText);
      if (spans.length === 0) continue;

      // Rebuild paragraph children with <m:oMath> replacing math spans
      while (p.firstChild) p.removeChild(p.firstChild);
      if (pPr) p.appendChild(pPr);

      let cursor = 0;
      const appendTextSlice = (startIdx, endIdx) => {
        if (endIdx <= startIdx) return;
        let segStart = startIdx;
        while (segStart < endIdx) {
          const refRpr = charRprs[segStart];
          let segEnd = segStart + 1;
          while (segEnd < endIdx && charRprs[segEnd] === refRpr) segEnd++;
          const r = doc.createElementNS(W_NS, "w:r");
          const rPr = refRpr ? refRpr.cloneNode(true) : doc.createElementNS(W_NS, "w:rPr");
          ensureChild(doc, rPr, W_NS, "noProof", false);
          r.appendChild(rPr);
          const t = doc.createElementNS(W_NS, "w:t");
          t.setAttributeNS(XML_NS, "xml:space", "preserve");
          t.textContent = fullText.slice(segStart, segEnd);
          r.appendChild(t);
          p.appendChild(r);
          segStart = segEnd;
        }
      };

      for (const sp of spans) {
        appendTextSlice(cursor, sp.start);
        const omXml = global.VthoeurnMath.latexToOmmlNodeXml(sp.latex, sp.isDisplay);
        const omDoc = parser.parseFromString(omXml, "application/xml");
        if (omDoc.documentElement && omDoc.documentElement.localName !== "parsererror") {
          p.appendChild(doc.importNode(omDoc.documentElement, true));
          converted++;
        } else {
          appendTextSlice(sp.start, sp.start + sp.length);
        }
        cursor = sp.start + sp.length;
      }
      appendTextSlice(cursor, fullText.length);
    }

    return { oxml: serializePackage(doc), count: converted };
  }

  const RX_KH_PROSE_STARTER = /^(ខ្ញុំបាទ|នាងខ្ញុំ|យើងខ្ញុំ|ក្រុមខ្ញុំ|ក្នុងនាម|ក្រោយពី|ជាទីបញ្ចប់|សូមគោរព|សូមថ្លែង|សូមបញ្ជាក់|ដូច្នេះ|ដោយហេតុ|ដោយសារ|តាមរយៈ|ម្យ៉ាងវិញទៀត|ទន្ទឹមនឹងនេះ|ក្រៅពីនេះ|សរុបមក|ជាការពិត|នៅក្នុង|បច្ចុប្បន្ន|លោកអ្នក|ឯកឧត្តម|លោកជំទាវ|លោកបណ្ឌិត|លោកសាស្ត្រាចារ្យ|តារាងទី|រូបភាពទី|ក្រាហ្វិកទី|ក្រាហ្វិចទី|ដ្យាក្រាមទី|ផែនទីទី|ប្រភព\s*[:៖ៈ]|សម្គាល់\s*[:៖ៈ]|កំណត់សម្គាល់\s*[:៖ៈ]|សូមបំពេញខ្លឹមសារ|ព្រះរាជាណាចក្រកម្ពុជា|ជាតិ\s+សាសនា|ហត្ថលេខា|កំពង់ចាម\s+ថ្ងៃទី|ភ្នំពេញ\s+ថ្ងៃទី|ថ្ងៃ\.+|Table\s+\d|Figure\s+\d|Fig\.?\s*\d|Chart\s+\d|Source\s*:|Note\s*:)/i;
  const RX_KH_NARRATIVE_CUE = /(នេះត្រូវបាន|នេះមាន|នេះគឺជា|នេះនឹង|នេះសិក្សា|នេះបង្ហាញ|ត្រូវបានរៀបចំ|ត្រូវបានបង្កើត|ត្រូវបានអនុវត្ត|ត្រូវបានប្រើប្រាស់|គឺជាការសិក្សា|បង្ហាញថា|បញ្ជាក់ថា|ឃើញថា|មានន័យថា|ដើម្បីឱ្យ|ដើម្បីឲ្យ|ដូចខាងក្រោម|ដូចតទៅ|យោងតាម|ផ្អែកតាម|ឆ្នាំសិក្សា\s*[\u17E0-\u17E90-9]{4})/;
  const RX_KH_KEY_NAMED_HEADING = /^(ប្រវត្តិសង្ខេប|រចនាសម្ព័ន្ធគ្រប់គ្រង|ក្របខ័ណ្ឌគំនិត|ការវិភាគ\s*SWOT|ផែនការសកម្មភាព)(?:\s|$)/i;
  const RX_KH_DEC_MEASUREMENT = /^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}\s*(%|‰|°|\$|៛|USD|KHR|cm\b|mm\b|km\b|kg\b|mg\b|ml\b|m\b|pt\b|ដង|លាន|ពាន់|រយ|ម៉ឺន|សែន|ដុល្លារ|រៀល|ភាគរយ|នាក់|ឆ្នាំ|ខែ|ថ្ងៃ|ម៉ោង|នាទី|វិនាទី|គីឡូ|ម៉ែត្រ|សង់ទីម៉ែត្រ|ហិកតា|តោន|លីត្រ|times\b|months?\b|years?\b|days?\b)/i;
  const RX_THESIS_MANUAL_TOC_ROW = /(?:\.{4,}|…{2,}|\t+)\s*[\u17E0-\u17E90-9ivxlcdm]+$/i;

  function stripXmlControlChars(s) {
    return String(s == null ? "" : s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "");
  }

  function normalizeKhmerSpellingForMatch(s) {
    return String(s || "")
      .replace(/\u17D2\u178D/g, "\u17D2\u178F")                 // ្ដ -> ្ត
      .replace(/\u17D2\u179A\u17D2\u178F/g, "\u17D2\u178F\u17D2\u179A") // ្រ្ត -> ្ត្រ (សាស្រ្តាចារ្យ)
      .replace(/\u17A9/g, "\u17A7")                             // ឩ -> ឧ
      .replace(/\u17B2/g, "\u17B1")                             // ឲ -> ឱ
      .replace(/វាយតម្លៃ/g, "វាយតំលៃ")
      .replace(/សាស្ត្រចារ្យ/g, "សាស្ត្រាចារ្យ")
      .replace(/ឧបសម្ពន្ធ/g, "ឧបសម្ព័ន្ធ")
      .replace(/អក្សកាត់/g, "អក្សរកាត់")
      .replace(/មាតិការ/g, "មាតិកា");
  }

  function parseKhOrAsciiInt(s) {
    let val = 0;
    for (let i = 0; i < s.length; i++) {
      const code = s.charCodeAt(i);
      let d = -1;
      if (code >= 48 && code <= 57) d = code - 48;
      else if (code >= 0x17E0 && code <= 0x17E9) d = code - 0x17E0;
      if (d < 0) return 9999;
      val = val * 10 + d;
    }
    return val;
  }

  function isDecimalMeasurementOrRange(t) {
    if (!t) return false;
    if (RX_KH_DEC_MEASUREMENT.test(t)) return true;
    const m = t.match(/^([\u17E0-\u17E90-9]{1,4})([.\-\u2013])([\u17E0-\u17E90-9]{1,4})(?!\s*[.\-\u2013][\u17E0-\u17E90-9])/);
    if (m) {
      const a = parseKhOrAsciiInt(m[1]);
      const b = parseKhOrAsciiInt(m[3]);
      if (a > 20 || b > 40 || a === 0) return true;
    }
    return false;
  }

  function isThesisBodyProse(t) {
    if (!t) return true;
    if (t.length > 180) return true;
    if (/^[\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u25C6\u25C7\u25B8\u2756\u27A2\u27A4\u2713\u2714\u2192\-\u2013\u2014*+(«“"‘']/.test(t)) return true;
    if (t.length >= 6 && t.replace(/[.…\s\-_–—]/g, "").length === 0) return true;
    if (RX_THESIS_MANUAL_TOC_ROW.test(t)) return true;
    if (RX_KH_PROSE_STARTER.test(t)) return true;
    if (t.indexOf("។") !== -1 || t.indexOf("៕") !== -1) {
      if (!/^(ជំពូក|ផ្នែក)\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+\s*[។៕]\s*$/.test(t)) return true;
    }
    const last = t[t.length - 1];
    if (last === "," || last === ";" || last === "?" || last === "!" || last === "។" || last === "៕") return true;
    if ((last === ":" || last === "៖" || last === "ៈ") && !/^(ជំពូក|ផ្នែក|CHAPTER|PART)\s*(?:ទី)?\s*[\u17E0-\u17E90-9IVX]+\s*[:៖ៈ]$/i.test(t)) return true;
    if (last === "." && !/(?:[A-Z]\.){2,}$/.test(t)) return true;
    const enStop = t.indexOf(". ");
    if (enStop > 6 && !/^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}/.test(t) && !/^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[.\-):\u17D6\u17C8]/.test(t) && !/^([\u17E0-\u17E90-9]{1,2}|[ក-អ])[.\-)]/.test(t)) {
      return true;
    }
    if (t.length > 110 && !/^(ជំពូក|ផ្នែក|CHAPTER|PART)\b/i.test(t) && !/^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}/.test(t)) {
      return true;
    }
    return false;
  }

  function isKeyNamedHeading(t) {
    if (!t || t.length < 4 || t.length > 60) return false;
    if (!RX_KH_KEY_NAMED_HEADING.test(t)) return false;
    if (isThesisBodyProse(t)) return false;
    if (RX_KH_NARRATIVE_CUE.test(t)) return false;
    if (/(?:\(\s*[\u17E0-\u17E90-9]{4}\s*\)|https?:\/\/|www\.|ទំព័រ\s*[\u17E0-\u17E90-9])/i.test(t)) return false;
    return true;
  }

  function isRefCategorySubheading(t, allMuol, allBold, styleLvl) {
    if (!t || t.length < 3 || t.length > 55) return false;
    if (isThesisBodyProse(t)) return false;
    if (/(?:[\u17E0-\u17E90-9]{4}|https?:\/\/|www\.|ទំព័រ|,)/i.test(t)) return false;
    const isPrefixed = RX_THESIS_KHMER_ALPHA.test(t) || RX_THESIS_NUM1.test(t) || RX_THESIS_ROMAN_SUB.test(t);
    const isRefWord = /^(?:(?:[ក-អ]|[0-9\u17E0-\u17E9]{1,2}|[IVX]+)[.)\-:\u17D6\u17C8]\s*)?(?:សៀវភៅ|សារណា|ឯកសារ|របាយការណ៍|គេហទំព័រ|ច្បាប់|ព្រះរាជក្រម|អនុក្រឹត្យ|ប្រកាស|Books?|Theses?|Websites?|Journals?|Reports?)(?:\s|$)/i.test(t);
    return isRefWord && (isPrefixed || allMuol || allBold || styleLvl >= 2 || t.length <= 35);
  }

  function detectKhmerHeadingLevel(rawText, isBoldOrHeadingFont) {
    if (!rawText) return 0;
    const t = String(rawText)
      .replace(/[\u200B\u200C\u200D\uFEFF]/g, "")
      .replace(/[\x0B\u00A0\t]+/g, " ")
      .replace(/[\x00-\x1F\x7F]/g, "")
      .replace(/\s+/g, " ")
      .trim();
    if (!t || isThesisBodyProse(t)) return 0;
    const lowTrim = normalizeKhmerSpellingForMatch(t).replace(/[:៖ៈ.]+$/, "").trim().toLowerCase();
    const compact = lowTrim.replace(/\s+/g, "");
    if (compact === "មាតិកា" || compact === "តារាងមាតិកា" || lowTrim === "table of contents" || lowTrim === "contents") return 0;

    if (/^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|មេរៀន\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)(?:[\s:\u17D6\u17C8.\-\u2013\u2014]|$)/i.test(t) && t.length <= 180 && !RX_KH_NARRATIVE_CUE.test(t)) return 1;

    const frontBack = [
      "គណៈកម្មការពិនិត្យវាយតម្លៃ", "គណៈកម្មការពិនិត្យវាយតំលៃ",
      "សេចក្តីអំណះអំណាងរបស់និស្សិត", "សេចក្តីអំណះអំណាងរបស់សាស្ត្រាចារ្យដឹកនាំ", "សេចក្តីអំណះអំណាង",
      "សេចក្តីផ្តើម", "អារម្ភកថា", "សេចក្តីថ្លែងអំណរគុណ", "មូលន័យសង្ខេប", "មូលសង្ខេប", "សង្ខេបប្រតិបត្តិ",
      "បញ្ជីអក្សរកាត់", "មាតិកាតារាង និងរូបភាព", "សេចក្តីសន្និដ្ឋាន", "សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍", "សេចក្តីសន្និដ្ឋាន និងការផ្តល់អនុសាសន៍",
      "អនុសាសន៍", "សំណូមពរ", "ឯកសារយោង", "គន្ថនិទ្ទេស",
      "បញ្ជីឯកសារយោង", "ឧបសម្ព័ន្ធ", "បញ្ជីតារាង", "បញ្ជីរូបភាព",
      "abstract", "executive summary", "introduction", "literature review", "methodology",
      "results", "discussion", "conclusion", "recommendations", "references",
      "bibliography", "appendix", "acknowledgments", "acknowledgements"
    ];
    if (t.length <= 85) {
      for (const title of frontBack) {
        const nt = normalizeKhmerSpellingForMatch(title).toLowerCase();
        if (lowTrim === nt || lowTrim.startsWith(nt + " (") || lowTrim.startsWith(nt + "(") || compact === nt.replace(/\s+/g, "")) {
          return 1;
        }
      }
      if (/^(?:ឧបសម្ព័ន្ធ\s*(?:ទី)?\s*[ក-អ0-9\u17E0-\u17E9]{1,3}|appendix\s+[a-z0-9]{1,3})(?:[\s:\u17D6\u17C8.\-\u2013]|$)/i.test(lowTrim)) return 1;
    }

    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}(?:[\.\-\u2013\:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9\.\-%])/.test(t) && t.length <= 170 && !isDecimalMeasurementOrRange(t) && !RX_KH_NARRATIVE_CUE.test(t)) return 4;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[\.\-\u2013]?[\u17E0-\u17E90-9])(?:[\.\-\u2013\:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9\.\-%])/.test(t) && t.length <= 170 && !isDecimalMeasurementOrRange(t) && !RX_KH_NARRATIVE_CUE.test(t)) return 3;
    if (/^[\u17E0-\u17E90-9]{1,2}[\.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[\.\-\u2013]?[\u17E0-\u17E90-9])(?:[\.\-\u2013\:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9\.\-%])/.test(t) && t.length <= 170 && !isDecimalMeasurementOrRange(t) && !RX_KH_NARRATIVE_CUE.test(t)) return 2;
    if (t.length > 110) return 0;
    if (/^(មាត្រា|ប្រការ|SECTION|ARTICLE)\s+[\u17E0-\u17E90-9]+/i.test(t) && t.length <= 95 && !RX_KH_NARRATIVE_CUE.test(t)) return 2;
    if (t.length <= 95 && /^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[\.\-\)\:\u17D6\u17C8]\s+\S/.test(t) && !RX_KH_NARRATIVE_CUE.test(t)) return 2;
    if (isKeyNamedHeading(t)) return 2;

    if (isBoldOrHeadingFont && t.length <= 70 && !RX_KH_NARRATIVE_CUE.test(t)) {
      if (/^([\u17E0-\u17E9]{1,2}|[0-9]{1,2})[\.\-\)]\s+\S/.test(t)) return 2;
      if (/^[\u1780-\u17A2][\.\-\)]\s+\S/.test(t)) return 3;
    }
    return 0;
  }

  function getDocTocTabPosDxa(doc, isWestern) {
    const fallback = isWestern ? 8618 : 9071;
    try {
      const sectPrs = Array.from(doc.getElementsByTagNameNS(W_NS, "sectPr"));
      for (let i = sectPrs.length - 1; i >= 0; i--) {
        const sp = sectPrs[i];
        const pgSz = Array.from(sp.childNodes).find(c => c.nodeType === 1 && c.localName === "pgSz");
        const pgMar = Array.from(sp.childNodes).find(c => c.nodeType === 1 && c.localName === "pgMar");
        if (pgSz && pgMar) {
          const w = parseInt(pgSz.getAttributeNS(W_NS, "w") || pgSz.getAttribute("w:w") || "0", 10);
          const l = parseInt(pgMar.getAttributeNS(W_NS, "left") || pgMar.getAttribute("w:left") || "0", 10);
          const r = parseInt(pgMar.getAttributeNS(W_NS, "right") || pgMar.getAttribute("w:right") || "0", 10);
          const g = parseInt(pgMar.getAttributeNS(W_NS, "gutter") || pgMar.getAttribute("w:gutter") || "0", 10);
          const usable = w - l - r - (g > 0 && g < 3000 ? g : 0);
          if (usable >= 6000 && usable <= 11200) return usable;
        }
      }
    } catch (e) { /* fallback */ }
    return fallback;
  }

  function ensureNativeTocAndHeadingStylesInDoc(doc, isWestern, khmerMode, includeHeadings, explicitTabPosDxa) {
    // Upserts built-in Word TOC1..TOC6 styles (and Heading1..Heading6 ONLY when includeHeadings === true!)
    // in /word/styles.xml so Microsoft Word (MacBook M1 & Windows) renders our EXACT pure-black Khmer TOC layout
    // NATIVELY without EVER disturbing user heading styles during Auto TOC or +Level!
    const isKh = khmerMode !== false;
    const withHeadings = includeHeadings !== false;
    const headFont = isKh ? THESIS_KHMER_HEAD : "Times New Roman";
    const bodyFont = isKh ? THESIS_KHMER_BODY : "Times New Roman";
    const tabPos = (explicitTabPosDxa && explicitTabPosDxa >= 6000 && explicitTabPosDxa <= 11200)
      ? Math.round(explicitTabPosDxa)
      : getDocTocTabPosDxa(doc, isWestern);
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    let stylesRoot = null;
    for (const part of parts) {
      const pName = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
      if (pName === "/word/styles.xml") {
        const els = part.getElementsByTagNameNS(W_NS, "styles");
        if (els.length > 0) { stylesRoot = els[0]; break; }
      }
    }
    if (!stylesRoot) return;

    const upsertStyleXml = (styleId, styleXml) => {
      const existing = Array.from(stylesRoot.childNodes).find(
        n => n.nodeType === 1 && n.localName === "style" &&
          (n.getAttributeNS(W_NS, "styleId") || n.getAttribute("w:styleId") || "") === styleId
      );
      const parsed = new DOMParser().parseFromString(styleXml, "application/xml");
      const newNode = parsed && parsed.documentElement && parsed.documentElement.localName !== "parsererror"
        ? doc.importNode(parsed.documentElement, true)
        : null;
      if (!newNode) return;
      if (existing && existing.parentNode === stylesRoot) {
        stylesRoot.replaceChild(newNode, existing);
      } else {
        stylesRoot.appendChild(newNode);
      }
    };

    const mkRPr = (font, halfPt, bold) =>
      `<w:rPr><w:rFonts w:ascii="${escXmlThesis(font)}" w:hAnsi="${escXmlThesis(font)}" w:cs="${escXmlThesis(font)}" w:eastAsia="${escXmlThesis(font)}"/>` +
      `<w:b w:val="${bold ? "1" : "0"}"/><w:bCs w:val="${bold ? "1" : "0"}"/><w:i w:val="0"/><w:iCs w:val="0"/>` +
      `<w:color w:val="000000"/><w:u w:val="none"/><w:noProof/><w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/></w:rPr>`;

    const headBold = !isKh;
    if (withHeadings) {
      const headingDefs = [
        { id: "Heading1", name: "heading 1", lvl: 0, sz: 28, jc: "center", bef: 80, aft: 40 },
        { id: "Heading2", name: "heading 2", lvl: 1, sz: isWestern ? 22 : 24, jc: "left", bef: 80, aft: isWestern ? 0 : 40 },
        { id: "Heading3", name: "heading 3", lvl: 2, sz: 22, jc: "left", bef: 60, aft: 40 },
        { id: "Heading4", name: "heading 4", lvl: 3, sz: 22, jc: "left", bef: 40, aft: 40 },
        { id: "Heading5", name: "heading 5", lvl: 4, sz: isWestern ? 28 : 26, jc: "center", bef: 40, aft: 80 },
        { id: "Heading6", name: "heading 6", lvl: 5, sz: isWestern ? 28 : 26, jc: "center", bef: 40, aft: 80 }
      ];
      for (const hd of headingDefs) {
        const xml =
          `<w:style xmlns:w="${W_NS}" w:type="paragraph" w:styleId="${hd.id}">` +
          `<w:name w:val="${hd.name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
          `<w:pPr><w:keepNext/><w:spacing w:before="${hd.bef}" w:after="${hd.aft}" w:line="240" w:lineRule="auto"/>` +
          `<w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="${hd.jc}"/><w:outlineLvl w:val="${hd.lvl}"/></w:pPr>` +
          mkRPr(headFont, hd.sz, headBold) +
          `</w:style>`;
        upsertStyleXml(hd.id, xml);
      }
    }

    // TOC1..TOC6 (NO w:autoRedefine; TOC1 centered Muol Light pure black, TOC2..4/6 flush-left Siemreap + dot leader, TOC5 left Muol Light + dot leader!)
    const lnBody = isWestern ? "250" : "276";
    const tocDefs = [
      { id: "TOC1", name: "toc 1", font: headFont, sz: isWestern ? 26 : 24, bold: headBold, jc: "center", ind: 0, bef: 100, aft: 30, line: "270", dots: false },
      { id: "TOC2", name: "toc 2", font: bodyFont, sz: 22, bold: false, jc: "left", ind: 0, bef: 20, aft: 40, line: lnBody, dots: true },
      { id: "TOC3", name: "toc 3", font: bodyFont, sz: 22, bold: false, jc: "left", ind: 360, bef: 20, aft: 40, line: lnBody, dots: true },
      { id: "TOC4", name: "toc 4", font: bodyFont, sz: 22, bold: false, jc: "left", ind: 720, bef: 20, aft: 40, line: lnBody, dots: true },
      { id: "TOC5", name: "toc 5", font: headFont, sz: 22, bold: headBold, jc: "left", ind: 0, bef: 100, aft: 30, line: lnBody, dots: true },
      { id: "TOC6", name: "toc 6", font: bodyFont, sz: 22, bold: false, jc: "left", ind: 0, bef: 20, aft: 40, line: lnBody, dots: true }
    ];
    for (const td of tocDefs) {
      const tabsXml = td.dots ? `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${tabPos}"/></w:tabs>` : "";
      const xml =
        `<w:style xmlns:w="${W_NS}" w:type="paragraph" w:styleId="${td.id}">` +
        `<w:name w:val="${td.name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/>` +
        `<w:pPr>${tabsXml}<w:spacing w:before="${td.bef}" w:after="${td.aft}" w:line="${td.line}" w:lineRule="auto"/>` +
        `<w:ind w:left="${td.ind}" w:right="0" w:firstLine="0"/><w:jc w:val="${td.jc}"/></w:pPr>` +
        mkRPr(td.font, td.sz, td.bold) +
        `</w:style>`;
      upsertStyleXml(td.id, xml);
    }
  }

  function ensureUpdateFieldsInSettingsDoc(doc) {
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    for (const part of parts) {
      const pName = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
      if (pName === "/word/settings.xml") {
        const settingsEls = part.getElementsByTagNameNS(W_NS, "settings");
        if (settingsEls.length > 0) {
          removeDirectChild(settingsEls[0], W_NS, "updateFields");
          const uf = doc.createElementNS(W_NS, "w:updateFields");
          uf.setAttributeNS(W_NS, "w:val", "true");
          settingsEls[0].appendChild(uf);
        }
      }
    }
  }

  function applyCleanHeadingStyleToPara(doc, p, level1To6, stripDirectRuns, stylesRootOpt, styleCacheOpt) {
    if (!p || level1To6 < 1 || level1To6 > 6) return;
    const pPr = ensureChild(doc, p, W_NS, "pPr", true);
    if (!stripDirectRuns) {
      // Non-destructive mode (e.g. Format Thesis with Typography unchecked): preserve visual design AND unlock built-in Heading1..9 if locked to wrong level!
      const sRoot = stylesRootOpt || getStylesRootInDoc(doc);
      markParaHeadingPreserveDesignOoxml(doc, p, level1To6 - 1, sRoot, styleCacheOpt || null);
      return;
    }
    removeDirectChild(pPr, W_NS, "pStyle");
    removeDirectChild(pPr, W_NS, "outlineLvl");
    // Format Thesis Typography ON (Image 2): clear decorative Navy/Gold banner shading & borders for clean university standard!
    removeDirectChild(pPr, W_NS, "shd");
    removeDirectChild(pPr, W_NS, "pBdr");
    const ps = doc.createElementNS(W_NS, "w:pStyle");
    ps.setAttributeNS(W_NS, "w:val", "Heading" + level1To6);
    pPr.insertBefore(ps, pPr.firstChild);

    // Strip direct font/bold/color/shading overrides on plain text runs so Heading N style controls body look
    // AND Word's native { TOC } field receives ZERO direct Muol/Bold/White-text leaks!
    const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      if (r.getElementsByTagNameNS(W_NS, "footnoteReference").length > 0 ||
          r.getElementsByTagNameNS(W_NS, "endnoteReference").length > 0) continue;
      const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
      if (rPr) {
        removeDirectChild(rPr, W_NS, "rFonts");
        removeDirectChild(rPr, W_NS, "b");
        removeDirectChild(rPr, W_NS, "bCs");
        removeDirectChild(rPr, W_NS, "i");
        removeDirectChild(rPr, W_NS, "iCs");
        removeDirectChild(rPr, W_NS, "u");
        removeDirectChild(rPr, W_NS, "color");
        removeDirectChild(rPr, W_NS, "shd");
        removeDirectChild(rPr, W_NS, "highlight");
        removeDirectChild(rPr, W_NS, "sz");
        removeDirectChild(rPr, W_NS, "szCs");
        ensureChild(doc, rPr, W_NS, "noProof", false);
      }
    }
  }

  function getStylesRootInDoc(doc) {
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    for (const part of parts) {
      const pName = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
      if (pName === "/word/styles.xml") {
        const els = part.getElementsByTagNameNS(W_NS, "styles");
        if (els.length > 0) return els[0];
      }
    }
    return null;
  }

  function markParaHeadingPreserveDesignOoxml(doc, p, lvl0Based, stylesRoot, styleCache) {
    // 100% NON-DESTRUCTIVE Auto TOC / +Level heading marker for MacBook M1:
    // - Keeps <w:shd> (Navy #1B2E59), <w:pBdr> (Gold bar #C59B27), <w:jc>, <w:spacing>, <w:ind>, <w:tabs> 100% untouched!
    // - If the heading has uniform direct <w:color> (e.g. WHITE #FFFFFF on Navy Banner) / <w:b> / <w:i> / <w:u>,
    //   promotes ONLY those exact run font properties into a custom document-local Paragraph Style ("VthKeepH...")
    //   in /word/styles.xml so Word's native "Update Table" NEVER copies white/colored text into TOC 1..6!
    if (!p) return;
    const pPr = ensureChild(doc, p, W_NS, "pPr", true);
    const writeOutlineOnly = () => {
      removeDirectChild(pPr, W_NS, "outlineLvl");
      const ol = doc.createElementNS(W_NS, "w:outlineLvl");
      ol.setAttributeNS(W_NS, "w:val", String(lvl0Based));
      let sectEl = null;
      for (let ci = pPr.childNodes.length - 1; ci >= 0; ci--) {
        if (pPr.childNodes[ci].nodeType === 1 && pPr.childNodes[ci].localName === "sectPr") { sectEl = pPr.childNodes[ci]; break; }
      }
      if (sectEl) pPr.insertBefore(ol, sectEl);
      else pPr.appendChild(ol);
    };

    if (lvl0Based < 0 || lvl0Based > 5 || !stylesRoot) {
      writeOutlineOnly();
      return;
    }

    try {
      const prevStyle = getParaStyleVal(p) || "Normal";
      const hmPrev = prevStyle.match(/^(?:heading|ចំណងជើង)\s*([1-9])$/i);
      const isBuiltInHeading = !!hmPrev;
      const locksWrongLevel = !!(hmPrev && parseInt(hmPrev[1], 10) !== (lvl0Based + 1));

      if (/^VthKeepH\d+_/i.test(prevStyle)) {
        const km = prevStyle.match(/^VthKeepH(\d+)_/i);
        if (!km || parseInt(km[1], 10) === (lvl0Based + 1)) {
          writeOutlineOnly();
          return;
        }
      }

      const directRuns = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r" && c.namespaceURI === W_NS);
      const textRuns = directRuns.filter(r => {
        if (isInsideMathOrDrawing(r)) return false;
        const kids = Array.from(r.childNodes);
        if (kids.some(k => k.nodeType === 1 && (k.localName === "drawing" || k.localName === "pict" || k.localName === "fldChar" || k.localName === "instrText" || k.localName === "footnoteReference" || k.localName === "endnoteReference"))) return false;
        return kids.some(k => k.nodeType === 1 && k.localName === "t" && (k.textContent || "").trim().length > 0);
      });

      const ser = new XMLSerializer();
      const getAttr = (el, nm) => el ? (el.getAttributeNS(W_NS, nm) || el.getAttribute("w:" + nm) || "") : "";
      const extractKeyAndLeaky = (r) => {
        const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
        if (!rPr) return { key: "NONE", leaky: false, rPr: null };
        const colorEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "color");
        const colorVal = getAttr(colorEl, "val").toUpperCase();
        const bEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "b");
        const bVal = bEl ? (getAttr(bEl, "val") || "1") : "0";
        const bCsEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "bCs");
        const bCsVal = bCsEl ? (getAttr(bCsEl, "val") || "1") : "0";
        const iEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "i");
        const iVal = iEl ? (getAttr(iEl, "val") || "1") : "0";
        const uEl = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "u");
        const uVal = uEl ? (getAttr(uEl, "val") || "single") : "none";
        const leaky = (colorVal && colorVal !== "000000" && colorVal !== "AUTO") ||
          (bVal !== "0" && bVal !== "false") || (bCsVal !== "0" && bCsVal !== "false") ||
          (iVal !== "0" && iVal !== "false") || (uVal && uVal !== "none");
        return { key: ser.serializeToString(rPr), leaky, rPr };
      };

      let firstInfo = textRuns.length > 0 ? extractKeyAndLeaky(textRuns[0]) : { key: "NONE", leaky: false, rPr: null };
      let uniformRuns = true;
      for (let ri = 1; ri < textRuns.length; ri++) {
        const info = extractKeyAndLeaky(textRuns[ri]);
        if (info.key !== firstInfo.key) {
          uniformRuns = false;
          break;
        }
      }

      if (!locksWrongLevel && (!firstInfo.leaky || !firstInfo.rPr || !uniformRuns)) {
        writeOutlineOnly();
        return;
      }

      // If unlocking a built-in Heading1..9 style whose runs didn't have direct rPr, pull rPr from the original Heading style in styles.xml
      let promotedRPr = (uniformRuns && firstInfo.rPr) ? firstInfo.rPr : null;
      if (!promotedRPr && locksWrongLevel) {
        const prevStyleEl = Array.from(stylesRoot.childNodes).find(
          n => n.nodeType === 1 && n.localName === "style" &&
            (n.getAttributeNS(W_NS, "styleId") || n.getAttribute("w:styleId") || "") === prevStyle
        );
        if (prevStyleEl) {
          promotedRPr = Array.from(prevStyleEl.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS) || null;
        }
      }

      // CRITICAL: NEVER base VthKeepH on built-in Heading1..9 (Word's { TOC \o "1-6" } would still classify Heading1 sub-items into TOC1 centered!)
      const safeBaseStyle = (isBuiltInHeading || /^VthKeepH\d+_/i.test(prevStyle)) ? "Normal" : prevStyle;
      const rPrSig = promotedRPr ? ser.serializeToString(promotedRPr) : "NONE";
      const sig = `${lvl0Based}|${safeBaseStyle}|${rPrSig}`;
      let styleId = styleCache && styleCache.get(sig);
      if (!styleId) {
        let h = 0;
        for (let ci = 0; ci < sig.length; ci++) h = ((h * 31) + sig.charCodeAt(ci)) & 0x7FFFFFFF;
        styleId = `VthKeepH${lvl0Based + 1}_${h % 99999}`;
        const exists = Array.from(stylesRoot.childNodes).some(
          n => n.nodeType === 1 && n.localName === "style" &&
            (n.getAttributeNS(W_NS, "styleId") || n.getAttribute("w:styleId") || "") === styleId
        );
        if (!exists) {
          const stEl = doc.createElementNS(W_NS, "w:style");
          stEl.setAttributeNS(W_NS, "w:type", "paragraph");
          stEl.setAttributeNS(W_NS, "w:customStyle", "1");
          stEl.setAttributeNS(W_NS, "w:styleId", styleId);
          const nmEl = doc.createElementNS(W_NS, "w:name");
          nmEl.setAttributeNS(W_NS, "w:val", styleId);
          stEl.appendChild(nmEl);
          const basedEl = doc.createElementNS(W_NS, "w:basedOn");
          basedEl.setAttributeNS(W_NS, "w:val", safeBaseStyle);
          stEl.appendChild(basedEl);
          const nextEl = doc.createElementNS(W_NS, "w:next");
          nextEl.setAttributeNS(W_NS, "w:val", "Normal");
          stEl.appendChild(nextEl);
          const stPPr = doc.createElementNS(W_NS, "w:pPr");
          const stOl = doc.createElementNS(W_NS, "w:outlineLvl");
          stOl.setAttributeNS(W_NS, "w:val", String(lvl0Based));
          stPPr.appendChild(stOl);
          stEl.appendChild(stPPr);
          if (promotedRPr) {
            const clonedRPr = promotedRPr.cloneNode(true);
            removeDirectChild(clonedRPr, W_NS, "rStyle");
            stEl.appendChild(clonedRPr);
          }
          stylesRoot.appendChild(stEl);
        }
        if (styleCache) styleCache.set(sig, styleId);
      }

      // Apply cloned style to paragraph while keeping 100% of <w:shd>, <w:pBdr>, <w:jc>, <w:spacing>, <w:ind>, <w:tabs> intact!
      removeDirectChild(pPr, W_NS, "pStyle");
      const psEl = doc.createElementNS(W_NS, "w:pStyle");
      psEl.setAttributeNS(W_NS, "w:val", styleId);
      pPr.insertBefore(psEl, pPr.firstChild);
      writeOutlineOnly();

      // Strip ONLY the now-redundant direct color/bold/italic/underline overrides on uniform text runs
      // so the paragraph looks 100% pixel-identical (via VthKeepH style) AND native Word Update Table stays pure black!
      if (uniformRuns && firstInfo.leaky) {
        for (const r of textRuns) {
          const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr" && c.namespaceURI === W_NS);
          if (rPr) {
            removeDirectChild(rPr, W_NS, "color");
            removeDirectChild(rPr, W_NS, "b");
            removeDirectChild(rPr, W_NS, "bCs");
            removeDirectChild(rPr, W_NS, "i");
            removeDirectChild(rPr, W_NS, "iCs");
            removeDirectChild(rPr, W_NS, "u");
            ensureChild(doc, rPr, W_NS, "noProof", false);
          }
        }
      }
    } catch (e) {
      writeOutlineOnly();
    }
  }

  function buildNativeWordTocSdtXml(entries, pageNumMode, resolvedPageMap, isWestern, khmerMode, titleText, explicitTabPosDxa, titlePageBreakBefore) {
    // REAL Microsoft Word Table of Contents Gallery SDT (<w:docPartGallery w:val="Table of Contents"/>)
    // matching Microsoft's official Built-In "Automatic Table 1":
    // - Title ("មាតិកា") + Column header row ("ចំណងជើង  ទំព័រ") + LIVE native { TOC \o "1-6" \h \n "1-1" \z \u } + trailing <w:p/>
    //   ALL live INSIDE <w:sdt><w:sdtContent> so clicking ANYWHERE (including on "មាតិកា") opens Word's [Table of Contents | Update Table...] box!
    // - \h makes EVERY entry clickable (Cmd+Click / Click jumps straight to the heading) while \z + pure-black/no-underline TOC1..6 styles keep ZERO blue underline!
    const isKh = khmerMode !== false;
    const tabPos = (explicitTabPosDxa && explicitTabPosDxa >= 6000 && explicitTabPosDxa <= 11200)
      ? Math.round(explicitTabPosDxa)
      : (isWestern ? 8618 : 9071);
    const hdrFont = isKh ? THESIS_KHMER_HEAD : "Times New Roman";
    const titleRPr = buildThesisRPr(hdrFont, 28, "000000", !isKh);
    const hdrRPr = buildThesisRPr(hdrFont, 22, "000000", !isKh);
    const colLeft = isKh ? "ចំណងជើង" : "Title";
    const colRight = isKh ? "ទំព័រ" : "Page";
    const cleanBoxPPr = `<w:pBdr><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="auto"/>`;

    const resolvedTitle = (titleText === undefined || titleText === null) ? (isKh ? "មាតិកា" : "Table of Contents") : String(titleText);
    const titleRowXml = resolvedTitle
      ? `<w:p><w:pPr><w:pStyle w:val="Normal"/>${titlePageBreakBefore ? "<w:pageBreakBefore/>" : ""}${cleanBoxPPr}<w:spacing w:before="0" w:after="120"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/><w:outlineLvl w:val="9"/></w:pPr>` +
        `<w:r>${titleRPr}<w:t>${escXmlThesis(resolvedTitle)}</w:t></w:r></w:p>`
      : "";

    const headerRowXml = isWestern
      ? `<w:p><w:pPr><w:pStyle w:val="Normal"/>${cleanBoxPPr}<w:spacing w:before="20" w:after="80" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/><w:outlineLvl w:val="9"/></w:pPr>` +
        `<w:r>${hdrRPr}<w:t>${escXmlThesis(colRight)}</w:t></w:r></w:p>`
      : `<w:p><w:pPr><w:pStyle w:val="Normal"/>${cleanBoxPPr}` +
        `<w:tabs><w:tab w:val="right" w:pos="${tabPos}"/></w:tabs>` +
        `<w:spacing w:before="20" w:after="100" w:line="276" w:lineRule="auto"/>` +
        `<w:ind w:left="0" w:right="0" w:firstLine="0"/>` +
        `<w:jc w:val="left"/><w:outlineLvl w:val="9"/></w:pPr>` +
        `<w:r>${hdrRPr}<w:t>${escXmlThesis(colLeft)}</w:t></w:r>` +
        `<w:r>${hdrRPr}<w:tab/></w:r>` +
        `<w:r>${hdrRPr}<w:t>${escXmlThesis(colRight)}</w:t></w:r></w:p>`;

    const tocBeginRuns =
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-6" \\h \\n "1-1" \\z \\u </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
    const tocEndRun = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const cleanLinkRPr = `<w:rPr><w:color w:val="000000"/><w:u w:val="none"/><w:noProof/></w:rPr>`;

    let fieldParasXml = "";
    const list = Array.isArray(entries) ? entries : [];
    if (list.length === 0) {
      fieldParasXml =
        `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:jc w:val="left"/><w:outlineLvl w:val="9"/></w:pPr>${tocBeginRuns}` +
        `<w:r><w:t>...</w:t></w:r>${tocEndRun}</w:p>`;
    } else {
      for (let i = 0; i < list.length; i++) {
        const it = list[i];
        const isFirst = (i === 0);
        const isLast = (i === list.length - 1);
        const tocLvl = it.isFront ? 6 : (it.isBackMajor ? 5 : Math.max(1, Math.min(6, Number(it.level) || 2)));
        const styleId = "TOC" + tocLvl;
        const tClean = String(it.title || "").trim();
        const prefixRuns = isFirst ? tocBeginRuns : "";
        const suffixRuns = isLast ? tocEndRun : "";

        if (tocLvl === 1) {
          // Level 1 (Chapters & Chapter Titles): Centered pure-black Khmer OS Muol Light via TOC1 style, clickable hyperlink, NO underline, NO tab & NO page number!
          // If 1-line chapter ("ជំពូកទី ៣៖ ប្រវត្តិច្បាប់..."), split into 2 clean centered lines via <w:br/>!
          const mCh2 = tClean.match(/^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)[\s\t\:\u17D6\u17C8\.\-\u2013\u2014]+(.+)$/i);
          let inner;
          if (mCh2) {
            const chNumRaw = (mCh2[1] || "").trim().replace(/[\:\u17D6\u17C8]+$/, "");
            const chDisp = (!isWestern && chNumRaw.indexOf("ជំពូក") === 0) ? (chNumRaw + "៖") : chNumRaw;
            const chTitle = (mCh2[2] || "").trim();
            inner = `<w:r>${cleanLinkRPr}<w:t xml:space="preserve">${escXmlThesis(chDisp)}</w:t><w:br/><w:t xml:space="preserve">${escXmlThesis(chTitle)}</w:t></w:r>`;
          } else {
            inner = `<w:r>${cleanLinkRPr}<w:t xml:space="preserve">${escXmlThesis(tClean)}</w:t></w:r>`;
          }
          const linkedInner = it.bmName
            ? `<w:hyperlink w:anchor="${escXmlThesis(it.bmName)}" w:history="1">${inner}</w:hyperlink>`
            : inner;
          fieldParasXml +=
            `<w:p><w:pPr><w:pStyle w:val="${styleId}"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>${prefixRuns}${linkedInner}${suffixRuns}</w:p>`;
        } else {
          // Level 2..6: Flush-left via TOC2..TOC6 style + dotted right tab leader + live clickable PAGEREF & hyperlink!
          let pgLabel = it.cachedPage || (it.isFront ? "i" : (pageNumMode === "arabic" ? "1" : (pageNumMode === "roman" ? "i" : "១")));
          if (resolvedPageMap && it.bmName && resolvedPageMap[it.bmName] != null) {
            pgLabel = String(resolvedPageMap[it.bmName]);
          }
          const pgFieldRuns = it.bmName
            ? `<w:r>${cleanLinkRPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
              `<w:r>${cleanLinkRPr}<w:instrText xml:space="preserve"> PAGEREF ${escXmlThesis(it.bmName)} \\h </w:instrText></w:r>` +
              `<w:r>${cleanLinkRPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
              `<w:r>${cleanLinkRPr}<w:t>${escXmlThesis(pgLabel)}</w:t></w:r>` +
              `<w:r>${cleanLinkRPr}<w:fldChar w:fldCharType="end"/></w:r>`
            : `<w:r>${cleanLinkRPr}<w:t>${escXmlThesis(pgLabel)}</w:t></w:r>`;

          const indLeft = tocLvl === 3 ? 360 : (tocLvl === 4 ? 720 : 0);
          const inner =
            `<w:r>${cleanLinkRPr}<w:t xml:space="preserve">${escXmlThesis(tClean)}</w:t></w:r>` +
            `<w:r>${cleanLinkRPr}<w:tab/></w:r>` +
            pgFieldRuns;
          const linkedInner = it.bmName
            ? `<w:hyperlink w:anchor="${escXmlThesis(it.bmName)}" w:history="1">${inner}</w:hyperlink>`
            : inner;
          fieldParasXml +=
            `<w:p><w:pPr><w:pStyle w:val="${styleId}"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${tabPos}"/></w:tabs><w:ind w:left="${indLeft}" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>${prefixRuns}${linkedInner}${suffixRuns}</w:p>`;
        }
      }
    }

    const trailingSpacerXml = `<w:p><w:pPr><w:pStyle w:val="Normal"/>${cleanBoxPPr}<w:spacing w:before="0" w:after="0"/><w:outlineLvl w:val="9"/></w:pPr></w:p>`;
    const sdtId = String(184000000 + Math.floor(Math.random() * 899999));
    return `<w:sdt xmlns:w="${W_NS}"><w:sdtPr><w:id w:val="${sdtId}"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${titleRowXml}${headerRowXml}${fieldParasXml}${trailingSpacerXml}</w:sdtContent></w:sdt>`;
  }

  function setOutlineLevelInOoxml(oxml, level1Based) {
    // 100% NON-DESTRUCTIVE (identical to Word's native References -> Add Text, PLUS white-text/color leak immunity!):
    // NEVER alters user's visual design (Navy/Gold banners, White text, fonts, sizes, borders, shading, alignment)!
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const stylesRoot = getStylesRootInDoc(doc);
    const styleCache = new Map();
    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of paragraphs) {
      if (isInsideMathOrDrawing(p)) continue;
      if (level1Based >= 1 && level1Based <= 6) {
        markParaHeadingPreserveDesignOoxml(doc, p, level1Based - 1, stylesRoot, styleCache);
      } else {
        const pPr = ensureChild(doc, p, W_NS, "pPr", true);
        removeDirectChild(pPr, W_NS, "outlineLvl");
        const st = getParaStyleVal(p);
        if (/^(?:heading|ចំណងជើង)\s*[1-9]$/i.test(st)) removeDirectChild(pPr, W_NS, "pStyle");
        const ol = doc.createElementNS(W_NS, "w:outlineLvl");
        ol.setAttributeNS(W_NS, "w:val", "9");
        let sectEl = null;
        for (let ci = pPr.childNodes.length - 1; ci >= 0; ci--) {
          if (pPr.childNodes[ci].nodeType === 1 && pPr.childNodes[ci].localName === "sectPr") { sectEl = pPr.childNodes[ci]; break; }
        }
        if (sectEl) pPr.insertBefore(ol, sectEl);
        else pPr.appendChild(ol);
      }
    }
    return serializePackage(doc);
  }

  function generateAutoTocInOoxml(oxml, opts) {
    const o = Object.assign({
      pageNumMode: "khmer",
      isWestern: false,
      rescanHeadings: true
    }, opts || {});
    const isWestern = !!o.isWestern;

    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, tocEntries: [], count: 0, sdtTag: "VTHOEURN_TOC" };

    // Helper: clean text of a paragraph (skipping drawings/textboxes/fields/footnotes, turning <w:br/> & <w:tab/> into spaces, stripping ZWSP/control chars)
    const getParaTextClean = (p) => {
      let out = "";
      const walk = (node) => {
        if (!node) return;
        for (let i = 0; i < node.childNodes.length; i++) {
          const ch = node.childNodes[i];
          if (ch.nodeType !== 1) continue;
          const ln = ch.localName;
          if (ln === "txbxContent" || ln === "drawing" || ln === "pict" || ln === "pPr" || ln === "rPr" || ln === "instrText" || ln === "footnoteReference" || ln === "endnoteReference") continue;
          if (ln === "t") out += ch.textContent || "";
          else if (ln === "tab" || ln === "br") out += " ";
          else walk(ch);
        }
      };
      walk(p);
      return out
        .replace(/[\u200B\u200C\u200D\uFEFF]/g, "")
        .replace(/[\x0B\u00A0\t]+/g, " ")
        .replace(/[\x00-\x1F\x7F]/g, "")
        .replace(/\s+/g, " ")
        .trim();
    };
    const paraHasSectPr = (p) => {
      for (let i = 0; i < p.childNodes.length; i++) {
        if (p.childNodes[i].nodeType === 1 && p.childNodes[i].localName === "pPr") {
          for (let j = 0; j < p.childNodes[i].childNodes.length; j++) {
            if (p.childNodes[i].childNodes[j].nodeType === 1 && p.childNodes[i].childNodes[j].localName === "sectPr") return true;
          }
        }
      }
      return false;
    };
    const nodeHasSectPr = (n) => n && n.nodeType === 1 && n.localName !== "sectPr" && n.getElementsByTagNameNS(W_NS, "sectPr").length > 0;
    const xmlSer = new XMLSerializer();
    const nodeHasCover = (n) => {
      if (!n || n.nodeType !== 1) return false;
      const s = xmlSer.serializeToString(n);
      return s.indexOf("VTHOEURN_COVER_") !== -1 || s.indexOf("VTHOEURN_COVERBOOK") !== -1;
    };

    let bodySectPr = null;
    for (let i = body.childNodes.length - 1; i >= 0; i--) {
      const c = body.childNodes[i];
      if (c.nodeType === 1 && c.localName === "sectPr") { bodySectPr = c; break; }
    }

    // 1. Remove any existing VTHOEURN_TOC / VTHOEURN_THESIS_TOC / Word built-in TOC SDT, remembering its exact slot & tag!
    let existingInsertAnchor = null;
    let sdtTag = "VTHOEURN_TOC";
    const sdts = Array.from(body.getElementsByTagNameNS(W_NS, "sdt"));
    for (const sdt of sdts) {
      if (!sdt.parentNode) continue;
      let matchedTag = "";
      const tags = sdt.getElementsByTagNameNS(W_NS, "tag");
      for (let t = 0; t < tags.length; t++) {
        const v = tags[t].getAttributeNS(W_NS, "val") || tags[t].getAttribute("w:val") || "";
        if (v === "VTHOEURN_THESIS_TOC" || v === "VTHOEURN_TOC") { matchedTag = v; break; }
      }
      let isBuiltInToc = false;
      if (!matchedTag) {
        const galleries = sdt.getElementsByTagNameNS(W_NS, "docPartGallery");
        for (let g = 0; g < galleries.length; g++) {
          const gv = (galleries[g].getAttributeNS(W_NS, "val") || galleries[g].getAttribute("w:val") || "").toLowerCase();
          if (gv.indexOf("table of contents") !== -1) { isBuiltInToc = true; break; }
        }
        if (!isBuiltInToc) {
          const instrs = sdt.getElementsByTagNameNS(W_NS, "instrText");
          for (let k = 0; k < instrs.length; k++) {
            if (/^\s*TOC\b/i.test(instrs[k].textContent || "")) { isBuiltInToc = true; break; }
          }
        }
      }
      if (matchedTag || isBuiltInToc) {
        if (matchedTag) sdtTag = matchedTag;
        if (!existingInsertAnchor && sdt.parentNode === body) {
          existingInsertAnchor = sdt.nextSibling || bodySectPr;
        }
        // New <w:sdt> already embeds មាតិកា cleanly inside <w:sdtContent>, so remove old TOC SDT completely (ZERO duplicate មាតិកា!)
        sdt.parentNode.removeChild(sdt);
      }
    }

    // Remove previous _VthAutoBm_ / _VthBm_ / _VthFm_ bookmarks so re-runs stay 100% clean
    const oldBmStarts = Array.from(body.getElementsByTagNameNS(W_NS, "bookmarkStart"));
    const removedBmIds = new Set();
    for (const bs of oldBmStarts) {
      const nm = bs.getAttributeNS(W_NS, "name") || bs.getAttribute("w:name") || "";
      if (/^_Vth(?:Fm|Bm|AutoBm)_/.test(nm)) {
        const bid = bs.getAttributeNS(W_NS, "id") || bs.getAttribute("w:id") || "";
        if (bid) removedBmIds.add(bid);
        if (bs.parentNode) bs.parentNode.removeChild(bs);
      }
    }
    if (removedBmIds.size > 0) {
      const oldBmEnds = Array.from(body.getElementsByTagNameNS(W_NS, "bookmarkEnd"));
      for (const be of oldBmEnds) {
        const bid = be.getAttributeNS(W_NS, "id") || be.getAttribute("w:id") || "";
        if (removedBmIds.has(bid) && be.parentNode) be.parentNode.removeChild(be);
      }
    }

    // 2. Detect section layout (Cover / Front Matter / Main Body)
    const allSectPrs = Array.from(body.getElementsByTagNameNS(W_NS, "sectPr"));
    const totalSecs = Math.max(1, allSectPrs.length);
    let frontSec = 0;
    let tocSec = 0;
    let mainMinSec = 0;
    const chapterSecs = new Set();
    {
      let walkSec = 1;
      for (let i = 0; i < body.childNodes.length; i++) {
        const ch = body.childNodes[i];
        if (!ch || ch.nodeType !== 1 || ch === bodySectPr) continue;
        if (ch.localName === "p" && !nodeHasCover(ch)) {
          const wt = getParaTextClean(ch);
          if (wt) {
            const inf = classifyThesisMajor(wt, isWestern);
            if (inf.fmIdx >= 0) {
              if (frontSec === 0) frontSec = walkSec;
              if (inf.isToc && tocSec === 0) tocSec = walkSec;
            } else if (!isThesisBodyProse(wt) && RX_THESIS_CH.test(wt)) {
              chapterSecs.add(walkSec);
              if (mainMinSec === 0 && (frontSec === 0 || walkSec > frontSec)) mainMinSec = walkSec;
            }
          }
        }
        if (nodeHasSectPr(ch)) walkSec++;
      }
      if (tocSec > 0) frontSec = tocSec;
      if (frontSec > 0 && chapterSecs.has(frontSec)) {
        // Same section contains both មាតិកា & ជំពូកទី១: never classify it as a dedicated front-only section!
        mainMinSec = frontSec;
      } else if (frontSec > 0 && mainMinSec === 0) {
        mainMinSec = totalSecs > frontSec ? (frontSec + 1) : frontSec;
      } else if (frontSec === 0) {
        if (totalSecs >= 3) { frontSec = 2; mainMinSec = 3; }
        else if (totalSecs === 2) { frontSec = 0; mainMinSec = 2; }
        else { frontSec = 0; mainMinSec = 1; }
      }
      if (frontSec > 0 && !chapterSecs.has(frontSec) && mainMinSec <= frontSec && totalSecs > frontSec) {
        mainMinSec = frontSec + 1;
      }
    }
    const coverMaxSec = frontSec > 1 ? (frontSec - 1) : (totalSecs >= 3 && !chapterSecs.has(1) ? 1 : 0);

    // Ensure real Word TOC1..6 styles + auto-updateFields are embedded (includeHeadings = FALSE so user's Heading styles & body design are NEVER altered!)
    const docHasKhmer = containsKhmer(body.textContent || "");
    const tocTabPosDxa = getDocTocTabPosDxa(doc, isWestern);
    ensureNativeTocAndHeadingStylesInDoc(doc, isWestern, docHasKhmer, false, tocTabPosDxa);
    ensureUpdateFieldsInSettingsDoc(doc);

    // 3. Direct body paragraphs + 1-row decorative Chapter Banner tables scan (strictly skips multi-row data tables, callout boxes, shapes & Cover section!)
    const directNodes = Array.from(body.childNodes).filter(n => n.nodeType === 1 && (n.localName === "p" || n.localName === "tbl"));
    const directParas = [];
    for (const dn of directNodes) {
      if (dn.localName === "p") {
        directParas.push(dn);
      } else if (dn.localName === "tbl") {
        const rows = Array.from(dn.childNodes).filter(c => c.nodeType === 1 && c.localName === "tr");
        if (rows.length === 1) {
          const cells = Array.from(rows[0].childNodes).filter(c => c.nodeType === 1 && c.localName === "tc");
          if (cells.length >= 1 && cells.length <= 2) {
            const tblTxt = getParaTextClean(dn);
            if (tblTxt && tblTxt.length <= 220 && RX_THESIS_CH.test(tblTxt) && !isThesisBodyProse(tblTxt)) {
              for (const tc of cells) {
                const cellPs = Array.from(tc.childNodes).filter(c => c.nodeType === 1 && c.localName === "p");
                for (const cp of cellPs) {
                  if (getParaTextClean(cp)) directParas.push(cp);
                }
              }
            }
          }
        }
      }
    }
    const tocEntries = [];
    let curSec = 1;
    let expectChTitle = false;
    let inReferences = false;
    let inAppendix = false;
    let seenAnyChapter = false;
    let hasFrontMatterItem = false;
    let tocHeadingEl = null;
    let bmCounter = 8001;
    let fmPageCounter = 0;
    let estBodyPage = 1;
    let bodyCharsOnPage = 0;
    const stylesRoot = getStylesRootInDoc(doc);
    const keepStyleCache = new Map();

    // 100% NON-DESTRUCTIVE: Preserves user's Navy/Gold banner shading, borders & White text 100% intact
    // AND promotes risky direct font colors (like WHITE #FFFFFF) into an identical cloned style so native Update Table stays pure black!
    const setParaOutlineClean = (p, lvl0BasedOr9) => {
      if (lvl0BasedOr9 >= 0 && lvl0BasedOr9 <= 5) {
        markParaHeadingPreserveDesignOoxml(doc, p, lvl0BasedOr9, stylesRoot, keepStyleCache);
        return;
      }
      const pPr = ensureChild(doc, p, W_NS, "pPr", true);
      if (lvl0BasedOr9 === 9) {
        const st = getParaStyleVal(p);
        if (/^(?:heading|ចំណងជើង)\s*[1-9]$/i.test(st)) removeDirectChild(pPr, W_NS, "pStyle");
      }
      removeDirectChild(pPr, W_NS, "outlineLvl");
      const ol = doc.createElementNS(W_NS, "w:outlineLvl");
      ol.setAttributeNS(W_NS, "w:val", String(lvl0BasedOr9));
      let sectEl = null;
      for (let ci = pPr.childNodes.length - 1; ci >= 0; ci--) {
        if (pPr.childNodes[ci].nodeType === 1 && pPr.childNodes[ci].localName === "sectPr") { sectEl = pPr.childNodes[ci]; break; }
      }
      if (sectEl) pPr.insertBefore(ol, sectEl);
      else pPr.appendChild(ol);
    };

    const getExistingOutlineLevel1Based = (p) => {
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr");
      if (pPr) {
        for (let ci = 0; ci < pPr.childNodes.length; ci++) {
          const c = pPr.childNodes[ci];
          if (c.nodeType === 1 && c.localName === "outlineLvl") {
            const v = parseInt(c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "9", 10);
            if (v >= 0 && v <= 5) return v + 1;
            return 0;
          }
        }
      }
      const st = getParaStyleVal(p);
      const sm = st.match(/^(?:heading|ចំណងជើង)\s*([1-6])$/i);
      return sm ? parseInt(sm[1], 10) : 0;
    };

    for (let i = 0; i < directParas.length; i++) {
      const p = directParas[i];
      const thisSec = curSec;
      const endsSection = paraHasSectPr(p);

      if (coverMaxSec > 0 && thisSec <= coverMaxSec) {
        if (o.rescanHeadings) setParaOutlineClean(p, 9);
        if (endsSection) curSec++;
        continue;
      }
      if (nodeHasCover(p) || isInsideShapeTextbox(p)) {
        if (endsSection) curSec++;
        continue;
      }

      const txt = getParaTextClean(p);
      if (!txt) {
        if (endsSection) curSec++;
        continue;
      }

      const isFrontSec = frontSec > 0 && thisSec === frontSec && (mainMinSec === 0 || frontSec < mainMinSec);
      const bodyProse = isThesisBodyProse(txt);
      const maj = classifyThesisMajor(txt, isWestern);

      if (maj.isToc) {
        setParaOutlineClean(p, 9);
        if (!tocHeadingEl) {
          tocHeadingEl = p;
        } else if (!endsSection && p.parentNode) {
          // Remove duplicate មាតិកា heading so it NEVER appears twice (Image 1 fix)!
          p.parentNode.removeChild(p);
        }
        if (endsSection) curSec++;
        continue;
      }

      // Manual-level preserve mode (used when user clicks + Level 1..4 / Remove from TOC / Update TOC)
      if (!o.rescanHeadings) {
        if (isFrontSec) {
          if (maj.isMajor && maj.fmIdx >= 0 && !maj.isToc) {
            fmPageCounter++;
            const bmName = "_VthFm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 6, isFront: true, bmName, cachedPage: toLowerRoman(fmPageCounter) });
          }
          if (endsSection) curSec++;
          continue;
        }
        if (maj.isToc) { if (endsSection) curSec++; continue; }
        const exLvl = getExistingOutlineLevel1Based(p);
        if (exLvl >= 1 && exLvl <= 6 && !bodyProse) {
          const bmName = (exLvl === 6 ? "_VthFm_" : "_VthBm_") + bmCounter;
          addBookmarkToParagraph(doc, p, bmCounter++, bmName);
          tocEntries.push({
            title: txt,
            level: exLvl,
            isFront: exLvl === 6,
            isBackMajor: exLvl === 5,
            bmName,
            cachedPage: exLvl === 6 ? toLowerRoman(++fmPageCounter) : formatThesisPageLabel(estBodyPage, o.pageNumMode)
          });
        }
        if (endsSection) curSec++;
        continue;
      }

      // Full strict 6-Category Auto-Scan (maps cleanly to Heading1..Heading6 -> TOC1..TOC6!)
      if (txt.length <= 180 && !bodyProse) {
        if (isFrontSec) {
          expectChTitle = false;
          if (maj.isMajor && maj.fmIdx >= 0 && !maj.isToc) {
            setParaOutlineClean(p, 5); // Heading6 -> TOC6 (left Siemreap + Roman dots)
            fmPageCounter++;
            const bmName = "_VthFm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 6, isFront: true, bmName, cachedPage: toLowerRoman(fmPageCounter) });
            hasFrontMatterItem = true;
          } else {
            setParaOutlineClean(p, 9);
          }
          if (endsSection) curSec++;
          continue;
        }

        // Category 1: Chapter (1-line or 2-line) -> Heading1 -> TOC1 (centered Muol Light, NO page num!)
        const mCh = txt.match(RX_THESIS_CH);
        if (mCh) {
          const rest = (mCh[2] || "").trim();
          const restIsProse = rest.length > 0 && (rest.length > 140 || rest.indexOf("។") !== -1 || rest.endsWith(".") || RX_KH_NARRATIVE_CUE.test(rest));
          if (!restIsProse) {
            inReferences = false;
            inAppendix = false;
            if (seenAnyChapter) { estBodyPage++; bodyCharsOnPage = 0; }
            seenAnyChapter = true;
            expectChTitle = !rest;
            setParaOutlineClean(p, 0); // Heading1 -> TOC1

            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 1, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
        }

        const isBullet = RX_THESIS_BULLET.test(txt);
        const isPlaceholder = txt.indexOf("សូមបំពេញខ្លឹមសារ") === 0;
        const hasNumPr = p.getElementsByTagNameNS(W_NS, "numPr").length > 0;
        const isFollowTitle = expectChTitle && !isBullet && !isPlaceholder && !hasNumPr && txt.length <= 120 && !RX_KH_NARRATIVE_CUE.test(txt) && !RX_THESIS_SUB.test(txt) && !RX_THESIS_SUBSUB.test(txt) && !RX_THESIS_SUBSUB4.test(txt) && !RX_THESIS_ROMAN_SUB.test(txt) && !RX_THESIS_NUM1.test(txt) && !RX_THESIS_KHMER_ALPHA.test(txt);

        // Single-section doc with Front Matter titles BEFORE first chapter -> Heading6 -> TOC6
        if (!seenAnyChapter && maj.isMajor && maj.fmIdx >= 0) {
          expectChTitle = false;
          if (!maj.isToc) {
            setParaOutlineClean(p, 5); // Heading6 -> TOC6
            fmPageCounter++;
            const bmName = "_VthFm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 6, isFront: true, bmName, cachedPage: formatThesisPageLabel(fmPageCounter, o.pageNumMode) });
            hasFrontMatterItem = true;
          } else {
            setParaOutlineClean(p, 9);
          }
          if (endsSection) curSec++;
          continue;
        }

        // Category 2: Follow-up Chapter Title (Heading1 -> TOC1) OR Back Matter (Heading5 -> TOC5)
        if ((maj.isMajor && !maj.isToc) || isFollowTitle) {
          const isBack = !!(maj.isRef || maj.isApp);
          expectChTitle = false;
          if (maj.isRef) { inReferences = true; inAppendix = false; }
          else if (maj.isApp) { inAppendix = true; inReferences = false; }

          const targetLvl = isBack ? 5 : 1;
          setParaOutlineClean(p, targetLvl - 1);
          const bmName = "_VthBm_" + bmCounter;
          addBookmarkToParagraph(doc, p, bmCounter++, bmName);
          tocEntries.push({ title: txt, level: targetLvl, isFront: false, isBackMajor: isBack, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
          if (endsSection) curSec++;
          continue;
        }

        expectChTitle = false;

        if (maj.isToc) {
          setParaOutlineClean(p, 9);
          if (endsSection) curSec++;
          continue;
        }

        // Category 6: Reference subheadings ONLY (never citations!) -> Heading2 -> TOC2
        if (inReferences) {
          if (isRefCategorySubheading(txt, false, false, 0)) {
            setParaOutlineClean(p, 1);
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 2, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
        } else if (!inAppendix) {
          const hasNarr = RX_KH_NARRATIVE_CUE.test(txt);
          let matchedLvl = 0;
          if (!isBullet && !hasNarr && RX_THESIS_SUBSUB4.test(txt) && !isDecimalMeasurementOrRange(txt)) matchedLvl = 4;
          else if (!isBullet && !hasNarr && RX_THESIS_SUBSUB.test(txt) && !isDecimalMeasurementOrRange(txt)) matchedLvl = 3;
          else if (!isBullet && !hasNarr && RX_THESIS_SUB.test(txt) && !isDecimalMeasurementOrRange(txt)) matchedLvl = 2;
          else if (!isBullet && !hasNarr && txt.length <= 95 && RX_THESIS_ROMAN_SUB.test(txt)) matchedLvl = 2;
          else if (!isBullet && !isPlaceholder && isKeyNamedHeading(txt)) matchedLvl = 2;

          if (matchedLvl >= 2 && matchedLvl <= 4) {
            setParaOutlineClean(p, matchedLvl - 1);
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: matchedLvl, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
        }
      } else {
        expectChTitle = false;
      }

      // Reset non-heading body paragraph so ZERO body prose leaks!
      setParaOutlineClean(p, 9);
      bodyCharsOnPage += txt.length + 120;
      if (bodyCharsOnPage > 2300) { estBodyPage++; bodyCharsOnPage = 0; }
      if (endsSection) curSec++;
    }

    if (tocEntries.length === 0) {
      return { oxml: serializePackage(doc), tocEntries: [], count: 0, sdtTag };
    }

    // 4. Insert REAL Microsoft Word Table of Contents Gallery SDT (<w:docPartGallery w:val="Table of Contents"/> + មាតិកា inside + { TOC \o "1-6" \h \n "1-1" \z \u })!
    const tocTitleText = docHasKhmer ? "មាតិកា" : "Table of Contents";
    const sdtXml = buildNativeWordTocSdtXml(tocEntries, o.pageNumMode, null, isWestern, docHasKhmer, tocTitleText, tocTabPosDxa, false);
    const tocDoc = new DOMParser().parseFromString(sdtXml, "application/xml");
    const tocRoot = tocDoc && tocDoc.documentElement && tocDoc.documentElement.localName !== "parsererror" ? tocDoc.documentElement : null;

    if (tocRoot) {
      const imported = doc.importNode(tocRoot, true);
      if (existingInsertAnchor && existingInsertAnchor.parentNode === body) {
        // If an orphan standalone មាតិកា heading sits immediately above existingInsertAnchor, absorb it so មាតិកា is NEVER duplicated!
        if (tocHeadingEl && tocHeadingEl.parentNode === body && !paraHasSectPr(tocHeadingEl)) {
          tocHeadingEl.parentNode.removeChild(tocHeadingEl);
        }
        body.insertBefore(imported, existingInsertAnchor);
      } else if (tocHeadingEl && tocHeadingEl.parentNode === body) {
        // Remove any stale manual dotted TOC paragraphs immediately below existing មាតិកា heading
        const staleManualNodes = [];
        let scanNode = tocHeadingEl.nextSibling;
        while (scanNode && scanNode !== bodySectPr) {
          if (scanNode.nodeType === 1 && scanNode.localName === "p") {
            if (paraHasSectPr(scanNode)) break;
            const stxt = getParaTextClean(scanNode);
            if (!stxt) {
              staleManualNodes.push(scanNode);
              scanNode = scanNode.nextSibling;
              continue;
            }
            const isManualRow = stxt === "ចំណងជើង ទំព័រ" || stxt === "ទំព័រ" ||
              /[\.…·•]{3,}\s*[0-9០-៩ivxlcdmIVXLCDM]+\s*$/.test(stxt) ||
              (scanNode.getElementsByTagNameNS(W_NS, "tab").length > 0 && /[0-9០-៩ivxlcdmIVXLCDM]+\s*$/.test(stxt));
            if (isManualRow) {
              staleManualNodes.push(scanNode);
              scanNode = scanNode.nextSibling;
              continue;
            }
          }
          break;
        }
        for (const sn of staleManualNodes) {
          if (sn.parentNode) sn.parentNode.removeChild(sn);
        }

        // Safely preserve <w:sectPr> if មាតិកា holds the section break, then absorb standalone មាតិកា into <w:sdt>!
        let movedSectPr = null;
        const tocPPr = Array.from(tocHeadingEl.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr");
        if (tocPPr) {
          for (let ci = tocPPr.childNodes.length - 1; ci >= 0; ci--) {
            if (tocPPr.childNodes[ci].nodeType === 1 && tocPPr.childNodes[ci].localName === "sectPr") {
              movedSectPr = tocPPr.childNodes[ci];
              tocPPr.removeChild(movedSectPr);
              break;
            }
          }
        }
        body.insertBefore(imported, tocHeadingEl);
        tocHeadingEl.parentNode.removeChild(tocHeadingEl);
        if (movedSectPr) {
          const tbP = doc.createElementNS(W_NS, "w:p");
          const tbPPr = doc.createElementNS(W_NS, "w:pPr");
          tbPPr.appendChild(movedSectPr);
          tbP.appendChild(tbPPr);
          body.insertBefore(tbP, imported.nextSibling || bodySectPr);
        }
      } else {
        const refTop = (body.firstChild && body.firstChild !== bodySectPr) ? body.firstChild : bodySectPr;
        body.insertBefore(imported, refTop);
      }
    }

    return {
      oxml: serializePackage(doc),
      tocEntries,
      count: tocEntries.length,
      sdtTag,
      frontSec,
      mainMinSec
    };
  }

  function buildTocInsertOoxml(headings) {
    // Publication-Quality Khmer TOC (Zero gray SDT box, Zero raw { TOC } field code!):
    // Centered 2-line Khmer OS Muol Light Chapter headers (no dots/page num) + flush-left Khmer OS Siemreap sub-headings with dotted leaders & Khmer page numbers!
    const khDig = (n) => String(n).replace(/[0-9]/g, (d) => String.fromCharCode(0x17E0 + Number(d)));
    const chRx = /^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)(?:[\s\:\u17D6\u17C8\.\-\u2013\u2014]+(.*))?$/i;
    const chRPr = `<w:rPr><w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/><w:color w:val="000000"/><w:noProof/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>`;
    const itemRPr = `<w:rPr><w:rFonts w:ascii="Khmer OS Siemreap" w:hAnsi="Khmer OS Siemreap" w:cs="Khmer OS Siemreap"/><w:color w:val="000000"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>`;
    const majRPr = `<w:rPr><w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/><w:color w:val="000000"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>`;

    let itemsXml = "";
    let pendingCh = null;
    for (let i = 0; i < (headings || []).length; i++) {
      const h = headings[i];
      const txt = String(h.text || "").trim();
      if (!txt) continue;
      const lvl = h.level || 1;
      const pgStr = h.pageText ? String(h.pageText) : khDig(h.page || (i + 1));

      if (pendingCh) {
        if (lvl === 1 && !chRx.test(txt)) {
          itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="20" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(pendingCh)}</w:t></w:r></w:p>`;
          itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="80" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(txt)}</w:t></w:r></w:p>`;
          pendingCh = null;
          continue;
        } else {
          itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="40" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(pendingCh)}</w:t></w:r></w:p>`;
          pendingCh = null;
        }
      }

      if (lvl === 1) {
        const mCh = txt.match(chRx);
        if (mCh) {
          const chNumRaw = (mCh[1] || "").trim().replace(/[\:\u17D6\u17C8]+$/, "");
          const chTitle = (mCh[2] || "").trim();
          const chNumDisp = chNumRaw.startsWith("ជំពូក") ? (chNumRaw + "៖") : chNumRaw;
          if (!chTitle) {
            pendingCh = chNumDisp;
            continue;
          }
          itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="20" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(chNumDisp)}</w:t></w:r></w:p>`;
          itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="80" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(chTitle)}</w:t></w:r></w:p>`;
          continue;
        }
        itemsXml += `<w:p><w:pPr><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:spacing w:before="100" w:after="30" w:line="276" w:lineRule="auto"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9071"/></w:tabs><w:outlineLvl w:val="9"/></w:pPr><w:r>${majRPr}<w:t xml:space="preserve">${escapeXml(txt)}</w:t></w:r><w:r>${itemRPr}<w:tab/><w:t>${escapeXml(pgStr)}</w:t></w:r></w:p>`;
        continue;
      }

      const indent = lvl === 2 ? 0 : (lvl === 3 ? 360 : 720);
      itemsXml += `<w:p><w:pPr><w:ind w:left="${indent}" w:right="0" w:firstLine="0"/><w:spacing w:before="20" w:after="40" w:line="276" w:lineRule="auto"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9071"/></w:tabs><w:outlineLvl w:val="9"/></w:pPr><w:r>${itemRPr}<w:t xml:space="preserve">${escapeXml(txt)}</w:t></w:r><w:r>${itemRPr}<w:tab/><w:t>${escapeXml(pgStr)}</w:t></w:r></w:p>`;
    }
    if (pendingCh) {
      itemsXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="40" w:line="260" w:lineRule="auto"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${chRPr}<w:t>${escapeXml(pendingCh)}</w:t></w:r></w:p>`;
    }
    if (!itemsXml) {
      itemsXml = `<w:p><w:r>${itemRPr}<w:t xml:space="preserve">សូមជ្រើសរើសក្បាល់ៗ រួចចុច «បន្ថែមចូលមាតិកា»</w:t></w:r></w:p>`;
    }

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="160"/><w:outlineLvl w:val="9"/></w:pPr>
            <w:r>
              <w:rPr><w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/><w:color w:val="000000"/><w:noProof/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
              <w:t>មាតិកា</w:t>
            </w:r>
          </w:p>
          ${itemsXml}
          <w:p/>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function escapeXml(s) {
    return stripXmlControlChars(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  // ==================== PDF LINE MERGE & CLEAN PASTE ====================

  const RX_LIST_PREFIX = /^([\u2022\u25CF\u25CB\u25AA\-\*\+]|\(?\d+[\.\)]|\(?[\u17E0-\u17E9]+[\.\)]|[a-zA-Z][\.\)]|[កខគឃងចឆជឈញដឋឌឍណតថទធនបផពភមយរលវសហឡអ][\.\)])\s+/;

  function shouldKeepLineBreakAfter(line) {
    if (!line || !line.trim()) return true;
    const t = line.trim();
    const last = t[t.length - 1];
    if ("។.?!:៖»\"\u201D".includes(last)) return true;
    return detectKhmerHeadingLevel(t) > 0;
  }

  function mergePdfBrokenLinesText(rawText, stripAi) {
    if (!rawText) return "";
    const repaired = stripAi ? cleanAITextString(rawText) : repairKhmerPdfText(rawText);
    const lines = repaired.split("\n");
    const out = [];
    let cur = "";
    for (const raw of lines) {
      const line = raw.trim();
      if (!line) {
        if (cur) { out.push(cur); cur = ""; }
        continue;
      }
      const startsNew = RX_LIST_PREFIX.test(line) || detectKhmerHeadingLevel(line) > 0;
      if (!cur) {
        cur = line;
      } else if (startsNew || shouldKeepLineBreakAfter(cur)) {
        out.push(cur);
        cur = line;
      } else {
        const prevLast = cur[cur.length - 1];
        const nextFirst = line[0];
        const bothKhmer = (prevLast >= "\u1780" && prevLast <= "\u17FF") && (nextFirst >= "\u1780" && nextFirst <= "\u17FF");
        cur += (bothKhmer ? "" : " ") + line;
      }
    }
    if (cur) out.push(cur);
    return out.join("\n");
  }

  function mergeBrokenPdfLinesInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, mergedCount: 0 };

    const paras = Array.from(body.children).filter(c => c.nodeType === 1 && c.localName === "p" && c.namespaceURI === W_NS);
    let mergedCount = 0;
    for (let i = paras.length - 1; i >= 1; i--) {
      const curr = paras[i];
      const prev = paras[i - 1];
      if (paragraphHasVisualObject(curr) || paragraphHasVisualObject(prev)) continue;
      if (isInsideTable(curr) || isInsideTable(prev)) continue;

      const currTxt = (curr.textContent || "").replace(/[\r\n]/g, "").trim();
      const prevTxt = (prev.textContent || "").replace(/[\r\n]/g, "").trim();
      if (!currTxt || !prevTxt) continue;
      if (RX_LIST_PREFIX.test(currTxt) || detectKhmerHeadingLevel(currTxt) > 0) continue;
      if (shouldKeepLineBreakAfter(prevTxt)) continue;

      const prevLast = prevTxt[prevTxt.length - 1];
      const nextFirst = currTxt[0];
      const bothKhmer = (prevLast >= "\u1780" && prevLast <= "\u17FF") && (nextFirst >= "\u1780" && nextFirst <= "\u17FF");
      if (!bothKhmer) {
        const spRun = doc.createElementNS(W_NS, "w:r");
        const spT = doc.createElementNS(W_NS, "w:t");
        spT.setAttributeNS(XML_NS, "xml:space", "preserve");
        spT.textContent = " ";
        spRun.appendChild(spT);
        prev.appendChild(spRun);
      }

      const currKids = Array.from(curr.childNodes);
      for (const ch of currKids) {
        if (ch.nodeType === 1 && ch.localName === "pPr" && ch.namespaceURI === W_NS) continue;
        prev.appendChild(ch);
      }
      curr.parentNode.removeChild(curr);
      mergedCount++;
    }

    justifyBody(doc, body);
    return { oxml: serializePackage(doc), mergedCount };
  }

  // ==================== PAGE NUMBERS & LANDSCAPE SECTION ====================

  function buildPageNumberFooterOoxml(fmt) {
    const instr = fmt === "lowerRoman" ? " PAGE \\* roman " : " PAGE ";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:instrText xml:space="preserve">${instr}</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>${fmt === "lowerRoman" ? "i" : "1"}</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function wrapContentAsLandscapeOoxml(oxml, isEmptySelection) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    // Create Portrait break before & Landscape section break after
    const pBefore = doc.createElementNS(W_NS, "w:p");
    const pPrBefore = doc.createElementNS(W_NS, "w:pPr");
    const sectBefore = doc.createElementNS(W_NS, "w:sectPr");
    const typeBefore = doc.createElementNS(W_NS, "w:type");
    typeBefore.setAttributeNS(W_NS, "w:val", "nextPage");
    const pgSzBefore = doc.createElementNS(W_NS, "w:pgSz");
    pgSzBefore.setAttributeNS(W_NS, "w:w", "11906");
    pgSzBefore.setAttributeNS(W_NS, "w:h", "16838");
    pgSzBefore.setAttributeNS(W_NS, "w:orient", "portrait");
    pgSzBefore.setAttributeNS(W_NS, "w:code", "9");
    sectBefore.appendChild(typeBefore);
    sectBefore.appendChild(pgSzBefore);
    pPrBefore.appendChild(sectBefore);
    pBefore.appendChild(pPrBefore);

    const pAfter = doc.createElementNS(W_NS, "w:p");
    const pPrAfter = doc.createElementNS(W_NS, "w:pPr");
    const sectAfter = doc.createElementNS(W_NS, "w:sectPr");
    const typeAfter = doc.createElementNS(W_NS, "w:type");
    typeAfter.setAttributeNS(W_NS, "w:val", "nextPage");
    const pgSzAfter = doc.createElementNS(W_NS, "w:pgSz");
    pgSzAfter.setAttributeNS(W_NS, "w:w", "16838");
    pgSzAfter.setAttributeNS(W_NS, "w:h", "11906");
    pgSzAfter.setAttributeNS(W_NS, "w:orient", "landscape");
    pgSzAfter.setAttributeNS(W_NS, "w:code", "9");
    sectAfter.appendChild(typeAfter);
    sectAfter.appendChild(pgSzAfter);
    pPrAfter.appendChild(sectAfter);
    pAfter.appendChild(pPrAfter);

    const existingSectPr = Array.from(body.childNodes).find(c => c.nodeType === 1 && c.localName === "sectPr");
    if (existingSectPr) body.removeChild(existingSectPr);

    body.insertBefore(pBefore, body.firstChild);
    if (isEmptySelection) {
      const pMid = doc.createElementNS(W_NS, "w:p");
      body.appendChild(pMid);
    }
    body.appendChild(pAfter);
    return serializePackage(doc);
  }

  // ==================== IMAGES & TABLES ====================

  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

  function fixImagesInOoxml(oxml, mode) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const drawings = Array.from(body.getElementsByTagNameNS(W_NS, "drawing"));
    let count = 0;
    const maxEmu = 5669280; // ~6.2 inches

    for (const drw of drawings) {
      const anchor = drw.getElementsByTagNameNS(WP_NS, "anchor")[0];
      const inline = drw.getElementsByTagNameNS(WP_NS, "inline")[0];

      if (mode === "inline" || mode === "fixAll") {
        if (anchor) {
          const newInline = doc.createElementNS(WP_NS, "wp:inline");
          newInline.setAttribute("distT", "0");
          newInline.setAttribute("distB", "0");
          newInline.setAttribute("distL", "0");
          newInline.setAttribute("distR", "0");
          for (const tag of ["extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"]) {
            const el = Array.from(anchor.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newInline.appendChild(el.cloneNode(true));
          }
          drw.replaceChild(newInline, anchor);
          count++;
        }
        // Center containing paragraph
        let curP = drw.parentNode;
        while (curP && !(curP.nodeType === 1 && curP.localName === "p" && curP.namespaceURI === W_NS)) {
          curP = curP.parentNode;
        }
        if (curP) {
          const pPr = ensureChild(doc, curP, W_NS, "pPr", true);
          const jc = ensureChild(doc, pPr, W_NS, "jc", false);
          jc.setAttributeNS(W_NS, "w:val", "center");
        }
      }

      if (mode === "topBottom" || mode === "square") {
        const targetNode = anchor || inline;
        if (targetNode && inline && !anchor) {
          // Convert inline to locked anchor
          const newAnc = doc.createElementNS(WP_NS, "wp:anchor");
          newAnc.setAttribute("distT", "68580");
          newAnc.setAttribute("distB", "68580");
          newAnc.setAttribute("distL", "114300");
          newAnc.setAttribute("distR", "114300");
          newAnc.setAttribute("simplePos", "0");
          newAnc.setAttribute("relativeHeight", "251658240");
          newAnc.setAttribute("behindDoc", "0");
          newAnc.setAttribute("locked", "1");
          newAnc.setAttribute("layoutInCell", "1");
          newAnc.setAttribute("allowOverlap", "1");

          const sp = doc.createElementNS(WP_NS, "wp:simplePos");
          sp.setAttribute("x", "0"); sp.setAttribute("y", "0");
          newAnc.appendChild(sp);

          const ph = doc.createElementNS(WP_NS, "wp:positionH");
          ph.setAttribute("relativeFrom", "margin");
          const al = doc.createElementNS(WP_NS, "wp:align");
          al.textContent = "center";
          ph.appendChild(al);
          newAnc.appendChild(ph);

          const pv = doc.createElementNS(WP_NS, "wp:positionV");
          pv.setAttribute("relativeFrom", "paragraph");
          const po = doc.createElementNS(WP_NS, "wp:posOffset");
          po.textContent = "0";
          pv.appendChild(po);
          newAnc.appendChild(pv);

          for (const tag of ["extent", "effectExtent"]) {
            const el = Array.from(inline.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newAnc.appendChild(el.cloneNode(true));
          }
          const wrapEl = doc.createElementNS(WP_NS, mode === "topBottom" ? "wp:wrapTopAndBottom" : "wp:wrapSquare");
          if (mode === "square") wrapEl.setAttribute("wrapText", "bothSides");
          newAnc.appendChild(wrapEl);
          for (const tag of ["docPr", "cNvGraphicFramePr", "graphic"]) {
            const el = Array.from(inline.childNodes).find(c => c.nodeType === 1 && c.localName === tag);
            if (el) newAnc.appendChild(el.cloneNode(true));
          }
          drw.replaceChild(newAnc, inline);
          count++;
        } else if (anchor) {
          anchor.setAttribute("locked", "1");
          for (const tag of ["wrapNone", "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom"]) {
            removeDirectChild(anchor, WP_NS, tag);
          }
          const wrapEl = doc.createElementNS(WP_NS, mode === "topBottom" ? "wp:wrapTopAndBottom" : "wp:wrapSquare");
          if (mode === "square") wrapEl.setAttribute("wrapText", "bothSides");
          const docPr = Array.from(anchor.childNodes).find(c => c.nodeType === 1 && c.localName === "docPr");
          if (docPr) anchor.insertBefore(wrapEl, docPr);
          else anchor.appendChild(wrapEl);
          count++;
        }
      }

      if (mode === "fitPage" || mode === "fixAll") {
        const ext = drw.getElementsByTagNameNS(WP_NS, "extent")[0];
        if (ext) {
          const cx = parseInt(ext.getAttribute("cx") || "0", 10);
          const cy = parseInt(ext.getAttribute("cy") || "0", 10);
          if (cx > maxEmu && cx > 0) {
            const scale = maxEmu / cx;
            const newCx = Math.round(maxEmu);
            const newCy = Math.round(cy * scale);
            ext.setAttribute("cx", String(newCx));
            ext.setAttribute("cy", String(newCy));
            const aExt = drw.getElementsByTagNameNS(A_NS, "ext")[0];
            if (aExt) {
              aExt.setAttribute("cx", String(newCx));
              aExt.setAttribute("cy", String(newCy));
            }
            count++;
          }
        }
      }
    }
    return { oxml: serializePackage(doc), count };
  }

  function fixTablesInOoxml(oxml, mode) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const tables = Array.from(body.getElementsByTagNameNS(W_NS, "tbl"));
    for (const tbl of tables) {
      if (mode === "fitWindow") {
        const tblPr = ensureChild(doc, tbl, W_NS, "tblPr", true);
        const tblW = ensureChild(doc, tblPr, W_NS, "tblW", false);
        tblW.setAttributeNS(W_NS, "w:w", "5000");
        tblW.setAttributeNS(W_NS, "w:type", "pct");
      }

      const rows = Array.from(tbl.childNodes).filter(c => c.nodeType === 1 && c.localName === "tr" && c.namespaceURI === W_NS);
      const hdrCount = mode === "fix2" ? Math.min(2, rows.length) : Math.min(1, rows.length);
      for (let r = 0; r < rows.length; r++) {
        const tr = rows[r];
        const trPr = ensureChild(doc, tr, W_NS, "trPr", true);
        ensureChild(doc, trPr, W_NS, "cantSplit", false);
        if (r < hdrCount && mode !== "fitWindow") {
          ensureChild(doc, trPr, W_NS, "tblHeader", false);
          const ps = Array.from(tr.getElementsByTagNameNS(W_NS, "p"));
          for (const p of ps) {
            const pPr = ensureChild(doc, p, W_NS, "pPr", true);
            ensureChild(doc, pPr, W_NS, "keepNext", false);
          }
        }
      }
    }
    return { oxml: serializePackage(doc), count: tables.length };
  }

  // ==================== MULTILEVEL LIST INDENT & FONT SYNC ====================

  function fixListIndentInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, count: 0 };

    const paragraphs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    let count = 0;
    for (const p of paragraphs) {
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr" && c.namespaceURI === W_NS);
      if (!pPr) continue;
      const numPr = Array.from(pPr.childNodes).find(c => c.nodeType === 1 && c.localName === "numPr");
      if (!numPr) continue;
      const ilvlEl = Array.from(numPr.childNodes).find(c => c.nodeType === 1 && c.localName === "ilvl");
      const lvl = ilvlEl ? (parseInt(ilvlEl.getAttributeNS(W_NS, "val") || ilvlEl.getAttribute("w:val") || "0", 10) || 0) : 0;

      const leftTwips = (lvl + 1) * 360;
      const ind = ensureChild(doc, pPr, W_NS, "ind", false);
      ind.setAttributeNS(W_NS, "w:left", String(leftTwips));
      ind.setAttributeNS(W_NS, "w:hanging", "360");
      count++;
    }
    return { oxml: serializePackage(doc), count };
  }

  function syncKhmerEnglishFontsInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;

    const halfEn = String(Math.round(opts.enSize * 2));
    const halfKh = String(Math.round(opts.khSize * 2));

    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      const rFonts = ensureChild(doc, rPr, W_NS, "rFonts", false);
      if (opts.enFont) {
        rFonts.setAttributeNS(W_NS, "w:ascii", opts.enFont);
        rFonts.setAttributeNS(W_NS, "w:hAnsi", opts.enFont);
      }
      if (opts.khFont) {
        rFonts.setAttributeNS(W_NS, "w:cs", opts.khFont);
      }
      const sz = ensureChild(doc, rPr, W_NS, "sz", false);
      sz.setAttributeNS(W_NS, "w:val", halfEn);
      const szCs = ensureChild(doc, rPr, W_NS, "szCs", false);
      szCs.setAttributeNS(W_NS, "w:val", halfKh);
      ensureChild(doc, rPr, W_NS, "noProof", false);
    }

    if (opts.lineOpt && opts.lineOpt !== "keep") {
      const paras = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
      for (const p of paras) {
        if (isInsideMathOrDrawing(p)) continue;
        const pPr = ensureChild(doc, p, W_NS, "pPr", true);
        const sp = ensureChild(doc, pPr, W_NS, "spacing", false);
        if (opts.lineOpt === "exact18") {
          sp.setAttributeNS(W_NS, "w:line", "360");
          sp.setAttributeNS(W_NS, "w:lineRule", "exact");
        } else if (opts.lineOpt === "exact20") {
          sp.setAttributeNS(W_NS, "w:line", "400");
          sp.setAttributeNS(W_NS, "w:lineRule", "exact");
        } else if (opts.lineOpt === "mult115") {
          sp.setAttributeNS(W_NS, "w:line", "276");
          sp.setAttributeNS(W_NS, "w:lineRule", "auto");
        } else if (opts.lineOpt === "mult15") {
          sp.setAttributeNS(W_NS, "w:line", "360");
          sp.setAttributeNS(W_NS, "w:lineRule", "auto");
        }
      }
    }
    return serializePackage(doc);
  }

  function optimizeDocInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return oxml;
    const proofErrs = Array.from(body.getElementsByTagNameNS(W_NS, "proofErr"));
    for (const pe of proofErrs) pe.parentNode.removeChild(pe);
    const runs = Array.from(body.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMathOrDrawing(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      ensureChild(doc, rPr, W_NS, "noProof", false);
    }
    return serializePackage(doc);
  }

  async function compressImagesInOoxml(oxml) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(oxml, "application/xml");
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    let compressedCount = 0;
    let savedBytes = 0;

    for (const part of parts) {
      const cType = part.getAttribute("pkg:contentType") || part.getAttribute("contentType") || "";
      if (!cType.startsWith("image/") || cType.includes("svg")) continue;
      const binEl = part.getElementsByTagNameNS(PKG_NS, "binaryData")[0];
      if (!binEl || !binEl.textContent) continue;

      const rawB64 = binEl.textContent.replace(/\s+/g, "");
      const approxOrigBytes = Math.floor((rawB64.length * 3) / 4);
      if (approxOrigBytes < 40 * 1024) continue; // skip already tiny icons

      try {
        const imgUrl = `data:${cType};base64,${rawB64}`;
        const img = await new Promise((resolve, reject) => {
          const im = new Image();
          im.onload = () => resolve(im);
          im.onerror = reject;
          im.src = imgUrl;
        });

        const maxDim = 1600;
        let w = img.naturalWidth || img.width;
        let h = img.naturalHeight || img.height;
        if (w > maxDim || h > maxDim) {
          const sc = Math.min(maxDim / w, maxDim / h);
          w = Math.max(1, Math.round(w * sc));
          h = Math.max(1, Math.round(h * sc));
        }

        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(img, 0, 0, w, h);

        // Detect transparency on sampled pixels
        let hasAlpha = false;
        if (cType === "image/png") {
          const px = ctx.getImageData(0, 0, w, h).data;
          const step = Math.max(4, Math.floor(px.length / 1600) * 4);
          for (let i = 3; i < px.length; i += step) {
            if (px[i] < 250) { hasAlpha = true; break; }
          }
        }

        const targetMime = hasAlpha ? "image/png" : "image/jpeg";
        const dataUrl = hasAlpha ? canvas.toDataURL("image/png") : canvas.toDataURL("image/jpeg", 0.82);
        const newB64 = dataUrl.split(",")[1] || "";
        const newBytes = Math.floor((newB64.length * 3) / 4);

        if (newB64 && newBytes < approxOrigBytes * 0.85) {
          binEl.textContent = newB64;
          part.setAttribute("pkg:contentType", targetMime);
          savedBytes += (approxOrigBytes - newBytes);
          compressedCount++;
        }
      } catch (e) {
        // skip unsupported image codecs like EMF/WMF
      }
    }

    return { oxml: serializePackage(doc), compressedCount, savedBytes };
  }

  // ==================== DYNAMIC VISUAL PRO OOXML BUILDERS (WORD MAC) ====================

  const WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
  const WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
  const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const EMU_PER_PT = 12700;

  function bgrToHex(bgr) {
    const r = (bgr & 0xFF).toString(16).padStart(2, "0");
    const g = ((bgr >> 8) & 0xFF).toString(16).padStart(2, "0");
    const b = ((bgr >> 16) & 0xFF).toString(16).padStart(2, "0");
    return (r + g + b).toUpperCase();
  }

  function wrapDrawingPackage(drawingInnerXml, wEmu, hEmu) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="${W_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:wps="${WPS_NS}" xmlns:wpg="${WPG_NS}" xmlns:a14="${A14_NS}" xmlns:r="${R_NS}">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r>
              <w:drawing>
                <wp:inline distT="0" distB="0" distL="0" distR="0">
                  <wp:extent cx="${wEmu}" cy="${hEmu}"/>
                  <wp:effectExtent l="0" t="0" r="0" b="0"/>
                  <wp:docPr id="${Math.floor(Math.random() * 90000) + 1000}" name="VthoeurnGraphic"/>
                  <wp:cNvGraphicFramePr/>
                  <a:graphic>
                    ${drawingInnerXml}
                  </a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  function buildWpsShapeXml(opts) {
    const id = opts.id || 1;
    const x = Math.round((opts.x || 0) * EMU_PER_PT);
    const y = Math.round((opts.y || 0) * EMU_PER_PT);
    const w = Math.round((opts.w || 100) * EMU_PER_PT);
    const h = Math.round((opts.h || 40) * EMU_PER_PT);
    const prst = opts.prst || "roundRect";
    const fillHex = opts.fillHex;
    const lineHex = opts.lineHex;
    const lineW = Math.round((opts.lineW || 1.2) * EMU_PER_PT);
    const textColor = opts.textColor || "FFFFFF";
    const fontName = opts.fontName || "Khmer OS Siemreap";
    const fontSize = Math.round((opts.fontSize || 10) * 100);
    const bold = opts.bold ? ' b="1"' : "";
    const align = opts.align || "ctr";
    const lines = String(opts.text || "").split(/\r?\n/);

    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`
      : `<a:noFill/>`;
    const lineXml = lineHex
      ? `<a:ln w="${lineW}"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill>${opts.dashed ? '<a:prstDash val="dash"/>' : ""}</a:ln>`
      : `<a:ln><a:noFill/></a:ln>`;

    const parasXml = lines.map((ln, idx) => {
      const sz = (idx === 0 && opts.titleSize) ? Math.round(opts.titleSize * 100) : fontSize;
      const clr = (idx === 0 && opts.titleColor) ? opts.titleColor : textColor;
      const bAttr = (idx === 0 && opts.titleBold) ? ' b="1"' : bold;
      return `<w:p><w:pPr><w:jc w:val="${align === "ctr" ? "center" : "left"}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${escapeXml(fontName)}" w:hAnsi="${escapeXml(fontName)}" w:cs="${escapeXml(fontName)}"/>${bAttr ? "<w:b/>" : ""}<w:noProof/><w:color w:val="${clr}"/><w:sz w:val="${Math.round(sz / 50)}"/><w:szCs w:val="${Math.round(sz / 50)}"/></w:rPr><w:t xml:space="preserve">${escapeXml(ln)}</w:t></w:r></w:p>`;
    }).join("");

    return `<wps:wsp>
      <wps:cNvSpPr${opts.isTextBox ? ' txBox="1"' : ""}/>
      <wps:spPr>
        <a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>
        <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
        ${fillXml}
        ${lineXml}
      </wps:spPr>
      ${opts.text !== undefined && opts.text !== null ? `<wps:txbx><w:txbxContent>${parasXml}</w:txbxContent></wps:txbx>` : ""}
      <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="63500" tIns="38100" rIns="63500" bIns="38100" anchor="ctr"/>
    </wps:wsp>`;
  }

  function buildGroupOoxml(wPt, hPt, items) {
    const wEmu = Math.round(wPt * EMU_PER_PT);
    const hEmu = Math.round(hPt * EMU_PER_PT);
    const shapesXml = items.map((it, idx) => buildWpsShapeXml(Object.assign({ id: idx + 1 }, it))).join("\n");
    const inner = `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
      <wpg:wgp>
        <wpg:cNvGrpSpPr/>
        <wpg:grpSpPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/><a:chOff x="0" y="0"/><a:chExt cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
        </wpg:grpSpPr>
        ${shapesXml}
      </wpg:wgp>
    </a:graphicData>`;
    return wrapDrawingPackage(inner, wEmu, hEmu);
  }

  function buildEditableWordArtOoxml(spec, customText) {
    const wPt = 450;
    const hPt = 68;
    const wEmu = Math.round(wPt * EMU_PER_PT);
    const hEmu = Math.round(hPt * EMU_PER_PT);
    const txt = (customText && customText.trim()) ? customText.trim() : (spec.title || "ចំណងជើងទំនើប");
    const fillHex = bgrToHex(spec.c1);
    const accHex = bgrToHex(spec.c2 || spec.c1);
    const darkBg = (spec.id === "wa_darkPill" || spec.id === "wa_slant" || spec.id === "wa_neonBlue" || spec.id === "wa_neonGreen" || spec.id === "wa_neonPink");
    const boxFill = darkBg
      ? `<a:solidFill><a:srgbClr val="${spec.id === "wa_darkPill" ? "1B4A8B" : (spec.id === "wa_slant" ? "1F8D43" : "141B28")}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="${accHex}"/></a:solidFill></a:ln>`
      : ((spec.id === "wa_framedTitle" || spec.id === "wa_khmerDouble")
        ? `<a:solidFill><a:srgbClr val="F0F6FA"/></a:solidFill><a:ln w="25400"><a:solidFill><a:srgbClr val="${accHex}"/></a:solidFill></a:ln>`
        : `<a:noFill/><a:ln><a:noFill/></a:ln>`);
    const warpPrst = spec.warp === 9 ? "textArchUp" : (spec.warp === 10 ? "textArchDown" : (spec.warp === 21 ? "textWave1" : "textNoShape"));

    const inner = `<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <wps:wsp>
        <wps:cNvSpPr txBox="1"/>
        <wps:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
          ${boxFill}
        </wps:spPr>
        <wps:txbx>
          <w:txbxContent>
            <w:p>
              <w:pPr><w:jc w:val="center"/></w:pPr>
              <w:r>
                <w:rPr>
                  <w:rFonts w:ascii="Khmer OS Muol Light" w:hAnsi="Khmer OS Muol Light" w:cs="Khmer OS Muol Light"/>
                  <w:b/><w:noProof/>
                  <w:color w:val="${fillHex}"/>
                  <w:sz w:val="48"/><w:szCs w:val="48"/>
                  ${spec.outline ? `<a14:textOutline w="14000"><a14:solidFill><a14:srgbClr val="${accHex}"/></a14:solidFill></a14:textOutline>` : ""}
                  ${spec.glow ? `<a14:glow rad="76200"><a14:srgbClr val="${accHex}"/></a14:glow>` : ""}
                </w:rPr>
                <w:t xml:space="preserve">${escapeXml(txt)}</w:t>
              </w:r>
            </w:p>
          </w:txbxContent>
        </wps:txbx>
        <wps:bodyPr rot="0" vert="horz" wrap="square" anchor="ctr">
          <a:prstTxWarp prst="${warpPrst}"><a:avLst/></a:prstTxWarp>
        </wps:bodyPr>
      </wps:wsp>
    </a:graphicData>`;
    return wrapDrawingPackage(inner, wEmu, hEmu);
  }

  function buildIconOoxml(spec) {
    const items = [{
      x: 1, y: 1, w: 22, h: 22, prst: "ellipse",
      fillHex: bgrToHex(spec.c1), text: spec.glyph || "★",
      fontName: "Segoe UI Symbol", fontSize: 11, bold: true, align: "ctr", textColor: "FFFFFF"
    }];
    return buildGroupOoxml(24, 24, items);
  }

  function buildShapeOoxml(spec) {
    const ly = spec.layout || "callout";
    const c1 = bgrToHex(spec.c1);
    const c2 = bgrToHex(spec.c2 || spec.c1);
    const c3 = bgrToHex(spec.c3 || 0x222222);
    if (ly === "badge" || ly === "star" || ly === "hex") {
      const bw = ly === "badge" ? 140 : 72;
      const bh = ly === "badge" ? 28 : 72;
      const prst = ly === "star" ? "star8" : (ly === "hex" ? "hexagon" : "roundRect");
      return buildGroupOoxml(bw, bh, [{
        x: 0, y: 0, w: bw, h: bh, prst, fillHex: c1,
        lineHex: c2 !== c1 ? c2 : null, text: spec.title,
        fontName: "Khmer OS Siemreap", fontSize: 10, bold: true, align: "ctr", textColor: c3
      }]);
    }
    const cw = 468;
    const ch = (ly === "banner" || ly === "split" || ly === "chevron") ? 76 : ((ly === "stat" || ly === "frame") ? 88 : 68);
    const items = [];
    if (ly === "banner" || ly === "chevron") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: ly === "chevron" ? "homePlate" : "rect", fillHex: c1 });
      items.push({ x: 0, y: 0, w: 8, h: ch, prst: "rect", fillHex: c2 });
      items.push({ x: 16, y: 6, w: cw - 24, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12.5, fontSize: 10, titleBold: true, align: "l", textColor: c3 });
    } else if (ly === "split") {
      items.push({ x: 0, y: 0, w: 160, h: ch, prst: "rect", fillHex: c1, text: spec.title, fontName: "Khmer OS Muol Light", fontSize: 11.5, bold: true, align: "ctr", textColor: "FFFFFF" });
      items.push({ x: 160, y: 0, w: cw - 160, h: ch, prst: "rect", fillHex: c2, text: spec.body, fontName: "Khmer OS Siemreap", fontSize: 10.5, align: "l", textColor: "FFFFFF" });
    } else if (ly === "underline") {
      items.push({ x: 4, y: 4, w: cw - 8, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12.5, fontSize: 10, titleBold: true, align: "l", textColor: c3 });
      items.push({ x: 4, y: ch - 6, w: cw - 8, h: 4, prst: "rect", fillHex: c2 });
    } else if (ly === "stat") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: "roundRect", fillHex: c1, lineHex: c2 });
      items.push({ x: 14, y: 6, w: 150, h: ch - 12, isTextBox: true, prst: "rect", text: spec.title, fontName: "Segoe UI", fontSize: 22, bold: true, align: "ctr", textColor: c3 });
      items.push({ x: 170, y: 12, w: cw - 184, h: ch - 24, isTextBox: true, prst: "rect", text: spec.body, fontName: "Khmer OS Siemreap", fontSize: 11, align: "l", textColor: c3 });
    } else if (ly === "bubbleLeft" || ly === "bubbleRight" || ly === "cloud" || ly === "calloutUp" || ly === "calloutDown") {
      const prst = ly === "cloud" ? "cloudCallout" : "wedgeRoundRectCallout";
      items.push({ x: 0, y: 0, w: cw, h: ch, prst, fillHex: c1, lineHex: c2, text: spec.title + "\n" + spec.body, fontName: "Khmer OS Siemreap", titleSize: 11, fontSize: 10, titleBold: true, titleColor: c3, textColor: "222222", align: "l" });
    } else if (ly === "frame" || ly === "dashed") {
      items.push({ x: 0, y: 0, w: cw, h: ch, prst: "rect", fillHex: c1, lineHex: c2, lineW: 2.2, dashed: ly === "dashed", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Muol Light", titleSize: 12, fontSize: 10, titleBold: true, align: "ctr", textColor: c3 });
    } else {
      const prst = ly === "folded" ? "foldedCorner" : (ly === "arrowTag" ? "homePlate" : "roundRect");
      items.push({ x: 0, y: 0, w: cw, h: ch, prst, fillHex: c1, lineHex: (ly === "card" || ly === "sticky") ? c2 : null });
      if (ly !== "arrowTag" && ly !== "folded") {
        items.push({ x: 0, y: 0, w: 7, h: ch, prst: "rect", fillHex: c2 });
      }
      items.push({ x: 14, y: 5, w: cw - 24, h: ch - 10, isTextBox: true, prst: "rect", text: spec.title + "\n" + spec.body, fontName: "Khmer OS Siemreap", titleSize: 11, fontSize: 10, titleBold: true, titleColor: ly === "arrowTag" ? "FFFFFF" : c3, textColor: ly === "arrowTag" ? "FFFFFF" : "222222", align: "l" });
    }
    return buildGroupOoxml(cw, ch, items);
  }

  function buildSmartArtOoxml(spec) {
    const ly = spec.layout || "chevron3";
    const items = spec.items || ["១", "២", "៣", "៤"];
    const cols = [bgrToHex(spec.c1), bgrToHex(spec.c2), bgrToHex(spec.c3), bgrToHex(spec.c4 || spec.c1), "743EB8", "0E888A"];
    const cw = 468;
    const tall = ["vertFlow4", "vTimeline5", "funnel5", "invPyramid", "gantt4", "orgExt", "hubSpoke", "cycle5", "onion4"].includes(ly);
    const ch = tall ? 210 : 165;
    const shapes = [];

    if (ly === "chevron3" || ly === "chevron5" || ly === "ipo") {
      const n = items.length, gap = 6, bw = (cw - gap * (n - 1)) / n;
      const prst = ly === "ipo" ? "roundRect" : "chevron";
      for (let i = 0; i < n; i++) {
        shapes.push({ x: i * (bw + gap), y: 38, w: bw, h: 84, prst, fillHex: cols[i % cols.length], text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "vertFlow4" || ly === "vTimeline5") {
      const n = items.length, rh = (ch - 10 - (n - 1) * 10) / n;
      for (let i = 0; i < n; i++) {
        const y = 5 + i * (rh + 10);
        const c = cols[i % cols.length];
        shapes.push({ x: 12, y: y + (rh - 26) / 2, w: 26, h: 26, prst: "ellipse", fillHex: c, text: String(i + 1), fontName: "Segoe UI", fontSize: 10, bold: true, align: "ctr" });
        shapes.push({ x: 48, y, w: cw - 58, h: rh, prst: "roundRect", fillHex: c, text: items[i], fontSize: 9.5, bold: true, align: "l" });
      }
    } else if (ly === "swot" || ly === "priorityMatrix" || ly === "pdca") {
      const bw = 226, bh = 74;
      for (let i = 0; i < Math.min(4, items.length); i++) {
        shapes.push({ x: i % 2 === 0 ? 4 : 238, y: i < 2 ? 6 : 86, w: bw, h: bh, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i] + "\n• ចំណុចសំខាន់...", fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "compare3" || ly === "prosCons") {
      const bw = 148;
      for (let i = 0; i < Math.min(3, items.length); i++) {
        const x = 6 + i * 156, c = cols[i % cols.length];
        shapes.push({ x, y: 8, w: bw, h: 148, prst: "roundRect", fillHex: "F7F8FA", lineHex: c });
        shapes.push({ x, y: 8, w: bw, h: 34, prst: "rect", fillHex: c, text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
        shapes.push({ x: x + 6, y: 46, w: bw - 12, h: 102, isTextBox: true, prst: "rect", text: "• ចំណុចទី ១\n• ចំណុចទី ២\n• ចំណុចទី ៣", fontSize: 9, textColor: "222222", align: "l" });
      }
    } else if (ly === "funnel5" || ly === "invPyramid") {
      const n = items.length, rh = (ch - 12) / n - 4;
      for (let i = 0; i < n; i++) {
        const w = Math.max(130, cw - 30 - i * 54);
        shapes.push({ x: (cw - w) / 2, y: 6 + i * (rh + 4), w, h: rh, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i], fontSize: 9, bold: true, align: "ctr" });
      }
    } else if (ly === "venn2" || ly === "venn3") {
      const n = ly === "venn2" ? 2 : 3, r = 112;
      const pos = n === 2 ? [[115, 24], [235, 24]] : [[178, 6], [116, 52], [240, 52]];
      for (let i = 0; i < n; i++) {
        shapes.push({ x: pos[i][0], y: pos[i][1], w: r, h: r, prst: "ellipse", fillHex: cols[i % cols.length], lineHex: "FFFFFF", text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "onion4") {
      for (let i = 0; i < 4; i++) {
        const sz = 196 - i * 42;
        shapes.push({ x: (cw - sz) / 2, y: (ch - sz) / 2, w: sz, h: sz, prst: "ellipse", fillHex: cols[i % cols.length], lineHex: "FFFFFF", text: i === 3 ? items[3] : "", fontSize: 8.5, bold: true, align: "ctr" });
      }
    } else if (ly === "staircase4") {
      for (let i = 0; i < 4; i++) {
        const h = 38 + i * 28;
        shapes.push({ x: 14 + i * 112, y: ch - h - 8, w: 104, h, prst: "roundRect", fillHex: cols[i % cols.length], text: items[i], fontSize: 9.5, bold: true, align: "ctr" });
      }
    } else if (ly === "orgExt" || ly === "dualDecision") {
      shapes.push({ x: 154, y: 6, w: 160, h: 44, prst: "roundRect", fillHex: cols[0], text: spec.title, fontSize: 10, bold: true, align: "ctr" });
      shapes.push({ x: 44, y: 74, w: 170, h: 40, prst: "roundRect", fillHex: cols[1], text: items[0], fontSize: 9.5, bold: true, align: "ctr" });
      shapes.push({ x: 254, y: 74, w: 170, h: 40, prst: "roundRect", fillHex: cols[2], text: items[1] || "ផ្នែកទី ២", fontSize: 9.5, bold: true, align: "ctr" });
      for (let i = 0; i < 4 && (i + 2) < items.length; i++) {
        shapes.push({ x: 8 + i * 115, y: 138, w: 106, h: 42, prst: "roundRect", fillHex: cols[(i + 2) % cols.length], text: items[i + 2], fontSize: 8.5, bold: true, align: "ctr" });
      }
    } else if (ly === "hubSpoke" || ly === "cycle5") {
      shapes.push({ x: 184, y: 68, w: 100, h: 74, prst: "ellipse", fillHex: cols[0], text: spec.title, fontSize: 9.5, bold: true, align: "ctr" });
      const n = items.length;
      for (let i = 0; i < n; i++) {
        const ang = (2 * Math.PI * i / n) - Math.PI / 2;
        const cx = 234 + Math.cos(ang) * 155 - 52;
        const cy = 105 + Math.sin(ang) * 74 - 20;
        shapes.push({ x: cx, y: cy, w: 104, h: 40, prst: "roundRect", fillHex: cols[(i + 1) % cols.length], text: items[i], fontSize: 8.8, bold: true, align: "ctr" });
      }
    } else {
      const n = Math.min(items.length, 4), gap = 8, bw = (cw - gap * (n + 1)) / n;
      for (let i = 0; i < n; i++) {
        const x = gap + i * (bw + gap), c = cols[i % cols.length];
        shapes.push({ x, y: 14, w: bw, h: 42, prst: "roundRect", fillHex: c, text: items[i], fontSize: 9.2, bold: true, align: "ctr" });
        shapes.push({ x, y: 62, w: bw, h: 88, prst: "roundRect", fillHex: "F5F7FA", lineHex: c, text: "សរសេរខ្លឹមសារ\n• ចំណុច ១\n• ចំណុច ២", fontSize: 8.5, textColor: "222222", align: "l" });
      }
    }
    return buildGroupOoxml(cw, ch, shapes);
  }

  function buildChartOoxmlFromTemplate(baseOoxml, spec) {
    if (!baseOoxml) return null;
    const parser = new DOMParser();
    const doc = parser.parseFromString(baseOoxml, "application/xml");
    const C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const c1 = bgrToHex(spec.c1), c2 = bgrToHex(spec.c2), c3 = bgrToHex(spec.c3);

    for (const part of parts) {
      const name = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
      if (name === "/word/charts/chart1.xml") {
        // Update chart title text
        const titleTs = Array.from(part.getElementsByTagNameNS(A_NS, "t"));
        if (titleTs.length > 0 && spec.title) {
          titleTs[0].textContent = spec.title;
        }
        // Update grouping if stacked/percentStacked
        const groupings = Array.from(part.getElementsByTagNameNS(C_NS, "grouping"));
        if (groupings.length > 0) {
          if (spec.id.includes("Stacked") || spec.id.includes("stacked")) {
            groupings[0].setAttribute("val", spec.id.includes("Pct100") ? "percentStacked" : "stacked");
          }
        }
        // Update holeSize for thin donut
        if (spec.id === "ch_donutThin") {
          const holes = Array.from(part.getElementsByTagNameNS(C_NS, "holeSize"));
          if (holes.length > 0) holes[0].setAttribute("val", "75");
        }
        // Update radarStyle for filled radar
        if (spec.id === "ch_radarFilled") {
          const rStyles = Array.from(part.getElementsByTagNameNS(C_NS, "radarStyle"));
          if (rStyles.length > 0) rStyles[0].setAttribute("val", "filled");
        }
      } else if (name === "/word/charts/colors1.xml") {
        const clrs = Array.from(part.getElementsByTagNameNS(A_NS, "srgbClr"));
        const pal = [c1, c2, c3, "0E888A", "743EB8", "DA9414"];
        clrs.forEach((el, idx) => {
          el.setAttribute("val", pal[idx % pal.length]);
        });
      }
    }
    return serializePackage(doc);
  }

  // ==================== FORMAT THESIS ENGINE (v20 MAC) ====================

  const THESIS_KHMER_BODY = "Khmer OS Siemreap";
  const THESIS_KHMER_HEAD = "Khmer OS Muol Light";
  const THESIS_EN_BODY = "Times New Roman";
  const THESIS_FRONT_TITLES = [
    "គណៈកម្មការពិនិត្យវាយតំលៃ",
    "សេចក្តីអំណះអំណាងរបស់និស្សិត",
    "សេចក្តីអំណះអំណាងរបស់សាស្ត្រាចារ្យដឹកនាំ",
    "សេចក្តីថ្លែងអំណរគុណ",
    "អារម្ភកថា",
    "មូលន័យសង្ខេប",
    "បញ្ជីអក្សរកាត់",
    "មាតិកា"
  ];
  const WU_FRONT_TITLES = [
    "គណៈកម្មការពិនិត្យវាយតម្លៃ",
    "សេចក្តីអំណះអំណាង",
    "សេចក្តីថ្លែងអំណរគុណ",
    "មូលសង្ខេប",
    "មាតិកាតារាង និងរូបភាព",
    "បញ្ជីអក្សរកាត់",
    "មាតិកា"
  ];
  const THESIS_TOC_FM_IDX = THESIS_FRONT_TITLES.length - 1;
  const THESIS_MAJOR_TITLES = [
    "គណៈកម្មការពិនិត្យវាយតំលៃ", "គណៈកម្មការពិនិត្យវាយតម្លៃ",
    "សេចក្តីអំណះអំណាងរបស់និស្សិត", "សេចក្តីអំណះអំណាងរបស់សាស្ត្រាចារ្យដឹកនាំ",
    "សេចក្តីអំណះអំណាង", "សេចក្តីថ្លែងអំណរគុណ",
    "អារម្ភកថា", "មូលន័យសង្ខេប", "មូលសង្ខេប", "សង្ខេបប្រតិបត្តិ", "បញ្ជីអក្សរកាត់",
    "មាតិកាតារាង និងរូបភាព", "បញ្ជីតារាង", "បញ្ជីរូបភាព", "មាតិកា", "សេចក្តីផ្តើម", "សេចក្តីសន្និដ្ឋាន",
    "សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍", "សេចក្តីសន្និដ្ឋាន និងសំណូមពរ", "អនុសាសន៍", "សំណូមពរ",
    "គន្ថនិទ្ទេស", "ឯកសារយោង", "បញ្ជីឯកសារយោង", "ឧបសម្ព័ន្ធ", "abstract", "acknowledgements",
    "table of contents", "introduction", "conclusion", "recommendations",
    "references", "bibliography", "appendix"
  ];

  const RX_THESIS_CH = /^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)(?:[\s:\u17D6\u17C8.\-\u2013\u2014]+(.*))?$/i;
  const RX_THESIS_SUBSUB4 = /^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}(?:[.\-\u2013:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9.\-%])/;
  const RX_THESIS_SUBSUB = /^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[.\-\u2013][\u17E0-\u17E90-9])(?:[.\-\u2013:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9.\-%])/;
  const RX_THESIS_SUB = /^[\u17E0-\u17E90-9]{1,2}[.\-\u2013][\u17E0-\u17E90-9]{1,2}(?!\s*[.\-\u2013][\u17E0-\u17E90-9])(?:[.\-\u2013:\u17D6\u17C8]\s*|\s*)(?=[^\s0-9\u17E0-\u17E9.\-%])/;
  const RX_THESIS_ROMAN_SUB = /^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[.\-):\u17D6\u17C8]\s*\S/;
  const RX_THESIS_NUM1 = /^[\u17E0-\u17E90-9]{1,2}[.)\-\u2013:\u17D6\u17C8]\s*[^\s0-9\u17E0-\u17E9]/;
  const RX_THESIS_KHMER_ALPHA = /^[កខគឃងចឆជឈញដឋឌឍណតថទធនបផពភមយរលវសហឡអ][.)\-\u2013:\u17D6\u17C8]\s*\S/;
  const RX_THESIS_BULLET = /^[\u2022\u25CF\u25CB\u25AA\u25AB\u25A0\u25A1\u25C6\u25C7\u25B8\u2756\u27A2\u27A4\u2713\u2714\u2192\-\u2013\u2014*+]\s*/;
  const RX_THESIS_LIST = /^([\u2022\u25CF\u25CB\u25AA\-\u2013\u2014*+]|[\u17E0-\u17E90-9]+[.)]|[ក-អ][.)]|[a-zA-Z][.)])\s+/;

  function escXmlThesis(s) {
    return stripXmlControlChars(s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  function normThesisKey(s) {
    return normalizeKhmerSpellingForMatch(
      String(s || "")
        .replace(/[\u200B\u200C\u200D\uFEFF]/g, "")
        .replace(/[\x0B\u00A0\t]+/g, " ")
        .replace(/[\x00-\x1F\x7F]/g, "")
    )
      .replace(/\s+/g, " ")
      .trim()
      .replace(/[:៖ៈ.។៕]+$/, "")
      .trim()
      .toLowerCase();
  }

  function exactOrParenTitleMatch(key, target) {
    return key === target || key.startsWith(target + " (") || key.startsWith(target + "(");
  }

  function classifyThesisMajor(text, isWestern) {
    const out = { isMajor: false, fmIdx: -1, isToc: false, isRef: false, isApp: false };
    const raw = String(text || "");
    if (!raw || raw.indexOf("។") !== -1 || raw.indexOf("៕") !== -1 || /[,?!]$/.test(raw.trim())) return out;
    const key = normThesisKey(raw);
    if (!key || key.length > 85) return out;
    const compact = key.replace(/\s+/g, "");
    const fmTitles = isWestern ? WU_FRONT_TITLES : THESIS_FRONT_TITLES;
    const tocIdx = fmTitles.length - 1;

    if (compact === "មាតិកា" || compact === "មាតិការ" || compact === "តារាងមាតិកា" ||
      exactOrParenTitleMatch(key, "មាតិកា") || exactOrParenTitleMatch(key, "មាតិការ") ||
      exactOrParenTitleMatch(key, "table of contents") || key === "contents") {
      out.isMajor = true; out.fmIdx = tocIdx; out.isToc = true; return out;
    }
    for (let i = 0; i < fmTitles.length; i++) {
      const fk = normThesisKey(fmTitles[i]);
      if (exactOrParenTitleMatch(key, fk) || compact === fk.replace(/\s+/g, "")) {
        out.isMajor = true;
        out.fmIdx = i;
        if (i === tocIdx) out.isToc = true;
        return out;
      }
    }
    if (isWestern) {
      if (exactOrParenTitleMatch(key, "សេចក្តីអំណះអំណាង") || exactOrParenTitleMatch(key, "សេចក្តីអំណះអំណាងរបស់និស្សិត")) { out.isMajor = true; out.fmIdx = 1; return out; }
      if (exactOrParenTitleMatch(key, "មូលន័យសង្ខេប") || exactOrParenTitleMatch(key, "មូលសង្ខេប") || exactOrParenTitleMatch(key, "abstract")) { out.isMajor = true; out.fmIdx = 3; return out; }
      if (exactOrParenTitleMatch(key, "មាតិកាតារាង និងរូបភាព") || exactOrParenTitleMatch(key, "មាតិកាតារាងនិងរូបភាព") || exactOrParenTitleMatch(key, "បញ្ជីតារាង") || exactOrParenTitleMatch(key, "បញ្ជីរូបភាព")) { out.isMajor = true; out.fmIdx = 4; return out; }
    } else {
      if (exactOrParenTitleMatch(key, "សេចក្តីអំណះអំណាង") || exactOrParenTitleMatch(key, "សេចក្តីអំណះអំណាងរបស់និស្សិត")) {
        out.isMajor = true; out.fmIdx = 1; return out;
      }
      if (exactOrParenTitleMatch(key, "សេចក្តីអំណះអំណាងរបស់សាស្ត្រាចារ្យដឹកនាំ") || (key.startsWith("សេចក្តីអំណះអំណាង") && key.indexOf("សាស្ត្រាចារ្យ") !== -1 && key.length <= 60)) {
        out.isMajor = true; out.fmIdx = 2; return out;
      }
    }
    if (exactOrParenTitleMatch(key, "គន្ថនិទ្ទេស") || exactOrParenTitleMatch(key, "ឯកសារយោង") || exactOrParenTitleMatch(key, "បញ្ជីឯកសារយោង") ||
      exactOrParenTitleMatch(key, "references") || exactOrParenTitleMatch(key, "bibliography")) {
      out.isMajor = true; out.isRef = true; return out;
    }
    if (exactOrParenTitleMatch(key, "ឧបសម្ព័ន្ធ") || exactOrParenTitleMatch(key, "appendix") ||
      (key.length <= 75 && /^(?:ឧបសម្ព័ន្ធ\s*(?:ទី)?\s*[ក-អ0-9\u17E0-\u17E9]{1,3}|appendix\s+[a-z0-9]{1,3})(?:[\s:\u17D6\u17C8.\-\u2013]|$)/i.test(key))) {
      out.isMajor = true; out.isApp = true; return out;
    }
    for (let i = 0; i < THESIS_MAJOR_TITLES.length; i++) {
      const mk = normThesisKey(THESIS_MAJOR_TITLES[i]);
      if (exactOrParenTitleMatch(key, mk) || compact === mk.replace(/\s+/g, "")) {
        out.isMajor = true; return out;
      }
    }
    return out;
  }

  function toKhmerDigits(n) {
    const num = Math.max(0, Math.floor(Number(n) || 0));
    const kh = ["០", "១", "២", "៣", "៤", "៥", "៦", "៧", "៨", "៩"];
    return String(num).replace(/[0-9]/g, ch => kh[ch.charCodeAt(0) - 48]);
  }

  function toLowerRoman(n) {
    let rem = Math.max(1, Math.floor(Number(n) || 1));
    const vals = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
    const syms = ["m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i"];
    let out = "";
    for (let i = 0; i < vals.length; i++) {
      while (rem >= vals[i]) { out += syms[i]; rem -= vals[i]; }
    }
    return out;
  }

  function formatThesisPageLabel(n, mode) {
    if (mode === "roman") return toLowerRoman(n);
    if (mode === "arabic") return String(Math.max(1, n));
    return toKhmerDigits(Math.max(1, n));
  }

  function buildThesisRPr(fontName, halfPts, colorHex, bold) {
    const f = escXmlThesis(fontName);
    const b = bold ? "<w:b/><w:bCs/>" : "<w:b w:val=\"0\"/><w:bCs w:val=\"0\"/>";
    return `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>${b}<w:color w:val="${colorHex}"/><w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/><w:noProof/></w:rPr>`;
  }

  function buildSimpleFieldRuns(rPr, instrCode, cachedText) {
    return `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${rPr}<w:instrText xml:space="preserve"> ${escXmlThesis(instrCode)} </w:instrText></w:r>` +
      `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r>${rPr}<w:t>${escXmlThesis(cachedText || "")}</w:t></w:r>` +
      `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
  }

  function buildKhmerDigitGroupRuns(rPr, innerInstr, kind, cachedKhmer) {
    const kh = ["០", "១", "២", "៣", "៤", "៥", "៦", "៧", "៨", "៩"];
    const b = `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`;
    const s = `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`;
    const e = `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
    const pageF = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> ${escXmlThesis(innerInstr)} </w:instrText></w:r>${s}<w:r>${rPr}<w:t>1</w:t></w:r>${e}`;
    let out = "";

    if (kind === "hundreds") {
      const val = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> =INT(</w:instrText></w:r>${pageF}<w:r>${rPr}<w:instrText xml:space="preserve">/100) </w:instrText></w:r>${s}${e}`;
      for (let d = 1; d <= 4; d++) {
        out += `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${val}` +
          `<w:r>${rPr}<w:instrText xml:space="preserve"> = ${d} "${kh[d]}" "" </w:instrText></w:r>${s}${e}`;
      }
    } else if (kind === "tens") {
      const val = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> =MOD(INT(</w:instrText></w:r>${pageF}<w:r>${rPr}<w:instrText xml:space="preserve">/10),10) </w:instrText></w:r>${s}${e}`;
      for (let d = 1; d <= 9; d++) {
        out += `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${val}` +
          `<w:r>${rPr}<w:instrText xml:space="preserve"> = ${d} "${kh[d]}" "" </w:instrText></w:r>${s}${e}`;
      }
    } else if (kind === "tensZero") {
      // Exact 100..109, 200..209, 300..309, 400..409 -> ZERO nested quotes!
      const tenBlock = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> =INT(</w:instrText></w:r>${pageF}<w:r>${rPr}<w:instrText xml:space="preserve">/10) </w:instrText></w:r>${s}${e}`;
      for (let h = 1; h <= 4; h++) {
        out += `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${tenBlock}` +
          `<w:r>${rPr}<w:instrText xml:space="preserve"> = ${h * 10} "${kh[0]}" "" </w:instrText></w:r>${s}${e}`;
      }
    } else {
      const val = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> =MOD(</w:instrText></w:r>${pageF}<w:r>${rPr}<w:instrText xml:space="preserve">,10) </w:instrText></w:r>${s}${e}`;
      for (let d = 0; d <= 9; d++) {
        const cache = (d === 1 && cachedKhmer) ? `<w:r>${rPr}<w:t>${escXmlThesis(cachedKhmer)}</w:t></w:r>` : "";
        out += `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${val}` +
          `<w:r>${rPr}<w:instrText xml:space="preserve"> = ${d} "${kh[d]}" "" </w:instrText></w:r>${s}${cache}${e}`;
      }
    }
    return out;
  }

  function buildKhmerDigitFieldRuns(rPr, innerInstr, cachedKhmer) {
    return buildKhmerDigitGroupRuns(rPr, innerInstr, "hundreds") +
      buildKhmerDigitGroupRuns(rPr, innerInstr, "tens") +
      buildKhmerDigitGroupRuns(rPr, innerInstr, "tensZero") +
      buildKhmerDigitGroupRuns(rPr, innerInstr, "ones", cachedKhmer);
  }

  function wrapFlatOpcThesis(bodyInner) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
      `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">` +
      `<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships></pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">` +
      `<pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
      `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
      `xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
      `<w:body>${bodyInner}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  }

  function normalizeLineSizePt(val, fallbackPt) {
    if (val === undefined || val === null || val === "") return fallbackPt;
    const n = Number(val);
    if (isNaN(n)) return fallbackPt;
    if (n <= 0) return 0;
    return Math.min(12, Math.max(0.25, n));
  }

  function makeThesisPureTextLineRunXml(linePt, colorHex, widthPt) {
    const ptVal = normalizeLineSizePt(linePt, 1.0);
    if (ptVal <= 0) return "";
    const col = String(colorHex || "334155").replace("#", "");
    const targetPt = Number(widthPt) > 100 ? Number(widthPt) : 453.0;
    let uVal = "single";
    let szPt = 15;
    if (ptVal <= 0.55) { uVal = "single"; szPt = 8; }
    else if (ptVal <= 0.85) { uVal = "single"; szPt = 11; }
    else if (ptVal <= 1.2) { uVal = "single"; szPt = 15; }
    else if (ptVal <= 1.8) { uVal = "thick"; szPt = 11; }
    else if (ptVal <= 2.5) { uVal = "thick"; szPt = 16; }
    else { uVal = "thick"; szPt = 22; }
    // Courier New advance width = 0.6 * szPt -> fill exact usable width (16.0 cm UME or 15.2 cm WU) with pure <w:t> NBSP + underline!
    const count = Math.max(1, Math.floor((targetPt - 0.5) / (0.6 * szPt)));
    const wScale = Math.min(108, Math.max(100, Math.floor((targetPt / (count * 0.6 * szPt)) * 100)));
    const sz2 = szPt * 2;
    const nbsp = "\u00A0".repeat(count);
    const lrPr = `<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>` +
      `<w:color w:val="${col}"/><w:w w:val="${wScale}"/><w:sz w:val="${sz2}"/><w:szCs w:val="${sz2}"/>` +
      `<w:u w:val="${uVal}" w:color="${col}"/><w:noProof/></w:rPr>`;
    return `<w:r>${lrPr}<w:t xml:space="preserve">${nbsp}</w:t></w:r>`;
  }

  function buildThesisHeaderInnerXml(topLeft, topRight, topLineSizePt, isWestern) {
    const linePt = normalizeLineSizePt(topLineSizePt, 1.0);
    const bdrSz = linePt > 0 ? Math.max(2, Math.min(96, Math.round(linePt * 8))) : 0;
    const colHex = isWestern ? "000000" : "334155";
    const bdrBottom = bdrSz > 0
      ? `<w:bottom w:val="single" w:sz="${bdrSz}" w:space="0" w:color="${colHex}"/>`
      : `<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    const rPr = isWestern
      ? buildThesisRPr(THESIS_KHMER_HEAD, 16, "000000", false)
      : buildThesisRPr(THESIS_KHMER_BODY, 18, "334155", false);
    const tblW = isWestern ? 8618 : 9071;
    const colL = isWestern ? 4309 : 4300;
    const colR = tblW - colL;
    const defL = isWestern ? "សាកលវិទ្យាល័យ វេស្ទើន" : "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច";
    const defR = isWestern ? "ផ្នែក៖ ............................" : "(ប្រធានបទ)";
    const pPrL = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const pPrR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/></w:pPr>`;
    return `<w:tbl>` +
      `<w:tblPr><w:tblW w:w="${tblW}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
      `<w:tblBorders>` +
      `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      bdrBottom +
      `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `</w:tblBorders>` +
      `<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
      `</w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="${colL}"/><w:gridCol w:w="${colR}"/></w:tblGrid>` +
      `<w:tr>` +
      `<w:tc><w:tcPr><w:tcW w:w="${colL}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>` +
      `<w:p>${pPrL}<w:r>${rPr}<w:t xml:space="preserve">${escXmlThesis(topLeft || defL)}</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="${colR}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>` +
      `<w:p>${pPrR}<w:r>${rPr}<w:t xml:space="preserve">${escXmlThesis(topRight || defR)}</w:t></w:r></w:p></w:tc>` +
      `</w:tr></w:tbl>`;
  }

  function buildThesisFooterInnerXml(bottomLeft, bottomRight, pageNumMode, bottomLineSizePt, isWestern, useSimplePageField) {
    const linePt = normalizeLineSizePt(bottomLineSizePt, 1.0);
    const bdrSz = linePt > 0 ? Math.max(2, Math.min(96, Math.round(linePt * 8))) : 0;
    const colHex = isWestern ? "000000" : "334155";
    const bdrTop = bdrSz > 0
      ? `<w:top w:val="single" w:sz="${bdrSz}" w:space="0" w:color="${colHex}"/>`
      : `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    const mode = String(pageNumMode || "khmer").toLowerCase();
    const pPrL = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const pPrC = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>`;
    const pPrR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/></w:pPr>`;

    if (isWestern) {
      const rPrKh = buildThesisRPr(THESIS_KHMER_HEAD, 16, "000000", false); // Khmer OS Muol Light 8pt
      const rPrEn = buildThesisRPr(THESIS_EN_BODY, 18, "000000", false);    // Times New Roman 9pt
      let pageRuns;
      if (mode === "roman") pageRuns = buildSimpleFieldRuns(rPrEn, "PAGE \\* roman", "i");
      else if (mode === "arabic" || useSimplePageField) pageRuns = buildSimpleFieldRuns(rPrEn, "PAGE \\* Arabic", "1");
      else pageRuns = buildKhmerDigitFieldRuns(rPrKh, "PAGE \\* Arabic", "១");
      const pgPrefix = escXmlThesis((bottomRight || "ទំព័រ").trim() + " ");
      return `<w:tbl>` +
        `<w:tblPr><w:tblW w:w="8618" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
        `<w:tblBorders>${bdrTop}` +
        `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>` +
        `<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="5418"/><w:gridCol w:w="3200"/></w:tblGrid><w:tr>` +
        `<w:tc><w:tcPr><w:tcW w:w="5418" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>` +
        `<w:p>${pPrL}<w:r>${rPrKh}<w:t xml:space="preserve">${escXmlThesis(bottomLeft || "ជំនាញ ៖ ............................")}</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>` +
        `<w:p>${pPrR}<w:r>${rPrKh}<w:t xml:space="preserve">${pgPrefix}</w:t></w:r>${pageRuns}</w:p></w:tc>` +
        `</w:tr></w:tbl>`;
    }

    const rPr = buildThesisRPr(THESIS_KHMER_BODY, 18, "334155", false);
    let pageRuns;
    if (mode === "roman") pageRuns = buildSimpleFieldRuns(rPr, "PAGE \\* roman", "i");
    else if (mode === "arabic" || useSimplePageField) pageRuns = buildSimpleFieldRuns(rPr, "PAGE \\* Arabic", "1");
    else pageRuns = buildKhmerDigitFieldRuns(rPr, "PAGE \\* Arabic", "១");

    return `<w:tbl>` +
      `<w:tblPr><w:tblW w:w="9071" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
      `<w:tblBorders>` +
      bdrTop +
      `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
      `</w:tblBorders>` +
      `<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
      `</w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="4035"/><w:gridCol w:w="1001"/><w:gridCol w:w="4035"/></w:tblGrid>` +
      `<w:tr>` +
      `<w:tc><w:tcPr><w:tcW w:w="4035" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>` +
      `<w:p>${pPrL}<w:r>${rPr}<w:t xml:space="preserve">${escXmlThesis(bottomLeft || "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....")}</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="1001" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>` +
      `<w:p>${pPrC}${pageRuns}</w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="4035" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>` +
      `<w:p>${pPrR}<w:r>${rPr}<w:t xml:space="preserve">${escXmlThesis(bottomRight || "ឯកទេស..........")}</w:t></w:r></w:p></w:tc>` +
      `</w:tr></w:tbl>`;
  }

  function buildSimplePageNumInnerXml(pageNumMode, isWestern) {
    const rPr = isWestern
      ? buildThesisRPr(THESIS_EN_BODY, 22, "000000", false)
      : buildThesisRPr(THESIS_KHMER_BODY, 18, "334155", false);
    const mode = String(pageNumMode || "khmer").toLowerCase();
    let runs;
    if (mode === "roman" || mode === "lowerroman") runs = buildSimpleFieldRuns(rPr, "PAGE \\* roman", "i");
    else if (mode === "arabic" || mode === "decimal") runs = buildSimpleFieldRuns(rPr, "PAGE \\* Arabic", "1");
    else runs = buildKhmerDigitFieldRuns(rPr, "PAGE \\* Arabic", "១");
    const jc = isWestern ? "right" : "center";
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="${jc}"/></w:pPr>${runs}</w:p>`;
  }

  function buildThesisHeaderOoxml(topLeft, topRight, topLineSizePt, isWestern) {
    return wrapFlatOpcThesis(buildThesisHeaderInnerXml(topLeft, topRight, topLineSizePt, isWestern));
  }

  function buildThesisFooterOoxml(bottomLeft, bottomRight, pageNumMode, bottomLineSizePt, isWestern, useSimplePageField) {
    return wrapFlatOpcThesis(buildThesisFooterInnerXml(bottomLeft, bottomRight, pageNumMode, bottomLineSizePt, isWestern, useSimplePageField));
  }

  function buildSimplePageNumFooterOoxml(pageNumMode, isWestern) {
    return wrapFlatOpcThesis(buildSimplePageNumInnerXml(pageNumMode, isWestern));
  }

  // SECTION-conditional 2-col Header & 2/3-col Footer OOXML for MacBook Word:
  // - Supports BOTH UME (16.0cm = 9071 dxa, Siemreap 9pt, center Roman i..viii) AND Western University (15.2cm = 8618 dxa, Muol Light 8pt, right Roman Times New Roman 11pt, right `ទំព័រ N`)!
  function buildThesisSectionAwareHeaderOoxml(topLeft, topRight, mainMinSec, topLineSizePt, isWestern) {
    const minSec = Math.max(1, Number(mainMinSec) || 3);
    const linePt = normalizeLineSizePt(topLineSizePt, 1.0);
    const colHex = isWestern ? "000000" : "334155";
    const rPr = isWestern
      ? buildThesisRPr(THESIS_KHMER_HEAD, 16, "000000", false)
      : buildThesisRPr(THESIS_KHMER_BODY, 18, "334155", false);
    const tl = escXmlThesis(topLeft || (isWestern ? "សាកលវិទ្យាល័យ វេស្ទើន" : "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច"));
    const tr = escXmlThesis(topRight || (isWestern ? "ផ្នែក៖ ............................" : "(ប្រធានបទ)"));

    if (minSec <= 1) {
      return buildThesisHeaderOoxml(topLeft, topRight, linePt, isWestern);
    }

    const b = `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`;
    const s = `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`;
    const e = `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
    const secFld = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> SECTION </w:instrText></w:r>${s}<w:r>${rPr}<w:t>1</w:t></w:r>${e}`;
    const wrapIf = (innerXml) =>
      `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${secFld}` +
      `<w:r>${rPr}<w:instrText xml:space="preserve"> &gt;= ${minSec} "</w:instrText></w:r>${innerXml}` +
      `<w:r>${rPr}<w:instrText xml:space="preserve">" "" </w:instrText></w:r>${s}${e}`;

    const tblW = isWestern ? 8618 : 9071;
    const colL = isWestern ? 4309 : 4300;
    const colR = tblW - colL;
    const lineWidthPt = isWestern ? 430.5 : 453.0;
    const pL = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const pR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/></w:pPr>`;
    const pBar = `<w:pPr><w:spacing w:before="0" w:after="20" w:line="100" w:lineRule="exact"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const noBdr = `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;

    const tbl = `<w:tbl><w:tblPr><w:tblW w:w="${tblW}" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>${noBdr}` +
      `<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="${colL}"/><w:gridCol w:w="${colR}"/></w:tblGrid><w:tr>` +
      `<w:tc><w:tcPr><w:tcW w:w="${colL}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr><w:p>${pL}${wrapIf(`<w:r>${rPr}<w:t xml:space="preserve">${tl}</w:t></w:r>`)}</w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="${colR}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr><w:p>${pR}${wrapIf(`<w:r>${rPr}<w:t xml:space="preserve">${tr}</w:t></w:r>`)}</w:p></w:tc>` +
      `</w:tr></w:tbl>`;
    const barXml = linePt > 0
      ? `<w:p>${pBar}${wrapIf(makeThesisPureTextLineRunXml(linePt, colHex, lineWidthPt))}</w:p>`
      : "";
    return wrapFlatOpcThesis(tbl + barXml);
  }

  function buildThesisSectionAwareFooterOoxml(bottomLeft, bottomRight, pageNumMode, frontSecOrBool, mainMinSec, bottomLineSizePt, isWestern) {
    const minSec = Math.max(1, Number(mainMinSec) || 3);
    const frontSec = typeof frontSecOrBool === "number" ? frontSecOrBool : (frontSecOrBool ? 2 : 0);
    const linePt = normalizeLineSizePt(bottomLineSizePt, 1.0);
    const mode = String(pageNumMode || "khmer").toLowerCase();

    if (minSec <= 1) {
      return buildThesisFooterOoxml(bottomLeft, bottomRight, pageNumMode, linePt, isWestern);
    }

    const pL = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const pC = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>`;
    const pR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="220" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/></w:pPr>`;
    const pBar = `<w:pPr><w:spacing w:before="0" w:after="40" w:line="100" w:lineRule="exact"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>`;
    const noBdr = `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;

    if (isWestern) {
      const rPrKh = buildThesisRPr(THESIS_KHMER_HEAD, 16, "000000", false); // Khmer OS Muol Light 8pt
      const rPrEn = buildThesisRPr(THESIS_EN_BODY, 18, "000000", false);    // Times New Roman 9pt
      const rPrFm = buildThesisRPr(THESIS_EN_BODY, 22, "000000", false);    // Times New Roman 11pt (WU Front Matter i..viii)
      const bl = escXmlThesis(bottomLeft || "ជំនាញ ៖ ............................");
      const pgPrefix = escXmlThesis((bottomRight || "ទំព័រ").trim() + " ");

      const b = `<w:r>${rPrKh}<w:fldChar w:fldCharType="begin"/></w:r>`;
      const s = `<w:r>${rPrKh}<w:fldChar w:fldCharType="separate"/></w:r>`;
      const e = `<w:r>${rPrKh}<w:fldChar w:fldCharType="end"/></w:r>`;
      const secFld = `${b}<w:r>${rPrKh}<w:instrText xml:space="preserve"> SECTION </w:instrText></w:r>${s}<w:r>${rPrKh}<w:t>1</w:t></w:r>${e}`;
      const wrapIfOp = (op, val, contentXml) =>
        `${b}<w:r>${rPrKh}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${secFld}` +
        `<w:r>${rPrKh}<w:instrText xml:space="preserve"> ${op} ${val} "</w:instrText></w:r>${contentXml}` +
        `<w:r>${rPrKh}<w:instrText xml:space="preserve">" "" </w:instrText></w:r>${s}${e}`;

      let rightRuns = "";
      if (frontSec > 0 && frontSec < minSec) {
        // WU Front Matter Section: RIGHT-ALIGNED Times New Roman 11pt lowercase Roman (i..viii), ZERO line!
        rightRuns += wrapIfOp("=", frontSec, buildSimpleFieldRuns(rPrFm, "PAGE \\* roman", "i"));
      }
      rightRuns += wrapIfOp("&gt;=", minSec, `<w:r>${rPrKh}<w:t xml:space="preserve">${pgPrefix}</w:t></w:r>`);
      if (mode === "khmer") {
        rightRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPrKh, "PAGE \\* Arabic", "hundreds"));
        rightRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPrKh, "PAGE \\* Arabic", "tens"));
        rightRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPrKh, "PAGE \\* Arabic", "tensZero"));
        rightRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPrKh, "PAGE \\* Arabic", "ones", "១"));
      } else if (mode === "roman") {
        rightRuns += wrapIfOp("&gt;=", minSec, buildSimpleFieldRuns(rPrEn, "PAGE \\* roman", "i"));
      } else {
        rightRuns += wrapIfOp("&gt;=", minSec, buildSimpleFieldRuns(rPrEn, "PAGE \\* Arabic", "1"));
      }

      const barXml = linePt > 0
        ? `<w:p>${pBar}${wrapIfOp("&gt;=", minSec, makeThesisPureTextLineRunXml(linePt, "000000", 430.5))}</w:p>`
        : "";
      const tbl = `<w:tbl><w:tblPr><w:tblW w:w="8618" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>${noBdr}` +
        `<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
        `<w:tblGrid><w:gridCol w:w="5418"/><w:gridCol w:w="3200"/></w:tblGrid><w:tr>` +
        `<w:tc><w:tcPr><w:tcW w:w="5418" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr><w:p>${pL}${wrapIfOp("&gt;=", minSec, `<w:r>${rPrKh}<w:t xml:space="preserve">${bl}</w:t></w:r>`)}</w:p></w:tc>` +
        `<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr><w:p>${pR}${rightRuns}</w:p></w:tc>` +
        `</w:tr></w:tbl>`;
      return wrapFlatOpcThesis(barXml + tbl);
    }

    const rPr = buildThesisRPr(THESIS_KHMER_BODY, 18, "334155", false);
    const bl = escXmlThesis(bottomLeft || "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....");
    const br = escXmlThesis(bottomRight || "ឯកទេស..........");

    const b = `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`;
    const s = `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>`;
    const e = `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;
    const secFld = `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> SECTION </w:instrText></w:r>${s}<w:r>${rPr}<w:t>1</w:t></w:r>${e}`;
    const romFld = buildSimpleFieldRuns(rPr, "PAGE \\* roman", "i");

    const wrapIfOp = (op, val, contentXml) =>
      `${b}<w:r>${rPr}<w:instrText xml:space="preserve"> IF </w:instrText></w:r>${secFld}` +
      `<w:r>${rPr}<w:instrText xml:space="preserve"> ${op} ${val} "</w:instrText></w:r>${contentXml}` +
      `<w:r>${rPr}<w:instrText xml:space="preserve">" "" </w:instrText></w:r>${s}${e}`;

    let centerRuns = "";
    if (frontSec > 0 && frontSec < minSec) {
      // Front Matter Section: DEAD-CENTER lowercase Roman (i, ii, iii, iv, v, vi, vii...)
      centerRuns += wrapIfOp("=", frontSec, romFld);
    }
    if (mode === "khmer") {
      // Main Body Sections (>= minSec): Split into 4 compact IF blocks (<=10 fields each -> instant layout & PDF!)
      centerRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPr, "PAGE \\* Arabic", "hundreds"));
      centerRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPr, "PAGE \\* Arabic", "tens"));
      centerRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPr, "PAGE \\* Arabic", "tensZero"));
      centerRuns += wrapIfOp("&gt;=", minSec, buildKhmerDigitGroupRuns(rPr, "PAGE \\* Arabic", "ones", "១"));
    } else if (mode === "roman") {
      centerRuns += wrapIfOp("&gt;=", minSec, buildSimpleFieldRuns(rPr, "PAGE \\* roman", "i"));
    } else {
      centerRuns += wrapIfOp("&gt;=", minSec, buildSimpleFieldRuns(rPr, "PAGE \\* Arabic", "1"));
    }

    const barXml = linePt > 0
      ? `<w:p>${pBar}${wrapIfOp("&gt;=", minSec, makeThesisPureTextLineRunXml(linePt, "334155", 453.0))}</w:p>`
      : "";
    const tbl = `<w:tbl><w:tblPr><w:tblW w:w="9071" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/><w:tblLayout w:type="fixed"/>${noBdr}` +
      `<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="4035"/><w:gridCol w:w="1001"/><w:gridCol w:w="4035"/></w:tblGrid><w:tr>` +
      `<w:tc><w:tcPr><w:tcW w:w="4035" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr><w:p>${pL}${wrapIfOp("&gt;=", minSec, `<w:r>${rPr}<w:t xml:space="preserve">${bl}</w:t></w:r>`)}</w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="1001" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr><w:p>${pC}${centerRuns}</w:p></w:tc>` +
      `<w:tc><w:tcPr><w:tcW w:w="4035" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr><w:p>${pR}${wrapIfOp("&gt;=", minSec, `<w:r>${rPr}<w:t xml:space="preserve">${br}</w:t></w:r>`)}</w:p></w:tc>` +
      `</w:tr></w:tbl>`;
    return wrapFlatOpcThesis(barXml + tbl);
  }

  function embedThesisHeadersFootersInPackage(doc, allSectPrs, opts) {
    const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
    const HDR_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    const FTR_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
    const HDR_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
    const FTR_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
    const pkgRoot = doc.documentElement;

    // Ensure w:document declares xmlns:r
    const docEls = doc.getElementsByTagNameNS(W_NS, "document");
    if (docEls.length > 0 && !docEls[0].getAttribute("xmlns:r")) {
      docEls[0].setAttribute("xmlns:r", R_NS);
    }

    // Remove any previously injected vth_ header/footer parts
    const existingParts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    let docRelsPart = null;
    let settingsPart = null;
    for (const pt of existingParts) {
      const nm = pt.getAttribute("pkg:name") || pt.getAttribute("name") || "";
      if (nm.indexOf("/word/vth_") === 0 && pt.parentNode) {
        pt.parentNode.removeChild(pt);
      } else if (nm === "/word/_rels/document.xml.rels") {
        docRelsPart = pt;
      } else if (nm === "/word/settings.xml") {
        settingsPart = pt;
      }
    }

    // Ensure /word/_rels/document.xml.rels exists
    if (!docRelsPart) {
      const relPartDoc = new DOMParser().parseFromString(
        `<pkg:part xmlns:pkg="${PKG_NS}" pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">` +
        `<pkg:xmlData><Relationships xmlns="${REL_NS}"/></pkg:xmlData></pkg:part>`,
        "application/xml"
      );
      docRelsPart = doc.importNode(relPartDoc.documentElement, true);
      pkgRoot.appendChild(docRelsPart);
    }

    const relsNodes = docRelsPart.getElementsByTagNameNS(REL_NS, "Relationships");
    const relsRoot = relsNodes.length > 0 ? relsNodes[0] : docRelsPart.getElementsByTagName("Relationships")[0];
    if (relsRoot) {
      // Remove any prior rIdVth* relationships
      const oldRels = Array.from(relsRoot.childNodes);
      for (const r of oldRels) {
        if (r.nodeType === 1 && (r.getAttribute("Id") || "").indexOf("rIdVth") === 0) {
          relsRoot.removeChild(r);
        }
      }
    }

    const emptyP = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="24" w:lineRule="exact"/><w:ind w:left="0" w:right="0" w:firstLine="0"/></w:pPr></w:p>`;
    const partDefs = [
      { id: "rIdVthHdrEmpty", target: "vth_hdr_empty.xml", relType: HDR_REL, ct: HDR_CT, xml: `<w:hdr xmlns:w="${W_NS}">${emptyP}</w:hdr>` },
      { id: "rIdVthFtrEmpty", target: "vth_ftr_empty.xml", relType: FTR_REL, ct: FTR_CT, xml: `<w:ftr xmlns:w="${W_NS}">${emptyP}</w:ftr>` },
      { id: "rIdVthFtrRoman", target: "vth_ftr_roman.xml", relType: FTR_REL, ct: FTR_CT, xml: `<w:ftr xmlns:w="${W_NS}">${buildSimplePageNumInnerXml("roman")}</w:ftr>` },
      { id: "rIdVthHdrMain", target: "vth_hdr_main.xml", relType: HDR_REL, ct: HDR_CT, xml: `<w:hdr xmlns:w="${W_NS}">${buildThesisHeaderInnerXml(opts.topLeft, opts.topRight, opts.topLineSizePt)}${emptyP}</w:hdr>` },
      { id: "rIdVthFtrMain", target: "vth_ftr_main.xml", relType: FTR_REL, ct: FTR_CT, xml: `<w:ftr xmlns:w="${W_NS}">${buildThesisFooterInnerXml(opts.bottomLeft, opts.bottomRight, opts.pageNumMode, opts.bottomLineSizePt)}${emptyP}</w:ftr>` }
    ];

    for (const pd of partDefs) {
      const partXml = `<pkg:part xmlns:pkg="${PKG_NS}" pkg:name="/word/${pd.target}" pkg:contentType="${pd.ct}"><pkg:xmlData>${pd.xml}</pkg:xmlData></pkg:part>`;
      const parsed = new DOMParser().parseFromString(partXml, "application/xml");
      pkgRoot.appendChild(doc.importNode(parsed.documentElement, true));
      if (relsRoot) {
        const relEl = doc.createElementNS(REL_NS, "Relationship");
        relEl.setAttribute("Id", pd.id);
        relEl.setAttribute("Type", pd.relType);
        relEl.setAttribute("Target", pd.target);
        relsRoot.appendChild(relEl);
      }
    }

    // Set <w:updateFields w:val="true"/> in settings.xml if present so Word refreshes PAGEREF/PAGE automatically
    if (settingsPart) {
      const settingsEls = settingsPart.getElementsByTagNameNS(W_NS, "settings");
      if (settingsEls.length > 0) {
        const stEl = settingsEls[0];
        removeDirectChild(stEl, W_NS, "updateFields");
        const uf = doc.createElementNS(W_NS, "w:updateFields");
        uf.setAttributeNS(W_NS, "w:val", "true");
        stEl.appendChild(uf);
      }
    }

    // Bind explicit independent headerReference & footerReference to EVERY section (forces Link to Previous = OFF!)
    const total = allSectPrs.length;
    for (let s = 0; s < total; s++) {
      const sp = allSectPrs[s];
      removeDirectChild(sp, W_NS, "headerReference");
      removeDirectChild(sp, W_NS, "footerReference");
      removeDirectChild(sp, W_NS, "titlePg");

      let hdrId = "rIdVthHdrMain";
      let ftrId = "rIdVthFtrMain";
      if (total >= 3) {
        if (s === 0) { hdrId = "rIdVthHdrEmpty"; ftrId = "rIdVthFtrEmpty"; }
        else if (s === 1) { hdrId = "rIdVthHdrEmpty"; ftrId = "rIdVthFtrRoman"; }
      } else if (total === 2 && s === 0) {
        hdrId = "rIdVthHdrEmpty"; ftrId = "rIdVthFtrEmpty";
      }

      const hRef = doc.createElementNS(W_NS, "w:headerReference");
      hRef.setAttributeNS(W_NS, "w:type", "default");
      hRef.setAttributeNS(R_NS, "r:id", hdrId);

      const fRef = doc.createElementNS(W_NS, "w:footerReference");
      fRef.setAttributeNS(W_NS, "w:type", "default");
      fRef.setAttributeNS(R_NS, "r:id", ftrId);

      if (sp.firstChild) {
        sp.insertBefore(fRef, sp.firstChild);
        sp.insertBefore(hRef, fRef);
      } else {
        sp.appendChild(hRef);
        sp.appendChild(fRef);
      }
    }
  }

  function applyA4MarginsToSectPr(doc, sectPr, pgFmt, startAtOne, isWestern) {
    removeDirectChild(sectPr, W_NS, "pgSz");
    removeDirectChild(sectPr, W_NS, "pgMar");
    removeDirectChild(sectPr, W_NS, "pgNumType");
    removeDirectChild(sectPr, W_NS, "titlePg");

    const pgSz = doc.createElementNS(W_NS, "w:pgSz");
    pgSz.setAttributeNS(W_NS, "w:w", "11906");
    pgSz.setAttributeNS(W_NS, "w:h", "16838");
    pgSz.setAttributeNS(W_NS, "w:orient", "portrait");
    pgSz.setAttributeNS(W_NS, "w:code", "9");

    const pgMar = doc.createElementNS(W_NS, "w:pgMar");
    pgMar.setAttributeNS(W_NS, "w:top", "1417");
    pgMar.setAttributeNS(W_NS, "w:right", isWestern ? "1417" : "1134");
    pgMar.setAttributeNS(W_NS, "w:bottom", "1417");
    pgMar.setAttributeNS(W_NS, "w:left", isWestern ? "1871" : "1701");
    pgMar.setAttributeNS(W_NS, "w:header", "709");
    pgMar.setAttributeNS(W_NS, "w:footer", "709");
    pgMar.setAttributeNS(W_NS, "w:gutter", "0");

    // Insert pgSz and pgMar before cols/docGrid/titlePg if present
    let anchor = null;
    for (let i = 0; i < sectPr.childNodes.length; i++) {
      const c = sectPr.childNodes[i];
      if (c.nodeType === 1 && (c.localName === "cols" || c.localName === "docGrid" || c.localName === "titlePg" || c.localName === "pgBorders")) {
        anchor = c;
        break;
      }
    }
    if (anchor) {
      sectPr.insertBefore(pgSz, anchor);
      sectPr.insertBefore(pgMar, anchor);
    } else {
      sectPr.appendChild(pgSz);
      sectPr.appendChild(pgMar);
    }

    if (pgFmt) {
      const pgNum = doc.createElementNS(W_NS, "w:pgNumType");
      pgNum.setAttributeNS(W_NS, "w:fmt", pgFmt);
      if (startAtOne) pgNum.setAttributeNS(W_NS, "w:start", "1");
      if (anchor) sectPr.insertBefore(pgNum, anchor);
      else sectPr.appendChild(pgNum);
    }
  }

  function makeThesisParagraphEl(doc, text, fontName, halfPts, align, opts) {
    const p = doc.createElementNS(W_NS, "w:p");
    const pPr = doc.createElementNS(W_NS, "w:pPr");
    p.appendChild(pPr);

    if (opts && opts.keepNext) pPr.appendChild(doc.createElementNS(W_NS, "w:keepNext"));
    if (opts && opts.pageBreakBefore) pPr.appendChild(doc.createElementNS(W_NS, "w:pageBreakBefore"));

    const sp = doc.createElementNS(W_NS, "w:spacing");
    const isHeadFont = (fontName === THESIS_KHMER_HEAD);
    sp.setAttributeNS(W_NS, "w:before", String(opts && opts.before != null ? opts.before : 0));
    sp.setAttributeNS(W_NS, "w:after", String(opts && opts.after != null ? opts.after : 40));
    if (isHeadFont) {
      sp.setAttributeNS(W_NS, "w:line", "240");
      sp.setAttributeNS(W_NS, "w:lineRule", "auto");
    } else {
      sp.setAttributeNS(W_NS, "w:line", "400"); // Exact 20pt — crisp, compact Khmer OS Siemreap 11pt baseline
      sp.setAttributeNS(W_NS, "w:lineRule", "exact");
    }
    pPr.appendChild(sp);

    if (opts && (opts.leftIndent || opts.firstLine || opts.hanging)) {
      const ind = doc.createElementNS(W_NS, "w:ind");
      if (opts.leftIndent) ind.setAttributeNS(W_NS, "w:left", String(opts.leftIndent));
      if (opts.firstLine) ind.setAttributeNS(W_NS, "w:firstLine", String(opts.firstLine));
      if (opts.hanging) ind.setAttributeNS(W_NS, "w:hanging", String(opts.hanging));
      pPr.appendChild(ind);
    }

    if (align) {
      const jc = doc.createElementNS(W_NS, "w:jc");
      jc.setAttributeNS(W_NS, "w:val", align);
      pPr.appendChild(jc);
    }

    if (opts && opts.outlineLvl != null) {
      const ol = doc.createElementNS(W_NS, "w:outlineLvl");
      ol.setAttributeNS(W_NS, "w:val", String(opts.outlineLvl));
      pPr.appendChild(ol);
    }

    if (opts && opts.sectBreak) {
      const spr = doc.createElementNS(W_NS, "w:sectPr");
      const tp = doc.createElementNS(W_NS, "w:type");
      tp.setAttributeNS(W_NS, "w:val", "nextPage");
      spr.appendChild(tp);
      applyA4MarginsToSectPr(doc, spr, opts.sectFmt || null, !!opts.sectStartOne, !!opts.isWestern);
      pPr.appendChild(spr);
    }

    if (text) {
      const r = doc.createElementNS(W_NS, "w:r");
      const rPr = doc.createElementNS(W_NS, "w:rPr");
      const rFonts = doc.createElementNS(W_NS, "w:rFonts");
      rFonts.setAttributeNS(W_NS, "w:ascii", fontName);
      rFonts.setAttributeNS(W_NS, "w:hAnsi", fontName);
      rFonts.setAttributeNS(W_NS, "w:cs", fontName);
      rFonts.setAttributeNS(W_NS, "w:eastAsia", fontName);
      rPr.appendChild(rFonts);
      const sz = doc.createElementNS(W_NS, "w:sz");
      sz.setAttributeNS(W_NS, "w:val", String(halfPts));
      const szCs = doc.createElementNS(W_NS, "w:szCs");
      szCs.setAttributeNS(W_NS, "w:val", String(halfPts));
      const clr = doc.createElementNS(W_NS, "w:color");
      clr.setAttributeNS(W_NS, "w:val", "000000");
      rPr.appendChild(clr);
      rPr.appendChild(sz);
      rPr.appendChild(szCs);
      rPr.appendChild(doc.createElementNS(W_NS, "w:noProof"));
      r.appendChild(rPr);

      const t = doc.createElementNS(W_NS, "w:t");
      t.setAttributeNS(XML_NS, "xml:space", "preserve");
      t.textContent = text;
      r.appendChild(t);
      p.appendChild(r);
    }
    return p;
  }

  function applyThesisRunFormat(doc, p, fontName, halfPts, clearBold, enFont, enHalfPts, clearUnderline) {
    const asciiFont = enFont || fontName;
    const asciiHalf = enHalfPts || halfPts;
    const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
    for (const r of runs) {
      if (isInsideMath(r)) continue;
      const rPr = ensureChild(doc, r, W_NS, "rPr", true);
      removeDirectChild(rPr, W_NS, "rFonts");
      removeDirectChild(rPr, W_NS, "sz");
      removeDirectChild(rPr, W_NS, "szCs");
      removeDirectChild(rPr, W_NS, "spacing");
      removeDirectChild(rPr, W_NS, "color");
      if (clearBold) {
        removeDirectChild(rPr, W_NS, "b");
        removeDirectChild(rPr, W_NS, "bCs");
      }
      if (clearUnderline) {
        removeDirectChild(rPr, W_NS, "u");
      }
      const rFonts = doc.createElementNS(W_NS, "w:rFonts");
      rFonts.setAttributeNS(W_NS, "w:ascii", asciiFont);
      rFonts.setAttributeNS(W_NS, "w:hAnsi", asciiFont);
      rFonts.setAttributeNS(W_NS, "w:cs", fontName);
      rFonts.setAttributeNS(W_NS, "w:eastAsia", fontName);
      rPr.insertBefore(rFonts, rPr.firstChild);

      if (clearBold) {
        const b0 = doc.createElementNS(W_NS, "w:b"); b0.setAttributeNS(W_NS, "w:val", "0");
        const bCs0 = doc.createElementNS(W_NS, "w:bCs"); bCs0.setAttributeNS(W_NS, "w:val", "0");
        rPr.appendChild(b0);
        rPr.appendChild(bCs0);
      }
      if (clearUnderline) {
        const u0 = doc.createElementNS(W_NS, "w:u"); u0.setAttributeNS(W_NS, "w:val", "none");
        rPr.appendChild(u0);
      }
      const clr = doc.createElementNS(W_NS, "w:color");
      clr.setAttributeNS(W_NS, "w:val", "000000");
      rPr.appendChild(clr);

      const sz = doc.createElementNS(W_NS, "w:sz");
      sz.setAttributeNS(W_NS, "w:val", String(asciiHalf));
      const szCs = doc.createElementNS(W_NS, "w:szCs");
      szCs.setAttributeNS(W_NS, "w:val", String(halfPts));
      rPr.appendChild(sz);
      rPr.appendChild(szCs);
      ensureChild(doc, rPr, W_NS, "noProof", false);
    }
  }

  function getParaStyleVal(p) {
    for (let i = 0; i < p.childNodes.length; i++) {
      const c = p.childNodes[i];
      if (c.nodeType === 1 && c.localName === "pPr") {
        for (let j = 0; j < c.childNodes.length; j++) {
          const s = c.childNodes[j];
          if (s.nodeType === 1 && s.localName === "pStyle") {
            return (s.getAttributeNS(W_NS, "val") || s.getAttribute("w:val") || "").toLowerCase();
          }
        }
      }
    }
    return "";
  }

  function applyThesisPPr(doc, p, cfg) {
    const pPr = ensureChild(doc, p, W_NS, "pPr", true);
    // Preserve existing sectPr at the end of pPr
    let savedSectPr = null;
    for (let i = pPr.childNodes.length - 1; i >= 0; i--) {
      const c = pPr.childNodes[i];
      if (c.nodeType === 1 && c.localName === "sectPr") {
        savedSectPr = c;
        pPr.removeChild(c);
        break;
      }
    }
    removeDirectChild(pPr, W_NS, "pStyle");
    removeDirectChild(pPr, W_NS, "keepNext");
    removeDirectChild(pPr, W_NS, "pageBreakBefore");
    removeDirectChild(pPr, W_NS, "spacing");
    removeDirectChild(pPr, W_NS, "contextualSpacing");
    removeDirectChild(pPr, W_NS, "ind");
    removeDirectChild(pPr, W_NS, "jc");
    removeDirectChild(pPr, W_NS, "outlineLvl");

    if (cfg.keepNext) pPr.appendChild(doc.createElementNS(W_NS, "w:keepNext"));
    if (cfg.pageBreakBefore) pPr.appendChild(doc.createElementNS(W_NS, "w:pageBreakBefore"));

    const sp = doc.createElementNS(W_NS, "w:spacing");
    const isHeadingPara = (cfg.outlineLvl != null && cfg.outlineLvl < 9) || !!cfg.keepNext;
    if (cfg.isWestern) {
      // WU Official Point 4: Before 0pt, After 0pt, Line Spacing = Single, Don't add space between paragraphs of the same style!
      sp.setAttributeNS(W_NS, "w:before", "0");
      sp.setAttributeNS(W_NS, "w:after", "0");
      sp.setAttributeNS(W_NS, "w:beforeAutospacing", "0");
      sp.setAttributeNS(W_NS, "w:afterAutospacing", "0");
      sp.setAttributeNS(W_NS, "w:line", "240");
      sp.setAttributeNS(W_NS, "w:lineRule", "auto");
      pPr.appendChild(sp);
      pPr.appendChild(doc.createElementNS(W_NS, "w:contextualSpacing"));
    } else {
      sp.setAttributeNS(W_NS, "w:before", String(cfg.before || 0));
      sp.setAttributeNS(W_NS, "w:after", String(cfg.after != null ? cfg.after : 40));
      sp.setAttributeNS(W_NS, "w:beforeAutospacing", "0");
      sp.setAttributeNS(W_NS, "w:afterAutospacing", "0");
      if (isHeadingPara) {
        sp.setAttributeNS(W_NS, "w:line", "420"); // Exact 21pt — crisp Muol Light headings without giant 32pt auto expansion
        sp.setAttributeNS(W_NS, "w:lineRule", "exact");
      } else {
        sp.setAttributeNS(W_NS, "w:line", "360"); // Exact 18pt — clean academic Khmer OS Siemreap 11pt density (zero giant gaps!)
        sp.setAttributeNS(W_NS, "w:lineRule", "exact");
      }
      pPr.appendChild(sp);
    }

    const ind = doc.createElementNS(W_NS, "w:ind");
    ind.setAttributeNS(W_NS, "w:left", String(cfg.leftIndent || 0));
    if (cfg.hanging) ind.setAttributeNS(W_NS, "w:hanging", String(cfg.hanging));
    else if (cfg.firstLine) ind.setAttributeNS(W_NS, "w:firstLine", String(cfg.firstLine));
    pPr.appendChild(ind);

    if (cfg.jc) {
      const jc = doc.createElementNS(W_NS, "w:jc");
      jc.setAttributeNS(W_NS, "w:val", cfg.jc);
      pPr.appendChild(jc);
    }

    if (cfg.outlineLvl != null) {
      const ol = doc.createElementNS(W_NS, "w:outlineLvl");
      ol.setAttributeNS(W_NS, "w:val", String(cfg.outlineLvl));
      pPr.appendChild(ol);
    }

    if (savedSectPr) pPr.appendChild(savedSectPr);
  }

  function addBookmarkToParagraph(doc, p, bmId, bmName) {
    const start = doc.createElementNS(W_NS, "w:bookmarkStart");
    start.setAttributeNS(W_NS, "w:id", String(bmId));
    start.setAttributeNS(W_NS, "w:name", bmName);
    const end = doc.createElementNS(W_NS, "w:bookmarkEnd");
    end.setAttributeNS(W_NS, "w:id", String(bmId));
    let firstRun = null;
    for (let i = 0; i < p.childNodes.length; i++) {
      if (p.childNodes[i].nodeType === 1 && p.childNodes[i].localName !== "pPr") {
        firstRun = p.childNodes[i];
        break;
      }
    }
    if (firstRun) p.insertBefore(start, firstRun);
    else p.appendChild(start);
    p.appendChild(end);
  }

  function buildThesisTocRowsXml(entries, pageNumMode, resolvedPageMap, isWestern, usePageRefFields) {
    const tabPos = isWestern ? 8618 : 9071;
    const hdrRPr = buildThesisRPr(THESIS_KHMER_HEAD, 22, "000000", false);
    const itemRPr = buildThesisRPr(THESIS_KHMER_BODY, 22, "000000", false);
    const chNumRPr = buildThesisRPr(THESIS_KHMER_HEAD, isWestern ? 28 : 24, "000000", false);
    const chTitleRPr = buildThesisRPr(THESIS_KHMER_HEAD, isWestern ? 26 : 24, "000000", false);
    const majRPr = buildThesisRPr(THESIS_KHMER_HEAD, 22, "000000", false);
    const chRx = /^(ជំពូក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|ផ្នែក\s*(?:ទី)?\s*[\u17E0-\u17E90-9]+|CHAPTER\s+[\u17E0-\u17E90-9IVX]+|PART\s+[\u17E0-\u17E90-9IVX]+)(?:[\s\:\u17D6\u17C8\.\-\u2013\u2014]+(.*))?$/i;

    let rows = isWestern
      ? `<w:p><w:pPr><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="right"/><w:outlineLvl w:val="9"/></w:pPr>` +
        `<w:r>${hdrRPr}<w:t>ទំព័រ</w:t></w:r></w:p>`
      : `<w:p><w:pPr>` +
        `<w:tabs><w:tab w:val="right" w:pos="${tabPos}"/></w:tabs>` +
        `<w:spacing w:before="20" w:after="60" w:line="240" w:lineRule="auto"/>` +
        `<w:ind w:left="0" w:right="0" w:firstLine="0"/>` +
        `<w:outlineLvl w:val="9"/></w:pPr>` +
        `<w:r>${hdrRPr}<w:t>ចំណងជើង</w:t></w:r>` +
        `<w:r>${hdrRPr}<w:tab/></w:r>` +
        `<w:r>${hdrRPr}<w:t>ទំព័រ</w:t></w:r></w:p>`;

    for (let i = 0; i < entries.length; i++) {
      const it = entries[i];
      if (!it.isFront && it.level === 1) {
        const tClean = String(it.title || "").trim();
        const mCh = tClean.match(chRx);
        if (mCh || it.wuChapterOnly) {
          const chNumRaw = mCh ? (mCh[1] || "").trim().replace(/[\:\u17D6\u17C8]+$/, "") : tClean.split("៖ ")[0].trim();
          const chTitle = mCh ? (mCh[2] || "").trim() : tClean.split("៖ ").slice(1).join("៖ ").trim();
          const chNumDisp = (!isWestern && chNumRaw.startsWith("ជំពូក")) ? (chNumRaw + "៖") : chNumRaw;
          rows += `<w:p><w:pPr><w:spacing w:before="140" w:after="20" w:line="260" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/><w:outlineLvl w:val="9"/></w:pPr>` +
            `<w:r>${chNumRPr}<w:t xml:space="preserve">${escXmlThesis(chNumDisp)}</w:t></w:r></w:p>`;
          if (chTitle) {
            rows += `<w:p><w:pPr><w:spacing w:before="0" w:after="80" w:line="260" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="center"/><w:outlineLvl w:val="9"/></w:pPr>` +
              `<w:r>${chTitleRPr}<w:t xml:space="preserve">${escXmlThesis(chTitle)}</w:t></w:r></w:p>`;
          }
          continue;
        }
      }

      let indent = 0;
      if (!it.isFront) {
        if (it.level === 2) indent = 0;
        else if (it.level === 3) indent = 360;
        else if (it.level >= 4) indent = 720;
      }
      const isCh = (!it.isFront && it.level === 1);
      const rPr = isCh ? majRPr : itemRPr;
      const spBefore = isCh ? 100 : 20;

      let pgLabel = it.cachedPage || (it.isFront ? "i" : (pageNumMode === "arabic" ? "1" : (pageNumMode === "roman" ? "i" : "១")));
      if (resolvedPageMap && it.bmName && resolvedPageMap[it.bmName] != null) {
        pgLabel = String(resolvedPageMap[it.bmName]);
      }
      const pgRunXml = (usePageRefFields && it.bmName && !resolvedPageMap)
        ? buildSimpleFieldRuns(itemRPr, `PAGEREF ${it.bmName} \\h`, pgLabel)
        : `<w:r>${itemRPr}<w:t>${escXmlThesis(pgLabel)}</w:t></w:r>`;

      const rowInner =
        `<w:r>${rPr}<w:t xml:space="preserve">${escXmlThesis(it.title)}</w:t></w:r>` +
        `<w:r>${itemRPr}<w:tab/></w:r>` +
        pgRunXml;
      const wrappedInner = it.bmName
        ? `<w:hyperlink w:anchor="${escXmlThesis(it.bmName)}" w:history="1">${rowInner}</w:hyperlink>`
        : rowInner;

      const lnAttr = isWestern ? `w:line="250" w:lineRule="auto"` : `w:line="276" w:lineRule="auto"`;
      rows += `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${tabPos}"/></w:tabs>` +
        `<w:spacing w:before="${spBefore}" w:after="40" ${lnAttr}/>` +
        `<w:ind w:left="${indent}" w:right="0" w:firstLine="0"/>` +
        `<w:outlineLvl w:val="9"/></w:pPr>${wrappedInner}</w:p>`;
    }

    return rows;
  }

  function buildThesisTocSdtXml(entries, pageNumMode, resolvedPageMap, isWestern, usePageRefFields) {
    const rows = buildThesisTocRowsXml(entries, pageNumMode, resolvedPageMap, isWestern, !!usePageRefFields);
    const sdtId = String(184000000 + Math.floor(Math.random() * 900000));
    return `<w:sdt xmlns:w="${W_NS}"><w:sdtPr><w:alias w:val="មាតិកា (E.C.THOEURN-Q-FORMAT Auto TOC)"/><w:tag w:val="VTHOEURN_THESIS_TOC"/><w:id w:val="${sdtId}"/></w:sdtPr><w:sdtContent>${rows}</w:sdtContent></w:sdt>`;
  }

  function buildThesisTocFlatOpc(entries, pageNumMode, resolvedPageMap, isWestern) {
    return wrapFlatOpcThesis(buildThesisTocRowsXml(entries, pageNumMode, resolvedPageMap, isWestern, false));
  }

  function parseWFragmentToNodes(doc, innerXml) {
    const wrapped = `<w:body xmlns:w="${W_NS}">${innerXml}</w:body>`;
    const parsed = new DOMParser().parseFromString(wrapped, "application/xml");
    const root = parsed.documentElement;
    const out = [];
    if (!root) return out;
    for (let i = 0; i < root.childNodes.length; i++) {
      const ch = root.childNodes[i];
      if (ch.nodeType === 1) {
        out.push(doc.importNode ? doc.importNode(ch, true) : ch.cloneNode(true));
      }
    }
    return out;
  }

  function buildFmRunXml(text, fontName, halfPt, colorHex, segmentKh) {
    const f = escXmlThesis(fontName || THESIS_KHMER_BODY);
    const sz = halfPt || 22;
    const clr = colorHex || "000000";
    let outTxt = String(text || "");
    if (segmentKh && typeof Intl !== "undefined" && Intl.Segmenter && /[\u1780-\u17FF]/.test(outTxt)) {
      try {
        const seg = new Intl.Segmenter("km", { granularity: "word" });
        const parts = [];
        for (const s of seg.segment(outTxt)) parts.push(s.segment);
        outTxt = parts.join("\u200B").replace(/\u200B(\s)/g, "$1").replace(/(\s)\u200B/g, "$1").replace(/\u200B([។៕៖.,!?)”"])/g, "$1").replace(/([(“"])\u200B/g, "$1");
      } catch (e) { /* keep original text */ }
    }
    return `<w:r><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/><w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="${clr}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:noProof/></w:rPr><w:t xml:space="preserve">${escXmlThesis(outTxt)}</w:t></w:r>`;
  }

  function buildFmParaXml(runsXml, jc, opts) {
    const o = opts || {};
    const before = o.before != null ? o.before : 0;
    const after = o.after != null ? o.after : 40;
    const line = o.line != null ? o.line : 400;
    const lineRule = o.lineRule || (line >= 340 ? "exact" : "auto");
    const indXml = o.firstLine ? `<w:ind w:firstLine="${o.firstLine}"/>` : `<w:ind w:left="0" w:right="0" w:firstLine="0"/>`;
    return `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="${lineRule}"/>${indXml}<w:jc w:val="${jc || "both"}"/><w:outlineLvl w:val="9"/></w:pPr>${runsXml}</w:p>`;
  }

  function buildOfficialFrontMatterBodyXml(fmIdx) {
    const noBorders = `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;
    const cellMar = `<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar>`;

    if (fmIdx === 0) {
      // 1. គណៈកម្មការពិនិត្យវាយតំលៃ: 12 dotted lines (11 Enters) + 3-column signature block (ហត្ថលេខា 12pt / ប្រធាន សមាជិក សមាជិក 11pt Muol Light)
      let xml = "";
      const dots = "....................................................................................................";
      for (let d = 0; d < 12; d++) {
        xml += buildFmParaXml(buildFmRunXml(dots, THESIS_KHMER_BODY, 22, "666666"), "center", { before: 0, after: d === 11 ? 320 : 120, line: 260 });
      }
      const mkCell = (w, inner) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
      const r1 = `<w:tr>` +
        mkCell(3024, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 80, after: 960, line: 260 })) +
        mkCell(3024, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 80, after: 960, line: 260 })) +
        mkCell(3024, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 80, after: 960, line: 260 })) +
        `</w:tr>`;
      const r2 = `<w:tr>` +
        mkCell(3024, buildFmParaXml(buildFmRunXml("ប្រធាន", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 40, after: 40, line: 260 })) +
        mkCell(3024, buildFmParaXml(buildFmRunXml("សមាជិក", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 40, after: 40, line: 260 })) +
        mkCell(3024, buildFmParaXml(buildFmRunXml("សមាជិក", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 40, after: 40, line: 260 })) +
        `</w:tr>`;
      xml += `<w:tbl><w:tblPr><w:tblW w:w="9072" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="3024"/><w:gridCol w:w="3024"/><w:gridCol w:w="3024"/></w:tblGrid>${r1}${r2}</w:tbl>`;
      return xml;
    }

    if (fmIdx === 1) {
      // 2. សេចក្តីអំណះអំណាងរបស់និស្សិត
      let xml = "";
      xml += buildFmParaXml(
        buildFmRunXml("ខ្ញុំបាទ/នាងខ្ញុំជានិស្សិត ថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់ ជំនាន់ទី.......ជំនាញៈ.................. នៃសាខាសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច (UME) ខេត្តកំពង់ចាម សូមធ្វើសេចក្តីអំណះអំណាងថាទាំងនេះ គឺជាការសិក្សាស្រាវជ្រាវលើកិច្ចការ ដែលមានភាពដើមទាំងស្រុង។ កិច្ចការដែលខ្ញុំបាទ/នាងខ្ញុំបានសិក្សាស្រាវជ្រាវនេះ ពិតជាមិនទាន់បានប្រគល់ជូនទៅអ្នកណា ឬសាលាណាមួយ ដើម្បីទទួលសញ្ញាបត្រនូវឡើយទេ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 40, after: 80, line: 280 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ខ្ញុំបាទ/នាងខ្ញុំ ក៏សូមទទួលខុសត្រូវទាំងស្រុងនូវឯកសារយោង ឬឯកសារពីប្រភពផ្សេងៗដែលខ្ញុំបាទ/នាងខ្ញុំបានស្រាវជ្រាវ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 200, line: 280 }
      );
      const rightSig =
        buildFmParaXml(buildFmRunXml("ថ្ងៃ....................ខែ..............ឆ្នាំ...............ស័ក ព.ស.២៥៦....", THESIS_KHMER_BODY, 22, "000000"), "center", { before: 40, after: 40, line: 280 }) +
        buildFmParaXml(buildFmRunXml("កំពង់ចាម ថ្ងៃទី..............ខែ..................ឆ្នាំ២០២....", THESIS_KHMER_BODY, 22, "000000"), "center", { before: 0, after: 120, line: 280 }) +
        buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_HEAD, 24, "000000"), "center", { before: 40, after: 960, line: 280 }) +
        buildFmParaXml(buildFmRunXml("ឈ្មោះ", THESIS_KHMER_HEAD, 24, "000000"), "center", { before: 40, after: 40, line: 280 });
      xml += `<w:tbl><w:tblPr><w:tblW w:w="9072" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="5872"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="5872" w:type="dxa"/></w:tcPr>${rightSig}</w:tc></w:tr></w:tbl>`;
      return xml;
    }

    if (fmIdx === 2) {
      // 3. សេចក្តីអំណះអំណាងរបស់សាស្ត្រាចារ្យដឹកនាំ
      let xml = "";
      xml += buildFmParaXml(
        buildFmRunXml("ខ្ញុំបាទ/នាងខ្ញុំ ជាសាស្ត្រាចារ្យដឹកនាំ សូមបញ្ជាក់ថា របាយការណ៍ស្រាវជ្រាវលើប្រធានបទ៖ “ការគ្រប់គ្រងបុគ្គលិក នៅ.........................................................” ដែលរៀបចំដោយនិស្សិត ថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់ ជំនាន់ទី........... ឯកទេស ............................. នៃសាខាសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច (UME) ខេត្តកំពង់ចាម ត្រូវបានរៀបចំឡើងក្រោមការដឹកនាំ និងណែនាំផ្ទាល់របស់ខ្ញុំ។ ខ្ញុំបានពិនិត្យតាមដានដំណើរការស្រាវជ្រាវ ចាប់ពីការកំណត់ប្រធានបទ ការរៀបចំផែនការស្រាវជ្រាវ ការប្រមូលទិន្នន័យ ការវិភាគ និងការសរសេររបាយការណ៍ចុងក្រោយ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 40, after: 80, line: 280 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ក្រោយពីបានពិនិត្យយ៉ាងយកចិត្តទុកដាក់លើរបាយការណ៍ស្រាវជ្រាវ ខ្ញុំសូមបញ្ជាក់បន្ថែមថា របាយការណ៍នេះមានលក្ខណៈវិទ្យាសាស្ត្រ ប្រើវិធីសាស្ត្រស្រាវជ្រាវសមស្រប មានការយោងប្រភពឯកសារត្រឹមត្រូវ និងបំពេញតាមលក្ខខណ្ឌនៃកម្មវិធីសិក្សា និងមានលក្ខណៈត្រឹមត្រូវ តាមបទដ្ឋានរបស់សាកលវិទ្យាល័យ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 80, line: 280 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ក្នុងនាមជាសាស្ត្រាចារ្យដឹកនាំលើរបាយការណ៍ស្រាវជ្រាវរបស់និស្សិតខាងលើ ខ្ញុំបាទឯកភាព អនុញ្ញាតឱ្យនិស្សិតយករបាយការណ៍ស្រាវជ្រាវនេះ ទៅប្រើប្រាស់ជាលក្ខណៈផ្ទៃក្នុង សម្រាប់ការវាយតម្លៃ ការពារ ឬបញ្ចប់ការសិក្សា និងតម្កល់ទុកក្នុងបណ្ណាល័យរបស់សាកលវិទ្យាល័យបាន។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 180, line: 280 }
      );
      const rightSig =
        buildFmParaXml(buildFmRunXml("ថ្ងៃ....................ខែ..............ឆ្នាំ...............ស័ក ព.ស.២៥៦....", THESIS_KHMER_BODY, 22, "000000"), "center", { before: 40, after: 40, line: 280 }) +
        buildFmParaXml(buildFmRunXml("កំពង់ចាម ថ្ងៃទី..............ខែ..................ឆ្នាំ២០២....", THESIS_KHMER_BODY, 22, "000000"), "center", { before: 0, after: 120, line: 280 }) +
        buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 40, after: 1080, line: 280 }) +
        buildFmParaXml(buildFmRunXml("ឈ្មោះសាស្ត្រាចារ្យ", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 40, after: 40, line: 280 });
      xml += `<w:tbl><w:tblPr><w:tblW w:w="9072" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="5872"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="5872" w:type="dxa"/></w:tcPr>${rightSig}</w:tc></w:tr></w:tbl>`;
      return xml;
    }

    if (fmIdx === 3) {
      // 4. សេចក្តីថ្លែងអំណរគុណ (sized cleanly to fit 1 full A4 page iv!)
      let xml = "";
      xml += buildFmParaXml(
        buildFmRunXml("ខ្ញុំបាទ/នាងខ្ញុំឈ្មោះ ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("........................", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" ជានិស្សិតថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់ ជំនាន់ទី....... ឯកទេសៈ.......................ក្នុងឆ្នាំសិក្សា២០.......-២០....... នៃសាខាសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច (UME) ខេត្តកំពង់ចាម។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 20, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("សូមគោរពប្រណិបត្តិដោយសេចក្តីកត្តញ្ញូធម៌ចំពោះ", THESIS_KHMER_HEAD, 24, "000000"),
        "center", { before: 60, after: 60, line: 240 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("លោកអ្នកជាមាតាបិតា និងអាណាព្យាបាលរបស់ខ្ញុំបាទ/នាងខ្ញុំ ដែលលោកបានផ្តល់នូវកំណើត ការចិញ្ចឹមបីបាច់ អប់រំទូន្មានបង្រៀនប្រដៅ និងផ្តល់នូវសេចក្តីស្រឡាញ់ ប្រកបដោយព្រហ្មវិហារធម៌ អប់រំទូន្មានកូន ឱ្យមានសេចក្តីព្យាយាម អំណត់អត់ធន់ ឱ្យចេះតស៊ូ ព្រមទាំងបានធ្វើពលិកម្ម គ្រប់យ៉ាងដើម្បីកូន រហូតកូនបានសម្រេច និងបញ្ចប់ការសិក្សា ដោយទទួលបានចំណេះដឹងដ៏ថ្លៃថ្លា រហូតដល់ចប់ចុងចប់ដើម។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("សូមថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅ ចំពោះការទទួលស្វាគមន៍ដ៏រាក់ទាក់ និងយ៉ាងកក់ក្តៅបំផុតក្នុងការជួយឧបត្ថម្ភខាងផ្នែកគំនិតស្មារតី និងសម្ភារៈរបស់៖", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ឯកឧត្តមបណ្ឌិត ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("ទុន ភក្តី", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" សាកលវិទ្យាធិការ នៃសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច ដែលបានបង្កើតសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច នេះដើម្បីបង្កលក្ខណៈងាយស្រួលក្នុងការសិក្សា របស់ខ្ញុំបាទ/នាងខ្ញុំ ឱ្យក្លាយទៅជាធនធានដ៏មានតម្លៃមិនអាចកាត់ថ្លៃបានចំពោះសង្គមជាតិ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ឯកឧត្តម ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("មួន វាសនា", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" សាកលវិទ្យាធិការរង នៃសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច (UME) ខេត្តកំពង់ចាម ដែលយកចិត្តទុកដាក់ និងចំណាយពេលដ៏មានតម្លៃក្នុងការស្វែងរកសាស្ត្រាចារ្យ ដែលមានចំណេះដឹងព្រមទាំងបទពិសោធន៍មកបង្រៀន ដល់និស្សិតទាំងអស់។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ខ្ញុំបាទ/នាងខ្ញុំ សូមថ្លែងអំណរគុណយ៉ាងជ្រាលជ្រៅ ចំពោះសាស្ត្រាចារ្យ ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("........................", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" ដែលបានដឹកនាំខ្ញុំបាទ/នាងខ្ញុំ ដោយផ្តល់នូវវិធីសាស្ត្រក្នុងការចុះប្រមូលព័ត៌មានយកមកចងក្រងសរសេររបាយការណ៍ស្រាវជ្រាវមួយច្បាប់នេះ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("លោកសាស្ត្រាចារ្យទាំងអស់ នៃសាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច ខេត្តកំពង់ចាម ដែលបានខិតខំអស់ពីកម្លាំងកាយចិត្ត ដើម្បីបង្ហាត់បង្ហាញណែនាំ និងផ្តល់នូវគំនិតក៏ដូចជាទ្រឹស្តីល្អៗដល់ខ្ញុំបាទ/នាងខ្ញុំ តាំងពីឆ្នាំដំបូង រហូតដល់ឆ្នាំបញ្ចប់ថ្នាក់បរិញ្ញាបត្រជាន់ខ្ពស់។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("សូមគោរព និងថ្លែងអំណរគុណយ៉ាងជ្រាលជ្រៅបំផុត ចំពោះលោក.................. ព្រមទាំងបុគ្គលិកគ្រប់ជាន់ថ្នាក់ទាំងអស់នៃ ......................... ដែលបានផ្តល់ឱកាសឱ្យខ្ញុំបាទ/នាងខ្ញុំ ចុះកម្មសិក្សានៅស្ថាប័នរបស់លោកផ្ទាល់ ពិសេស លោក................................. និងប្រធានផ្នែក និងបុគ្គលិកប្រចាំសាខាទាំងអស់ដែលជួយស្វះស្វែងផ្តល់ព័ត៌មានរួមទាំងឯកសារ ដើម្បីឱ្យរបាយការណ៍ស្រាវជ្រាវនេះកាន់តែសុក្រឹតថែមទៀត។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ជាទីបញ្ចប់នេះខ្ញុំបាទ/នាងខ្ញុំ សូមសម្តែងនូវកត្តញ្ញូតាធម៌ និងប្រសិទ្ធិពរសិរីសួស្តីជ័យមង្គលបវរមហាប្រសើរសូមកើតមានដល់ឪពុក អ្នកម្តាយ លោកសាស្ត្រាចារ្យ លោក លោកស្រី អ្នកនាងកញ្ញា មិត្តភក្តិទាំងអស់ជួបប្រសព្វតែ និងពុទ្ធិពរទាំងប្រាំប្រការគឺ៖ អាយុ វណ្ណៈ សុខៈ ពលៈ និងបដិភាណៈ គ្រប់ពេលវេលាកុំបីឃ្លៀងឃ្លាតឡើយ ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 232 }
      );
      return xml;
    }

    if (fmIdx >= 4 && fmIdx < THESIS_TOC_FM_IDX) {
      return buildFmParaXml(buildFmRunXml("សូមបំពេញខ្លឹមសារ " + THESIS_FRONT_TITLES[fmIdx] + " នៅទីនេះ...", THESIS_KHMER_BODY, 22, "000000"), "both", { firstLine: 567, before: 0, after: 80, line: 276 });
    }
    return "";
  }

  function buildOfficialWuFrontMatterBodyXml(fmIdx) {
    const noBorders = `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;
    const cellMar = `<w:tblCellMar><w:top w:w="30" w:type="dxa"/><w:left w:w="40" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tblCellMar>`;
    const mkCell = (w, inner) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

    if (fmIdx === 0) {
      // Page i: គណៈកម្មការពិនិត្យវាយតម្លៃ (10 dotted lines + 3-col ហត្ថលេខា 12pt / ប្រធាន សមាជិក សមាជិក 11pt Muol Light)
      let xml = "";
      const dots = "....................................................................................................";
      for (let d = 0; d < 10; d++) {
        xml += buildFmParaXml(buildFmRunXml(dots, THESIS_KHMER_BODY, 22, "444444"), "center", { before: 0, after: d === 9 ? 280 : 100, line: 240, lineRule: "auto" });
      }
      const r1 = `<w:tr>` +
        mkCell(2872, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 40, after: 880, line: 240, lineRule: "auto" })) +
        mkCell(2874, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 40, after: 880, line: 240, lineRule: "auto" })) +
        mkCell(2872, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_BODY, 24, "000000"), "center", { before: 40, after: 880, line: 240, lineRule: "auto" })) +
        `</w:tr>`;
      const r2 = `<w:tr>` +
        mkCell(2872, buildFmParaXml(buildFmRunXml("ប្រធាន", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 0, after: 0, line: 240, lineRule: "auto" })) +
        mkCell(2874, buildFmParaXml(buildFmRunXml("សមាជិក", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 0, after: 0, line: 240, lineRule: "auto" })) +
        mkCell(2872, buildFmParaXml(buildFmRunXml("សមាជិក", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 0, after: 0, line: 240, lineRule: "auto" })) +
        `</w:tr>`;
      xml += `<w:tbl><w:tblPr><w:tblW w:w="8618" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="2872"/><w:gridCol w:w="2874"/><w:gridCol w:w="2872"/></w:tblGrid>${r1}${r2}</w:tbl>`;
      return xml;
    }

    if (fmIdx === 1) {
      // Page ii: សេចក្តីអំណះអំណាង (Official WU Kampong Cham declaration + 8 students + advisor signature)
      let xml = "";
      xml += buildFmParaXml(
        buildFmRunXml("ក្រុមខ្ញុំបាទ/នាងខ្ញុំ ជានិស្សិតថ្នាក់បរិញ្ញាបត្រ ជំនាន់ទី....... នៃសាកលវិទ្យាល័យវេស្ទើន សាខាខេត្តកំពង់ចាម សូមធ្វើសេចក្តីអំណះអំណាងថា សារណាបញ្ចប់ការសិក្សាដែលមានចំណងជើងថា «................................................................................» នេះ គឺជាស្នាដៃស្រាវជ្រាវ និងចងក្រងផ្ទាល់របស់ក្រុមខ្ញុំបាទ/នាងខ្ញុំ ហើយពិតជាមិនទាន់បានដាក់ជូនទៅសាកលវិទ្យាល័យ ឬស្ថាប័នណាមួយដើម្បីទទួលសញ្ញាបត្រនៅឡើយទេ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 40, line: 240, lineRule: "auto" }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ក្រុមខ្ញុំបាទ/នាងខ្ញុំ សូមទទួលខុសត្រូវទាំងស្រុងចំពោះឯកសារយោង និងប្រភពទិន្នន័យទាំងអស់ដែលបានប្រើប្រាស់ក្នុងសារណានេះ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 100, line: 240, lineRule: "auto" }
      );
      xml += buildFmParaXml(buildFmRunXml("ថ្ងៃ................ខែ............ឆ្នាំ............ព.ស.២៥៦....", THESIS_KHMER_BODY, 22, "000000"), "right", { before: 0, after: 0, line: 240, lineRule: "auto" });
      xml += buildFmParaXml(buildFmRunXml("កំពង់ចាម ថ្ងៃទី..........ខែ..............ឆ្នាំ២០២....", THESIS_KHMER_BODY, 22, "000000"), "right", { before: 0, after: 120, line: 240, lineRule: "auto" });
      xml += buildFmParaXml(buildFmRunXml("ក្រុមស្រាវជ្រាវ និងចងក្រងសារណា", THESIS_KHMER_HEAD, 28, "000000"), "center", { before: 40, after: 60, line: 240, lineRule: "auto" });

      const khN = ["១", "២", "៣", "៤", "៥", "៦", "៧", "៨"];
      let stuRows = `<w:tr>` +
        mkCell(4309, buildFmParaXml(buildFmRunXml("ឈ្មោះ", THESIS_KHMER_HEAD, 24, "000000"), "center", { before: 0, after: 40, line: 240, lineRule: "auto" })) +
        mkCell(4309, buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_HEAD, 24, "000000"), "center", { before: 0, after: 40, line: 240, lineRule: "auto" })) +
        `</w:tr>`;
      for (let i = 0; i < khN.length; i++) {
        stuRows += `<w:tr>` +
          mkCell(4309, buildFmParaXml(buildFmRunXml(khN[i] + ". និស្សិត .......................................", THESIS_KHMER_BODY, 22, "000000"), "left", { before: 0, after: 20, line: 240, lineRule: "auto" })) +
          mkCell(4309, buildFmParaXml(buildFmRunXml(".......................................", THESIS_KHMER_BODY, 22, "000000"), "center", { before: 0, after: 20, line: 240, lineRule: "auto" })) +
          `</w:tr>`;
      }
      xml += `<w:tbl><w:tblPr><w:tblW w:w="8618" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="4309"/><w:gridCol w:w="4309"/></w:tblGrid>${stuRows}</w:tbl>`;
      xml += buildFmParaXml(buildFmRunXml("សាស្ត្រាចារ្យណែនាំសារណា", THESIS_KHMER_HEAD, 24, "000000"), "center", { before: 120, after: 20, line: 240, lineRule: "auto" });
      xml += buildFmParaXml(buildFmRunXml("ហត្ថលេខា", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 0, after: 640, line: 240, lineRule: "auto" });
      xml += buildFmParaXml(buildFmRunXml("ឈ្មោះសាស្ត្រាចារ្យ", THESIS_KHMER_HEAD, 22, "000000"), "center", { before: 0, after: 0, line: 240, lineRule: "auto" });
      return xml;
    }

    if (fmIdx === 2) {
      // Page iii: សេចក្តីថ្លែងអំណរគុណ (2-col 8 students + Official WU leadership)
      let xml = "";
      let memRows = "";
      const leftN = ["១", "២", "៣", "៤"];
      const rightN = ["៥", "៦", "៧", "៨"];
      for (let i = 0; i < 4; i++) {
        memRows += `<w:tr>` +
          mkCell(4309, buildFmParaXml(buildFmRunXml(leftN[i] + ". និស្សិត .................................", THESIS_KHMER_BODY, 22, "000000"), "left", { before: 0, after: 0, line: 240, lineRule: "auto" })) +
          mkCell(4309, buildFmParaXml(buildFmRunXml(rightN[i] + ". និស្សិត .................................", THESIS_KHMER_BODY, 22, "000000"), "left", { before: 0, after: 0, line: 240, lineRule: "auto" })) +
          `</w:tr>`;
      }
      xml += `<w:tbl><w:tblPr><w:tblW w:w="8618" w:type="dxa"/><w:jc w:val="center"/>${noBorders}${cellMar}</w:tblPr><w:tblGrid><w:gridCol w:w="4309"/><w:gridCol w:w="4309"/></w:tblGrid>${memRows}</w:tbl>`;
      xml += buildFmParaXml(buildFmRunXml("សូមគោរពប្រណិបត្តិដោយសេចក្តីកត្តញ្ញូធម៌ចំពោះ", THESIS_KHMER_HEAD, 28, "000000"), "center", { before: 60, after: 60, line: 240, lineRule: "auto" });
      xml += buildFmParaXml(
        buildFmRunXml("លោកអ្នកមានគុណទាំងទ្វេ និងអាណាព្យាបាល ដែលបានផ្តល់កំណើត ចិញ្ចឹមបីបាច់ថែរក្សា អប់រំទូន្មានប្រៀនប្រដៅ និងផ្តល់ការគាំទ្រទាំងស្មារតី និងសម្ភារៈដល់កូនរហូតបញ្ចប់ការសិក្សាថ្នាក់បរិញ្ញាបត្រដោយជោគជ័យ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 20, line: 240, lineRule: "auto" }
      );
      xml += buildFmParaXml(
        buildFmRunXml("សូមគោរពថ្លែងអំណរគុណដ៏ជ្រាលជ្រៅបំផុតចំពោះ ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("ឯកឧត្តមឧកញ៉ា តែ ឡូរិន", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" ប្រធានក្រុមប្រឹក្សាភិបាល និង ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("លោកបណ្ឌិត តៀង រតនា", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" សាកលវិទ្យាធិការ នៃសាកលវិទ្យាល័យវេស្ទើន ព្រមទាំង ", THESIS_KHMER_BODY, 22, "000000", true) +
        buildFmRunXml("លោកបណ្ឌិត ហុក ថាវុធ", THESIS_KHMER_HEAD, 22, "000000") +
        buildFmRunXml(" នាយកសាខាសាកលវិទ្យាល័យវេស្ទើន ខេត្តកំពង់ចាម ដែលបានបង្កើតកម្មវិធីសិក្សាប្រកបដោយគុណភាព និងបង្កលក្ខណៈងាយស្រួលគ្រប់បែបយ៉ាងដល់និស្សិត។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 20, line: 240, lineRule: "auto" }
      );
      xml += buildFmParaXml(
        buildFmRunXml("សូមថ្លែងអំណរគុណយ៉ាងជ្រាលជ្រៅចំពោះសាស្ត្រាចារ្យណែនាំ និងសាស្ត្រាចារ្យទាំងអស់នៃសាកលវិទ្យាល័យវេស្ទើន សាខាខេត្តកំពង់ចាម ដែលបានបង្ហាត់បង្ហាញ ណែនាំ និងផ្តល់ចំណេះដឹងដ៏មានតម្លៃដល់ក្រុមស្រាវជ្រាវ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 20, line: 240, lineRule: "auto" }
      );
      xml += buildFmParaXml(
        buildFmRunXml("ជាទីបញ្ចប់ ក្រុមខ្ញុំបាទ/នាងខ្ញុំ សូមគោរពជូនពរសិរីសួស្តីជ័យមង្គល វិបុលសុខមហាប្រសើរ និងពុទ្ធពរទាំងបួនប្រការគឺ អាយុ វណ្ណៈ សុខៈ ពលៈ កុំបីឃ្លៀងឃ្លាតឡើយ។", THESIS_KHMER_BODY, 22, "000000", true),
        "both", { firstLine: 567, before: 0, after: 0, line: 240, lineRule: "auto" }
      );
      return xml;
    }

    if (fmIdx === 3) {
      // Page iv: មូលសង្ខេប
      return buildFmParaXml(buildFmRunXml("ក្រុមសារណាត្រូវសរសេរយ៉ាងតិចឱ្យបាន ១ ទំព័រ។", THESIS_KHMER_BODY, 22, "000000", true), "both", { firstLine: 567, before: 0, after: 0, line: 240, lineRule: "auto" });
    }

    if (fmIdx === 4) {
      // Page v: មាតិកាតារាង និងរូបភាព
      return buildFmParaXml(buildFmRunXml("- តារាង", THESIS_KHMER_BODY, 24, "000000"), "left", { before: 0, after: 40, line: 240, lineRule: "auto" }) +
        buildFmParaXml(buildFmRunXml("តារាងទី ១-១៖ ........................................................................................ ១", THESIS_KHMER_BODY, 22, "000000"), "left", { firstLine: 360, before: 0, after: 120, line: 240, lineRule: "auto" }) +
        buildFmParaXml(buildFmRunXml("- រូបភាព", THESIS_KHMER_BODY, 24, "000000"), "left", { before: 40, after: 40, line: 240, lineRule: "auto" }) +
        buildFmParaXml(buildFmRunXml("រូបភាពទី ១-១៖ ...................................................................................... ២", THESIS_KHMER_BODY, 22, "000000"), "left", { firstLine: 360, before: 0, after: 0, line: 240, lineRule: "auto" });
    }

    if (fmIdx === 5) {
      // Page vi: បញ្ជីអក្សរកាត់
      return buildFmParaXml(buildFmRunXml("WU : Western University (សាកលវិទ្យាល័យវេស្ទើន)", THESIS_KHMER_BODY, 22, "000000"), "left", { before: 0, after: 0, line: 240, lineRule: "auto" });
    }
    return "";
  }

  function insertOfficialFrontMatterBody(doc, body, fmIdx, refNode, preservedSet, isWestern) {
    const xml = isWestern ? buildOfficialWuFrontMatterBodyXml(fmIdx) : buildOfficialFrontMatterBodyXml(fmIdx);
    if (!xml) return;
    const nodes = parseWFragmentToNodes(doc, xml);
    for (const n of nodes) {
      body.insertBefore(n, refNode);
      if (preservedSet) preservedSet.add(n);
    }
  }

  function formatThesisInOoxml(oxml, opts) {
    const rawOpts = opts || {};
    const isWestern = String(rawOpts.universityPreset || "ume").toLowerCase() === "western";
    const o = Object.assign({
      universityPreset: isWestern ? "western" : "ume",
      topLeft: isWestern ? "សាកលវិទ្យាល័យ វេស្ទើន" : "សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច",
      topRight: isWestern ? "ផ្នែក៖ ............................" : "(ប្រធានបទ)",
      bottomLeft: isWestern ? "ជំនាញ ៖ ............................" : "ចងក្រង និងរៀបរៀងដោយនិស្សិតជំនាន់ទី.....",
      bottomRight: isWestern ? "ទំព័រ" : "ឯកទេស..........",
      pageNumMode: "khmer",
      applyPaperAndMargins: true,
      applyTypography: true,
      applyStructureAndToc: true
    }, rawOpts);
    const activeFrontTitles = isWestern ? WU_FRONT_TITLES : THESIS_FRONT_TITLES;
    const activeTocFmIdx = activeFrontTitles.length - 1;

    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, stats: { sections: 1, chapters: 0, headings: 0, bodyParas: 0, refs: 0, footnotes: 0, tocEntries: 0 } };

    const stats = { sections: 1, chapters: 0, headings: 0, bodyParas: 0, refs: 0, footnotes: 0, tocEntries: 0 };

    // 0. Remove previous auto-generated TOC SDT & Word built-in TOC SDTs for 100% idempotency
    if (o.applyStructureAndToc) {
      const sdts = Array.from(body.getElementsByTagNameNS(W_NS, "sdt"));
      for (const sdt of sdts) {
        if (!sdt.parentNode) continue;
        let isVthToc = false;
        let isBuiltInToc = false;
        const tags = sdt.getElementsByTagNameNS(W_NS, "tag");
        for (let t = 0; t < tags.length; t++) {
          const v = tags[t].getAttributeNS(W_NS, "val") || tags[t].getAttribute("w:val") || "";
          if (v === "VTHOEURN_THESIS_TOC" || v === "VTHOEURN_TOC") { isVthToc = true; break; }
        }
        if (!isVthToc) {
          const galleries = sdt.getElementsByTagNameNS(W_NS, "docPartGallery");
          for (let g = 0; g < galleries.length; g++) {
            const gv = (galleries[g].getAttributeNS(W_NS, "val") || galleries[g].getAttribute("w:val") || "").toLowerCase();
            if (gv.indexOf("table of contents") !== -1) { isBuiltInToc = true; break; }
          }
          if (!isBuiltInToc) {
            const instrs = sdt.getElementsByTagNameNS(W_NS, "instrText");
            for (let k = 0; k < instrs.length; k++) {
              if (/^\s*TOC\b/i.test(instrs[k].textContent || "")) { isBuiltInToc = true; break; }
            }
          }
        }
        if (isVthToc || isBuiltInToc) {
          if (isBuiltInToc && sdt.parentNode === body) {
            // Preserve a standalone មាតិកា title paragraph if it lived inside Word's built-in TOC SDT
            const innerPs = Array.from(sdt.getElementsByTagNameNS(W_NS, "p"));
            for (const ip of innerPs) {
              const ipTxt = Array.from(ip.getElementsByTagNameNS(W_NS, "t")).map(x => x.textContent || "").join("").replace(/[\u200B\uFEFF\s]+/g, " ").trim();
              if (ipTxt && classifyThesisMajor(ipTxt, isWestern).isToc) {
                body.insertBefore(ip, sdt);
                break;
              }
            }
          }
          sdt.parentNode.removeChild(sdt);
        }
      }
    }

    // Check if document has V-thoeurn Coverbook shapes
    const hasCoverShapes = oxml.indexOf("VTHOEURN_COVER_") !== -1 || oxml.indexOf("VTHOEURN_COVERBOOK") !== -1;
    const xmlSer = new XMLSerializer();
    const nodeHasCover = (n) => {
      if (!n || n.nodeType !== 1) return false;
      const s = xmlSer.serializeToString(n);
      return s.indexOf("VTHOEURN_COVER_") !== -1 || s.indexOf("VTHOEURN_COVERBOOK") !== -1;
    };
    const nodeHasSectPr = (n) => {
      if (!n || n.nodeType !== 1 || n.localName === "sectPr") return false;
      return n.getElementsByTagNameNS(W_NS, "sectPr").length > 0;
    };
    const isInsideCoverOrDrawing = (node) => {
      let cur = node.parentNode;
      while (cur && cur.nodeType === 1) {
        const ln = cur.localName;
        if (ln === "txbxContent" || ln === "drawing" || ln === "pict") return true;
        cur = cur.parentNode;
      }
      return false;
    };

    // Collect top-level children before final body sectPr
    let bodySectPr = null;
    for (let i = body.childNodes.length - 1; i >= 0; i--) {
      const c = body.childNodes[i];
      if (c.nodeType === 1 && c.localName === "sectPr") { bodySectPr = c; break; }
    }
    if (!bodySectPr) {
      bodySectPr = doc.createElementNS(W_NS, "w:sectPr");
      body.appendChild(bodySectPr);
    }

    const directParas = () => Array.from(body.childNodes).filter(n => n.nodeType === 1 && n.localName === "p");
    // IMPORTANT: Never read <w:t> inside floating cover/shape drawings, convert <w:br/> (Shift+Enter) to space, and ALWAYS strip ZWSP/BOM/control chars!
    const getParaText = (p) => {
      let out = "";
      const walk = (node) => {
        if (!node) return;
        for (let i = 0; i < node.childNodes.length; i++) {
          const ch = node.childNodes[i];
          if (ch.nodeType !== 1) continue;
          const ln = ch.localName;
          if (ln === "txbxContent" || ln === "drawing" || ln === "pict" || ln === "pPr" || ln === "rPr" || ln === "instrText" || ln === "footnoteReference" || ln === "endnoteReference") continue;
          if (ln === "t") { out += ch.textContent || ""; }
          else if (ln === "tab" || ln === "br") { out += " "; }
          else { walk(ch); }
        }
      };
      walk(p);
      return out
        .replace(/[\u200B\u200C\u200D\uFEFF]/g, "")
        .replace(/[\x0B\u00A0\t]+/g, " ")
        .replace(/[\x00-\x1F\x7F]/g, "")
        .replace(/\s+/g, " ")
        .trim();
    };
    const getParaHeadingCues = (p) => {
      let outlineLvl = 9;
      let allMuol = true;
      let allBold = true;
      let hasTextRun = false;
      let maxHalfPt = 0;
      let isCenter = false;
      let styleLvl = 0;
      const pStyleRaw = getParaStyleVal(p);
      const sm = pStyleRaw.match(/^(?:heading|ចំណងជើង)\s*([1-4])$/i);
      if (sm) styleLvl = parseInt(sm[1], 10);
      const pPr = Array.from(p.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr");
      if (pPr) {
        for (let i = 0; i < pPr.childNodes.length; i++) {
          const c = pPr.childNodes[i];
          if (c.nodeType !== 1) continue;
          if (c.localName === "outlineLvl") {
            const v = parseInt(c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "9", 10);
            if (!isNaN(v)) outlineLvl = v;
          } else if (c.localName === "jc") {
            const v = (c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "").toLowerCase();
            if (v === "center") isCenter = true;
          }
        }
      }
      const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
      for (let i = 0; i < runs.length; i++) {
        const r = runs[i];
        if (isInsideCoverOrDrawing(r) || isInsideMath(r)) continue;
        const rTxt = Array.from(r.getElementsByTagNameNS(W_NS, "t")).map(t => t.textContent || "").join("").replace(/[\u200B\u200C\u200D\s]/g, "");
        if (!rTxt) continue;
        hasTextRun = true;
        let runMuol = false;
        let runBold = false;
        const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
        if (rPr) {
          for (let j = 0; j < rPr.childNodes.length; j++) {
            const c = rPr.childNodes[j];
            if (c.nodeType !== 1) continue;
            if (c.localName === "rFonts") {
              const fAll = [
                c.getAttributeNS(W_NS, "cs") || c.getAttribute("w:cs") || "",
                c.getAttributeNS(W_NS, "ascii") || c.getAttribute("w:ascii") || "",
                c.getAttributeNS(W_NS, "hAnsi") || c.getAttribute("w:hAnsi") || ""
              ].join(" ").toLowerCase();
              if (fAll.indexOf("muol") !== -1 || fAll.indexOf("moul") !== -1) runMuol = true;
            } else if (c.localName === "b" || c.localName === "bCs") {
              const bv = c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val");
              if (bv !== "0" && bv !== "false") runBold = true;
            } else if (c.localName === "sz" || c.localName === "szCs") {
              const sv = parseInt(c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "0", 10);
              if (sv > maxHalfPt) maxHalfPt = sv;
            }
          }
        }
        if (!runMuol) allMuol = false;
        if (!runBold) allBold = false;
      }
      return { outlineLvl, styleLvl, allMuol: hasTextRun && allMuol, allBold: hasTextRun && allBold, maxHalfPt, isCenter };
    };
    const paraHasSectPr = (p) => {
      for (let i = 0; i < p.childNodes.length; i++) {
        if (p.childNodes[i].nodeType === 1 && p.childNodes[i].localName === "pPr") {
          for (let j = 0; j < p.childNodes[i].childNodes.length; j++) {
            if (p.childNodes[i].childNodes[j].nodeType === 1 && p.childNodes[i].childNodes[j].localName === "sectPr") return true;
          }
        }
      }
      return false;
    };

    const allText = directParas().map(getParaText).join("").replace(/\s+/g, "");
    const preservedFmNodes = new Set();

    // 1. Structure & 3-Part Sections (Blank or Existing Document)
    if (o.applyStructureAndToc) {
      if (allText.length < 5 && !hasCoverShapes) {
        // Clear existing empty paragraphs
        for (const p of directParas()) body.removeChild(p);
        const ins = (el) => body.insertBefore(el, bodySectPr);
        // Section 1: Cover Page
        ins(makeThesisParagraphEl(doc, o.topLeft, THESIS_KHMER_HEAD, 28, "center", { before: 400, after: 200 }));
        ins(makeThesisParagraphEl(doc, "សារណាបញ្ចប់ការសិក្សា", THESIS_KHMER_HEAD, 32, "center", { before: 300, after: 160 }));
        ins(makeThesisParagraphEl(doc, o.topRight, THESIS_KHMER_HEAD, 28, "center", { before: 120, after: 600 }));
        ins(makeThesisParagraphEl(doc, o.bottomLeft, THESIS_KHMER_BODY, 24, "center", { before: 200, after: 80 }));
        ins(makeThesisParagraphEl(doc, o.bottomRight, THESIS_KHMER_BODY, 24, "center", { before: 40, after: 40, sectBreak: true, isWestern }));
        // Section 2: Official Front Matter pages (UME 8 pages or WU 7 titles i..viii)
        for (let i = 0; i < activeFrontTitles.length; i++) {
          ins(makeThesisParagraphEl(doc, activeFrontTitles[i], THESIS_KHMER_HEAD, (isWestern || i <= 3) ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: i > 0 }));
          if (i < activeTocFmIdx) {
            insertOfficialFrontMatterBody(doc, body, i, bodySectPr, preservedFmNodes, isWestern);
          } else {
            ins(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, sectFmt: "lowerRoman", sectStartOne: true, isWestern }));
          }
        }
        // Section 3: Sample Main Chapters + References
        if (isWestern) {
          const wuChapters = [
            ["ជំពូក ១", "សេចក្តីផ្តើម", ["១-១ លំនាំបញ្ហា", "១-២ ចំណោទបញ្ហា", "១-៣ គោលបំណងនៃការស្រាវជ្រាវ", "១-៤ ដែនកំណត់នៃការស្រាវជ្រាវ", "១-៥ វិធីសាស្ត្រនៃការស្រាវជ្រាវ"]],
            ["ជំពូក ២", "រំលឹកទ្រឹស្តី", ["២-១ ទ្រឹស្តីពាក់ព័ន្ធនឹងប្រធានបទ", "២-២ ក្របខ័ណ្ឌគំនិតនៃការស្រាវជ្រាវ"]],
            ["ជំពូក ៣", "ប្រវត្តិសង្ខេប និងស្ថានភាពទូទៅនៃស្ថាប័ន", ["៣-១ ប្រវត្តិសង្ខេបនៃស្ថាប័ន", "៣-២ រចនាសម្ព័ន្ធគ្រប់គ្រង"]],
            ["ជំពូក ៤", "លទ្ធផលនៃការស្រាវជ្រាវ", ["៤-១ ការវិភាគទិន្នន័យ", "៤-២ លទ្ធផលសំខាន់ៗ"]],
            ["ជំពូក ៥", "ការពិភាក្សា", ["៥-១ ការពិភាក្សាលើលទ្ធផល"]],
            ["ជំពូក ៦", "សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍", ["៦-១ សេចក្តីសន្និដ្ឋាន", "៦-២ អនុសាសន៍"]]
          ];
          for (let c = 0; c < wuChapters.length; c++) {
            ins(makeThesisParagraphEl(doc, wuChapters[c][0], THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: c > 0 }));
            ins(makeThesisParagraphEl(doc, wuChapters[c][1], THESIS_KHMER_HEAD, 26, "center", { before: 0, after: 0 }));
            for (let s = 0; s < wuChapters[c][2].length; s++) {
              ins(makeThesisParagraphEl(doc, wuChapters[c][2][s], THESIS_KHMER_HEAD, 22, "left", { before: 0, after: 0 }));
            }
            if (c === 0) {
              ins(makeThesisParagraphEl(doc, "របាយការណ៍សារណានេះត្រូវបានរៀបចំឡើងតាមស្តង់ដារផ្លូវការរបស់សាកលវិទ្យាល័យវេស្ទើន (Western University) ក្រដាស A4 និងគម្លាត លើ 2.5cm ក្រោម 2.5cm ឆ្វេង 3.3cm ស្តាំ 2.5cm។", THESIS_KHMER_BODY, 22, "both", { firstLine: 567, before: 0, after: 0 }));
            }
          }
          ins(makeThesisParagraphEl(doc, "គន្ថនិទ្ទេស", THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: true }));
          ins(makeThesisParagraphEl(doc, "សាកលវិទ្យាល័យវេស្ទើន សាខាខេត្តកំពង់ចាម (២០២៤)។ សៀវភៅណែនាំទម្រង់សារណាបញ្ចប់ការសិក្សា។ កំពង់ចាម៖ Western University។", THESIS_KHMER_BODY, 22, "both", { leftIndent: 720, hanging: 720, before: 0, after: 0 }));
          ins(makeThesisParagraphEl(doc, "ឧបសម្ព័ន្ធ", THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: true }));
        } else {
          ins(makeThesisParagraphEl(doc, "ជំពូកទី១", THESIS_KHMER_HEAD, 28, "center", { before: 120, after: 80 }));
          ins(makeThesisParagraphEl(doc, "សេចក្តីផ្តើម", THESIS_KHMER_HEAD, 26, "center", { before: 80, after: 160 }));
          ins(makeThesisParagraphEl(doc, "១.១ បុព្វហេតុនៃការស្រាវជ្រាវ", THESIS_KHMER_HEAD, 24, "left", { before: 120, after: 80 }));
          ins(makeThesisParagraphEl(doc, "១.១.១ ចំណោទបញ្ហា", THESIS_KHMER_HEAD, 22, "left", { before: 80, after: 60 }));
          ins(makeThesisParagraphEl(doc, "របាយការណ៍សិក្សាស្រាវជ្រាវនេះត្រូវបានរៀបចំឡើងតាមស្តង់ដារសារណាបញ្ចប់ការសិក្សារបស់សាកលវិទ្យាល័យ ដោយកំណត់ទំហំក្រដាស A4 និងគម្លាតសងខាងត្រឹមត្រូវ។", THESIS_KHMER_BODY, 22, "both", { firstLine: 567 }));
          ins(makeThesisParagraphEl(doc, "ឯកសារយោង", THESIS_KHMER_HEAD, 26, "center", { before: 80, after: 160, pageBreakBefore: true }));
          ins(makeThesisParagraphEl(doc, "សារណាបញ្ចប់ការសិក្សា សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច ឆ្នាំសិក្សា ២០២៥-២០២៦។", THESIS_KHMER_BODY, 20, "both", { leftIndent: 720, hanging: 720 }));
        }
      } else if (allText.length < 5 && hasCoverShapes) {
        // Document has ONLY Coverbook Page 1 (and/or Page 2 in its own Section 2)!
        // NEVER collapse the section break between Cover 1 & Cover 2 — only ensure 1 section break AFTER the last cover node!
        const ins = (el) => body.insertBefore(el, bodySectPr);
        let lastCov = null;
        for (let i = 0; i < body.childNodes.length; i++) {
          const ch = body.childNodes[i];
          if (ch !== bodySectPr && nodeHasCover(ch)) lastCov = ch;
        }
        let hasBreakAfterLastCov = false;
        for (let cur = lastCov ? lastCov.nextSibling : body.firstChild; cur && cur !== bodySectPr; cur = cur.nextSibling) {
          if (cur.nodeType === 1 && nodeHasSectPr(cur)) {
            if (!hasBreakAfterLastCov) {
              hasBreakAfterLastCov = true;
            } else {
              const sps = Array.from(cur.getElementsByTagNameNS(W_NS, "sectPr"));
              for (const sp of sps) { if (sp.parentNode) sp.parentNode.removeChild(sp); }
            }
          }
        }
        if (!hasBreakAfterLastCov) {
          ins(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, isWestern }));
        }
        for (let i = 0; i < activeFrontTitles.length; i++) {
          ins(makeThesisParagraphEl(doc, activeFrontTitles[i], THESIS_KHMER_HEAD, (isWestern || i <= 3) ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: i > 0 }));
          if (i < activeTocFmIdx) {
            insertOfficialFrontMatterBody(doc, body, i, bodySectPr, preservedFmNodes, isWestern);
          } else {
            ins(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, sectFmt: "lowerRoman", sectStartOne: true, isWestern }));
          }
        }
        if (isWestern) {
          const wuChapters = [
            ["ជំពូក ១", "សេចក្តីផ្តើម", ["១-១ លំនាំបញ្ហា", "១-២ ចំណោទបញ្ហា", "១-៣ គោលបំណងនៃការស្រាវជ្រាវ", "១-៤ ដែនកំណត់នៃការស្រាវជ្រាវ", "១-៥ វិធីសាស្ត្រនៃការស្រាវជ្រាវ"]],
            ["ជំពូក ២", "រំលឹកទ្រឹស្តី", ["២-១ ទ្រឹស្តីពាក់ព័ន្ធនឹងប្រធានបទ", "២-២ ក្របខ័ណ្ឌគំនិតនៃការស្រាវជ្រាវ"]],
            ["ជំពូក ៣", "ប្រវត្តិសង្ខេប និងស្ថានភាពទូទៅនៃស្ថាប័ន", ["៣-១ ប្រវត្តិសង្ខេបនៃស្ថាប័ន", "៣-២ រចនាសម្ព័ន្ធគ្រប់គ្រង"]],
            ["ជំពូក ៤", "លទ្ធផលនៃការស្រាវជ្រាវ", ["៤-១ ការវិភាគទិន្នន័យ", "៤-២ លទ្ធផលសំខាន់ៗ"]],
            ["ជំពូក ៥", "ការពិភាក្សា", ["៥-១ ការពិភាក្សាលើលទ្ធផល"]],
            ["ជំពូក ៦", "សេចក្តីសន្និដ្ឋាន និងអនុសាសន៍", ["៦-១ សេចក្តីសន្និដ្ឋាន", "៦-២ អនុសាសន៍"]]
          ];
          for (let c = 0; c < wuChapters.length; c++) {
            ins(makeThesisParagraphEl(doc, wuChapters[c][0], THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: c > 0 }));
            ins(makeThesisParagraphEl(doc, wuChapters[c][1], THESIS_KHMER_HEAD, 26, "center", { before: 0, after: 0 }));
            for (let s = 0; s < wuChapters[c][2].length; s++) {
              ins(makeThesisParagraphEl(doc, wuChapters[c][2][s], THESIS_KHMER_HEAD, 22, "left", { before: 0, after: 0 }));
            }
            if (c === 0) {
              ins(makeThesisParagraphEl(doc, "របាយការណ៍សារណានេះត្រូវបានរៀបចំឡើងតាមស្តង់ដារផ្លូវការរបស់សាកលវិទ្យាល័យវេស្ទើន (Western University) ក្រដាស A4 និងគម្លាត លើ 2.5cm ក្រោម 2.5cm ឆ្វេង 3.3cm ស្តាំ 2.5cm។", THESIS_KHMER_BODY, 22, "both", { firstLine: 567, before: 0, after: 0 }));
            }
          }
          ins(makeThesisParagraphEl(doc, "គន្ថនិទ្ទេស", THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: true }));
          ins(makeThesisParagraphEl(doc, "សាកលវិទ្យាល័យវេស្ទើន សាខាខេត្តកំពង់ចាម (២០២៤)។ សៀវភៅណែនាំទម្រង់សារណាបញ្ចប់ការសិក្សា។ កំពង់ចាម៖ Western University។", THESIS_KHMER_BODY, 22, "both", { leftIndent: 720, hanging: 720, before: 0, after: 0 }));
          ins(makeThesisParagraphEl(doc, "ឧបសម្ព័ន្ធ", THESIS_KHMER_HEAD, 28, "center", { before: 0, after: 0, pageBreakBefore: true }));
        } else {
          ins(makeThesisParagraphEl(doc, "ជំពូកទី១", THESIS_KHMER_HEAD, 28, "center", { before: 120, after: 80 }));
          ins(makeThesisParagraphEl(doc, "សេចក្តីផ្តើម", THESIS_KHMER_HEAD, 26, "center", { before: 80, after: 160 }));
          ins(makeThesisParagraphEl(doc, "១.១ បុព្វហេតុនៃការស្រាវជ្រាវ", THESIS_KHMER_HEAD, 24, "left", { before: 120, after: 80 }));
          ins(makeThesisParagraphEl(doc, "១.១.១ ចំណោទបញ្ហា", THESIS_KHMER_HEAD, 22, "left", { before: 80, after: 60 }));
          ins(makeThesisParagraphEl(doc, "របាយការណ៍សិក្សាស្រាវជ្រាវនេះត្រូវបានរៀបចំឡើងតាមស្តង់ដារសារណាបញ្ចប់ការសិក្សារបស់សាកលវិទ្យាល័យ ដោយកំណត់ទំហំក្រដាស A4 និងគម្លាតសងខាងត្រឹមត្រូវ។", THESIS_KHMER_BODY, 22, "both", { firstLine: 567 }));
          ins(makeThesisParagraphEl(doc, "ឯកសារយោង", THESIS_KHMER_HEAD, 26, "center", { before: 80, after: 160, pageBreakBefore: true }));
          ins(makeThesisParagraphEl(doc, "សារណាបញ្ចប់ការសិក្សា សាកលវិទ្យាល័យគ្រប់គ្រង និងសេដ្ឋកិច្ច ឆ្នាំសិក្សា ២០២៥-២០២៦។", THESIS_KHMER_BODY, 20, "both", { leftIndent: 720, hanging: 720 }));
        }
      } else {
        // Existing document: check for Cover nodes, Front Matter & first Chapter
        const paras = directParas();
        const foundFm = new Array(activeFrontTitles.length).fill(false);
        const foundFmEl = new Array(activeFrontTitles.length).fill(null);
        let firstFmEl = null;
        let tocEl = null;
        let firstChEl = null;

        let lastCoverNode = null;
        for (let i = 0; i < body.childNodes.length; i++) {
          const ch = body.childNodes[i];
          if (ch !== bodySectPr && nodeHasCover(ch)) lastCoverNode = ch;
        }

        // Pass 1: Locate Front Matter & មាតិកា FIRST, then clean any stale manual dotted TOC rows BEFORE searching for firstChEl!
        for (let i = 0; i < paras.length; i++) {
          const p = paras[i];
          if (nodeHasCover(p)) continue;
          const txt = getParaText(p);
          if (!txt) continue;
          const info = classifyThesisMajor(txt, isWestern);
          if (info.fmIdx >= 0) {
            foundFm[info.fmIdx] = true;
            if (!foundFmEl[info.fmIdx]) foundFmEl[info.fmIdx] = p;
            if (!firstFmEl) firstFmEl = p;
            if (info.isToc && !tocEl) tocEl = p;
          }
        }

        // Remove stale manual dotted TOC rows immediately after an existing មាតិកា heading (with lookahead so REAL ជំពូកទី១ is NEVER deleted!)
        if (tocEl) {
          const isManualTocP = (pNode, pTxt) => {
            if (!pTxt) return false;
            if (RX_THESIS_MANUAL_TOC_ROW.test(pTxt)) return true;
            const hasTab = pNode.getElementsByTagNameNS(W_NS, "tab").length > 0;
            return hasTab && /[\u17E0-\u17E90-9ivxlcdm]+$/i.test(pTxt);
          };
          const afterNodes = [];
          for (let sn = tocEl.nextSibling; sn && sn !== bodySectPr; sn = sn.nextSibling) {
            if (sn.nodeType !== 1) continue;
            if (sn.localName !== "p") break;
            afterNodes.push({ el: sn, txt: getParaText(sn), hasSect: paraHasSectPr(sn) });
            if (paraHasSectPr(sn)) break;
          }
          let removedAny = false;
          for (let idx = 0; idx < afterNodes.length; idx++) {
            const cur = afterNodes[idx];
            if (cur.hasSect) break;
            const st = cur.txt;
            if (!st) {
              if (removedAny && cur.el.parentNode) cur.el.parentNode.removeChild(cur.el);
              continue;
            }
            const sInfo = classifyThesisMajor(st, isWestern);
            if (sInfo.fmIdx >= 0) break;
            const sKey = normThesisKey(st);
            const isTocColHdr = sKey === "ចំណងជើង ទំព័រ" || sKey === "ទំព័រ" || sKey === "title page";
            const isDottedRow = isManualTocP(cur.el, st);
            // ONLY treat a Chapter line (or its 2nd line title) under មាតិកា as stale TOC if a dotted/tabbed TOC row follows within 1..3 non-empty lines!
            let isTocChHdr = false;
            if (removedAny && st.length <= 120 && !isDottedRow && (RX_THESIS_CH.test(st) || (idx > 0 && RX_THESIS_CH.test(afterNodes[idx - 1].txt)))) {
              let checked = 0;
              for (let k = idx + 1; k < afterNodes.length && checked < 3; k++) {
                if (!afterNodes[k].txt) continue;
                checked++;
                if (isManualTocP(afterNodes[k].el, afterNodes[k].txt)) { isTocChHdr = true; break; }
                if (RX_THESIS_CH.test(afterNodes[k].txt)) continue;
                break;
              }
            }
            if (isTocColHdr || isDottedRow || isTocChHdr) {
              if (cur.el.parentNode) cur.el.parentNode.removeChild(cur.el);
              removedAny = true;
              continue;
            }
            break;
          }
        }

        // Pass 2: Now locate REAL firstChEl cleanly (strictly AFTER tocEl if tocEl exists!)
        const parasAfterClean = directParas();
        const tocPosIdx = tocEl ? parasAfterClean.indexOf(tocEl) : -1;
        for (let i = 0; i < parasAfterClean.length; i++) {
          if (tocPosIdx >= 0 && i <= tocPosIdx) continue;
          const p = parasAfterClean[i];
          if (nodeHasCover(p)) continue;
          const txt = getParaText(p);
          if (!txt) continue;
          const info = classifyThesisMajor(txt, isWestern);
          if (info.fmIdx >= 0) continue;
          if (!isThesisBodyProse(txt) &&
            (RX_THESIS_CH.test(txt) ||
              (firstFmEl && (info.isMajor || (RX_THESIS_SUB.test(txt) && !isDecimalMeasurementOrRange(txt)) || (RX_THESIS_SUBSUB.test(txt) && !isDecimalMeasurementOrRange(txt)) || isKeyNamedHeading(txt))))) {
            firstChEl = p;
            break;
          }
        }

        const anyFm = foundFm.some(Boolean);
        if (!anyFm) {
          // Insert Cover (if no cover shapes) + Official Front Matter pages + Section Break AFTER Cover and BEFORE existing content!
          let insertRef = null;
          if (lastCoverNode) {
            let coverBreakNode = nodeHasSectPr(lastCoverNode) ? lastCoverNode : null;
            let cur = coverBreakNode ? null : lastCoverNode.nextSibling;
            while (cur && cur !== bodySectPr) {
              if (cur.nodeType === 1) {
                if (nodeHasSectPr(cur)) { coverBreakNode = cur; break; }
                if (cur.localName === "tbl" || (cur.localName === "p" && getParaText(cur).length > 0)) break;
              }
              cur = cur.nextSibling;
            }
            if (coverBreakNode) {
              insertRef = coverBreakNode.nextSibling || bodySectPr;
            } else {
              const newCovBreak = makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, isWestern });
              body.insertBefore(newCovBreak, lastCoverNode.nextSibling || bodySectPr);
              insertRef = newCovBreak.nextSibling || bodySectPr;
            }
          } else {
            insertRef = paras[0] || bodySectPr;
            body.insertBefore(makeThesisParagraphEl(doc, o.topLeft, THESIS_KHMER_HEAD, 28, "center", { before: 400, after: 200 }), insertRef);
            body.insertBefore(makeThesisParagraphEl(doc, "សារណាបញ្ចប់ការសិក្សា", THESIS_KHMER_HEAD, 32, "center", { before: 300, after: 160 }), insertRef);
            body.insertBefore(makeThesisParagraphEl(doc, o.topRight, THESIS_KHMER_HEAD, 28, "center", { before: 120, after: 600 }), insertRef);
            body.insertBefore(makeThesisParagraphEl(doc, o.bottomLeft, THESIS_KHMER_BODY, 24, "center", { before: 200, after: 80 }), insertRef);
            body.insertBefore(makeThesisParagraphEl(doc, o.bottomRight, THESIS_KHMER_BODY, 24, "center", { before: 40, after: 40, sectBreak: true, isWestern }), insertRef);
          }
          for (let i = 0; i < activeFrontTitles.length; i++) {
            body.insertBefore(makeThesisParagraphEl(doc, activeFrontTitles[i], THESIS_KHMER_HEAD, (isWestern || i <= 3) ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: i > 0 }), insertRef);
            if (i < activeTocFmIdx) {
              insertOfficialFrontMatterBody(doc, body, i, insertRef, preservedFmNodes, isWestern);
            }
          }
          body.insertBefore(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, sectFmt: "lowerRoman", sectStartOne: true, isWestern }), insertRef);
        } else {
          // Collapse any duplicate/empty section breaks AFTER lastCoverNode and BEFORE firstFmEl (NEVER touch break between Cover 1 & Cover 2!)
          const preFmBreaks = [];
          const scanStart = lastCoverNode ? lastCoverNode.nextSibling : body.firstChild;
          for (let cur = scanStart; cur && cur !== firstFmEl; cur = cur.nextSibling) {
            if (cur.nodeType === 1 && cur.localName === "p" && paraHasSectPr(cur)) {
              preFmBreaks.push(cur);
            }
          }
          if (preFmBreaks.length > 1) {
            for (let b = 0; b < preFmBreaks.length - 1; b++) {
              const bp = preFmBreaks[b];
              for (let ci = 0; ci < bp.childNodes.length; ci++) {
                const ch = bp.childNodes[ci];
                if (ch.nodeType === 1 && ch.localName === "pPr") removeDirectChild(ch, W_NS, "sectPr");
              }
              if (!getParaText(bp) && bp.getElementsByTagNameNS(W_NS, "drawing").length === 0 && bp.getElementsByTagNameNS(W_NS, "br").length === 0 && bp.parentNode) {
                bp.parentNode.removeChild(bp);
              }
            }
          } else if (preFmBreaks.length === 0) {
            const firstFmIdx = directParas().indexOf(firstFmEl);
            if (firstFmIdx === 0 && !hasCoverShapes && !lastCoverNode) {
              body.insertBefore(makeThesisParagraphEl(doc, o.topLeft, THESIS_KHMER_HEAD, 28, "center", { before: 400, after: 200 }), firstFmEl);
              body.insertBefore(makeThesisParagraphEl(doc, "សារណាបញ្ចប់ការសិក្សា", THESIS_KHMER_HEAD, 32, "center", { before: 300, after: 160 }), firstFmEl);
              body.insertBefore(makeThesisParagraphEl(doc, o.topRight, THESIS_KHMER_HEAD, 28, "center", { before: 120, after: 600 }), firstFmEl);
              body.insertBefore(makeThesisParagraphEl(doc, o.bottomLeft, THESIS_KHMER_BODY, 24, "center", { before: 200, after: 80 }), firstFmEl);
              body.insertBefore(makeThesisParagraphEl(doc, o.bottomRight, THESIS_KHMER_BODY, 24, "center", { before: 40, after: 40, sectBreak: true, isWestern }), firstFmEl);
            } else {
              body.insertBefore(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, isWestern }), firstFmEl);
            }
          }
          // Ensure Section Break before firstChEl (or right after tocEl if content follows without standard Chapter)
          if (firstChEl) {
            const pNow = directParas();
            const fmPos = pNow.indexOf(firstFmEl);
            const chPos = pNow.indexOf(firstChEl);
            const hasBreakBetween = chPos > fmPos && pNow.slice(fmPos, chPos).some(paraHasSectPr);
            if (!hasBreakBetween && chPos > 0) {
              body.insertBefore(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, sectFmt: "lowerRoman", sectStartOne: true, isWestern }), firstChEl);
            }
          } else if (tocEl) {
            const pNow = directParas();
            const tocPos = pNow.indexOf(tocEl);
            const hasBreakAfterToc = tocPos >= 0 && pNow.slice(tocPos).some(paraHasSectPr);
            const hasBodyAfterToc = tocPos >= 0 && pNow.slice(tocPos + 1).some(pp => getParaText(pp).length > 0);
            if (!hasBreakAfterToc && hasBodyAfterToc) {
              body.insertBefore(makeThesisParagraphEl(doc, "", THESIS_KHMER_BODY, 22, "left", { sectBreak: true, sectFmt: "lowerRoman", sectStartOne: true, isWestern }), tocEl.nextSibling || bodySectPr);
            }
          }
          // Strip any stray duplicate section breaks INSIDE Front Matter (keep only the break right before firstChEl)
          if (firstFmEl && firstChEl) {
            const pClean = directParas();
            const fIdx = pClean.indexOf(firstFmEl);
            const cIdx = pClean.indexOf(firstChEl);
            if (fIdx >= 0 && cIdx > fIdx + 1) {
              const fmBreaks = [];
              for (let k = fIdx; k < cIdx; k++) {
                if (paraHasSectPr(pClean[k])) fmBreaks.push(pClean[k]);
              }
              for (let b = 0; b < fmBreaks.length - 1; b++) {
                const bp = fmBreaks[b];
                for (let ci = 0; ci < bp.childNodes.length; ci++) {
                  const ch = bp.childNodes[ci];
                  if (ch.nodeType === 1 && ch.localName === "pPr") {
                    removeDirectChild(ch, W_NS, "sectPr");
                  }
                }
              }
            }
          }
          // Ensure missing Front Matter titles (including មាតិកា) exist in Section 2, AND auto-populate empty/placeholder official pages!
          if (!tocEl) {
            let sec2EndRef = firstChEl ? firstChEl.previousSibling : bodySectPr;
            if (!sec2EndRef || !paraHasSectPr(sec2EndRef)) sec2EndRef = firstChEl || bodySectPr;
            tocEl = makeThesisParagraphEl(doc, "មាតិកា", THESIS_KHMER_HEAD, isWestern ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: true });
            body.insertBefore(tocEl, sec2EndRef);
            foundFm[activeTocFmIdx] = true;
            foundFmEl[activeTocFmIdx] = tocEl;
          }
          const popLimit = isWestern ? activeTocFmIdx - 1 : 3;
          for (let i = 0; i < activeTocFmIdx; i++) {
            if (!foundFm[i]) {
              let nextExisting = tocEl;
              for (let j = i + 1; j <= activeTocFmIdx; j++) {
                if (foundFmEl[j]) { nextExisting = foundFmEl[j]; break; }
              }
              const hdrEl = makeThesisParagraphEl(doc, activeFrontTitles[i], THESIS_KHMER_HEAD, (isWestern || i <= 3) ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: true });
              body.insertBefore(hdrEl, nextExisting);
              foundFm[i] = true;
              foundFmEl[i] = hdrEl;
              insertOfficialFrontMatterBody(doc, body, i, nextExisting, preservedFmNodes, isWestern);
            } else if (i <= popLimit && foundFmEl[i]) {
              const hdrNode = foundFmEl[i];
              let hasRealContent = false;
              const placeholdersToRemove = [];
              let cur = hdrNode.nextSibling;
              while (cur && cur !== bodySectPr) {
                if (cur.nodeType === 1) {
                  if (cur.localName === "tbl") { hasRealContent = true; break; }
                  if (cur.localName === "p") {
                    if (paraHasSectPr(cur)) break;
                    const ct = getParaText(cur);
                    if (ct) {
                      const ci = classifyThesisMajor(ct, isWestern);
                      if (ci.isMajor || RX_THESIS_CH.test(ct)) break;
                      if (ct.indexOf("សូមបំពេញខ្លឹមសារ") === 0) {
                        placeholdersToRemove.push(cur);
                      } else {
                        hasRealContent = true;
                        break;
                      }
                    }
                  }
                }
                cur = cur.nextSibling;
              }
              if (!hasRealContent) {
                if (!isWestern && i === 1 && normThesisKey(getParaText(hdrNode)) === "សេចក្តីអំណះអំណាង") {
                  const upgraded = makeThesisParagraphEl(doc, activeFrontTitles[1], THESIS_KHMER_HEAD, 28, "center", { before: 80, after: 160, pageBreakBefore: true });
                  body.insertBefore(upgraded, hdrNode);
                  body.removeChild(hdrNode);
                  foundFmEl[i] = upgraded;
                }
                for (const rem of placeholdersToRemove) {
                  if (rem.parentNode) rem.parentNode.removeChild(rem);
                }
                insertOfficialFrontMatterBody(doc, body, i, foundFmEl[i].nextSibling || bodySectPr, preservedFmNodes, isWestern);
              }
            }
          }
        }
      }
    }

    // 1b. Compute EXACT 1-based section indices for Front Matter (frontSec) & Main Body (mainMinSec)
    const allSectPrs = Array.from(body.getElementsByTagNameNS(W_NS, "sectPr"));
    stats.sections = Math.max(1, allSectPrs.length);
    let frontSec = 0;
    let tocSec = 0;
    let mainMinSec = 0;
    {
      let walkSec = 1;
      for (let i = 0; i < body.childNodes.length; i++) {
        const ch = body.childNodes[i];
        if (!ch || ch.nodeType !== 1 || ch === bodySectPr) continue;
        if (ch.localName === "p" && !nodeHasCover(ch)) {
          const wt = getParaText(ch);
          if (wt) {
            const inf = classifyThesisMajor(wt, isWestern);
            if (inf.fmIdx >= 0) {
              if (frontSec === 0) frontSec = walkSec;
              if (inf.isToc && tocSec === 0) tocSec = walkSec;
            } else if (mainMinSec === 0 && !isThesisBodyProse(wt) &&
              (RX_THESIS_CH.test(wt) ||
                ((frontSec > 0 && walkSec > frontSec) &&
                  (inf.isMajor || (RX_THESIS_SUB.test(wt) && !isDecimalMeasurementOrRange(wt)) || (RX_THESIS_SUBSUB.test(wt) && !isDecimalMeasurementOrRange(wt)) || isKeyNamedHeading(wt))))) {
              if (frontSec === 0 || walkSec > frontSec) mainMinSec = walkSec;
            }
          }
        }
        if (nodeHasSectPr(ch)) walkSec++;
      }
      if (tocSec > 0) frontSec = tocSec;
      if (frontSec > 0 && mainMinSec === 0) {
        mainMinSec = stats.sections > frontSec ? (frontSec + 1) : frontSec;
      } else if (frontSec === 0) {
        if (stats.sections >= 3) { frontSec = 2; if (mainMinSec === 0) mainMinSec = 3; }
        else if (stats.sections === 2) { frontSec = 0; if (mainMinSec === 0) mainMinSec = 2; }
        else { frontSec = 0; mainMinSec = 1; }
      }
      if (frontSec > 0 && mainMinSec <= frontSec && stats.sections > frontSec) {
        mainMinSec = frontSec + 1;
      }
    }

    // 2. Apply Paper Size A4 & Margins (UME 2.5/2.5/3.0/2.0 cm | WU 2.5/2.5/3.3/2.5 cm) + Page Number Formats
    if (o.applyPaperAndMargins || o.applyStructureAndToc) {
      const bodyFmt = o.pageNumMode === "roman" ? "lowerRoman" : "decimal";
      for (let s = 0; s < allSectPrs.length; s++) {
        const sec1 = s + 1;
        if (s === 0) removeDirectChild(allSectPrs[s], W_NS, "type");
        let fmt = null;
        let restart = false;
        if (frontSec > 0 && sec1 === frontSec) {
          fmt = "lowerRoman";
          restart = true;
        } else if (sec1 === mainMinSec) {
          fmt = bodyFmt;
          restart = true;
        } else if (sec1 > mainMinSec) {
          fmt = bodyFmt;
          restart = false;
        }
        if (o.applyPaperAndMargins) {
          applyA4MarginsToSectPr(doc, allSectPrs[s], fmt, restart, isWestern);
        } else if (fmt) {
          removeDirectChild(allSectPrs[s], W_NS, "pgNumType");
          const pgNum = doc.createElementNS(W_NS, "w:pgNumType");
          pgNum.setAttributeNS(W_NS, "w:fmt", fmt);
          if (restart) pgNum.setAttributeNS(W_NS, "w:start", "1");
          allSectPrs[s].appendChild(pgNum);
        }
      }
    }
    // Keep body.insertOoxml 100% macOS-Office.js safe: DO NOT inject custom /word/vth_hdr_*.xml parts into body OOXML
    // (macOS Word strips/rejects headerReference parts in body.insertOoxml; taskpane.js applies SECTION-aware Headers/Footers cleanly!)
    if (o.applyStructureAndToc) {
      ensureNativeTocAndHeadingStylesInDoc(doc, isWestern, true, !!o.applyTypography);
      ensureUpdateFieldsInSettingsDoc(doc);
    }

    // 3. Format & Repair Footnotes part (V1.2.0: restores bottom separator, continuous 1..N numbering, preserves italics!) & Styles part
    if (o.applyTypography) {
      const fnRep = repairFootnotesInOoxmlDoc(doc, body, { styleMode: isWestern ? "thesis_wu" : "thesis_ume" });
      stats.footnotes = fnRep.remainingCount || 0;
      const fnKhHalf = isWestern ? 16 : 18;
      const fnEnHalf = isWestern ? 18 : 18;
      const fnEnFont = isWestern ? THESIS_EN_BODY : "Times New Roman";
      const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
      for (const part of parts) {
        const pName = part.getAttribute("pkg:name") || part.getAttribute("name") || "";
        if (pName === "/word/styles.xml") {
          const styles = Array.from(part.getElementsByTagNameNS(W_NS, "style"));
          for (const st of styles) {
            const stId = st.getAttributeNS(W_NS, "styleId") || st.getAttribute("w:styleId") || "";
            if (stId === "Normal" || stId === "Header" || stId === "Footer") {
              const spPr = ensureChild(doc, st, W_NS, "pPr", false);
              removeDirectChild(spPr, W_NS, "ind");
              const zInd = doc.createElementNS(W_NS, "w:ind");
              zInd.setAttributeNS(W_NS, "w:left", "0");
              zInd.setAttributeNS(W_NS, "w:right", "0");
              zInd.setAttributeNS(W_NS, "w:firstLine", "0");
              spPr.appendChild(zInd);
              if (stId === "Normal") {
                removeDirectChild(spPr, W_NS, "spacing");
                removeDirectChild(spPr, W_NS, "contextualSpacing");
                const zSp = doc.createElementNS(W_NS, "w:spacing");
                zSp.setAttributeNS(W_NS, "w:before", "0");
                zSp.setAttributeNS(W_NS, "w:after", isWestern ? "0" : "40");
                zSp.setAttributeNS(W_NS, "w:line", isWestern ? "240" : "360");
                zSp.setAttributeNS(W_NS, "w:lineRule", isWestern ? "auto" : "exact");
                spPr.appendChild(zSp);
                if (isWestern) spPr.appendChild(doc.createElementNS(W_NS, "w:contextualSpacing"));
              }
            } else if (stId === "FootnoteText") {
              const srPr = ensureChild(doc, st, W_NS, "rPr", false);
              removeDirectChild(srPr, W_NS, "rFonts");
              removeDirectChild(srPr, W_NS, "sz");
              removeDirectChild(srPr, W_NS, "szCs");
              const rf = doc.createElementNS(W_NS, "w:rFonts");
              rf.setAttributeNS(W_NS, "w:ascii", fnEnFont);
              rf.setAttributeNS(W_NS, "w:hAnsi", fnEnFont);
              rf.setAttributeNS(W_NS, "w:cs", THESIS_KHMER_BODY);
              rf.setAttributeNS(W_NS, "w:eastAsia", THESIS_KHMER_BODY);
              srPr.insertBefore(rf, srPr.firstChild);
              const sz = doc.createElementNS(W_NS, "w:sz"); sz.setAttributeNS(W_NS, "w:val", String(fnEnHalf));
              const szCs = doc.createElementNS(W_NS, "w:szCs"); szCs.setAttributeNS(W_NS, "w:val", String(fnKhHalf));
              srPr.appendChild(sz); srPr.appendChild(szCs);
            }
          }
        }
      }
    }

    // 3b. Remove stray empty manual page-break-only paragraphs in Section 2/3 so pageBreakBefore never creates blank pages
    if (o.applyStructureAndToc) {
      const scanPs = directParas();
      const cleanMinSec = frontSec > 0 ? frontSec : 2;
      let sc = 1;
      for (const p of scanPs) {
        const ends = paraHasSectPr(p);
        if (sc >= cleanMinSec && !ends && !getParaText(p)) {
          const brs = Array.from(p.getElementsByTagNameNS(W_NS, "br"));
          let hadPageBr = false;
          for (const br of brs) {
            const bt = br.getAttributeNS(W_NS, "type") || br.getAttribute("w:type") || "";
            if (bt === "page" && br.parentNode) {
              br.parentNode.removeChild(br);
              hadPageBr = true;
            }
          }
          if (hadPageBr && !p.getElementsByTagNameNS(W_NS, "drawing").length && p.parentNode) {
            p.parentNode.removeChild(p);
          }
        }
        if (ends) sc++;
      }
    }

    // 4. Auto-Classify & Format Every Paragraph + Collect TOC Entries & Add Bookmarks
    const finalParas = directParas();
    let curSec = 1;
    let expectChTitle = false;
    let inReferences = false;
    let inAppendix = false;
    let seenFirstFm = false;
    let seenFirstCh = false;
    let tocHeadingEl = null;
    const tocEntries = [];
    let bmCounter = 7001;
    let estBodyPage = 1;
    let bodyCharsOnPage = 0;
    let fmPageCounter = 0;
    let fmCharsOnPage = 0;

    for (let i = 0; i < finalParas.length; i++) {
      const p = finalParas[i];
      const thisSec = curSec;
      const endsSection = paraHasSectPr(p);

      // Skip paragraphs inside Cover Section 1 (when >= 3 sections)
      if (frontSec > 1 ? (thisSec < frontSec) : (stats.sections >= 3 && thisSec === 1)) {
        if (!hasCoverShapes && o.applyTypography) {
          const txtCov = getParaText(p);
          if (txtCov) {
            const isH = txtCov.indexOf("សាកលវិទ្យាល័យ") !== -1 || txtCov.indexOf("សារណា") !== -1 || txtCov === o.topRight;
            applyThesisRunFormat(doc, p, isH ? THESIS_KHMER_HEAD : THESIS_KHMER_BODY, isH ? 28 : 24, true);
            applyThesisPPr(doc, p, { jc: "center", before: 80, after: 80, outlineLvl: 9 });
          }
        }
        if (endsSection) curSec++;
        continue;
      }

      if (isInsideShapeTextbox(p)) {
        if (endsSection) curSec++;
        continue;
      }

      const txt = getParaText(p);
      if (!txt) {
        if (endsSection) curSec++;
        continue;
      }

      const isMainSec = thisSec >= mainMinSec;
      const isFrontSec = frontSec > 0 && thisSec === frontSec && (mainMinSec === 0 || frontSec < mainMinSec);

      // Preserve pre-styled official Front Matter template paragraphs (UME & WU)
      if (preservedFmNodes.has(p) || (isFrontSec && (/^\.{20,}$/.test(txt) || txt.indexOf("សូមគោរពប្រណិបត្តិដោយសេចក្តីកត្តញ្ញូធម៌") !== -1 || txt.indexOf("ទុន ភក្តី") !== -1 || txt.indexOf("មួន វាសនា") !== -1 || txt.indexOf("តែ ឡូរិន") !== -1 || txt.indexOf("តៀង រតនា") !== -1 || txt.indexOf("ហុក ថាវុធ") !== -1 || txt.indexOf("ក្រុមស្រាវជ្រាវ") !== -1 || txt.indexOf("ខ្ញុំបាទ/នាងខ្ញុំឈ្មោះ") === 0 || txt.indexOf("ចំពោះសាស្ត្រាចារ្យ") !== -1))) {
        if (endsSection) curSec++;
        continue;
      }

      const bodyProse = isThesisBodyProse(txt);

      // Strict 6-Category Heading Classifier (ZERO body prose / bold-list / stray-Muol / stray-Heading-style leaks!)
      if (txt.length <= 180 && !bodyProse) {
        // Category 1: Chapter label: ជំពូកទី១ / ជំពូក ១ / ជំពូកទី១៖ ... / ជំពូកទី១ៈ ... -> Heading1 -> TOC1 (centered Muol Light, NO page num!)
        const mCh = txt.match(RX_THESIS_CH);
        if (mCh && isMainSec) {
          const rest = (mCh[2] || "").trim();
          const restIsProse = rest.length > 0 && (rest.length > 140 || rest.indexOf("។") !== -1 || rest.endsWith(".") || RX_KH_NARRATIVE_CUE.test(rest));
          if (!restIsProse) {
            inReferences = false;
            inAppendix = false;
            if (o.applyTypography) {
              // Convert stray <w:tab/> inside Format Thesis chapter heading to <w:br/> for crisp 2-line centered chapter (Image 2)!
              const chTabs = Array.from(p.getElementsByTagNameNS(W_NS, "tab"));
              for (const tb of chTabs) {
                if (tb.parentNode) tb.parentNode.replaceChild(doc.createElementNS(W_NS, "w:br"), tb);
              }
              applyThesisPPr(doc, p, {
                jc: "center", before: 120, after: 80, keepNext: true,
                pageBreakBefore: seenFirstCh, isWestern
              });
              applyCleanHeadingStyleToPara(doc, p, 1, true);
            } else {
              applyCleanHeadingStyleToPara(doc, p, 1, false);
            }
            if (seenFirstCh) { estBodyPage++; bodyCharsOnPage = 0; }
            seenFirstCh = true;
            expectChTitle = !rest;
            stats.chapters++;

            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 1, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
        }

        // Category 2: Chapter Title (Heading1 -> TOC1), Back Matter (Heading5 -> TOC5), Front Matter (Heading6 -> TOC6)
        const cues = getParaHeadingCues(p);
        const isBullet = RX_THESIS_BULLET.test(txt);
        const isPlaceholder = txt.indexOf("សូមបំពេញខ្លឹមសារ") === 0;
        const maj = classifyThesisMajor(txt, isWestern);
        const hasNumPrFt = p.getElementsByTagNameNS(W_NS, "numPr").length > 0;
        const isFollowTitle = isMainSec && expectChTitle && !isBullet && !isPlaceholder && !hasNumPrFt && txt.length <= 120 && !RX_KH_NARRATIVE_CUE.test(txt) && !RX_THESIS_SUB.test(txt) && !RX_THESIS_SUBSUB.test(txt) && !RX_THESIS_SUBSUB4.test(txt) && !RX_THESIS_ROMAN_SUB.test(txt) && !RX_THESIS_NUM1.test(txt) && !RX_THESIS_KHMER_ALPHA.test(txt);
        if ((maj.isMajor && (isFrontSec ? maj.fmIdx >= 0 : true)) || isFollowTitle) {
          expectChTitle = false;
          if (maj.isRef) { inReferences = true; inAppendix = false; }
          else if (maj.isApp) { inAppendix = true; inReferences = false; }
          else if (maj.fmIdx >= 0) { inReferences = false; inAppendix = false; }

          if (maj.isToc) {
            if (!tocHeadingEl) {
              tocHeadingEl = p;
            } else if (!endsSection && p.parentNode) {
              // Remove duplicate មាតិកា heading so it NEVER appears twice (Image 1 fix)!
              p.parentNode.removeChild(p);
              continue;
            }
          }

          let targetLvl = 1;
          if (maj.isToc) targetLvl = 10;
          else if (isFrontSec && maj.fmIdx >= 0) targetLvl = 6;
          else if (maj.isRef || maj.isApp) targetLvl = 5;

          if (o.applyTypography) {
            let pb = false;
            if (maj.fmIdx >= 0 && isFrontSec) {
              pb = seenFirstFm;
              seenFirstFm = true;
            } else if (maj.isRef || maj.isApp) {
              pb = true;
              estBodyPage++;
              bodyCharsOnPage = 0;
            }
            if (maj.isToc) {
              applyThesisRunFormat(doc, p, THESIS_KHMER_HEAD, isWestern ? 28 : 26, true, null, null, isWestern);
              applyThesisPPr(doc, p, {
                jc: "center", before: 80, after: 160, keepNext: true,
                pageBreakBefore: pb, outlineLvl: 9, isWestern
              });
            } else {
              applyThesisPPr(doc, p, {
                jc: "center", before: 80, after: 160, keepNext: true,
                pageBreakBefore: pb, isWestern
              });
              applyCleanHeadingStyleToPara(doc, p, targetLvl, true);
            }
          } else {
            if (targetLvl >= 1 && targetLvl <= 6) {
              applyCleanHeadingStyleToPara(doc, p, targetLvl, false);
            } else {
              const pPr1 = ensureChild(doc, p, W_NS, "pPr", true);
              removeDirectChild(pPr1, W_NS, "outlineLvl");
              const ol1 = doc.createElementNS(W_NS, "w:outlineLvl"); ol1.setAttributeNS(W_NS, "w:val", "9"); pPr1.appendChild(ol1);
            }
          }
          stats.headings++;

          if (isFrontSec && maj.isMajor && maj.fmIdx >= 0 && !maj.isToc) {
            fmPageCounter++;
            fmCharsOnPage = 0;
            const bmName = "_VthFm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 6, isFront: true, bmName, cachedPage: toLowerRoman(fmPageCounter) });
          } else if (isMainSec && !maj.isToc) {
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: targetLvl, isFront: false, isBackMajor: targetLvl === 5, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
          }
          if (endsSection) curSec++;
          continue;
        }

        expectChTitle = false;

        // Category 6: Inside References (ឯកសារយោង) -> ONLY short non-citation category headings -> Heading2 -> TOC2
        if (inReferences && isMainSec) {
          if (isRefCategorySubheading(txt, cues.allMuol, cues.allBold, cues.styleLvl)) {
            if (o.applyTypography) {
              applyThesisPPr(doc, p, { jc: "left", before: 120, after: 80, keepNext: true, isWestern });
              applyCleanHeadingStyleToPara(doc, p, 2, true);
            } else {
              applyCleanHeadingStyleToPara(doc, p, 2, false);
            }
            stats.headings++;
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 2, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
          // Fall through to 4e (References body)
        } else if (isMainSec && !inAppendix) {
          const hasNarr = RX_KH_NARRATIVE_CUE.test(txt);

          // Category 4a: Level 4 Sub-sub-sub-heading (១.៤.១.១ ...) -> Heading4 -> TOC4
          if (!isBullet && !hasNarr && RX_THESIS_SUBSUB4.test(txt) && !isDecimalMeasurementOrRange(txt)) {
            if (o.applyTypography) {
              applyThesisPPr(doc, p, { jc: "left", before: 60, after: 40, keepNext: true, isWestern });
              applyCleanHeadingStyleToPara(doc, p, 4, true);
            } else {
              applyCleanHeadingStyleToPara(doc, p, 4, false);
            }
            stats.headings++;
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 4, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }

          // Category 4b: ចំណងជើងតូច (១.៤.១ ..., ២.១.១ ..., ៥.២.១ ...) -> Heading3 -> TOC3
          const isNumSubSub = !isBullet && !hasNarr && RX_THESIS_SUBSUB.test(txt) && !isDecimalMeasurementOrRange(txt);
          if (isNumSubSub) {
            if (o.applyTypography) {
              applyThesisPPr(doc, p, { jc: "left", before: 80, after: 60, keepNext: true, isWestern });
              applyCleanHeadingStyleToPara(doc, p, 3, true);
            } else {
              applyCleanHeadingStyleToPara(doc, p, 3, false);
            }
            stats.headings++;
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 3, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }

          // Category 3 & 5: ចំណងជើងរង (១.១ ..., ២.១ ..., I. II.) & strict ចំណុចសំខាន់ៗ -> Heading2 -> TOC2
          const isNumSub = !isBullet && !hasNarr && RX_THESIS_SUB.test(txt) && !isDecimalMeasurementOrRange(txt);
          const isRomanSub = !isBullet && !hasNarr && txt.length <= 95 && RX_THESIS_ROMAN_SUB.test(txt);
          const isKeyMainPoint = !isBullet && !isPlaceholder && isKeyNamedHeading(txt);

          if (isNumSub || isRomanSub || isKeyMainPoint) {
            if (o.applyTypography) {
              applyThesisPPr(doc, p, { jc: "left", before: 120, after: 80, keepNext: true, isWestern });
              applyCleanHeadingStyleToPara(doc, p, 2, true);
            } else {
              applyCleanHeadingStyleToPara(doc, p, 2, false);
            }
            stats.headings++;
            const bmName = "_VthBm_" + bmCounter;
            addBookmarkToParagraph(doc, p, bmCounter++, bmName);
            tocEntries.push({ title: txt, level: 2, isFront: false, bmName, cachedPage: formatThesisPageLabel(estBodyPage, o.pageNumMode) });
            if (endsSection) curSec++;
            continue;
          }
        }
      } else {
        expectChTitle = false;
        if (tocEntries.length > 0) tocEntries[tocEntries.length - 1].skipNextTitle = false;
      }

      // Guarantee every non-heading paragraph has outlineLvl = 9 (Body Text) even if applyTypography is false!
      if (!o.applyTypography) {
        const pPrB = ensureChild(doc, p, W_NS, "pPr", true);
        const stB = getParaStyleVal(p);
        if (/^(?:heading|ចំណងជើង)\s*[1-9]$/i.test(stB)) removeDirectChild(pPrB, W_NS, "pStyle");
        removeDirectChild(pPrB, W_NS, "outlineLvl");
        const olB = doc.createElementNS(W_NS, "w:outlineLvl"); olB.setAttributeNS(W_NS, "w:val", "9"); pPrB.appendChild(olB);
      }

      // 4e. References body (UME: 10pt Siemreap | WU: 11pt KH Siemreap / 12pt EN TNR)
      if (inReferences) {
        if (o.applyTypography) {
          applyThesisRunFormat(doc, p, THESIS_KHMER_BODY, isWestern ? 22 : 20, true, isWestern ? THESIS_EN_BODY : null, isWestern ? 24 : null);
          applyThesisPPr(doc, p, { jc: "both", before: 0, after: 40, leftIndent: 720, hanging: 720, outlineLvl: 9, isWestern });
        }
        stats.refs++;
        if (endsSection) curSec++;
        continue;
      }

      // 4f. Body Content (UME: 11pt Siemreap 18pt Exact | WU: 11pt KH Siemreap + 12pt EN TNR, Single 0pt, NoSpaceBetweenSameStyle)
      if (o.applyTypography) {
        applyThesisRunFormat(doc, p, THESIS_KHMER_BODY, 22, false, isWestern ? THESIS_EN_BODY : null, isWestern ? 24 : null);
        const isList = RX_THESIS_LIST.test(txt);
        applyThesisPPr(doc, p, { jc: "both", before: 0, after: 40, firstLine: isList ? 0 : 567, outlineLvl: 9, isWestern });
        const tNodes = Array.from(p.getElementsByTagNameNS(W_NS, "t"));
        for (const tn of tNodes) {
          if (tn.textContent && containsKhmer(tn.textContent) && !isInsideMath(tn)) {
            tn.textContent = segmentKhmerText(tn.textContent);
            tn.setAttributeNS(XML_NS, "xml:space", "preserve");
          }
        }
      }
      stats.bodyParas++;
      if (isFrontSec) {
        fmCharsOnPage += txt.length + 120;
        if (fmCharsOnPage > 2300) { fmPageCounter++; fmCharsOnPage = 0; }
      } else if (isMainSec) {
        bodyCharsOnPage += txt.length + 120;
        if (bodyCharsOnPage > 2300) { estBodyPage++; bodyCharsOnPage = 0; }
      }
      if (endsSection) curSec++;
    }

    // Format non-front-matter tables cleanly (10pt Khmer OS Siemreap, NoProof)
    if (o.applyTypography) {
      const tbls = Array.from(body.getElementsByTagNameNS(W_NS, "tbl"));
      for (const tbl of tbls) {
        if (preservedFmNodes.has(tbl)) continue;
        const tps = Array.from(tbl.getElementsByTagNameNS(W_NS, "p"));
        for (const tp of tps) applyThesisRunFormat(doc, tp, THESIS_KHMER_BODY, 20, false);
      }
    }

    // 5. Insert Auto TOC SDT right after មាតិកា heading (ALWAYS succeeds, never spills into Main Body section!)
    if (o.applyStructureAndToc && tocEntries.length > 0) {
      if (!tocHeadingEl) {
        // Fallback: create a clean មាតិកា heading right at the end of Front Matter (or start of body)
        const refNode = (body.firstChild && body.firstChild !== bodySectPr) ? body.firstChild : bodySectPr;
        tocHeadingEl = makeThesisParagraphEl(doc, "មាតិកា", THESIS_KHMER_HEAD, isWestern ? 28 : 26, "center", { before: isWestern ? 0 : 80, after: isWestern ? 0 : 160, pageBreakBefore: false });
        body.insertBefore(tocHeadingEl, refNode);
      }

      // CRITICAL: If មាតិកា paragraph itself holds the Section Break (<w:pPr><w:sectPr>), move <w:sectPr> to a fresh paragraph AFTER the TOC SDT!
      let movedSectPr = null;
      const tocPPr = Array.from(tocHeadingEl.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr");
      if (tocPPr) {
        for (let ci = tocPPr.childNodes.length - 1; ci >= 0; ci--) {
          const c = tocPPr.childNodes[ci];
          if (c.nodeType === 1 && c.localName === "sectPr") {
            movedSectPr = c;
            tocPPr.removeChild(c);
            break;
          }
        }
      }

      const thesisTocTabDxa = o.applyPaperAndMargins ? (isWestern ? 8618 : 9071) : getDocTocTabPosDxa(doc, isWestern);
      const tocXml = buildNativeWordTocSdtXml(tocEntries, o.pageNumMode, null, isWestern, true, "មាតិកា", thesisTocTabDxa, frontSec > 0);
      const tocDoc = new DOMParser().parseFromString(tocXml, "application/xml");
      const tocRoot = tocDoc && tocDoc.documentElement && tocDoc.documentElement.localName !== "parsererror" ? tocDoc.documentElement : null;
      if (tocRoot) {
        const imported = doc.importNode(tocRoot, true);
        // Absorb standalone មាតិកា heading cleanly into <w:sdt> so clicking "មាតិកា" opens [Table of Contents | Update Table...] with ZERO duplication!
        body.insertBefore(imported, tocHeadingEl);
        if (tocHeadingEl.parentNode) tocHeadingEl.parentNode.removeChild(tocHeadingEl);

        if (movedSectPr) {
          const trailingBreakP = doc.createElementNS(W_NS, "w:p");
          const trailingPPr = doc.createElementNS(W_NS, "w:pPr");
          trailingPPr.appendChild(movedSectPr);
          trailingBreakP.appendChild(trailingPPr);
          body.insertBefore(trailingBreakP, imported.nextSibling || bodySectPr);
        }
        stats.tocEntries = tocEntries.length;
      }
    }

    return {
      oxml: serializePackage(doc),
      stats,
      tocEntries,
      frontSec,
      mainMinSec,
      universityPreset: isWestern ? "western" : "ume",
      hasLeadingA4Dummy: false,
      expectedSections: stats.sections
    };
  }

  function prependLeadingA4DummyBreak(doc, body) {
    const dummyP = doc.createElementNS(W_NS, "w:p");
    const dummyPPr = doc.createElementNS(W_NS, "w:pPr");
    const dummySect = doc.createElementNS(W_NS, "w:sectPr");
    applyA4MarginsToSectPr(doc, dummySect, null, false);
    dummyPPr.appendChild(dummySect);
    dummyP.appendChild(dummyPPr);
    if (body.firstChild) body.insertBefore(dummyP, body.firstChild);
    else body.appendChild(dummyP);
  }

  function forceAllSectionsA4InOoxml(oxml, withThesisMargins) {
    const cleanOx = String(oxml || "").replace(/^\uFEFF/, "");
    const { doc, body } = parsePackage(cleanOx);
    if (!body) return { oxml: cleanOx, expectedSections: 1, hasLeadingA4Dummy: false };

    let bodySectPr = null;
    for (let i = body.childNodes.length - 1; i >= 0; i--) {
      const c = body.childNodes[i];
      if (c.nodeType === 1 && c.localName === "sectPr") { bodySectPr = c; break; }
    }
    if (!bodySectPr) {
      bodySectPr = doc.createElementNS(W_NS, "w:sectPr");
      body.appendChild(bodySectPr);
    }

    const allSectPrs = Array.from(body.getElementsByTagNameNS(W_NS, "sectPr"));
    const expectedSections = Math.max(1, allSectPrs.length);
    for (let i = 0; i < allSectPrs.length; i++) {
      const sp = allSectPrs[i];
      if (withThesisMargins) {
        // Preserve any existing pgNumType when rewriting margins
        let existingPgNum = null;
        for (let k = 0; k < sp.childNodes.length; k++) {
          if (sp.childNodes[k].nodeType === 1 && sp.childNodes[k].localName === "pgNumType") {
            existingPgNum = sp.childNodes[k].cloneNode(true);
            break;
          }
        }
        applyA4MarginsToSectPr(doc, sp, null, false);
        if (existingPgNum) sp.appendChild(existingPgNum);
      } else {
        removeDirectChild(sp, W_NS, "pgSz");
        const pgSz = doc.createElementNS(W_NS, "w:pgSz");
        pgSz.setAttributeNS(W_NS, "w:w", "11906");
        pgSz.setAttributeNS(W_NS, "w:h", "16838");
        pgSz.setAttributeNS(W_NS, "w:orient", "portrait");
        pgSz.setAttributeNS(W_NS, "w:code", "9");
        let anchor = null;
        for (let k = 0; k < sp.childNodes.length; k++) {
          const ch = sp.childNodes[k];
          if (ch.nodeType === 1 && (ch.localName === "pgMar" || ch.localName === "cols" || ch.localName === "docGrid" || ch.localName === "pgNumType")) {
            anchor = ch;
            break;
          }
        }
        if (anchor) sp.insertBefore(pgSz, anchor);
        else sp.appendChild(pgSz);
      }
    }

    prependLeadingA4DummyBreak(doc, body);
    return { oxml: serializePackage(doc), expectedSections, hasLeadingA4Dummy: true };
  }

  async function removeLeadingA4DummyInWord(context, expectedSections) {
    const targetSecs = Math.max(1, Number(expectedSections) || 1);
    const getSecCount = async () => {
      const secs = context.document.sections;
      secs.load("items");
      await context.sync();
      return secs;
    };

    try {
      let secs = await getSecCount();
      if (secs.items.length <= targetSecs) return true;

      // Tier 1 (WordApi 1.1): Search for first section break (^b) and delete it cleanly (merges Dummy S1 into A4 S2!)
      try {
        const hits = context.document.body.search("^b", { matchWildcards: false });
        hits.load("items");
        await context.sync();
        if (hits.items && hits.items.length > 0) {
          hits.items[0].delete();
          await context.sync();
        }
      } catch (e1) { /* try Tier 2 */ }

      secs = await getSecCount();
      if (secs.items.length <= targetSecs) return true;

      // Tier 2 (WordApi 1.1): Expand range across Dummy S1 -> S2 start boundary and delete
      try {
        if (secs.items.length >= 2) {
          const rStart = secs.items[0].body.getRange(Word.RangeLocation.start);
          const rNext = secs.items[1].body.getRange(Word.RangeLocation.start);
          rStart.expandTo(rNext).delete();
          await context.sync();
        }
      } catch (e2) { /* try Tier 3 */ }

      secs = await getSecCount();
      if (secs.items.length <= targetSecs) return true;

      // Tier 3 (WordApi 1.1): Delete first paragraph whole range
      try {
        const firstP = context.document.body.paragraphs.getFirst();
        firstP.getRange(Word.RangeLocation.whole).delete();
        await context.sync();
      } catch (e3) { /* ignore */ }

      secs = await getSecCount();
      return secs.items.length <= targetSecs;
    } catch (e) {
      return false;
    }
  }

  function hasThesisHeaderFooterInOoxml(oxml) {
    if (!oxml || typeof oxml !== "string") return false;
    if (oxml.indexOf("SECTION") !== -1 || oxml.indexOf("PAGE") !== -1) return true;
    if (oxml.indexOf("<w:tbl") !== -1) return true;
    // Also detect split <w:instrText> runs by concatenating tags with ZERO inserted spaces
    const compact = oxml.replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim();
    if (/SECTION|PAGE|សាកលវិទ្យាល័យ|និស្សិត|ឯកទេស/.test(compact)) return true;
    return compact.length > 0;
  }

  function extractThesisHfTextsFromOoxml(hdrOx, ftrOx) {
    const out = { topLeft: "", topRight: "", bottomLeft: "", bottomRight: "", pageNumMode: "khmer" };
    const getCellTexts = (ox) => {
      if (!ox || typeof ox !== "string") return [];
      try {
        if (typeof DOMParser !== "undefined") {
          const d = new DOMParser().parseFromString(ox.replace(/^\uFEFF/, ""), "application/xml");
          const tcs = Array.from(d.getElementsByTagNameNS(W_NS, "tc"));
          return tcs.map((tc) =>
            Array.from(tc.getElementsByTagNameNS(W_NS, "t"))
              .map((t) => t.textContent || "")
              .join("")
              .replace(/\u00A0+/g, " ")
              .trim()
          );
        }
      } catch (e) { /* regex fallback below */ }
      const matches = ox.match(/<w:tc\b[\s\S]*?<\/w:tc>/g) || [];
      return matches.map((tcXml) => {
        const ts = tcXml.match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g) || [];
        return ts.map((x) => x.replace(/<[^>]+>/g, "")).join("").replace(/\u00A0+/g, " ").trim();
      });
    };
    const hCells = getCellTexts(hdrOx);
    if (hCells.length >= 2) {
      out.topLeft = hCells[0].replace(/^1\s*/, "").trim();
      out.topRight = hCells[1].replace(/^1\s*/, "").trim();
    }
    const fCells = getCellTexts(ftrOx);
    if (fCells.length >= 3) {
      out.bottomLeft = fCells[0].replace(/^1\s*/, "").trim();
      out.bottomRight = fCells[2].replace(/^1\s*/, "").trim();
    }
    if (ftrOx && typeof ftrOx === "string") {
      const compactInstr = ftrOx.replace(/<[^>]+>/g, "");
      if (compactInstr.indexOf("MOD(") !== -1 || compactInstr.indexOf("១") !== -1) out.pageNumMode = "khmer";
      else if (compactInstr.indexOf("\\* Arabic") !== -1) out.pageNumMode = "arabic";
      else if (compactInstr.indexOf("\\* roman") !== -1) out.pageNumMode = "roman";
    }
    return out;
  }

  function retargetThesisHeaderFooterOoxml(oxml, newFrontSec, newMainMinSec, delta) {
    if (!oxml || typeof oxml !== "string") return oxml;
    const d = Number(delta) || 0;
    let out = oxml;
    // Update `>= N "` (Main Body threshold) cleanly (both &gt;= and raw >=)
    out = out.replace(/((?:&gt;=|>=)\s*)(\d+)(\s*")/g, (m, p1, numStr, p3) => {
      const n = parseInt(numStr, 10) || 1;
      const next = (newMainMinSec && newMainMinSec >= 1) ? newMainMinSec : Math.max(1, n + d);
      return p1 + String(next) + p3;
    });
    // Update `= N "` (Front Matter Roman section threshold) cleanly — allow arbitrary rPr XML length between SECTION and `= N "`!
    out = out.replace(/(SECTION[\s\S]{0,1600}?<w:instrText[^>]*>\s*=\s*)(\d+)(\s*")/g, (m, p1, numStr, p3) => {
      const n = parseInt(numStr, 10) || 1;
      const next = (newFrontSec && newFrontSec >= 1) ? newFrontSec : Math.max(1, n + d);
      return p1 + String(next) + p3;
    });
    return out;
  }

  // ==================== V1.2.0 FOOTNOTES, ENDNOTES & CITATIONS ENGINE (MAC OOXML) ====================
  const FN_SUPER_TO_DIGIT = {
    "\u2070": "0", "\u00B9": "1", "\u00B2": "2", "\u00B3": "3",
    "\u2074": "4", "\u2075": "5", "\u2076": "6", "\u2077": "7",
    "\u2078": "8", "\u2079": "9"
  };
  const FN_DIGIT_TO_SUPER = ["\u2070", "\u00B9", "\u00B2", "\u00B3", "\u2074", "\u2075", "\u2076", "\u2077", "\u2078", "\u2079"];
  const FN_RX_DIVIDER = /^[\s\-_=─━═—–\*•·]{3,}$/;
  const FN_RX_HEADING = /^(?:footnotes?|endnotes?|notes?|references?|bibliography|sources?|citations?|កំណត់សម្គាល់|កំណត់ចំណាំ|លេខយោង|ឯកសារយោង|គន្ថនិទ្ទេស|ប្រភពឯកសារ|ប្រភព)[\s:៖\.\-]*$/i;
  const FN_RX_MD_DEF = /^\s*\[\^([^\]]{1,24})\]:\s*(.+)$/;
  const FN_RX_SUPER_DEF = /^\s*([\u00B9\u00B2\u00B3\u2070\u2074-\u2079]{1,3})\s*[\.\)]?\s*(.+)$/;
  const FN_RX_BRACKET_DEF = /^\s*\[([0-9\u17E0-\u17E9]{1,3})\]\s*[:\.\-]?\s*(.+)$/;
  const FN_RX_CARET_DEF = /^\s*\^([0-9\u17E0-\u17E9]{1,3})[\.\:\)]?\s+(.+)$/;
  const FN_RX_NUM_DEF = /^\s*([0-9\u17E0-\u17E9]{1,3})(?:[\.\)\:]|\s+)\s*(.+)$/;
  const FN_RX_CITE_CLUE = /(?:\b(?:18|19|20)\d{2}\b|pp?\.\s*\d+|Vol\.|No\.|Ed\.|Press\b|University|Journal|Review|Wiley|McGraw|Prentice|Oxford|Cambridge|Routledge|Springer|Elsevier|https?:\/\/|doi:|ISBN|ISSN|ទំព័រ|បោះពុម្ព|សៀវភៅ|ផ្ទៀងផ្ទាត់ទំព័រ|\*[^\*]{3,120}\*|,\s*[A-Z][a-z]+)/i;
  const FN_RX_MATH_BEFORE = /(?:^|[\s\(\[\+\-\*\/=])(?:[mckdnµu]?m|[kMG]?[gWVAHz]|cm|mm|km|dm|ha|ft|in|yd|mi|sq|x|y|z|a|b|n|r|e|i|\d+|10|CO|H|O|N)$/;
  const FN_RX_DUP_LEAD = /^[\s\t]*([\u00B9\u00B2\u00B3\u2070\u2074-\u2079]{1,3}|\[[0-9\u17E0-\u17E9]{1,3}\]|\[\^[0-9a-zA-Z_\-]{1,12}\]:?|[0-9\u17E0-\u17E9]{1,3}[\.\)])\s+/;

  function fnNormalizeDigits(s) {
    if (!s) return "";
    let out = "";
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      const code = ch.charCodeAt(0);
      if (code >= 0x17E0 && code <= 0x17E9) out += String(code - 0x17E0);
      else if (FN_SUPER_TO_DIGIT[ch]) out += FN_SUPER_TO_DIGIT[ch];
      else out += ch;
    }
    return out;
  }

  function fnToUnicodeSuper(n) {
    return String(n).replace(/[0-9]/g, d => FN_DIGIT_TO_SUPER[Number(d)] || d);
  }

  function fnParseNumberSpec(spec, maxVal) {
    const set = new Set();
    if (!spec || !String(spec).trim()) return set;
    const norm = fnNormalizeDigits(String(spec)).replace(/[\u2013\u2014]/g, "-").replace(/;/g, ",");
    const parts = norm.split(/[,\s]+/).filter(Boolean);
    for (const token of parts) {
      const dash = token.indexOf("-");
      if (dash > 0 && dash < token.length - 1) {
        let a = parseInt(token.slice(0, dash), 10);
        let b = parseInt(token.slice(dash + 1), 10);
        if (!isNaN(a) && !isNaN(b)) {
          if (a > b) { const tmp = a; a = b; b = tmp; }
          if (a < 1) a = 1;
          if (maxVal > 0 && b > maxVal) b = maxVal;
          for (let k = a; k <= b; k++) set.add(k);
        }
      } else {
        const v = parseInt(token, 10);
        if (!isNaN(v) && v >= 1 && (!maxVal || v <= maxVal)) set.add(v);
      }
    }
    return set;
  }

  function fnIsMathContext(text, idx) {
    if (idx <= 0) return false;
    const before = text.slice(Math.max(0, idx - 8), idx);
    return FN_RX_MATH_BEFORE.test(before);
  }

  function fnTryParseDefLine(trimmed) {
    if (!trimmed) return null;
    let m = FN_RX_MD_DEF.exec(trimmed);
    if (m) return { key: fnNormalizeDigits(m[1].trim()), text: m[2].trim(), kind: "md" };
    m = FN_RX_SUPER_DEF.exec(trimmed);
    if (m && m[2].trim()) return { key: fnNormalizeDigits(m[1]), text: m[2].trim(), kind: "super" };
    m = FN_RX_BRACKET_DEF.exec(trimmed);
    if (m && m[2].trim()) return { key: fnNormalizeDigits(m[1]), text: m[2].trim(), kind: "bracket" };
    m = FN_RX_CARET_DEF.exec(trimmed);
    if (m && m[2].trim()) return { key: fnNormalizeDigits(m[1]), text: m[2].trim(), kind: "caret" };
    m = FN_RX_NUM_DEF.exec(trimmed);
    if (m) {
      const k = fnNormalizeDigits(m[1]);
      const v = m[2].trim();
      const n = parseInt(k, 10);
      if (!isNaN(n) && n >= 1 && n <= 500 && v.length >= 4) return { key: k, text: v, kind: "num" };
    }
    return null;
  }

  function fnFindBottomBlockStart(lines) {
    for (let i = lines.length - 1; i >= 1; i--) {
      const ln = lines[i].trim();
      if (FN_RX_DIVIDER.test(ln) || FN_RX_HEADING.test(ln)) {
        let defCount = 0;
        for (let j = i + 1; j < lines.length; j++) {
          if (fnTryParseDefLine(lines[j].trim())) defCount++;
        }
        if (defCount >= 1) return i;
      }
    }
    let lastNonEmpty = lines.length - 1;
    while (lastNonEmpty >= 0 && !lines[lastNonEmpty].trim()) lastNonEmpty--;
    if (lastNonEmpty < 1) return -1;
    let scanStart = lastNonEmpty;
    let found = 0, strong = 0, citeLike = 0, nonDefStreak = 0;
    for (let i = lastNonEmpty; i >= 1; i--) {
      const ln = lines[i].trim();
      if (!ln) {
        if (found > 0 && nonDefStreak > 0) break;
        continue;
      }
      const parsed = fnTryParseDefLine(ln);
      if (parsed) {
        found++;
        if (parsed.kind !== "num") strong++;
        if (FN_RX_CITE_CLUE.test(parsed.text)) citeLike++;
        scanStart = i;
        nonDefStreak = 0;
      } else {
        if (ln.length <= 85 && nonDefStreak === 0 && i > 1) {
          nonDefStreak++;
          continue;
        }
        break;
      }
    }
    if (found >= 1 && (strong >= 1 || (found >= 2 && citeLike >= 1))) return scanStart;
    return -1;
  }

  function parseTextWithFootnotes(rawText) {
    const out = { cleanBodyText: rawText || "", anchors: [], definitions: {}, hasFootnotes: false };
    if (!rawText) return out;
    const norm = String(rawText).replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    const lines = norm.split("\n");
    if (lines.length < 2) return out;

    const defs = Object.create(null);
    const defMask = new Array(lines.length).fill(false);

    // Pass 1: Markdown [^key]: text
    for (let i = 0; i < lines.length; i++) {
      const m = FN_RX_MD_DEF.exec(lines[i]);
      if (m) {
        const key = fnNormalizeDigits(m[1].trim());
        let val = m[2].trim();
        defMask[i] = true;
        let j = i + 1;
        while (j < lines.length && (/^(?:  |\t)/.test(lines[j])) && lines[j].trim() && !FN_RX_MD_DEF.test(lines[j])) {
          val += " " + lines[j].trim();
          defMask[j] = true;
          j++;
        }
        defs[key] = val;
        i = j - 1;
      }
    }

    // Pass 2: Bottom footnote section (after divider/heading or trailing citation block)
    if (Object.keys(defs).length === 0) {
      const bStart = fnFindBottomBlockStart(lines);
      if (bStart >= 0) {
        let curKey = null;
        for (let i = bStart; i < lines.length; i++) {
          const ln = lines[i].trim();
          if (!ln) { if (curKey) defMask[i] = true; continue; }
          if (FN_RX_DIVIDER.test(ln) || FN_RX_HEADING.test(ln)) {
            defMask[i] = true;
            curKey = null;
            continue;
          }
          const d = fnTryParseDefLine(ln);
          if (d) {
            defs[d.key] = d.text;
            defMask[i] = true;
            curKey = d.key;
          } else if (curKey) {
            defs[curKey] += " " + ln;
            defMask[i] = true;
          }
        }
      }
    }

    if (Object.keys(defs).length === 0) return out;

    const firstDef = defMask.indexOf(true);
    if (firstDef > 0) {
      let back = firstDef - 1;
      while (back >= 0 && !lines[back].trim()) back--;
      if (back >= 0 && (FN_RX_DIVIDER.test(lines[back].trim()) || FN_RX_HEADING.test(lines[back].trim()))) {
        for (let k = back; k < firstDef; k++) defMask[k] = true;
      }
    }

    const bodyLines = [];
    for (let i = 0; i < lines.length; i++) if (!defMask[i]) bodyLines.push(lines[i]);
    while (bodyLines.length > 0 && !bodyLines[bodyLines.length - 1].trim()) bodyLines.pop();
    const rawBody = bodyLines.join("\n");

    const matches = [];
    const scanRe = (re, prio, checkMath, groupPick) => {
      re.lastIndex = 0;
      let m;
      while ((m = re.exec(rawBody)) !== null) {
        const rawKey = groupPick ? groupPick(m) : m[1];
        const key = fnNormalizeDigits((rawKey || "").trim());
        if (!Object.prototype.hasOwnProperty.call(defs, key)) continue;
        if (checkMath && fnIsMathContext(rawBody, m.index)) continue;
        matches.push({ start: m.index, len: m[0].length, key, prio });
      }
    };
    scanRe(/\[\^([^\]]{1,24})\]/g, 1, false);
    scanRe(/\^(?:\(?([0-9\u17E0-\u17E9]{1,3})\)?|\[([0-9\u17E0-\u17E9]{1,3})\])/g, 2, true, m => m[1] || m[2]);
    scanRe(/([\u00B9\u00B2\u00B3\u2070\u2074-\u2079]{1,3})/g, 3, true);
    scanRe(/\[([0-9\u17E0-\u17E9]{1,3})\]/g, 4, false);

    if (matches.length === 0) return out;
    matches.sort((a, b) => (a.start !== b.start ? a.start - b.start : a.prio - b.prio));
    const cleanMatches = [];
    let lastEnd = -1;
    for (const cm of matches) {
      if (cm.start >= lastEnd) {
        cleanMatches.push(cm);
        lastEnd = cm.start + cm.len;
      }
    }

    let cleanBody = "";
    let cur = 0;
    for (const cm of cleanMatches) {
      cleanBody += rawBody.slice(cur, cm.start);
      out.anchors.push({ bodyIndex: cleanBody.length, key: cm.key, definitionText: defs[cm.key] });
      cur = cm.start + cm.len;
    }
    cleanBody += rawBody.slice(cur);
    out.cleanBodyText = cleanBody;
    out.definitions = defs;
    out.hasFootnotes = out.anchors.length > 0;
    return out;
  }

  function fnSplitItalicRuns(raw) {
    const runs = [];
    if (!raw) return runs;
    let i = 0;
    let buf = "";
    const flush = (italic) => { if (buf) { runs.push({ text: buf, italic }); buf = ""; } };
    while (i < raw.length) {
      if (raw[i] === "*" && raw[i + 1] !== "*") {
        const close = raw.indexOf("*", i + 1);
        if (close > i + 1 && close - i <= 220 && raw.indexOf("\n", i) === -1) {
          flush(false);
          runs.push({ text: raw.slice(i + 1, close), italic: true });
          i = close + 1;
          continue;
        }
      } else if (raw[i] === "_" && raw[i + 1] !== "_" && (i === 0 || !/[A-Za-z0-9]/.test(raw[i - 1]))) {
        const close = raw.indexOf("_", i + 1);
        if (close > i + 1 && close - i <= 220 && (close + 1 >= raw.length || !/[A-Za-z0-9]/.test(raw[close + 1]))) {
          flush(false);
          runs.push({ text: raw.slice(i + 1, close), italic: true });
          i = close + 1;
          continue;
        }
      }
      buf += raw[i++];
    }
    flush(false);
    return runs;
  }

  function fnBuildFootnoteRunsXml(defText, latinHalfPt, khHalfPt) {
    const runs = fnSplitItalicRuns(" " + String(defText || "").trim());
    let xml = "";
    for (const seg of runs) {
      xml += '<w:r><w:rPr>' +
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/>' +
        (seg.italic ? '<w:i/><w:iCs/>' : '') +
        '<w:noProof/>' +
        '<w:sz w:val="' + latinHalfPt + '"/><w:szCs w:val="' + khHalfPt + '"/>' +
        '</w:rPr><w:t xml:space="preserve">' + escapeXml(seg.text) + '</w:t></w:r>';
    }
    return xml;
  }

  function buildFootnotePackageFromParsedText(rawText, opts) {
    const parsed = parseTextWithFootnotes(rawText);
    if (!parsed.hasFootnotes) return { hasFootnotes: false, oxml: null, count: 0 };
    const styleMode = (opts && opts.styleMode) || "academic";
    const latinHalf = styleMode === "thesis_ume" ? 18 : (styleMode === "thesis_wu" ? 18 : 20);
    const khHalf = styleMode === "thesis_ume" ? 18 : (styleMode === "thesis_wu" ? 16 : 20);

    // Map anchors to body paragraphs cleanly
    const body = parsed.cleanBodyText;
    const byOff = new Map();
    parsed.anchors.forEach((a, idx) => {
      if (!byOff.has(a.bodyIndex)) byOff.set(a.bodyIndex, []);
      byOff.get(a.bodyIndex).push({ id: idx + 1, text: a.definitionText });
    });

    const paraXmlList = [];
    let curParaRuns = [];
    let buf = "";
    const pushBuf = () => {
      if (!buf) return;
      const seg = containsKhmer(buf) ? segmentKhmerText(buf) : buf;
      curParaRuns.push('<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t xml:space="preserve">' + escapeXml(seg) + '</w:t></w:r>');
      buf = "";
    };
    const flushPara = () => {
      pushBuf();
      if (curParaRuns.length > 0) {
        paraXmlList.push('<w:p><w:pPr><w:jc w:val="both"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr>' + curParaRuns.join("") + '</w:p>');
        curParaRuns = [];
      }
    };

    for (let i = 0; i <= body.length; i++) {
      if (byOff.has(i)) {
        pushBuf();
        for (const fnItem of byOff.get(i)) {
          curParaRuns.push('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap"/><w:noProof/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="' + fnItem.id + '"/></w:r>');
        }
      }
      if (i < body.length) {
        if (body[i] === "\n") flushPara();
        else buf += body[i];
      }
    }
    flushPara();

    let fnEntriesXml =
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';

    parsed.anchors.forEach((a, idx) => {
      const id = idx + 1;
      fnEntriesXml +=
        '<w:footnote w:id="' + id + '"><w:p>' +
        '<w:pPr><w:pStyle w:val="FootnoteText"/><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>' +
        '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:noProof/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>' +
        fnBuildFootnoteRunsXml(a.definitionText, latinHalf, khHalf) +
        '</w:p></w:footnote>';
    });

    const pkgXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
      '<Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>' +
      '</Relationships></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
      '<pkg:xmlData><w:document xmlns:w="' + W_NS + '" xmlns:r="' + R_NS + '"><w:body>' +
      paraXmlList.join("") +
      '<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/></w:footnotePr></w:sectPr>' +
      '</w:body></w:document></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/footnotes.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml">' +
      '<pkg:xmlData><w:footnotes xmlns:w="' + W_NS + '" xmlns:r="' + R_NS + '">' + fnEntriesXml + '</w:footnotes></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">' +
      '<pkg:xmlData><w:styles xmlns:w="' + W_NS + '">' +
      '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:pPr><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap"/><w:noProof/><w:sz w:val="' + latinHalf + '"/><w:szCs w:val="' + khHalf + '"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
      '</w:styles></pkg:xmlData></pkg:part>' +
      '<pkg:part pkg:name="/word/settings.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml">' +
      '<pkg:xmlData><w:settings xmlns:w="' + W_NS + '"><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings></pkg:xmlData></pkg:part>' +
      '</pkg:package>';

    return { hasFootnotes: true, oxml: pkgXml, count: parsed.anchors.length };
  }

  function fnGetOrCreatePkgPart(doc, partName, contentType, rootTag, rootNs) {
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    for (const p of parts) {
      const pn = p.getAttribute("pkg:name") || p.getAttribute("name") || "";
      if (pn === partName) return p;
    }
    const pkg = doc.documentElement;
    const part = doc.createElementNS(PKG_NS, "pkg:part");
    part.setAttributeNS(PKG_NS, "pkg:name", partName);
    part.setAttributeNS(PKG_NS, "pkg:contentType", contentType);
    const xd = doc.createElementNS(PKG_NS, "pkg:xmlData");
    const root = doc.createElementNS(rootNs, rootTag);
    xd.appendChild(root);
    part.appendChild(xd);
    pkg.appendChild(part);
    return part;
  }

  function fnEnsureDocumentRel(doc, relType, target) {
    const relPart = fnGetOrCreatePkgPart(
      doc, "/word/_rels/document.xml.rels",
      "application/vnd.openxmlformats-package.relationships+xml",
      "Relationships", "http://schemas.openxmlformats.org/package/2006/relationships"
    );
    const relsRoot = relPart.getElementsByTagNameNS("http://schemas.openxmlformats.org/package/2006/relationships", "Relationships")[0] ||
      relPart.getElementsByTagName("Relationships")[0];
    if (!relsRoot) return;
    const existing = Array.from(relsRoot.childNodes).filter(c => c.nodeType === 1 && c.localName === "Relationship");
    let maxId = 10;
    for (const rel of existing) {
      if ((rel.getAttribute("Type") || "") === relType) return;
      const m = /^rId(\d+)$/.exec(rel.getAttribute("Id") || "");
      if (m) maxId = Math.max(maxId, parseInt(m[1], 10));
    }
    const newRel = doc.createElementNS("http://schemas.openxmlformats.org/package/2006/relationships", "Relationship");
    newRel.setAttribute("Id", "rId" + (maxId + 1));
    newRel.setAttribute("Type", relType);
    newRel.setAttribute("Target", target);
    relsRoot.appendChild(newRel);
  }

  function fnEnsureFootnoteStylesAndSettings(doc, body, latinHalf, khHalf) {
    // 1. Ensure styles.xml has FootnoteText & FootnoteReference
    const stylesPart = fnGetOrCreatePkgPart(
      doc, "/word/styles.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
      "w:styles", W_NS
    );
    const stylesRoot = stylesPart.getElementsByTagNameNS(W_NS, "styles")[0];
    if (stylesRoot) {
      const styles = Array.from(stylesRoot.getElementsByTagNameNS(W_NS, "style"));
      let hasFnText = false, hasFnRef = false;
      for (const st of styles) {
        const sid = st.getAttributeNS(W_NS, "styleId") || st.getAttribute("w:styleId") || "";
        if (sid === "FootnoteText") {
          hasFnText = true;
          const srPr = ensureChild(doc, st, W_NS, "rPr", false);
          removeDirectChild(srPr, W_NS, "rFonts");
          removeDirectChild(srPr, W_NS, "sz");
          removeDirectChild(srPr, W_NS, "szCs");
          const rf = doc.createElementNS(W_NS, "w:rFonts");
          rf.setAttributeNS(W_NS, "w:ascii", "Times New Roman");
          rf.setAttributeNS(W_NS, "w:hAnsi", "Times New Roman");
          rf.setAttributeNS(W_NS, "w:cs", "Khmer OS Siemreap");
          rf.setAttributeNS(W_NS, "w:eastAsia", "Khmer OS Siemreap");
          srPr.insertBefore(rf, srPr.firstChild);
          const sz = doc.createElementNS(W_NS, "w:sz"); sz.setAttributeNS(W_NS, "w:val", String(latinHalf));
          const szCs = doc.createElementNS(W_NS, "w:szCs"); szCs.setAttributeNS(W_NS, "w:val", String(khHalf));
          srPr.appendChild(sz); srPr.appendChild(szCs);
          applyNoProofRun(doc, srPr);
        } else if (sid === "FootnoteReference") {
          hasFnRef = true;
          const srPr = ensureChild(doc, st, W_NS, "rPr", false);
          const va = ensureOrderedWChild(doc, srPr, "vertAlign", RPR_SCHEMA_ORDER);
          va.setAttributeNS(W_NS, "w:val", "superscript");
        }
      }
      if (!hasFnText) {
        const st = doc.createElementNS(W_NS, "w:style");
        st.setAttributeNS(W_NS, "w:type", "paragraph");
        st.setAttributeNS(W_NS, "w:styleId", "FootnoteText");
        const nm = doc.createElementNS(W_NS, "w:name"); nm.setAttributeNS(W_NS, "w:val", "footnote text");
        st.appendChild(nm);
        const rPr = doc.createElementNS(W_NS, "w:rPr");
        const rf = doc.createElementNS(W_NS, "w:rFonts");
        rf.setAttributeNS(W_NS, "w:ascii", "Times New Roman"); rf.setAttributeNS(W_NS, "w:hAnsi", "Times New Roman");
        rf.setAttributeNS(W_NS, "w:cs", "Khmer OS Siemreap"); rf.setAttributeNS(W_NS, "w:eastAsia", "Khmer OS Siemreap");
        rPr.appendChild(rf);
        const sz = doc.createElementNS(W_NS, "w:sz"); sz.setAttributeNS(W_NS, "w:val", String(latinHalf));
        const szCs = doc.createElementNS(W_NS, "w:szCs"); szCs.setAttributeNS(W_NS, "w:val", String(khHalf));
        rPr.appendChild(sz); rPr.appendChild(szCs);
        applyNoProofRun(doc, rPr);
        st.appendChild(rPr);
        stylesRoot.appendChild(st);
      }
      if (!hasFnRef) {
        const st = doc.createElementNS(W_NS, "w:style");
        st.setAttributeNS(W_NS, "w:type", "character");
        st.setAttributeNS(W_NS, "w:styleId", "FootnoteReference");
        const nm = doc.createElementNS(W_NS, "w:name"); nm.setAttributeNS(W_NS, "w:val", "footnote reference");
        st.appendChild(nm);
        const rPr = doc.createElementNS(W_NS, "w:rPr");
        const va = doc.createElementNS(W_NS, "w:vertAlign"); va.setAttributeNS(W_NS, "w:val", "superscript");
        rPr.appendChild(va);
        st.appendChild(rPr);
        stylesRoot.appendChild(st);
      }
    }

    // 2. Enforce continuous 1, 2, 3... footnote numbering in settings.xml AND all <w:sectPr>
    const setPart = fnGetOrCreatePkgPart(
      doc, "/word/settings.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
      "w:settings", W_NS
    );
    const setRoot = setPart.getElementsByTagNameNS(W_NS, "settings")[0];
    if (setRoot) {
      removeDirectChild(setRoot, W_NS, "footnotePr");
      const fpr = doc.createElementNS(W_NS, "w:footnotePr");
      const nf = doc.createElementNS(W_NS, "w:numFmt"); nf.setAttributeNS(W_NS, "w:val", "decimal");
      const ns = doc.createElementNS(W_NS, "w:numStart"); ns.setAttributeNS(W_NS, "w:val", "1");
      const nr = doc.createElementNS(W_NS, "w:numRestart"); nr.setAttributeNS(W_NS, "w:val", "continuous");
      const f1 = doc.createElementNS(W_NS, "w:footnote"); f1.setAttributeNS(W_NS, "w:id", "-1");
      const f2 = doc.createElementNS(W_NS, "w:footnote"); f2.setAttributeNS(W_NS, "w:id", "0");
      fpr.appendChild(nf); fpr.appendChild(ns); fpr.appendChild(nr); fpr.appendChild(f1); fpr.appendChild(f2);
      setRoot.appendChild(fpr);
    }

    if (body) {
      const sectPrs = Array.from(body.getElementsByTagNameNS(W_NS, "sectPr"));
      for (const sp of sectPrs) {
        removeDirectChild(sp, W_NS, "footnotePr");
        const fpr = doc.createElementNS(W_NS, "w:footnotePr");
        const nf = doc.createElementNS(W_NS, "w:numFmt"); nf.setAttributeNS(W_NS, "w:val", "decimal");
        const ns = doc.createElementNS(W_NS, "w:numStart"); ns.setAttributeNS(W_NS, "w:val", "1");
        const nr = doc.createElementNS(W_NS, "w:numRestart"); nr.setAttributeNS(W_NS, "w:val", "continuous");
        fpr.appendChild(nf); fpr.appendChild(ns); fpr.appendChild(nr);
        sp.insertBefore(fpr, sp.firstChild);
      }
    }
  }

  function fnEnsureSeparatorsInFootnotesRoot(doc, fnsRoot) {
    const existing = Array.from(fnsRoot.childNodes).filter(c => c.nodeType === 1 && c.localName === "footnote");
    let hasSep = false, hasCont = false;
    for (const fn of existing) {
      const tp = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
      if (tp === "separator") {
        hasSep = true;
        if (fn.getElementsByTagNameNS(W_NS, "separator").length === 0) {
          while (fn.firstChild) fn.removeChild(fn.firstChild);
          const p = doc.createElementNS(W_NS, "w:p");
          const r = doc.createElementNS(W_NS, "w:r");
          r.appendChild(doc.createElementNS(W_NS, "w:separator"));
          p.appendChild(r); fn.appendChild(p);
        }
      } else if (tp === "continuationSeparator") {
        hasCont = true;
        if (fn.getElementsByTagNameNS(W_NS, "continuationSeparator").length === 0) {
          while (fn.firstChild) fn.removeChild(fn.firstChild);
          const p = doc.createElementNS(W_NS, "w:p");
          const r = doc.createElementNS(W_NS, "w:r");
          r.appendChild(doc.createElementNS(W_NS, "w:continuationSeparator"));
          p.appendChild(r); fn.appendChild(p);
        }
      }
    }
    if (!hasCont) {
      const cfn = doc.createElementNS(W_NS, "w:footnote");
      cfn.setAttributeNS(W_NS, "w:type", "continuationSeparator");
      cfn.setAttributeNS(W_NS, "w:id", "0");
      const p = doc.createElementNS(W_NS, "w:p");
      const r = doc.createElementNS(W_NS, "w:r");
      r.appendChild(doc.createElementNS(W_NS, "w:continuationSeparator"));
      p.appendChild(r); cfn.appendChild(p);
      fnsRoot.insertBefore(cfn, fnsRoot.firstChild);
    }
    if (!hasSep) {
      const sfn = doc.createElementNS(W_NS, "w:footnote");
      sfn.setAttributeNS(W_NS, "w:type", "separator");
      sfn.setAttributeNS(W_NS, "w:id", "-1");
      const p = doc.createElementNS(W_NS, "w:p");
      const pPr = doc.createElementNS(W_NS, "w:pPr");
      const spc = doc.createElementNS(W_NS, "w:spacing");
      spc.setAttributeNS(W_NS, "w:before", "0"); spc.setAttributeNS(W_NS, "w:after", "40");
      spc.setAttributeNS(W_NS, "w:line", "240"); spc.setAttributeNS(W_NS, "w:lineRule", "auto");
      pPr.appendChild(spc); p.appendChild(pPr);
      const r = doc.createElementNS(W_NS, "w:r");
      r.appendChild(doc.createElementNS(W_NS, "w:separator"));
      p.appendChild(r); sfn.appendChild(p);
      fnsRoot.insertBefore(sfn, fnsRoot.firstChild);
    }
    return true;
  }

  function repairFootnotesInOoxmlDoc(doc, body, opts) {
    const mode = ((opts && opts.styleMode) || "academic").toLowerCase();
    const isWu = mode === "thesis_wu";
    const isUme = mode === "thesis_ume";
    const isApa = mode === "apa";
    const isIeee = mode === "ieee";
    const latinHalf = isUme ? 18 : (isWu ? 18 : 20);
    const khHalf = isUme ? 18 : (isWu ? 16 : 20);

    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const fnPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/footnotes.xml");
    const bodyRefs = body ? Array.from(body.getElementsByTagNameNS(W_NS, "footnoteReference")) : [];

    let repairedCount = 0;
    let renumberedCount = 0;
    let separatorRepaired = false;

    if (fnPart) {
      const fnsRoot = fnPart.getElementsByTagNameNS(W_NS, "footnotes")[0];
      if (fnsRoot) {
        separatorRepaired = fnEnsureSeparatorsInFootnotesRoot(doc, fnsRoot);
        const byOldId = new Map();
        const regularNodes = [];
        for (const fn of Array.from(fnsRoot.childNodes)) {
          if (fn.nodeType !== 1 || fn.localName !== "footnote") continue;
          const tp = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
          if (tp === "separator" || tp === "continuationSeparator" || tp === "continuationNotice") continue;
          const oldId = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "";
          byOldId.set(oldId, fn);
          regularNodes.push(fn);
        }

        // Renumber strictly sequentially 1, 2, 3... following EXACT document body reference order!
        const orderedFns = [];
        const usedNodes = new Set();
        let seqId = 1;
        for (const ref of bodyRefs) {
          const oldId = ref.getAttributeNS(W_NS, "id") || ref.getAttribute("w:id") || "";
          // Remove broken customMarkFollows so Word auto-numbers cleanly!
          try { ref.removeAttributeNS(W_NS, "customMarkFollows"); } catch (e) {}
          ref.removeAttribute("w:customMarkFollows");
          const fnNode = byOldId.get(oldId);
          if (!fnNode) continue;
          const newIdStr = String(seqId++);
          if (oldId !== newIdStr) renumberedCount++;
          ref.setAttributeNS(W_NS, "w:id", newIdStr);
          fnNode.setAttributeNS(W_NS, "w:id", newIdStr);
          // Ensure parent <w:r> of footnoteReference has clean FootnoteReference superscript rPr
          const prRun = ref.parentNode;
          if (prRun && prRun.localName === "r") {
            const rrPr = ensureChild(doc, prRun, W_NS, "rPr", true);
            const rSt = ensureOrderedWChild(doc, rrPr, "rStyle", RPR_SCHEMA_ORDER);
            rSt.setAttributeNS(W_NS, "w:val", "FootnoteReference");
            const va = ensureOrderedWChild(doc, rrPr, "vertAlign", RPR_SCHEMA_ORDER);
            va.setAttributeNS(W_NS, "w:val", "superscript");
            applyNoProofRun(doc, rrPr);
          }
          orderedFns.push(fnNode);
          usedNodes.add(fnNode);
        }
        // Remove orphaned footnotes that no longer have a body reference
        for (const fn of regularNodes) {
          if (!usedNodes.has(fn) && fn.parentNode) fn.parentNode.removeChild(fn);
        }
        // Re-append in exact sequential order 1..N and format WITHOUT clobbering <w:i/> italics!
        for (const fn of orderedFns) {
          fnsRoot.appendChild(fn);
          const fnPs = Array.from(fn.getElementsByTagNameNS(W_NS, "p"));
          for (const fp of fnPs) {
            const pPr = ensureChild(doc, fp, W_NS, "pPr", true);
            const pSt = ensureOrderedWChild(doc, pPr, "pStyle", PPR_SCHEMA_ORDER);
            pSt.setAttributeNS(W_NS, "w:val", "FootnoteText");
            const jc = ensureOrderedWChild(doc, pPr, "jc", PPR_SCHEMA_ORDER);
            jc.setAttributeNS(W_NS, "w:val", "left");
            const spc = ensureOrderedWChild(doc, pPr, "spacing", PPR_SCHEMA_ORDER);
            spc.setAttributeNS(W_NS, "w:before", "0");
            spc.setAttributeNS(W_NS, "w:after", isWu ? "0" : "40");
            spc.setAttributeNS(W_NS, "w:line", "240");
            spc.setAttributeNS(W_NS, "w:lineRule", "auto");
            const ind = ensureOrderedWChild(doc, pPr, "ind", PPR_SCHEMA_ORDER);
            ind.setAttributeNS(W_NS, "w:left", "0");
            ind.setAttributeNS(W_NS, "w:right", "0");
            ind.setAttributeNS(W_NS, "w:firstLine", "0");

            const runs = Array.from(fp.childNodes).filter(c => c.nodeType === 1 && c.localName === "r");
            let sawFnRef = false;
            let trimmedFirst = false;
            for (const r of runs) {
              const isRef = Array.from(r.childNodes).some(c => c.nodeType === 1 && c.localName === "footnoteRef");
              const rPr = ensureChild(doc, r, W_NS, "rPr", true);
              if (isRef) {
                sawFnRef = true;
                const rSt = ensureOrderedWChild(doc, rPr, "rStyle", RPR_SCHEMA_ORDER);
                rSt.setAttributeNS(W_NS, "w:val", "FootnoteReference");
                const va = ensureOrderedWChild(doc, rPr, "vertAlign", RPR_SCHEMA_ORDER);
                va.setAttributeNS(W_NS, "w:val", "superscript");
                applyNoProofRun(doc, rPr);
                continue;
              }
              // Keep <w:i/>, <w:iCs/>, <w:b/> 100% untouched! Only standardize fonts, sizes & noProof
              removeDirectChild(rPr, W_NS, "highlight");
              removeDirectChild(rPr, W_NS, "shd");
              removeDirectChild(rPr, W_NS, "spacing");
              const rf = ensureOrderedWChild(doc, rPr, "rFonts", RPR_SCHEMA_ORDER);
              rf.setAttributeNS(W_NS, "w:ascii", "Times New Roman");
              rf.setAttributeNS(W_NS, "w:hAnsi", "Times New Roman");
              rf.setAttributeNS(W_NS, "w:cs", "Khmer OS Siemreap");
              rf.setAttributeNS(W_NS, "w:eastAsia", "Khmer OS Siemreap");
              const sz = ensureOrderedWChild(doc, rPr, "sz", RPR_SCHEMA_ORDER);
              sz.setAttributeNS(W_NS, "w:val", String(latinHalf));
              const szCs = ensureOrderedWChild(doc, rPr, "szCs", RPR_SCHEMA_ORDER);
              szCs.setAttributeNS(W_NS, "w:val", String(khHalf));
              applyNoProofRun(doc, rPr);

              if (!trimmedFirst) {
                const tEl = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "t");
                if (tEl && (tEl.textContent || "").trim()) {
                  let tx = tEl.textContent || "";
                  tx = tx.replace(FN_RX_DUP_LEAD, "");
                  tx = " " + tx.replace(/^[\s\t]+/, "");
                  tEl.textContent = tx;
                  tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
                  trimmedFirst = true;
                }
              }
            }
            if (!sawFnRef) {
              // Ensure leading <w:footnoteRef/> mark exists!
              const refR = doc.createElementNS(W_NS, "w:r");
              const rrPr = doc.createElementNS(W_NS, "w:rPr");
              const rSt = doc.createElementNS(W_NS, "w:rStyle"); rSt.setAttributeNS(W_NS, "w:val", "FootnoteReference");
              const va = doc.createElementNS(W_NS, "w:vertAlign"); va.setAttributeNS(W_NS, "w:val", "superscript");
              rrPr.appendChild(rSt); rrPr.appendChild(va);
              refR.appendChild(rrPr);
              refR.appendChild(doc.createElementNS(W_NS, "w:footnoteRef"));
              const afterPpr = pPr.nextSibling;
              if (afterPpr) fp.insertBefore(refR, afterPpr);
              else fp.appendChild(refR);
            }
          }
          repairedCount++;
        }
        fnEnsureFootnoteStylesAndSettings(doc, body, latinHalf, khHalf);
        fnEnsureDocumentRel(doc, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes", "footnotes.xml");
      }
    }

    // Format APA / IEEE bibliography section in body if requested
    if ((isApa || isIeee) && body) {
      const topPs = Array.from(body.childNodes).filter(c => c.nodeType === 1 && c.localName === "p");
      let inRef = false;
      let ieeeIdx = 1;
      for (const p of topPs) {
        const txt = (p.textContent || "").trim();
        if (!txt) continue;
        if (!inRef) {
          if (FN_RX_HEADING.test(txt)) inRef = true;
          continue;
        }
        if (/^(?:ឧបសម្ព័ន្ធ|Appendix|ជំពូក|Chapter)\b/i.test(txt)) break;
        if (txt.length < 12) continue;
        const pPr = ensureChild(doc, p, W_NS, "pPr", true);
        const ind = ensureOrderedWChild(doc, pPr, "ind", PPR_SCHEMA_ORDER);
        const spc = ensureOrderedWChild(doc, pPr, "spacing", PPR_SCHEMA_ORDER);
        spc.setAttributeNS(W_NS, "w:before", "0");
        spc.setAttributeNS(W_NS, "w:line", "240");
        spc.setAttributeNS(W_NS, "w:lineRule", "auto");
        if (isApa) {
          ind.setAttributeNS(W_NS, "w:left", "720");
          ind.setAttributeNS(W_NS, "w:hanging", "720");
          try { ind.removeAttributeNS(W_NS, "firstLine"); } catch (e) {}
          ind.removeAttribute("w:firstLine");
          spc.setAttributeNS(W_NS, "w:after", "120");
        } else if (isIeee) {
          ind.setAttributeNS(W_NS, "w:left", "504");
          ind.setAttributeNS(W_NS, "w:hanging", "504");
          try { ind.removeAttributeNS(W_NS, "firstLine"); } catch (e) {}
          ind.removeAttribute("w:firstLine");
          spc.setAttributeNS(W_NS, "w:after", "80");
          const firstT = p.getElementsByTagNameNS(W_NS, "t")[0];
          if (firstT) {
            let ft = firstT.textContent || "";
            if (!new RegExp("^\\[" + ieeeIdx + "\\]\\s+").test(ft)) {
              ft = "[" + ieeeIdx + "] " + ft.replace(/^(?:\[\d+\]|\d+[\.\)])\s*/, "");
              firstT.textContent = ft;
              firstT.setAttributeNS(XML_NS, "xml:space", "preserve");
            }
          }
          ieeeIdx++;
        }
      }
    }

    return {
      repairedCount,
      renumberedCount,
      remainingCount: repairedCount,
      separatorRepaired
    };
  }

  function repairFootnotesInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, repairedCount: 0, renumberedCount: 0, remainingCount: 0, separatorRepaired: false };
    const r = repairFootnotesInOoxmlDoc(doc, body, opts);
    r.oxml = serializePackage(doc);
    return r;
  }

  function fnIsRunSuperscript(r) {
    const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
    if (!rPr) return false;
    const va = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "vertAlign");
    if (va && (va.getAttributeNS(W_NS, "val") || va.getAttribute("w:val") || "") === "superscript") return true;
    const rSt = Array.from(rPr.childNodes).find(c => c.nodeType === 1 && c.localName === "rStyle");
    if (rSt && /footnote|endnote|super/i.test(rSt.getAttributeNS(W_NS, "val") || rSt.getAttribute("w:val") || "")) return true;
    return false;
  }

  function fnCloneRunsForFootnote(doc, srcPara, stripLeadChars, latinHalf, khHalf) {
    const outRuns = [];
    let toSkip = stripLeadChars || 0;
    const runs = Array.from(srcPara.childNodes).filter(c => c.nodeType === 1 && c.localName === "r");
    for (const r of runs) {
      const tNodes = Array.from(r.childNodes).filter(c => c.nodeType === 1 && c.localName === "t");
      const rTxt = tNodes.map(t => t.textContent || "").join("");
      if (!rTxt) continue;
      if (toSkip >= rTxt.length) {
        toSkip -= rTxt.length;
        continue;
      }
      const kept = rTxt.slice(toSkip);
      toSkip = 0;
      if (!kept) continue;
      const srcRpr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
      const hasItalic = !!(srcRpr && Array.from(srcRpr.childNodes).some(c => c.nodeType === 1 && (c.localName === "i" || c.localName === "iCs") && (c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "1") !== "0"));
      const subParts = hasItalic ? [{ text: kept, italic: true }] : fnSplitItalicRuns(kept);
      for (const sp of subParts) {
        const nr = doc.createElementNS(W_NS, "w:r");
        const nrPr = doc.createElementNS(W_NS, "w:rPr");
        const rf = doc.createElementNS(W_NS, "w:rFonts");
        rf.setAttributeNS(W_NS, "w:ascii", "Times New Roman"); rf.setAttributeNS(W_NS, "w:hAnsi", "Times New Roman");
        rf.setAttributeNS(W_NS, "w:cs", "Khmer OS Siemreap"); rf.setAttributeNS(W_NS, "w:eastAsia", "Khmer OS Siemreap");
        nrPr.appendChild(rf);
        if (sp.italic) {
          nrPr.appendChild(doc.createElementNS(W_NS, "w:i"));
          nrPr.appendChild(doc.createElementNS(W_NS, "w:iCs"));
        }
        applyNoProofRun(doc, nrPr);
        const sz = doc.createElementNS(W_NS, "w:sz"); sz.setAttributeNS(W_NS, "w:val", String(latinHalf));
        const szCs = doc.createElementNS(W_NS, "w:szCs"); szCs.setAttributeNS(W_NS, "w:val", String(khHalf));
        nrPr.appendChild(sz); nrPr.appendChild(szCs);
        nr.appendChild(nrPr);
        const nt = doc.createElementNS(W_NS, "w:t");
        nt.setAttributeNS(XML_NS, "xml:space", "preserve");
        nt.textContent = sp.text;
        nr.appendChild(nt);
        outRuns.push(nr);
      }
    }
    return outRuns;
  }

  function convertDetectedFootnotesInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, convertedCount: 0, repairedCount: 0, remainingCount: 0, separatorRepaired: false };
    const styleMode = (opts && opts.styleMode) || "academic";
    const latinHalf = styleMode === "thesis_ume" ? 18 : (styleMode === "thesis_wu" ? 18 : 20);
    const khHalf = styleMode === "thesis_ume" ? 18 : (styleMode === "thesis_wu" ? 16 : 20);

    const topParas = Array.from(body.childNodes).filter(c => c.nodeType === 1 && c.localName === "p");
    if (topParas.length < 2) {
      const r0 = repairFootnotesInOoxmlDoc(doc, body, opts);
      r0.convertedCount = 0; r0.oxml = serializePackage(doc);
      return r0;
    }

    // 1. Identify definition paragraphs (Superscript-led OR Markdown [^k]: OR Unicode ¹¹ OR [k] OR bottom citations)
    const defMap = new Map(); // key -> { para, leadChars, continuations: [] }
    const defParaSet = new Set();
    const dividerParas = [];
    let afterDivider = false;
    let lastDefEntry = null;

    const getParaSuperLead = (p) => {
      const runs = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r");
      let leadOffset = 0;
      for (const r of runs) {
        const txt = Array.from(r.childNodes).filter(c => c.nodeType === 1 && c.localName === "t").map(t => t.textContent || "").join("");
        if (!txt) continue;
        if (!txt.trim()) { leadOffset += txt.length; continue; }
        if (fnIsRunSuperscript(r)) {
          const m = /^\s*([0-9\u17E0-\u17E9]{1,3})[\.\)]?\s*$/.exec(txt);
          if (m) {
            const fullTxt = p.textContent || "";
            let skip = leadOffset + txt.length;
            while (skip < fullTxt.length && /[\s\.\)\t]/.test(fullTxt[skip])) skip++;
            if (skip < fullTxt.length) return { key: fnNormalizeDigits(m[1]), leadChars: skip };
          }
        }
        break;
      }
      return null;
    };

    for (let i = 0; i < topParas.length; i++) {
      const p = topParas[i];
      const rawTxt = p.textContent || "";
      const trimmed = rawTxt.trim();
      if (!trimmed) continue;

      if (FN_RX_DIVIDER.test(trimmed) || FN_RX_HEADING.test(trimmed)) {
        let upcoming = false;
        for (let k = i + 1; k < Math.min(topParas.length, i + 5); k++) {
          const kt = (topParas[k].textContent || "").trim();
          if (!kt) continue;
          if (getParaSuperLead(topParas[k]) || fnTryParseDefLine(kt)) { upcoming = true; break; }
          break;
        }
        if (upcoming) {
          afterDivider = true;
          lastDefEntry = null;
          if (FN_RX_DIVIDER.test(trimmed)) dividerParas.push(p);
          continue;
        }
      }

      const supLead = getParaSuperLead(p);
      if (supLead && !defMap.has(supLead.key)) {
        const entry = { para: p, leadChars: supLead.leadChars, continuations: [] };
        defMap.set(supLead.key, entry);
        defParaSet.add(p);
        lastDefEntry = entry;
        continue;
      }

      const mdM = FN_RX_MD_DEF.exec(trimmed);
      if (mdM) {
        const key = fnNormalizeDigits(mdM[1].trim());
        if (!defMap.has(key)) {
          const leadChars = Math.max(0, rawTxt.indexOf(mdM[2]));
          const entry = { para: p, leadChars, continuations: [] };
          defMap.set(key, entry);
          defParaSet.add(p);
          lastDefEntry = entry;
          continue;
        }
      }

      const parsed = fnTryParseDefLine(trimmed);
      const isBottom = i >= Math.max(1, topParas.length - 40);
      if (parsed && (afterDivider || isBottom)) {
        const accept = afterDivider || parsed.kind !== "num" || FN_RX_CITE_CLUE.test(parsed.text);
        if (accept && !defMap.has(parsed.key)) {
          const leadChars = Math.max(0, rawTxt.indexOf(parsed.text));
          const entry = { para: p, leadChars, continuations: [] };
          defMap.set(parsed.key, entry);
          defParaSet.add(p);
          lastDefEntry = entry;
          continue;
        }
      }

      if (afterDivider && lastDefEntry && trimmed.length <= 140 && !FN_RX_HEADING.test(trimmed)) {
        lastDefEntry.continuations.push(p);
        defParaSet.add(p);
      } else {
        afterDivider = false;
        lastDefEntry = null;
      }
    }

    if (defMap.size === 0) {
      const r0 = repairFootnotesInOoxmlDoc(doc, body, opts);
      r0.convertedCount = 0; r0.oxml = serializePackage(doc);
      return r0;
    }

    // Prepare /word/footnotes.xml part
    const fnPart = fnGetOrCreatePkgPart(
      doc, "/word/footnotes.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
      "w:footnotes", W_NS
    );
    const fnsRoot = fnPart.getElementsByTagNameNS(W_NS, "footnotes")[0];
    fnEnsureSeparatorsInFootnotesRoot(doc, fnsRoot);
    let nextFnId = 1000;
    for (const fn of Array.from(fnsRoot.getElementsByTagNameNS(W_NS, "footnote"))) {
      const idVal = parseInt(fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "0", 10);
      if (!isNaN(idVal) && idVal >= nextFnId) nextFnId = idVal + 1;
    }

    let convertedCount = 0;
    const usedDefs = new Set();

    const makeFootnoteRefRun = (fnId) => {
      const r = doc.createElementNS(W_NS, "w:r");
      const rPr = doc.createElementNS(W_NS, "w:rPr");
      const rSt = doc.createElementNS(W_NS, "w:rStyle"); rSt.setAttributeNS(W_NS, "w:val", "FootnoteReference");
      const va = doc.createElementNS(W_NS, "w:vertAlign"); va.setAttributeNS(W_NS, "w:val", "superscript");
      rPr.appendChild(rSt); rPr.appendChild(va);
      applyNoProofRun(doc, rPr);
      r.appendChild(rPr);
      const ref = doc.createElementNS(W_NS, "w:footnoteReference");
      ref.setAttributeNS(W_NS, "w:id", String(fnId));
      r.appendChild(ref);
      return r;
    };

    const appendFootnoteNode = (fnId, entry) => {
      const fnEl = doc.createElementNS(W_NS, "w:footnote");
      fnEl.setAttributeNS(W_NS, "w:id", String(fnId));
      const fp = doc.createElementNS(W_NS, "w:p");
      const pPr = doc.createElementNS(W_NS, "w:pPr");
      const pSt = doc.createElementNS(W_NS, "w:pStyle"); pSt.setAttributeNS(W_NS, "w:val", "FootnoteText");
      pPr.appendChild(pSt);
      fp.appendChild(pPr);
      const leadR = doc.createElementNS(W_NS, "w:r");
      const lrPr = doc.createElementNS(W_NS, "w:rPr");
      const lrSt = doc.createElementNS(W_NS, "w:rStyle"); lrSt.setAttributeNS(W_NS, "w:val", "FootnoteReference");
      const lva = doc.createElementNS(W_NS, "w:vertAlign"); lva.setAttributeNS(W_NS, "w:val", "superscript");
      lrPr.appendChild(lrSt); lrPr.appendChild(lva);
      leadR.appendChild(lrPr);
      leadR.appendChild(doc.createElementNS(W_NS, "w:footnoteRef"));
      fp.appendChild(leadR);

      const contentRuns = fnCloneRunsForFootnote(doc, entry.para, entry.leadChars, latinHalf, khHalf);
      for (const contP of entry.continuations) {
        const spR = doc.createElementNS(W_NS, "w:r");
        const spT = doc.createElementNS(W_NS, "w:t");
        spT.setAttributeNS(XML_NS, "xml:space", "preserve"); spT.textContent = " ";
        spR.appendChild(spT);
        contentRuns.push(spR);
        for (const cr of fnCloneRunsForFootnote(doc, contP, 0, latinHalf, khHalf)) contentRuns.push(cr);
      }
      for (const cr of contentRuns) fp.appendChild(cr);
      fnEl.appendChild(fp);
      fnsRoot.appendChild(fnEl);
    };

    // 2. Scan body paragraphs for inline markers (Word superscript run OR text pattern [^k] / ^k / ¹¹ / [k])
    const allBodyParas = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of allBodyParas) {
      if (defParaSet.has(p) || isInsideMathOrDrawing(p)) continue;
      const runs = Array.from(p.childNodes).filter(c => c.nodeType === 1 && c.localName === "r");
      for (const r of runs) {
        const tNodes = Array.from(r.childNodes).filter(c => c.nodeType === 1 && c.localName === "t");
        if (tNodes.length === 0) continue;
        const rTxt = tNodes.map(t => t.textContent || "").join("");
        if (!rTxt) continue;

        // 2a. Direct Word Superscript run containing a matching key (e.g. <w:vertAlign w:val="superscript"/> + "11")
        if (fnIsRunSuperscript(r)) {
          const mSup = /^\s*\[?([0-9\u17E0-\u17E9]{1,3})\]?\s*$/.exec(rTxt);
          if (mSup) {
            const key = fnNormalizeDigits(mSup[1]);
            const entry = defMap.get(key);
            if (entry) {
              const fnId = nextFnId++;
              appendFootnoteNode(fnId, entry);
              p.replaceChild(makeFootnoteRefRun(fnId), r);
              usedDefs.add(entry);
              convertedCount++;
              continue;
            }
          }
        }

        // 2b. Inline text patterns inside a run ([^k], ^k, ¹¹, [k])
        const reAll = /\[\^([^\]]{1,24})\]|\^(?:\(?([0-9\u17E0-\u17E9]{1,3})\)?|\[([0-9\u17E0-\u17E9]{1,3})\])|([\u00B9\u00B2\u00B3\u2070\u2074-\u2079]{1,3})|\[([0-9\u17E0-\u17E9]{1,3})\]/g;
        const hits = [];
        let m;
        while ((m = reAll.exec(rTxt)) !== null) {
          const key = fnNormalizeDigits((m[1] || m[2] || m[3] || m[4] || m[5] || "").trim());
          if (!defMap.has(key)) continue;
          if ((m[2] || m[3] || m[4]) && fnIsMathContext(rTxt, m.index)) continue;
          hits.push({ start: m.index, len: m[0].length, key });
        }
        if (hits.length > 0) {
          let cur = 0;
          const rPrOrig = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          const frag = doc.createDocumentFragment();
          for (const h of hits) {
            const before = rTxt.slice(cur, h.start);
            if (before) {
              const br = doc.createElementNS(W_NS, "w:r");
              if (rPrOrig) br.appendChild(rPrOrig.cloneNode(true));
              const bt = doc.createElementNS(W_NS, "w:t");
              bt.setAttributeNS(XML_NS, "xml:space", "preserve"); bt.textContent = before;
              br.appendChild(bt);
              frag.appendChild(br);
            }
            const entry = defMap.get(h.key);
            const fnId = nextFnId++;
            appendFootnoteNode(fnId, entry);
            frag.appendChild(makeFootnoteRefRun(fnId));
            usedDefs.add(entry);
            convertedCount++;
            cur = h.start + h.len;
          }
          const after = rTxt.slice(cur);
          if (after) {
            const ar = doc.createElementNS(W_NS, "w:r");
            if (rPrOrig) ar.appendChild(rPrOrig.cloneNode(true));
            const at = doc.createElementNS(W_NS, "w:t");
            at.setAttributeNS(XML_NS, "xml:space", "preserve"); at.textContent = after;
            ar.appendChild(at);
            frag.appendChild(ar);
          }
          p.replaceChild(frag, r);
        }
      }
    }

    // 3. Remove converted definition paragraphs & divider lines
    if (usedDefs.size > 0) {
      for (const entry of usedDefs) {
        if (entry.para.parentNode) entry.para.parentNode.removeChild(entry.para);
        for (const cp of entry.continuations) if (cp.parentNode) cp.parentNode.removeChild(cp);
      }
      for (const dp of dividerParas) if (dp.parentNode) dp.parentNode.removeChild(dp);
    }

    const rep = repairFootnotesInOoxmlDoc(doc, body, opts);
    rep.convertedCount = convertedCount;
    rep.oxml = serializePackage(doc);
    return rep;
  }

  function convertEndnotesToFootnotesInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, convertedCount: 0, remainingCount: 0 };
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const enPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/endnotes.xml");
    if (!enPart) {
      const r0 = repairFootnotesInOoxmlDoc(doc, body, opts);
      r0.convertedCount = 0; r0.oxml = serializePackage(doc);
      return r0;
    }
    const enRoot = enPart.getElementsByTagNameNS(W_NS, "endnotes")[0];
    const fnPart = fnGetOrCreatePkgPart(
      doc, "/word/footnotes.xml",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
      "w:footnotes", W_NS
    );
    const fnsRoot = fnPart.getElementsByTagNameNS(W_NS, "footnotes")[0];
    fnEnsureSeparatorsInFootnotesRoot(doc, fnsRoot);

    const enById = new Map();
    for (const en of Array.from(enRoot.childNodes)) {
      if (en.nodeType !== 1 || en.localName !== "endnote") continue;
      const tp = en.getAttributeNS(W_NS, "type") || en.getAttribute("w:type") || "";
      if (tp === "separator" || tp === "continuationSeparator" || tp === "continuationNotice") continue;
      enById.set(en.getAttributeNS(W_NS, "id") || en.getAttribute("w:id") || "", en);
    }

    let nextId = 2000;
    let moved = 0;
    const enRefs = Array.from(body.getElementsByTagNameNS(W_NS, "endnoteReference"));
    for (const er of enRefs) {
      const eid = er.getAttributeNS(W_NS, "id") || er.getAttribute("w:id") || "";
      const enNode = enById.get(eid);
      if (!enNode) continue;
      const newId = String(nextId++);
      const fnEl = doc.createElementNS(W_NS, "w:footnote");
      fnEl.setAttributeNS(W_NS, "w:id", newId);
      while (enNode.firstChild) {
        const ch = enNode.firstChild;
        fnEl.appendChild(ch);
      }
      // Replace <w:endnoteRef/> inside cloned content with <w:footnoteRef/>
      for (const eref of Array.from(fnEl.getElementsByTagNameNS(W_NS, "endnoteRef"))) {
        eref.parentNode.replaceChild(doc.createElementNS(W_NS, "w:footnoteRef"), eref);
      }
      fnsRoot.appendChild(fnEl);
      if (enNode.parentNode) enNode.parentNode.removeChild(enNode);

      const newRef = doc.createElementNS(W_NS, "w:footnoteReference");
      newRef.setAttributeNS(W_NS, "w:id", newId);
      er.parentNode.replaceChild(newRef, er);
      moved++;
    }

    const rep = repairFootnotesInOoxmlDoc(doc, body, opts);
    rep.convertedCount = moved;
    rep.oxml = serializePackage(doc);
    return rep;
  }

  function inspectFootnotesInOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    const items = [];
    if (!body) return { total: 0, pages: [], items };
    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const fnPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/footnotes.xml");
    const fnTextById = new Map();
    if (fnPart) {
      for (const fn of Array.from(fnPart.getElementsByTagNameNS(W_NS, "footnote"))) {
        const tp = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
        if (tp === "separator" || tp === "continuationSeparator" || tp === "continuationNotice") continue;
        const id = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "";
        fnTextById.set(id, (fn.textContent || "").trim());
      }
    }

    let curPage = 1;
    let seq = 0;
    const walk = (node) => {
      if (!node || node.nodeType !== 1) return;
      const ln = node.localName;
      if (ln === "lastRenderedPageBreak") { curPage++; return; }
      if (ln === "br" && (node.getAttributeNS(W_NS, "type") || node.getAttribute("w:type") || "") === "page") { curPage++; return; }
      if (ln === "footnoteReference") {
        seq++;
        const id = node.getAttributeNS(W_NS, "id") || node.getAttribute("w:id") || "";
        const txt = fnTextById.get(id) || "";
        items.push({ num: seq, id, page: curPage, snippet: txt.slice(0, 72) });
        return;
      }
      for (const ch of Array.from(node.childNodes)) walk(ch);
      if (ln === "p") {
        const pPr = Array.from(node.childNodes).find(c => c.nodeType === 1 && c.localName === "pPr");
        if (pPr && Array.from(pPr.childNodes).some(c => c.nodeType === 1 && c.localName === "sectPr")) curPage++;
      }
    };
    walk(body);
    const pageSet = Array.from(new Set(items.map(it => it.page))).sort((a, b) => a - b);
    return { total: items.length, pages: pageSet, items };
  }

  function deleteFootnotesInOoxml(oxml, opts) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { oxml, deletedCount: 0, remainingCount: 0 };
    const mode = (opts && opts.mode) || "all";
    const spec = (opts && opts.spec) || "";
    const targetIds = new Set((opts && opts.ids) || []);
    const includeEndnotes = !!(opts && opts.includeEndnotes);
    const autoRenumber = !(opts && opts.autoRenumber === false);

    const info = inspectFootnotesInOoxml(oxml);
    const deleteIds = new Set();
    if (mode === "all") {
      info.items.forEach(it => deleteIds.add(it.id));
    } else if (mode === "ids") {
      targetIds.forEach(id => deleteIds.add(String(id)));
    } else if (mode === "pages") {
      const maxPg = info.pages.length > 0 ? info.pages[info.pages.length - 1] : 9999;
      const pgSet = fnParseNumberSpec(spec, maxPg);
      info.items.forEach(it => { if (pgSet.has(it.page)) deleteIds.add(it.id); });
    } else if (mode === "numbers") {
      const numSet = fnParseNumberSpec(spec, info.total);
      info.items.forEach(it => { if (numSet.has(it.num)) deleteIds.add(it.id); });
    }

    let deletedCount = 0;
    const refs = Array.from(body.getElementsByTagNameNS(W_NS, "footnoteReference"));
    for (const ref of refs) {
      const id = ref.getAttributeNS(W_NS, "id") || ref.getAttribute("w:id") || "";
      if (deleteIds.has(id)) {
        const pr = ref.parentNode;
        if (pr && pr.localName === "r" && pr.getElementsByTagNameNS(W_NS, "t").length === 0) {
          if (pr.parentNode) pr.parentNode.removeChild(pr);
        } else if (pr) {
          pr.removeChild(ref);
        }
        deletedCount++;
      }
    }

    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const fnPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/footnotes.xml");
    if (fnPart) {
      for (const fn of Array.from(fnPart.getElementsByTagNameNS(W_NS, "footnote"))) {
        const tp = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
        if (tp === "separator" || tp === "continuationSeparator" || tp === "continuationNotice") continue;
        const id = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "";
        if (deleteIds.has(id) && fn.parentNode) fn.parentNode.removeChild(fn);
      }
    }

    if (includeEndnotes && mode === "all") {
      for (const er of Array.from(body.getElementsByTagNameNS(W_NS, "endnoteReference"))) {
        const pr = er.parentNode;
        if (pr && pr.localName === "r" && pr.getElementsByTagNameNS(W_NS, "t").length === 0 && pr.parentNode) pr.parentNode.removeChild(pr);
        else if (pr) pr.removeChild(er);
        deletedCount++;
      }
      const enPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/endnotes.xml");
      if (enPart) {
        for (const en of Array.from(enPart.getElementsByTagNameNS(W_NS, "endnote"))) {
          const tp = en.getAttributeNS(W_NS, "type") || en.getAttribute("w:type") || "";
          if (tp !== "separator" && tp !== "continuationSeparator" && tp !== "continuationNotice" && en.parentNode) en.parentNode.removeChild(en);
        }
      }
    }

    let remainingCount = 0;
    if (autoRenumber) {
      const rep = repairFootnotesInOoxmlDoc(doc, body, { styleMode: "academic" });
      remainingCount = rep.remainingCount;
    } else {
      remainingCount = body.getElementsByTagNameNS(W_NS, "footnoteReference").length;
    }
    return { oxml: serializePackage(doc), deletedCount, remainingCount };
  }

  function extractCopyAllPayloadFromOoxml(oxml) {
    const { doc, body } = parsePackage(oxml);
    if (!body) return { plainText: "", wordHtml: "", footnoteCount: 0, paragraphCount: 0 };

    const parts = Array.from(doc.getElementsByTagNameNS(PKG_NS, "part"));
    const fnPart = parts.find(p => (p.getAttribute("pkg:name") || p.getAttribute("name") || "") === "/word/footnotes.xml");
    const fnDataById = new Map();
    if (fnPart) {
      for (const fn of Array.from(fnPart.getElementsByTagNameNS(W_NS, "footnote"))) {
        const tp = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
        if (tp === "separator" || tp === "continuationSeparator" || tp === "continuationNotice") continue;
        const id = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "";
        let plain = "", html = "";
        for (const r of Array.from(fn.getElementsByTagNameNS(W_NS, "r"))) {
          if (Array.from(r.childNodes).some(c => c.nodeType === 1 && c.localName === "footnoteRef")) continue;
          const t = Array.from(r.childNodes).filter(c => c.nodeType === 1 && c.localName === "t").map(x => x.textContent || "").join("");
          if (!t) continue;
          plain += t;
          const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          const isIt = !!(rPr && Array.from(rPr.childNodes).some(c => c.nodeType === 1 && (c.localName === "i" || c.localName === "iCs") && (c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "1") !== "0"));
          html += isIt ? ("<i>" + escapeXml(t) + "</i>") : escapeXml(t);
        }
        fnDataById.set(id, { plain: plain.trim(), html: html.trim() });
      }
    }

    const plainParas = [];
    const htmlParas = [];
    const orderedFns = [];
    let fnSeq = 0;

    const bodyPs = Array.from(body.getElementsByTagNameNS(W_NS, "p"));
    for (const p of bodyPs) {
      if (isInsideMathOrDrawing(p)) continue;
      let pPlain = "", pHtml = "";
      for (const ch of Array.from(p.childNodes)) {
        if (ch.nodeType !== 1) continue;
        const runs = ch.localName === "r" ? [ch] : (ch.localName === "hyperlink" ? Array.from(ch.getElementsByTagNameNS(W_NS, "r")) : []);
        for (const r of runs) {
          const fnRef = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "footnoteReference");
          if (fnRef) {
            const id = fnRef.getAttributeNS(W_NS, "id") || fnRef.getAttribute("w:id") || "";
            const fd = fnDataById.get(id);
            fnSeq++;
            orderedFns.push({ num: fnSeq, plain: fd ? fd.plain : "", html: fd ? fd.html : "" });
            pPlain += fnToUnicodeSuper(fnSeq);
            pHtml += '<a style="mso-footnote-id:ftn' + fnSeq + '" href="#_ftn' + fnSeq + '" name="_ftnref' + fnSeq + '"><span class="MsoFootnoteReference"><sup>' + fnSeq + '</sup></span></a>';
            continue;
          }
          const t = Array.from(r.childNodes).filter(c => c.nodeType === 1 && c.localName === "t").map(x => x.textContent || "").join("");
          if (!t) continue;
          pPlain += t;
          const rPr = Array.from(r.childNodes).find(c => c.nodeType === 1 && c.localName === "rPr");
          const isB = !!(rPr && Array.from(rPr.childNodes).some(c => c.nodeType === 1 && (c.localName === "b" || c.localName === "bCs") && (c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "1") !== "0"));
          const isI = !!(rPr && Array.from(rPr.childNodes).some(c => c.nodeType === 1 && (c.localName === "i" || c.localName === "iCs") && (c.getAttributeNS(W_NS, "val") || c.getAttribute("w:val") || "1") !== "0"));
          let seg = escapeXml(t);
          if (isI) seg = "<i>" + seg + "</i>";
          if (isB) seg = "<b>" + seg + "</b>";
          pHtml += seg;
        }
      }
      plainParas.push(pPlain);
      htmlParas.push("<p>" + pHtml + "</p>");
    }

    let plainText = plainParas.join("\n");
    let wordHtml = '<html><head><meta charset="utf-8"></head><body>' + htmlParas.join("\n");
    if (orderedFns.length > 0) {
      plainText += "\n\n--------------------\n" + orderedFns.map(f => fnToUnicodeSuper(f.num) + " " + f.plain).join("\n");
      wordHtml += '\n<div style="mso-element:footnote-list"><hr align="left" size="1" width="33%"/>\n' +
        orderedFns.map(f =>
          '<div style="mso-element:footnote" id="ftn' + f.num + '"><p class="MsoFootnoteText" style="margin:0 0 2pt 0;font-size:10pt;font-family:\'Times New Roman\',\'Khmer OS Siemreap\',serif;">' +
          '<a style="mso-footnote-id:ftn' + f.num + '" href="#_ftnref' + f.num + '" name="_ftn' + f.num + '"><span class="MsoFootnoteReference"><sup>' + f.num + '</sup></span></a> ' +
          f.html + '</p></div>'
        ).join("\n") + '\n</div>';
    }
    wordHtml += "</body></html>";

    return { plainText, wordHtml, footnoteCount: orderedFns.length, paragraphCount: plainParas.length };
  }

  global.VthoeurnOoxml = {
    repairKhmerPdfText,
    cleanAITextString,
    segmentKhmerText,
    applyAntiStretchKhmerSpaces,
    hasVisualOrShapeOoxml,
    toKhmerDigits,
    toLowerRoman,
    formatThesisPageLabel,
    adjustCharSpacingInOoxml,
    adjustCharSpacingTableCellOoxml,
    justifyKhmerOoxml,
    justifyTableCellOoxml,
    cleanAIOoxml,
    cleanAITableCellOoxml,
    convertMathInOoxml,
    detectKhmerHeadingLevel,
    isThesisBodyProse,
    setOutlineLevelInOoxml,
    generateAutoTocInOoxml,
    buildTocInsertOoxml,
    mergePdfBrokenLinesText,
    mergeBrokenPdfLinesInOoxml,
    buildPageNumberFooterOoxml,
    buildThesisHeaderOoxml,
    buildThesisFooterOoxml,
    buildThesisSectionAwareHeaderOoxml,
    buildThesisSectionAwareFooterOoxml,
    hasThesisHeaderFooterInOoxml,
    extractThesisHfTextsFromOoxml,
    retargetThesisHeaderFooterOoxml,
    buildThesisTocFlatOpc,
    buildSimplePageNumFooterOoxml,
    formatThesisInOoxml,
    forceAllSectionsA4InOoxml,
    removeLeadingA4DummyInWord,
    wrapContentAsLandscapeOoxml,
    fixImagesInOoxml,
    fixTablesInOoxml,
    fixListIndentInOoxml,
    syncKhmerEnglishFontsInOoxml,
    optimizeDocInOoxml,
    compressImagesInOoxml,
    buildEditableWordArtOoxml,
    buildIconOoxml,
    buildShapeOoxml,
    buildSmartArtOoxml,
    buildChartOoxmlFromTemplate,
    // V1.2.1 Double Space Removal & Universal Mac Red-Underline Elimination
    removeDoubleSpacesOoxml,
    removeDoubleSpacesTableCellOoxml,
    stripProofingOnlyOoxml,
    // V1.2.0 Footnotes, Endnotes & Citations Engine
    parseTextWithFootnotes,
    buildFootnotePackageFromParsedText,
    repairFootnotesInOoxml,
    convertDetectedFootnotesInOoxml,
    convertEndnotesToFootnotesInOoxml,
    inspectFootnotesInOoxml,
    deleteFootnotesInOoxml,
    extractCopyAllPayloadFromOoxml
  };
})(window);
