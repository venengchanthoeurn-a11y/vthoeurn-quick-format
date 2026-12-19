(function (global) {
  "use strict";

  const WEEKDAYS_KH = ["អាទិត្យ", "ចន្ទ", "អង្គារ", "ពុធ", "ព្រហស្បតិ៍", "សុក្រ", "សៅរ៍"];
  const LUNAR_MONTHS_KH = [
    "មិគសិរ", "បុស្ស", "មាឃ", "ផល្គុន", "ចេត្រ", "ពិសាខ", "ជេស្ឋ",
    "អាសាឍ", "ស្រាពណ៍", "ភទ្របទ", "អស្សុជ", "កត្ដិក", "បឋមាសាឍ", "ទុតិយាសាឍ"
  ];
  const SOLAR_MONTHS_KH = [
    "មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា",
    "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"
  ];
  const SOLAR_MONTHS_EN = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  const ANIMAL_YEARS_KH = ["ជូត", "ឆ្លូវ", "ខាល", "ថោះ", "រោង", "ម្សាញ់", "មមី", "មមែ", "វក", "រកា", "ច", "កុរ"];
  const ERA_YEARS_KH = ["សំរឹទ្ធិស័ក", "ឯកស័ក", "ទោស័ក", "ត្រីស័ក", "ចត្វាស័ក", "បញ្ចស័ក", "ឆស័ក", "សប្តស័ក", "អដ្ឋស័ក", "នព្វស័ក"];
  const KH_UNITS = ["សូន្យ", "មួយ", "ពីរ", "បី", "បួន", "ប្រាំ", "ប្រាំមួយ", "ប្រាំពីរ", "ប្រាំបី", "ប្រាំបួន"];
  const KH_TENS = ["", "ដប់", "ម្ភៃ", "សាមសិប", "សែសិប", "ហាសិប", "ហុកសិប", "ចិតសិប", "ប៉ែតសិប", "កៅសិប"];
  const EN_UNITS = ["Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"];
  const EN_TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];

  const KH_NEW_YEAR_CACHE = {
    1879: new Date(1879, 3, 12, 11, 36),
    1897: new Date(1897, 3, 13, 2, 0),
    2011: new Date(2011, 3, 14, 13, 12),
    2012: new Date(2012, 3, 14, 19, 11),
    2013: new Date(2013, 3, 14, 2, 12),
    2014: new Date(2014, 3, 14, 8, 7),
    2015: new Date(2015, 3, 14, 14, 2)
  };
  const VISAKHA_CACHE = {};

  function toKhmerDigits(s) {
    return String(s == null ? "" : s).replace(/[0-9]/g, ch => String.fromCharCode(0x17E0 + ch.charCodeAt(0) - 48));
  }
  function toArabicDigits(s) {
    return String(s == null ? "" : s).replace(/[\u17E0-\u17E9]/g, ch => String.fromCharCode(48 + ch.charCodeAt(0) - 0x17E0));
  }
  function modPos(a, b) { return ((a % b) + b) % b; }
  function daysDiff(d1, d2) {
    const u1 = Date.UTC(d1.getFullYear(), d1.getMonth(), d1.getDate());
    const u2 = Date.UTC(d2.getFullYear(), d2.getMonth(), d2.getDate());
    return Math.round((u1 - u2) / 86400000);
  }
  function addDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }

  function getAharkun(beYear) { return Math.floor((beYear * 292207 + 499) / 800) + 4; }
  function getAharkunMod(beYear) { return modPos(beYear * 292207 + 499, 800); }
  function isKhmerSolarLeap(beYear) { return (800 - getAharkunMod(beYear)) <= 207; }
  function getAvoman(beYear) { return modPos(11 * getAharkun(beYear) + 25, 692); }
  function getBodithey(beYear) {
    const ahk = getAharkun(beYear);
    return modPos(Math.floor((11 * ahk + 25) / 692) + ahk + 29, 30);
  }
  function getBoditheyLeap(beYear) {
    const av = getAvoman(beYear), bd = getBodithey(beYear);
    let bLeap = (bd >= 25 || bd <= 5) ? 1 : 0;
    let aLeap = 0;
    if (isKhmerSolarLeap(beYear)) { if (av <= 126) aLeap = 1; }
    else if (av <= 137) { aLeap = (getAvoman(beYear + 1) === 0) ? 0 : 1; }
    if (bd === 25 && getBodithey(beYear + 1) === 5) bLeap = 0;
    if (bd === 24 && getBodithey(beYear + 1) === 6) bLeap = 1;
    if (bLeap && aLeap) return 3;
    if (bLeap) return 1;
    if (aLeap) return 2;
    return 0;
  }
  function getProtetinLeap(beYear) {
    const b = getBoditheyLeap(beYear);
    if (b === 3) return 1;
    if (b === 2 || b === 1) return b;
    if (getBoditheyLeap(beYear - 1) === 3) return 2;
    return 0;
  }
  function isKhmerLeapMonth(beYear) { return getProtetinLeap(beYear) === 1; }
  function isKhmerLeapDay(beYear) { return getProtetinLeap(beYear) === 2; }
  function daysInKhmerMonth(m, beYear) {
    if (m === 6 && isKhmerLeapDay(beYear)) return 30;
    if (m === 12 || m === 13) return 30;
    return m % 2 === 0 ? 29 : 30;
  }
  function daysInKhmerYear(beYear) {
    if (isKhmerLeapMonth(beYear)) return 384;
    if (isKhmerLeapDay(beYear)) return 355;
    return 354;
  }
  function nextKhmerMonth(m, beYear) {
    if (m === 6) return isKhmerLeapMonth(beYear) ? 12 : 7;
    if (m === 11) return 0;
    if (m === 12) return 13;
    if (m === 13) return 8;
    return m + 1;
  }
  function getMaybeBE(d) { return (d.getMonth() + 1 <= 4) ? (d.getFullYear() + 543) : (d.getFullYear() + 544); }

  function findLunarDateRaw(target) {
    let epoch = new Date(1900, 0, 1);
    let m = 1; // បុស្ស
    let d = 0;
    if (daysDiff(target, epoch) > 0) {
      while (daysDiff(target, epoch) > daysInKhmerYear(getMaybeBE(new Date(epoch.getFullYear() + 1, epoch.getMonth(), epoch.getDate())))) {
        epoch = addDays(epoch, daysInKhmerYear(getMaybeBE(new Date(epoch.getFullYear() + 1, epoch.getMonth(), epoch.getDate()))));
      }
    } else {
      do { epoch = addDays(epoch, -daysInKhmerYear(getMaybeBE(epoch))); }
      while (daysDiff(epoch, target) > 0);
    }
    while (daysDiff(target, epoch) > daysInKhmerMonth(m, getMaybeBE(epoch))) {
      epoch = addDays(epoch, daysInKhmerMonth(m, getMaybeBE(epoch)));
      m = nextKhmerMonth(m, getMaybeBE(epoch));
    }
    d += daysDiff(target, epoch);
    const maxM = daysInKhmerMonth(m, getMaybeBE(target));
    if (maxM <= d) {
      d = d % maxM;
      m = nextKhmerMonth(m, getMaybeBE(epoch));
    }
    return { day: d, month: m };
  }

  function getJsInfo(jsYear) {
    const h = 292207 * jsYear + 373;
    const harkun = Math.floor(h / 800) + 1;
    const krom = 800 - modPos(h, 800);
    const a = 11 * harkun + 650;
    return { harkun, krom, avaman: modPos(a, 692), bodithey: modPos(harkun + Math.floor(a / 692), 30) };
  }
  function getJsIsAthik(jsYear) {
    const c = getJsInfo(jsYear), n = getJsInfo(jsYear + 1);
    return !(c.bodithey === 25 && n.bodithey === 5) && (c.bodithey > 24 || c.bodithey < 6 || (c.bodithey === 24 && n.bodithey === 6));
  }
  function getJsIsChant(jsYear) {
    const c = getJsInfo(jsYear), n = getJsInfo(jsYear + 1), p = getJsInfo(jsYear - 1);
    const h366 = c.krom <= 207;
    return (h366 && c.avaman < 127) || (!(c.avaman === 137 && n.avaman === 0) && ((!h366 && c.avaman < 138) || (p.avaman === 137 && c.avaman === 0)));
  }
  function getSunInaugLibda(jsYear, sotin) {
    const prev = getJsInfo(jsYear - 1);
    const r2 = 800 * sotin + prev.krom;
    const reasey = Math.floor(r2 / 24350), r3 = modPos(r2, 24350);
    const angsar = Math.floor(r3 / 811), r4 = modPos(r3, 811);
    const libda = Math.floor(r4 / 14) - 3;
    const sunAvg = 1800 * reasey + 60 * angsar + libda;
    const s1 = 1800 * 2 + 60 * 20;
    let leftOver = sunAvg - s1;
    if (sunAvg < s1) leftOver += 1800 * 12;
    const kaen = Math.floor(leftOver / 1800);
    let rs = kaen;
    if (kaen >= 3 && kaen <= 5) rs = 1800 * 6 - leftOver;
    else if (kaen >= 6 && kaen <= 8) rs = leftOver - 1800 * 6;
    else if (kaen >= 9) rs = (1800 * 11 + 60 * 29 + 60) - leftOver;
    const lR = Math.floor(rs / 1800), lA = Math.floor(modPos(rs, 1800) / 60), lL = modPos(rs, 60);
    const khan = lA >= 15 ? 2 * lR + 1 : 2 * lR;
    const poui = lA >= 15 ? 60 * (lA - 15) + lL : 60 * lA + lL;
    const mults = [35, 32, 27, 22, 13, 5], chhayas = [0, 35, 67, 94, 116, 129];
    const mult = khan >= 0 && khan <= 5 ? mults[khan] : 0;
    const chh = khan >= 0 && khan <= 5 ? chhayas[khan] : 134;
    const q = Math.floor((poui * mult) / 900);
    const pholL = 60 * Math.floor((q + chh) / 60) + modPos(q + chh, 60);
    return kaen <= 5 ? sunAvg - pholL : sunAvg + pholL;
  }
  function getKhNewYearMoment(year) {
    if (KH_NEW_YEAR_CACHE[year]) return KH_NEW_YEAR_CACHE[year];
    const jsYear = year + 544 - 1182;
    const info = getJsInfo(jsYear);
    let bod = info.bodithey;
    if (getJsIsAthik(jsYear - 1) && getJsIsChant(jsYear - 1)) bod = modPos(bod + 1, 30);
    const lsDay = bod >= 6 ? bod - 1 : bod;
    const lsMonth = bod >= 6 ? 4 : 5;
    const sotins = getJsInfo(jsYear - 1).krom <= 207 ? [363, 364, 365, 366] : [362, 363, 364, 365];
    let firstAng = -1, nyH = 0, nyM = 0, found = false;
    sotins.forEach((st, idx) => {
      const sl = getSunInaugLibda(jsYear, st);
      const ang = Math.floor(modPos(sl, 1800) / 60), lib = modPos(sl, 60);
      if (idx === 0) firstAng = ang;
      if (ang === 0 && !found) {
        const mins = Math.max(0, Math.min(1439, 1440 - lib * 24));
        nyH = Math.floor(mins / 60); nyM = mins % 60; found = true;
      }
    });
    const numDays = firstAng === 0 ? 4 : 3;
    const ep = new Date(year, 3, 17, nyH, nyM);
    const khEp = findLunarDateRaw(ep);
    const diff = ((khEp.month - 4) * 29 + khEp.day) - ((lsMonth - 4) * 29 + lsDay);
    const res = new Date(year, 3, 17 - (diff + numDays - 1), nyH, nyM);
    KH_NEW_YEAR_CACHE[year] = res;
    return res;
  }
  function getVisakhaBochea(year) {
    if (VISAKHA_CACHE[year]) return VISAKHA_CACHE[year];
    let d = new Date(year, 0, 1);
    for (let i = 0; i < 366; i++) {
      const r = findLunarDateRaw(d);
      if (r.month === 5 && r.day === 14) { VISAKHA_CACHE[year] = d; return d; }
      d = addDays(d, 1);
    }
    return new Date(year, 4, 15);
  }

  function convertSolarToKhmer(dateObj, location, formatKind) {
    const dt = new Date(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate());
    const raw = findLunarDateRaw(dt);
    const vis = getVisakhaBochea(dt.getFullYear());
    const beYear = daysDiff(dt, vis) > 0 ? dt.getFullYear() + 544 : dt.getFullYear() + 543;
    const ny = getKhNewYearMoment(dt.getFullYear());
    const beforeNy = dt.getTime() < ny.getTime();
    const jsYear = beforeNy ? (dt.getFullYear() + 543 - 1182) : (dt.getFullYear() + 544 - 1182);
    const animalIdx = modPos(beforeNy ? (dt.getFullYear() + 543 + 4) : (dt.getFullYear() + 544 + 4), 12);
    const eraIdx = modPos(jsYear, 10);

    const wKh = WEEKDAYS_KH[dt.getDay()];
    const lDay = (raw.day % 15) + 1;
    const lDay2 = toKhmerDigits(String(lDay).padStart(2, "0"));
    const mStat = raw.day > 14 ? "រោច" : "កើត";
    const lMon = LUNAR_MONTHS_KH[raw.month];
    const sMon = SOLAR_MONTHS_KH[dt.getMonth()];
    const sMonEn = SOLAR_MONTHS_EN[dt.getMonth()];
    const aKh = ANIMAL_YEARS_KH[animalIdx];
    const eKh = ERA_YEARS_KH[eraIdx];
    const beKh = toKhmerDigits(beYear);
    const sDay2 = toKhmerDigits(String(dt.getDate()).padStart(2, "0"));
    const sYrKh = toKhmerDigits(dt.getFullYear());
    const loc = (location && location.trim()) ? location.trim() : "...............";

    const shortLunar = `ថ្ងៃ${wKh} ${lDay2}${mStat} ខែ${lMon} ឆ្នាំ${aKh} ${eKh} ព.ស.${beKh}`;
    const formalLunar = `ថ្ងៃ${wKh} ${lDay2}${mStat} ខែ${lMon} ឆ្នាំ${aKh} ${eKh} ពុទ្ធសករាជ ${beKh}`;
    const solarLine = `${loc} ថ្ងៃទី${sDay2} ខែ${sMon} ឆ្នាំ${sYrKh}`;
    const bilingualSolar = `ថ្ងៃទី${sDay2} ខែ${sMon} ឆ្នាំ${sYrKh} (${sMonEn} ${dt.getDate()}, ${dt.getFullYear()})`;

    let text = `${shortLunar}\n${solarLine}`;
    if (formatKind === "singleLine" || formatKind === "single") text = `${shortLunar} ${solarLine}`;
    else if (formatKind === "twoLines" || formatKind === "two") text = `${shortLunar}\n${solarLine}`;
    else if (formatKind === "formalLunar" || formatKind === "formal") text = `${formalLunar}\n${solarLine}`;
    else if (formatKind === "bilingual") text = bilingualSolar;
    return {
      text, shortLunar, formalLunar, solarLine, bilingualSolar, beYear, solarDate: dt,
      formatAdminTwoLines: (l) => `${shortLunar}\n${((l && l.trim()) ? l.trim() : "...............")} ថ្ងៃទី${sDay2} ខែ${sMon} ឆ្នាំ${sYrKh}`,
      formatAdminSingleLine: (l) => `${shortLunar} ${((l && l.trim()) ? l.trim() : "...............")} ថ្ងៃទី${sDay2} ខែ${sMon} ឆ្នាំ${sYrKh}`,
      formatFormalLunar: () => formalLunar,
      formatSolarLine: (l) => `${((l && l.trim()) ? l.trim() : "...............")} ថ្ងៃទី${sDay2} ខែ${sMon} ឆ្នាំ${sYrKh}`,
      formatBilingualSolar: () => bilingualSolar
    };
  }

  function fromSolarDate(dateObj, location, formatKind) {
    return convertSolarToKhmer(dateObj, location, formatKind || "twoLines");
  }

  // Exact Reverse Converter: Khmer Lunar (ថ្ងៃ កើត/រោច ខែ ព.ស.) -> Solar Date!
  function convertKhmerToSolar(lunarDay1To15, moonStatus0Kaeut1Roch, lunarMonthIdx0To13, beYear) {
    const approxY = beYear - 544;
    if (approxY < 1899 || approxY > 2101) {
      return { ok: false, errorKh: "ឆ្នាំ ព.ស. ត្រូវនៅចន្លោះ ២៤៤៣ ដល់ ២៦៤៤" };
    }
    const startY = Math.max(1900, approxY);
    const endY = Math.min(2100, approxY + 2);
    const d = new Date(startY, 0, 1);
    const endDt = new Date(endY, 0, 1);
    let foundMonthInBe = false;
    while (d < endDt) {
      const raw = findLunarDateRaw(d);
      const vis = getVisakhaBochea(d.getFullYear());
      const curBe = daysDiff(d, vis) > 0 ? d.getFullYear() + 544 : d.getFullYear() + 543;
      if (curBe === beYear && raw.month === lunarMonthIdx0To13) {
        foundMonthInBe = true;
        const curPhase = raw.day > 14 ? 1 : 0;
        const curDay = (raw.day % 15) + 1;
        if (curPhase === moonStatus0Kaeut1Roch && curDay === lunarDay1To15) {
          return { ok: true, solarDate: new Date(d.getFullYear(), d.getMonth(), d.getDate()) };
        }
      }
      d.setDate(d.getDate() + 1);
    }
    if (!foundMonthInBe && (lunarMonthIdx0To13 === 12 || lunarMonthIdx0To13 === 13)) {
      return { ok: false, errorKh: `ឆ្នាំ ព.ស.${toKhmerDigits(beYear)} មិនមានខែ${LUNAR_MONTHS_KH[lunarMonthIdx0To13]} ទេ (មិនមែនឆ្នាំលើកខែ)` };
    }
    if (moonStatus0Kaeut1Roch === 1 && lunarDay1To15 === 15) {
      return { ok: false, errorKh: `ខែ${LUNAR_MONTHS_KH[lunarMonthIdx0To13]} ព.ស.${toKhmerDigits(beYear)} មានត្រឹម ១៤រោច ទេ (គ្មាន ១៥រោច)` };
    }
    return { ok: false, errorKh: "រកមិនឃើញថ្ងៃសុរិយគតិត្រូវគ្នាសម្រាប់ថ្ងៃចន្ទគតិនេះទេ" };
  }

  function parseFlexibleDate(raw) {
    if (!raw || !String(raw).trim()) return null;
    const s = toArabicDigits(String(raw)).replace(/[\u200B\u00A0]/g, " ").trim();
    const mKh = s.match(/(\d{1,2})\s*ខែ\s*([^\s\d]+)\s*ឆ្នាំ\s*(\d{4})/);
    if (mKh) {
      const mo = SOLAR_MONTHS_KH.indexOf(mKh[2].trim()) + 1;
      const d = parseInt(mKh[1], 10), y = parseInt(mKh[3], 10);
      if (mo >= 1 && mo <= 12 && y >= 1900 && y <= 2100 && d >= 1 && d <= 31) return new Date(y, mo - 1, d);
    }
    const mIso = s.match(/(?:^|\D)(\d{4})\s*[-/.\s]\s*(\d{1,2})\s*[-/.\s]\s*(\d{1,2})(?:\D|$)/);
    if (mIso) {
      const y = parseInt(mIso[1], 10), mo = parseInt(mIso[2], 10), d = parseInt(mIso[3], 10);
      if (y >= 1900 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return new Date(y, mo - 1, d);
    }
    const mDmy = s.match(/(?:^|\D)(\d{1,2})\s*[-/.\s]\s*(\d{1,2})\s*[-/.\s]\s*(\d{2,4})(?:\D|$)/);
    if (mDmy) {
      let d = parseInt(mDmy[1], 10), mo = parseInt(mDmy[2], 10), y = parseInt(mDmy[3], 10);
      if (y < 100) y += (y >= 50 ? 1900 : 2000);
      if (mo > 12 && d >= 1 && d <= 12) { const tmp = d; d = mo; mo = tmp; }
      if (y >= 1900 && y <= 2100 && mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return new Date(y, mo - 1, d);
    }
    return null;
  }

  // ==================== NUMBER TO KHMER & ENGLISH WORDS ====================
  function underMillionKh(n) {
    if (n === 0) return "";
    let out = "";
    const saen = Math.floor(n / 100000); n %= 100000;
    const meun = Math.floor(n / 10000); n %= 10000;
    const poan = Math.floor(n / 1000); n %= 1000;
    const roy = Math.floor(n / 100); n %= 100;
    const ten = Math.floor(n / 10), unit = n % 10;
    if (saen > 0) out += KH_UNITS[saen] + "សែន";
    if (meun > 0) out += KH_UNITS[meun] + "ម៉ឺន";
    if (poan > 0) out += KH_UNITS[poan] + "ពាន់";
    if (roy > 0) out += KH_UNITS[roy] + "រយ";
    if (ten > 0) out += KH_TENS[ten];
    if (unit > 0) out += KH_UNITS[unit];
    return out;
  }
  function intToKhmerWords(val) {
    if (val === 0) return KH_UNITS[0];
    if (val < 0) return "ដក" + intToKhmerWords(Math.abs(val));
    let n = Math.floor(val), out = "";
    if (n >= 1e12) { out += intToKhmerWords(Math.floor(n / 1e12)) + "លានលាន"; n = n % 1e12; }
    if (n >= 1e6) { out += underMillionKh(Math.floor(n / 1e6)) + "លាន"; n = n % 1e6; }
    if (n > 0) out += underMillionKh(n);
    return out;
  }
  function underThousandEn(n) {
    const parts = [];
    if (n >= 100) { parts.push(EN_UNITS[Math.floor(n / 100)] + " Hundred"); n %= 100; }
    if (n >= 20) {
      let t = EN_TENS[Math.floor(n / 10)];
      if (n % 10 > 0) t += "-" + EN_UNITS[n % 10];
      parts.push(t);
    } else if (n > 0) parts.push(EN_UNITS[n]);
    return parts.join(" ");
  }
  function intToEnglishWords(val) {
    if (val === 0) return "Zero";
    if (val < 0) return "Minus " + intToEnglishWords(Math.abs(val));
    const scales = ["", "Thousand", "Million", "Billion", "Trillion"];
    const parts = [];
    let n = Math.floor(val), idx = 0;
    while (n > 0 && idx < scales.length) {
      const ch = n % 1000;
      if (ch > 0) parts.unshift(underThousandEn(ch) + (scales[idx] ? " " + scales[idx] : ""));
      n = Math.floor(n / 1000);
      idx++;
    }
    return parts.join(" ");
  }

  function convertNumberToWords(raw, unitOverride, addExact, outStyle) {
    const s = toArabicDigits(String(raw || "")).replace(/[\u200B\u00A0]/g, " ").trim();
    let detected = "plain";
    if (s.includes("៛") || s.includes("រៀល") || /khr/i.test(s)) detected = "riel";
    else if (s.includes("$") || /usd/i.test(s) || s.includes("ដុល្លារ")) detected = "usd";
    else if (s.includes("%") || s.includes("ភាគរយ")) detected = "percent";

    const m = s.match(/-?\d[\d,\s]*(?:\.\d+)?/);
    if (!m) return null;
    const val = parseFloat(m[0].replace(/[,\s]/g, ""));
    if (!Number.isFinite(val)) return null;

    const kind = (unitOverride && unitOverride !== "auto") ? unitOverride : detected;
    const neg = val < 0, absV = Math.abs(val), intP = Math.trunc(absV), fracP = absV - intP;
    const preKh = neg ? "ដក" : "", preEn = neg ? "Minus " : "";
    let kh = "", en = "";

    if (kind === "riel") {
      kh = preKh + intToKhmerWords(intP) + "រៀល" + (fracP > 1e-6 ? (" និង" + intToKhmerWords(Math.round(fracP * 100)) + "សេន") : (addExact ? "គត់" : ""));
      en = preEn + intToEnglishWords(intP) + (intP === 1 ? " Riel" : " Riels") + (addExact && fracP <= 1e-6 ? " Only" : "");
    } else if (kind === "usd") {
      const c = Math.round(fracP * 100);
      kh = preKh + intToKhmerWords(intP) + "ដុល្លារអាមេរិក" + (c > 0 ? (" និង" + intToKhmerWords(c) + "សេន") : (addExact ? "គត់" : ""));
      en = preEn + intToEnglishWords(intP) + (intP === 1 ? " US Dollar" : " US Dollars") + (c > 0 ? (" and " + intToEnglishWords(c) + (c === 1 ? " Cent" : " Cents")) : (addExact ? " Only" : ""));
    } else {
      kh = preKh + intToKhmerWords(intP);
      en = preEn + intToEnglishWords(intP);
      if (fracP > 1e-9) {
        const dec = String(absV).split(".")[1] || "";
        if (dec) {
          kh += "ក្បៀស" + dec.split("").map(d => KH_UNITS[parseInt(d, 10)]).join("");
          en += " Point " + dec.split("").map(d => EN_UNITS[parseInt(d, 10)]).join(" ");
        }
      }
      if (kind === "percent") { kh += "ភាគរយ"; en += " Percent"; }
    }

    let text = kh;
    if (outStyle === "keepNum") text = `${String(raw).trim()} (${kh})`;
    else if (outStyle === "bilingual") text = `${kh} (${en})`;
    return { text, kh, en, value: val, kind };
  }

  function parseFlexibleNumber(raw) {
    const res = convertNumberToWords(raw, "auto", true, "words");
    if (!res) return { isValid: false, value: 0, kind: "plain" };
    return { isValid: true, value: res.value, kind: res.kind };
  }

  function numberToKhmerWords(val, kind, addExact) {
    const res = convertNumberToWords(String(val), kind || "plain", addExact !== false, "words");
    return res ? res.kh : "";
  }

  function numberToEnglishWords(val, kind, addExact) {
    const res = convertNumberToWords(String(val), kind || "plain", addExact !== false, "words");
    return res ? res.en : "";
  }

  // ==================== EXCEL-STYLE DATA CALC & TREND ANALYZER ====================
  function extractDataPoints(rawText) {
    const norm = toArabicDigits(String(rawText || "")).replace(/\r\n?/g, "\n");
    let sym = "";
    if (norm.includes("៛")) sym = "៛";
    else if (norm.includes("$")) sym = "$";
    else if (norm.includes("%")) sym = "%";

    const pts = [];
    let idx = 1;
    for (const rawLn of norm.split("\n")) {
      const ln = rawLn.trim();
      if (!ln) continue;
      const mLab = ln.match(/^([^\t:៖=]+?)[\t:៖=]\s*[៛$]?\s*(-?\d[\d,\s]*(?:\.\d+)?)\s*[៛$%]?$/);
      if (mLab) {
        const v = parseFloat(mLab[2].replace(/[,\s]/g, ""));
        if (Number.isFinite(v)) {
          pts.push({ label: mLab[1].replace(/^[\s•\-]+/, "").trim() || ("ចំណុច " + idx), value: v });
          idx++;
          continue;
        }
      }
      const nums = ln.match(/-?\d[\d,]*(?:\.\d+)?/g) || [];
      for (const n of nums) {
        const v = parseFloat(n.replace(/,/g, ""));
        if (Number.isFinite(v)) {
          pts.push({ label: "ធាតុ " + toKhmerDigits(idx), value: v });
          idx++;
        }
      }
    }
    return { points: pts, sym, symbol: sym };
  }

  function analyzeDataPoints(points, sym) {
    const cSym = sym || "";
    if (!points || points.length === 0) {
      return {
        count: 0, sum: 0, sub: 0, subtractSeq: 0, mul: 0, product: 0, div: 0, divideSeq: 0,
        avg: 0, average: 0, min: 0, max: 0, growthPct: 0, trendDir: 0,
        trendKh: "▬ មិនទាន់មានទិន្នន័យ", trendLabelKh: "▬ មិនទាន់មានទិន្នន័យ",
        sym: cSym, currencySymbol: cSym
      };
    }
    let sum = 0, sub = points[0].value, mul = points[0].value, div = points[0].value;
    let min = points[0].value, max = points[0].value;
    for (let i = 0; i < points.length; i++) {
      const v = points[i].value;
      sum += v;
      if (v < min) min = v;
      if (v > max) max = v;
      if (i > 0) { sub -= v; mul *= v; if (Math.abs(v) > 1e-12) div /= v; }
    }
    const avg = sum / points.length;
    const first = points[0].value, last = points[points.length - 1].value;
    const delta = last - first;
    const growthPct = Math.abs(first) > 1e-12 ? ((delta / Math.abs(first)) * 100) : (last > 0 ? 100 : (last < 0 ? -100 : 0));
    let trendDir = 0, trendKh = "▬ ស្មើ / ថេរ (0.0%)";
    if (points.length > 1 && Math.abs(delta) > 1e-9) {
      if (delta > 0) { trendDir = 1; trendKh = `▲ កើនឡើង (+${growthPct.toFixed(1)}%)`; }
      else { trendDir = -1; trendKh = `▼ ថយចុះ (${growthPct.toFixed(1)}%)`; }
    }
    return {
      count: points.length, sum, sub, subtractSeq: sub, mul, product: mul, div, divideSeq: div,
      avg, average: avg, min, max, growthPct, trendDir,
      trendKh, trendLabelKh: trendKh, sym: cSym, currencySymbol: cSym
    };
  }

  function formatCalcNum(val, sym, useKhDigits) {
    const isInt = Math.abs(val - Math.round(val)) < 1e-9;
    let s = isInt ? Math.round(val).toLocaleString("en-US") : Number(val).toLocaleString("en-US", { maximumFractionDigits: 2 });
    if (useKhDigits) s = toKhmerDigits(s);
    if (sym === "$") return "$" + s;
    if (sym === "៛") return s + "៛";
    if (sym === "%") return s + "%";
    return s;
  }

  function renderChartToCanvas(canvas, points, chartType, title, trendKh) {
    if (!canvas) return "";
    const ctx = canvas.getContext("2d");
    const W = canvas.width, H = canvas.height;
    ctx.clearRect(0, 0, W, H);
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, W, H);
    ctx.strokeStyle = "#e2e8f0";
    ctx.lineWidth = 2;
    ctx.strokeRect(1, 1, W - 2, H - 2);

    ctx.fillStyle = "#0f294a";
    ctx.font = "bold 16px 'Khmer OS Siemreap', sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(`${title || "ការវិភាគទិន្នន័យ"}  (${trendKh || ""})`, W / 2, 28);

    if (!points || points.length === 0) return canvas.toDataURL("image/png");
    const palette = ["#0f766e", "#1d4ed8", "#0d9488", "#3b82f6", "#d97706", "#6366f1", "#e11d48"];
    const count = Math.min(points.length, 12);
    const maxV = Math.max(1, ...points.slice(0, count).map(p => Math.abs(p.value)));
    const sumPos = points.slice(0, count).reduce((a, b) => a + Math.abs(b.value), 0) || 1;

    if (chartType === "pie") {
      const cx = W * 0.34, cy = H * 0.56, r = Math.min(W * 0.25, H * 0.34);
      let start = -Math.PI / 2;
      for (let i = 0; i < count; i++) {
        const sweep = (Math.abs(points[i].value) / sumPos) * Math.PI * 2;
        ctx.beginPath();
        ctx.moveTo(cx, cy);
        ctx.arc(cx, cy, r, start, start + sweep);
        ctx.closePath();
        ctx.fillStyle = palette[i % palette.length];
        ctx.fill();
        ctx.strokeStyle = "#ffffff";
        ctx.lineWidth = 2;
        ctx.stroke();
        const ly = 56 + i * 24;
        if (ly < H - 14) {
          ctx.fillStyle = palette[i % palette.length];
          ctx.fillRect(W * 0.64, ly - 10, 12, 12);
          ctx.fillStyle = "#334155";
          ctx.font = "12px 'Khmer OS Siemreap', sans-serif";
          ctx.textAlign = "left";
          const pct = (Math.abs(points[i].value) / sumPos * 100).toFixed(1);
          ctx.fillText(`${points[i].label} (${pct}%)`, W * 0.64 + 18, ly);
        }
        start += sweep;
      }
    } else {
      const px = 34, py = 52, pw = W - 68, ph = H - 96;
      ctx.strokeStyle = "#e2e8f0";
      ctx.lineWidth = 1;
      for (let g = 0; g <= 4; g++) {
        const gy = py + (ph * g) / 4;
        ctx.beginPath(); ctx.moveTo(px, gy); ctx.lineTo(px + pw, gy); ctx.stroke();
      }
      const slot = pw / count;
      const ptsXY = [];
      for (let i = 0; i < count; i++) {
        const bh = Math.max(4, (Math.abs(points[i].value) / maxV) * (ph - 18));
        const cx = px + i * slot + slot / 2;
        const ty = py + ph - bh;
        ptsXY.push([cx, ty]);
        if (chartType !== "line") {
          const bw = Math.max(14, Math.min(48, slot - 14));
          const grd = ctx.createLinearGradient(0, ty, 0, py + ph);
          grd.addColorStop(0, "#0f766e");
          grd.addColorStop(1, "#1d4ed8");
          ctx.fillStyle = grd;
          ctx.fillRect(cx - bw / 2, ty, bw, bh);
        }
        ctx.fillStyle = "#0f294a";
        ctx.font = "11px 'Khmer OS Siemreap', sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(formatCalcNum(points[i].value, "", false), cx, Math.max(py - 4, ty - 6));
        ctx.fillStyle = "#475569";
        ctx.fillText(String(points[i].label).slice(0, 12), cx, py + ph + 18);
      }
      if (chartType === "line" && ptsXY.length >= 2) {
        ctx.beginPath();
        ctx.moveTo(ptsXY[0][0], ptsXY[0][1]);
        for (let i = 1; i < ptsXY.length; i++) ctx.lineTo(ptsXY[i][0], ptsXY[i][1]);
        ctx.strokeStyle = "#1d4ed8";
        ctx.lineWidth = 3;
        ctx.stroke();
        for (const [x, y] of ptsXY) {
          ctx.beginPath(); ctx.arc(x, y, 5, 0, Math.PI * 2);
          ctx.fillStyle = "#0f766e"; ctx.fill();
          ctx.strokeStyle = "#ffffff"; ctx.lineWidth = 2; ctx.stroke();
        }
      }
    }
    return canvas.toDataURL("image/png");
  }

  function escXml(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function isLikelyKhmerDateText(raw) {
    const s = String(raw || "");
    return s.includes("ព.ស.") || s.includes("ពុទ្ធសករាជ") || ((s.includes("កើត") || s.includes("រោច")) && s.includes("ខែ")) || /ថ្ងៃទី\s*[\u17E0-\u17E90-9]{1,2}\s*ខែ/.test(s);
  }

  function buildKhmerDateTextBoxOoxml(text) {
    const lines = String(text || "").replace(/\r\n?/g, "\n").split("\n").filter(l => l.trim().length > 0);
    const isMulti = lines.length >= 2;
    const cxEmu = isMulti ? 4450000 : 5600000;
    const cyEmu = isMulti ? 760000 : 460000;
    const uid = Math.floor(10000 + Math.random() * 80000);
    const rPrXml = `<w:rPr><w:rFonts w:ascii="Khmer OS Siemreap" w:hAnsi="Khmer OS Siemreap" w:eastAsia="Khmer OS Siemreap" w:cs="Khmer OS Siemreap" w:hint="cs"/><w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="000000"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="km-KH" w:eastAsia="km-KH" w:bidi="km-KH"/><w:noProof/></w:rPr>`;
    const parasXml = lines.map(ln =>
      `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/><w:jc w:val="center"/>${rPrXml}</w:pPr>` +
      `<w:r>${rPrXml}<w:t xml:space="preserve">${escXml(ln)}</w:t></w:r></w:p>`
    ).join("");

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
  <pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
    <pkg:xmlData>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
      </Relationships>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
    <pkg:xmlData>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults>
          <w:rPrDefault>${rPrXml}</w:rPrDefault>
          <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
        </w:docDefaults>
      </w:styles>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
    <pkg:xmlData>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <w:body>
          <w:p>
            <w:r>
              <w:rPr><w:noProof/></w:rPr>
              <w:drawing>
                <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251660000" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                  <wp:simplePos x="0" y="0"/>
                  <wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH>
                  <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                  <wp:extent cx="${cxEmu}" cy="${cyEmu}"/>
                  <wp:effectExtent l="0" t="0" r="0" b="0"/>
                  <wp:wrapNone/>
                  <wp:docPr id="${uid}" name="VTHOEURN_KH_DATE_${uid}"/>
                  <wp:cNvGraphicFramePr/>
                  <a:graphic>
                    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp>
                        <wps:cNvSpPr txBox="1"/>
                        <wps:spPr>
                          <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cxEmu}" cy="${cyEmu}"/></a:xfrm>
                          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                          <a:noFill/>
                          <a:ln><a:noFill/></a:ln>
                        </wps:spPr>
                        <wps:txbx><w:txbxContent>${parasXml}</w:txbxContent></wps:txbx>
                        <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="45720" tIns="22860" rIns="45720" bIns="22860" anchor="t"><a:spAutoFit/></wps:bodyPr>
                      </wps:wsp>
                    </a:graphicData>
                  </a:graphic>
                </wp:anchor>
              </w:drawing>
            </w:r>
          </w:p>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>`;
  }

  global.VthoeurnKhmerTools = {
    toKhmerDigits,
    toArabicDigits,
    convertSolarToKhmer,
    convertKhmerToSolar,
    fromSolarDate,
    parseFlexibleDate,
    parseFlexibleNumber,
    convertNumberToWords,
    numberToKhmerWords,
    numberToEnglishWords,
    extractDataPoints,
    analyzeDataPoints,
    formatCalcNum,
    formatNumber: formatCalcNum,
    renderChartToCanvas,
    isLikelyKhmerDateText,
    buildKhmerDateTextBoxOoxml,
    SOLAR_MONTHS_KH,
    LUNAR_MONTHS_KH,
    WEEKDAYS_KH
  };
})(typeof window !== "undefined" ? window : globalThis);
