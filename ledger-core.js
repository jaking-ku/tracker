// 웹앱(ledger.html)과 Supabase Edge Function이 함께 쓰는 공용 핵심 모듈 (복제 방지 단일 출처)

// 프로토타입 오염 키 차단용 공용 체크
export function isSafeKey(k) {
    return typeof k === "string" && k.length > 0 && k !== "__proto__" && k !== "constructor" && k !== "prototype";
}

export function fmtDateDot(d) {
    return String(d || "").replace(/-/g, ".");
}

export function normalizeDateStr(val, xlsxLib = null) {
    if (val == null || val === "") return "";
    if (val instanceof Date && !Number.isNaN(val.getTime())) {
        return `${val.getFullYear()}-${String(val.getMonth() + 1).padStart(2, "0")}-${String(val.getDate()).padStart(2, "0")}`;
    }
    const lib = xlsxLib || (typeof globalThis !== "undefined" ? globalThis.XLSX : null);
    if (typeof val === "number" && Number.isFinite(val)) {
        if (lib && lib.SSF && typeof lib.SSF.parse_date_code === "function") {
            const parsed = lib.SSF.parse_date_code(val);
            if (parsed) {
                return `${parsed.y}-${String(parsed.m).padStart(2, "0")}-${String(parsed.d).padStart(2, "0")}`;
            }
        }
        // SSF 미노출 환경(Deno npm:xlsx 등)용 순수 JS 엑셀 시리얼 날짜 변환
        const serial = Math.floor(val);
        const epochMs = serial >= 60
            ? Date.UTC(1899, 11, 30) + serial * 86400000
            : (serial >= 1 ? Date.UTC(1899, 11, 31) + serial * 86400000 : NaN);
        if (Number.isFinite(epochMs)) {
            const dt = new Date(epochMs);
            return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, "0")}-${String(dt.getUTCDate()).padStart(2, "0")}`;
        }
    }
    const s = String(val).trim();
    const m = s.match(/(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
    return s.slice(0, 10);
}

export function normalizeTimeStr(val) {
    if (val == null || val === "") return "00:00";
    if (val instanceof Date && !Number.isNaN(val.getTime())) {
        return `${String(val.getHours()).padStart(2, "0")}:${String(val.getMinutes()).padStart(2, "0")}`;
    }
    if (typeof val === "number" && Number.isFinite(val)) {
        const frac = ((val % 1) + 1) % 1;
        // 초 단위로 반올림 후 분 내림해 Python [:5](초 버림) 및 레거시 시간과 100% 일치시킴
        const totalSec = Math.round(frac * 86400) % 86400;
        const totalMin = Math.floor(totalSec / 60);
        return `${String(Math.floor(totalMin / 60)).padStart(2, "0")}:${String(totalMin % 60).padStart(2, "0")}`;
    }
    const s = String(val).trim();
    const m = s.match(/(\d{1,2}):(\d{2})/);
    return m ? `${m[1].padStart(2, "0")}:${m[2]}` : s.slice(0, 5);
}

export function parseAmount(val) {
    if (typeof val === "number" && Number.isFinite(val)) return Math.round(val);
    const s = String(val ?? "").replace(/[,\s원₩]/g, "").replace(/−/g, "-");
    const num = Number(s);
    return Number.isFinite(num) ? Math.round(num) : 0;
}

export function assignTxIds(rows, xlsxLib = null) {
    const counter = new Map();
    return rows.map((r) => {
        const date = normalizeDateStr(r.날짜, xlsxLib);
        const time = normalizeTimeStr(r.시간);
        const type = String(r.타입 ?? "").trim();
        const amount = parseAmount(r.금액);
        const desc = String(r.내용 ?? "").trim();
        const pay = String(r.결제수단 ?? "").trim();
        const base = `${date}|${time}|${type}|${amount}|${desc}|${pay}`;
        const occ = (counter.get(base) || 0) + 1;
        counter.set(base, occ);
        return {
            거래ID: r.거래ID || `${base}|${occ}`,
            날짜: date,
            시간: time,
            타입: type,
            대분류: String(r.대분류 ?? "미분류").trim() || "미분류",
            소분류: String(r.소분류 ?? "미분류").trim() || "미분류",
            내용: desc,
            금액: amount,
            화폐: String(r.화폐 ?? "KRW").trim() || "KRW",
            결제수단: pay,
            메모: String(r.메모 ?? "").trim(),
            태그: Array.isArray(r.태그) ? r.태그.filter((t) => typeof t === "string" && t.trim()).map((t) => t.trim()) : [],
            확인완료: r.확인완료 === true,
            수동분류: r.수동분류 === true,
            규칙분류: r.규칙분류 === true
        };
    });
}

export const WEDDING_KEYWORDS = [
    "베나 아모리스", "베나 아", "베나아", "아모리스", "최영태", "아틀레", "ATLE",
    "이서연", "벨로뜨", "빌라드70", "후안스냅", "섶길", "정주희",
    "카나혼인", "재단법인대전교", "오드리앤코", "더퀸한복", "블랑쉬",
    "오브제웨딩", "평창 라마다", "마운자로", "모산골약국",
    "아산소리 이비인후과", "센트럴이비인후과의원", "김민정", "이선자"
];

export function isWeddingTx(date, desc, amt) {
    if (WEDDING_KEYWORDS.some((kw) => desc.includes(kw))) return true;
    if (date === "2026-12-14" && desc === "송금 내역" && amt === -400000) return true;
    if (date === "2026-12-14" && desc === "키오스크_다우데이타(1)" && amt === -135000) return true;
    return false;
}

// 7대 정제 엔진 (Python scripts/03_analyze_banksalad.py와 동일 사양)
export function classifyAll(rawRows, overrides, includeCoupang) {
    const ovMap = (overrides && typeof overrides === "object") ? overrides : {};
    const n = rawRows.length;
    const autoStatus = new Array(n).fill("미분류");
    const autoReason = new Array(n).fill("");
    const effCategory = rawRows.map((r) => r.대분류);
    const isEvent = new Array(n).fill(false);

    // 1a. 가승인 취소 쌍 상계 (동일 타입 지출 +A / -A)
    const posMap = new Map();
    const negMap = new Map();
    for (let i = 0; i < n; i++) {
        const r = rawRows[i];
        if (r.타입 === "지출" && r.금액 !== 0) {
            const key = `${r.날짜}|${r.내용}|${r.결제수단}|${Math.abs(r.금액)}`;
            const target = r.금액 > 0 ? posMap : negMap;
            if (!target.has(key)) target.set(key, []);
            target.get(key).push(i);
        }
    }
    for (const [key, pIdxs] of posMap.entries()) {
        const nIdxs = negMap.get(key) || [];
        const cnt = Math.min(pIdxs.length, nIdxs.length);
        for (let k = 0; k < cnt; k++) {
            autoStatus[pIdxs[k]] = "가승인취소상계";
            autoReason[pIdxs[k]] = "동일 일자·내용·수단 +/− 가승인 취소 상계";
            autoStatus[nIdxs[k]] = "가승인취소상계";
            autoReason[nIdxs[k]] = "동일 일자·내용·수단 +/− 가승인 취소 상계";
        }
    }

    // 1b. 이종 타입 선승인 취소 쌍 상계 (예: 카카오_택시_선승인 지출 <-> 수입)
    const crossPos = new Map();
    const crossNeg = new Map();
    for (let i = 0; i < n; i++) {
        if (autoStatus[i] !== "미분류") continue;
        const r = rawRows[i];
        if ((r.타입 === "지출" || r.타입 === "수입") && r.금액 !== 0 && r.내용.includes("선승인")) {
            const key = `${r.날짜}|${r.내용}|${r.결제수단}|${Math.abs(r.금액)}`;
            const target = r.금액 > 0 ? crossPos : crossNeg;
            if (!target.has(key)) target.set(key, []);
            target.get(key).push(i);
        }
    }
    for (const [key, pIdxs] of crossPos.entries()) {
        const nIdxs = crossNeg.get(key) || [];
        const cnt = Math.min(pIdxs.length, nIdxs.length);
        for (let k = 0; k < cnt; k++) {
            autoStatus[pIdxs[k]] = "가승인취소상계";
            autoReason[pIdxs[k]] = "선승인 지출 및 환불 수입 1:1 상계";
            autoStatus[nIdxs[k]] = "가승인취소상계";
            autoReason[nIdxs[k]] = "선승인 지출 및 환불 수입 1:1 상계";
        }
    }

    // 1c. 체크카드 ↔ 간편결제 동시 기록 중복 제거
    const npPick = new Map();
    const npPay = new Map();
    const nicePick = [], niceNp = [], anthCard = [], anthBank = [];
    for (let i = 0; i < n; i++) {
        if (autoStatus[i] !== "미분류") continue;
        const r = rawRows[i];
        const compact = r.내용.replace(/\s+/g, "");
        if (r.타입 === "지출" && r.금액 < 0 && compact.includes("네이버플러스멤버십")) {
            const key = `${r.날짜}|${Math.abs(r.금액)}`;
            if (r.결제수단 === "Pick I 체크") {
                if (!npPick.has(key)) npPick.set(key, []);
                npPick.get(key).push(i);
            } else if (r.결제수단 === "네이버페이 간편결제") {
                if (!npPay.has(key)) npPay.set(key, []);
                npPay.get(key).push(i);
            }
        }
        if (r.날짜 === "2026-08-18" && r.금액 === -6801) {
            if (r.결제수단 === "Pick I 체크" && r.내용.includes("NICE")) nicePick.push(i);
            else if (r.결제수단 === "네이버페이 간편결제" && r.내용.includes("나이스")) niceNp.push(i);
        }
        if (r.날짜 === "2026-07-02" && r.내용.toUpperCase().includes("ANTHROPIC") && r.금액 < 0) {
            if (r.결제수단.includes("체크")) anthCard.push(i);
            else if (r.결제수단.includes("NH주거래")) anthBank.push(i);
        }
    }
    for (const [key, payIdxs] of npPay.entries()) {
        const pickIdxs = npPick.get(key) || [];
        const cnt = Math.min(payIdxs.length, pickIdxs.length);
        for (let k = 0; k < cnt; k++) {
            autoStatus[payIdxs[k]] = "내부이동제외";
            autoReason[payIdxs[k]] = "Pick I 체크와 네이버페이 간편결제 동시 기록 중복 제외";
        }
    }
    for (let k = 0; k < Math.min(nicePick.length, niceNp.length); k++) {
        autoStatus[niceNp[k]] = "내부이동제외";
        autoReason[niceNp[k]] = "결제대행사(NICE) 체크 및 간편결제 동시 기록 중복 제외";
    }
    for (let k = 0; k < Math.min(anthCard.length, anthBank.length); k++) {
        autoStatus[anthBank[k]] = "내부이동제외";
        autoReason[anthBank[k]] = "ANTHROPIC 체크승인 및 계좌출금 동시 기록 중복 제외";
    }

    // 2~7 규칙
    for (let i = 0; i < n; i++) {
        if (autoStatus[i] !== "미분류") continue;
        const r = rawRows[i];
        const amt = r.금액;
        if (amt === 0) {
            autoStatus[i] = "오류보정제외";
            autoReason[i] = "금액 0원 의미 없는 거래";
            continue;
        }
        if (r.타입 === "수입" && amt < 0) {
            autoStatus[i] = "오류보정제외";
            autoReason[i] = "뱅샐 음수 수입 표기 오류(취소 환불)";
            continue;
        }
        if (r.타입 === "이체") {
            if (r.결제수단.includes("청약") && amt > 0) {
                autoStatus[i] = "저축투자";
                effCategory[i] = "저축/청약";
                autoReason[i] = "청약통장 저축 납입";
            } else if (r.대분류 === "내계좌이체" || r.대분류 === "카드대금") {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = r.내용.includes("KB카드")
                    ? "회사 법인카드(KB) 실비 정산 출금(개인 소비 무관)"
                    : `이중계산 방지(${r.대분류})`;
            } else if (r.대분류 === "이체" && r.내용.includes("쿠팡")) {
                if (includeCoupang) {
                    autoStatus[i] = "복구소비";
                    effCategory[i] = "온라인쇼핑";
                    autoReason[i] = amt < 0
                        ? "이체로 누락된 쿠팡 계좌이체 소비 복구"
                        : "쿠팡 계좌이체 환불 순액 상계";
                } else {
                    autoStatus[i] = amt > 0 ? "정산기타입금" : "기타이체확인";
                    autoReason[i] = "토글에 의해 쿠팡 계좌이체 소비 제외 중";
                }
            } else if (amt > 0) {
                autoStatus[i] = "정산기타입금";
                autoReason[i] = "더치페이 등 타인 이체 입금(수입 과대 방지)";
            } else {
                autoStatus[i] = "기타이체확인";
                autoReason[i] = "카카오페이 등 용도 미확인 출금 이체";
            }
            continue;
        }
        if (r.타입 === "수입") {
            if (r.내용.includes("굴비적금") || r.내용 === "저금" || r.내용 === "구자원") {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = "적금 · 본인계좌 내부 이동(수입 과대 방지)";
            } else {
                autoStatus[i] = "실질수입";
                autoReason[i] = "급여 또는 외부 수입";
            }
            continue;
        }
        if (r.타입 === "지출") {
            if (r.내용 === "구자원" || (r.대분류 === "금융" && r.내용.includes("구자원"))) {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = "본인 계좌 이체 오분류 제외";
            } else if (r.대분류 === "교통" && r.소분류 === "택시" && r.결제수단 === "카카오페이 간편결제") {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = "회사 법인카드(KB) 실비 정산 택시 제외";
            } else if (
                (r.소분류 === "증권/투자" && r.내용 !== "311254352287") ||
                r.내용.includes("굴비적금") ||
                r.내용.includes("핀트머니") ||
                r.내용.includes("핀트투자")
            ) {
                autoStatus[i] = "저축투자";
                effCategory[i] = "저축/투자";
                autoReason[i] = "적금 · 투자 계좌 자산 축적";
            } else if (r.대분류 === "금융" && r.소분류 === "카드") {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = "카드대금 출금 이중계산 제외";
            } else if (r.소분류 === "결제/충전" && r.내용.includes("충전")) {
                autoStatus[i] = "내부이동제외";
                autoReason[i] = "간편결제 머니 충전 이중계산 제외";
            } else {
                autoStatus[i] = "순수소비";
                autoReason[i] = "실제 소비 지출";
                if (r.내용 === "311254352287") {
                    effCategory[i] = "금융";
                    autoReason[i] = "신한 MY CAR 대출 원리금 상환 (사용자 확정)";
                } else if (r.내용 === "김주희") {
                    effCategory[i] = "가족/용돈";
                    autoReason[i] = "엄마 정기 용돈 (사용자 확정)";
                } else if (r.내용.startsWith("미래") && amt === -35571) {
                    effCategory[i] = "금융";
                    autoReason[i] = "미래에셋생명 보험료 자동 분류 교정";
                } else if (r.내용 === "박종선") {
                    effCategory[i] = "뷰티/미용";
                    autoReason[i] = "박종선 바버샵 정기 이용(사용자 확정)";
                }
                if (r.대분류 === "결혼" || isWeddingTx(r.날짜, r.내용, amt)) {
                    effCategory[i] = "결혼";
                    isEvent[i] = true;
                    autoReason[i] = "결혼식 시트 연동 자동 분류(결혼)";
                } else if (
                    (r.대분류 === "온라인쇼핑" && r.내용.toUpperCase().includes("META")) ||
                    (r.대분류 === "의료/건강" && Math.abs(amt) >= 250000) ||
                    r.내용.includes("한국장학재단") ||
                    (r.날짜 === "2026-06-18" && r.내용 === "이승희" && amt === -2200000) ||
                    (r.날짜 === "2026-06-17" && r.내용 === "김주희" && amt === -700000)
                ) {
                    isEvent[i] = true;
                    autoReason[i] = "비정기 대형 이벤트 소비(상단 토글 분리 가능)";
                }
            }
        }
    }

    return rawRows.map((r, i) => {
        const ov = isSafeKey(r.거래ID) ? ovMap[r.거래ID] : undefined;
        let st = autoStatus[i];
        let evt = isEvent[i];
        let reason = autoReason[i];
        let effCat = effCategory[i];
        if (ov && ov !== "auto") {
            if (ov === "결혼") {
                st = "순수소비";
                evt = true;
                effCat = "결혼";
            } else if (ov === "비정기이벤트") {
                st = "순수소비";
                evt = true;
            } else if (ov === "순수소비") {
                st = "순수소비";
                evt = false;
            } else if (ov === "저축투자") {
                st = "저축투자";
                evt = false;
                effCat = "저축/투자";
            } else {
                st = ov;
                evt = false;
            }
            reason = `사용자 수동 보정: ${ov}`;
        }
        return {
            ...r,
            월: r.날짜.slice(0, 7),
            정제구분: st,
            비정기이벤트: evt,
            실효대분류: effCat,
            정제사유: reason,
            수동보정여부: Boolean(ov && ov !== "auto")
        };
    });
}

export function summarizeMonth(rows, excludeEvents) {
    let rawExp = 0, rawInc = 0, salary = 0, realInc = 0;
    let pureExp = 0, recovExp = 0, eventExp = 0;
    let savingInv = 0, canceledAbs = 0, internalExp = 0;
    let transferIn = 0, transferOut = 0, kbOut = 0;

    const catTotals = new Map();
    const payTotals = new Map();

    for (const r of rows) {
        if (r.타입 === "지출") rawExp += -r.금액;
        if (r.타입 === "수입") {
            rawInc += r.금액;
            if (r.대분류 === "급여") salary += r.금액;
        }
        if (r.정제구분 === "실질수입") {
            realInc += r.금액;
        } else if (r.정제구분 === "순수소비") {
            const val = -r.금액;
            if (r.비정기이벤트) {
                eventExp += val;
                if (!excludeEvents) {
                    pureExp += val;
                    catTotals.set(r.실효대분류, (catTotals.get(r.실효대분류) || 0) + val);
                    payTotals.set(r.결제수단 || "미상", (payTotals.get(r.결제수단 || "미상") || 0) + val);
                }
            } else {
                pureExp += val;
                catTotals.set(r.실효대분류, (catTotals.get(r.실효대분류) || 0) + val);
                payTotals.set(r.결제수단 || "미상", (payTotals.get(r.결제수단 || "미상") || 0) + val);
            }
        } else if (r.정제구분 === "복구소비") {
            const val = -r.금액;
            recovExp += val;
            catTotals.set(r.실효대분류, (catTotals.get(r.실효대분류) || 0) + val);
            payTotals.set(r.결제수단 || "미상", (payTotals.get(r.결제수단 || "미상") || 0) + val);
        } else if (r.정제구분 === "저축투자") {
            savingInv += Math.abs(r.금액);
        } else if (r.정제구분 === "가승인취소상계" && r.금액 < 0) {
            canceledAbs += Math.abs(r.금액);
        } else if (r.정제구분 === "내부이동제외" && r.타입 === "지출") {
            internalExp += -r.금액;
        } else if (r.정제구분 === "정산기타입금") {
            transferIn += r.금액;
        } else if (r.정제구분 === "기타이체확인") {
            transferOut += -r.금액;
        }
        if (r.내용.includes("KB카드") && r.금액 < 0) kbOut += -r.금액;
    }

    const totalCons = pureExp + recovExp;
    const dailyCons = excludeEvents ? totalCons : totalCons - eventExp;
    const surplus = realInc - totalCons - savingInv;
    const savingRate = salary > 0 ? (savingInv / salary) * 100 : (realInc > 0 ? (savingInv / realInc) * 100 : 0);

    return {
        rawExp, rawInc, salary, realInc, totalCons, dailyCons,
        recovExp, eventExp, savingInv, canceledAbs, internalExp,
        transferIn, transferOut, kbOut, surplus, savingRate,
        catTotals, payTotals
    };
}

export function normalizeMerchantKey(name) {
    return String(name || "").trim().toLowerCase();
}

export function getCategoryRules(overrides) {
    const raw = overrides && overrides.__categoryRules;
    return Array.isArray(raw) ? raw.filter((r) => r && r.merchant && r.category) : [];
}

export function isManualTx(rawTx, overrides) {
    if (!rawTx) return false;
    const ov = overrides && isSafeKey(rawTx.거래ID) ? overrides[rawTx.거래ID] : undefined;
    return rawTx.수동분류 === true || Boolean(ov && ov !== "auto");
}

export function applyRuleToRows(rows, rule, respectManual, closedMonths = [], overrides = {}) {
    if (!rule || rule.enabled === false) return 0;
    const key = normalizeMerchantKey(rule.merchant);
    const closedSet = closedMonths instanceof Set ? closedMonths : new Set(Array.isArray(closedMonths) ? closedMonths : []);
    let changed = 0;
    for (const t of rows) {
        if (normalizeMerchantKey(t.내용) !== key) continue;
        if (closedSet.has(String(t.날짜 || "").slice(0, 7))) continue;
        if (respectManual && isManualTx(t, overrides)) continue;
        let dirty = false;
        if (t.대분류 !== rule.category) { t.대분류 = rule.category; dirty = true; }
        if (rule.tag) {
            const tags = Array.isArray(t.태그) ? t.태그 : [];
            if (!tags.includes(rule.tag)) { t.태그 = [...tags, rule.tag]; dirty = true; }
        }
        if (!t.확인완료) { t.확인완료 = true; dirty = true; }
        t.규칙분류 = true;
        if (dirty) changed++;
    }
    return changed;
}

export function applyAllRulesToRows(rows, overrides = {}, respectManual = true, closedMonths = []) {
    let changed = 0;
    for (const rule of getCategoryRules(overrides)) {
        if (rule.enabled !== false) changed += applyRuleToRows(rows, rule, respectManual, closedMonths, overrides);
    }
    return changed;
}

// 확인 필요 모아보기 사유 반환
export function getReviewReason(r) {
    if (r.확인완료 === true) return null;
    if (r.정제구분 === "기타이체확인") return "이체인지 소비인지 확인이 필요해요";
    if (r.정제구분 === "오류보정제외") return "금액이나 구분에 오류가 있어 보여요";
    if ((r.정제구분 === "순수소비" || r.정제구분 === "복구소비") && r.실효대분류 === "미분류") return "카테고리가 정해지지 않았어요";
    return null;
}

// CSV 파서 (RFC 4180 호환)
export function parseCsvText(text) {
    const rows = [];
    let row = [], cell = "", inQuotes = false;
    const clean = text.replace(/^\uFEFF/, "");
    for (let i = 0; i < clean.length; i++) {
        const ch = clean[i];
        const next = clean[i + 1];
        if (inQuotes) {
            if (ch === '"' && next === '"') { cell += '"'; i++; }
            else if (ch === '"') inQuotes = false;
            else cell += ch;
        } else {
            if (ch === '"') inQuotes = true;
            else if (ch === ",") { row.push(cell); cell = ""; }
            else if (ch === "\n" || ch === "\r") {
                if (ch === "\r" && next === "\n") i++;
                row.push(cell);
                if (row.some((c) => c.trim() !== "")) rows.push(row);
                row = []; cell = "";
            } else cell += ch;
        }
    }
    row.push(cell);
    if (row.some((c) => c.trim() !== "")) rows.push(row);
    return rows;
}

export function rowsToTransactions(matrix, xlsxLib = null) {
    if (!matrix.length) return [];
    const headers = matrix[0].map((h) => String(h ?? "").trim());
    const colIdx = (name) => headers.findIndex((h) => h === name || h.includes(name));
    const idx = {
        날짜: colIdx("날짜"),
        시간: colIdx("시간"),
        타입: colIdx("타입"),
        대분류: colIdx("대분류"),
        소분류: colIdx("소분류"),
        내용: colIdx("내용"),
        금액: colIdx("금액"),
        화폐: colIdx("화폐"),
        결제수단: colIdx("결제수단"),
        메모: colIdx("메모")
    };
    if (idx.날짜 < 0 || idx.금액 < 0 || idx.내용 < 0) {
        throw new Error("뱅크샐러드 '가계부 내역' 컬럼(날짜, 금액, 내용 등)을 찾을 수 없습니다.");
    }
    const out = [];
    for (let i = 1; i < matrix.length; i++) {
        const r = matrix[i];
        const d = normalizeDateStr(r[idx.날짜], xlsxLib);
        if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) continue;
        out.push({
            날짜: d,
            시간: idx.시간 >= 0 ? normalizeTimeStr(r[idx.시간]) : "00:00",
            타입: idx.타입 >= 0 ? String(r[idx.타입] ?? "").trim() : "지출",
            대분류: idx.대분류 >= 0 ? String(r[idx.대분류] ?? "미분류").trim() : "미분류",
            소분류: idx.소분류 >= 0 ? String(r[idx.소분류] ?? "미분류").trim() : "미분류",
            내용: String(r[idx.내용] ?? "").trim(),
            금액: parseAmount(r[idx.금액]),
            화폐: idx.화폐 >= 0 ? String(r[idx.화폐] ?? "KRW").trim() : "KRW",
            결제수단: idx.결제수단 >= 0 ? String(r[idx.결제수단] ?? "").trim() : "",
            메모: idx.메모 >= 0 ? String(r[idx.메모] ?? "").trim() : ""
        });
    }
    return assignTxIds(out, xlsxLib);
}

export function parseBankSaladStatusSheet(ws, xlsxLib) {
    const lib = xlsxLib || (typeof globalThis !== "undefined" ? globalThis.XLSX : null);
    if (!lib) throw new Error("엑셀 읽기 도구를 찾을 수 없어요.");
    const matrix = lib.utils.sheet_to_json(ws, { header: 1, raw: true });
    const assets = [];
    let curCat = "";
    let mode = "";
    const investments = [];
    const insurances = [];
    const loans = [];
    for (const row of matrix) {
        const b = String(row[1] ?? "").trim();
        if (b.includes("3.재무현황")) { mode = "asset"; continue; }
        if (b.includes("4.보험현황")) { mode = "ins"; continue; }
        if (b.includes("5.투자현황")) { mode = "inv"; continue; }
        if (b.includes("6.대출현황")) { mode = "loan"; continue; }

        if (mode === "asset") {
            if (b === "총자산" || b === "순자산" || b === "항목") continue;
            if (b) curCat = b;
            const name = String(row[2] ?? "").trim();
            if (name && curCat) assets.push({ 분류: curCat, 상품명: name, 금액: parseAmount(row[4]) });
        } else if (mode === "ins") {
            if (!b || b === "금융사" || b === "총계") continue;
            insurances.push({
                금융사: b,
                보험명: String(row[2] ?? "").trim(),
                계약상태: String(row[4] ?? "").trim(),
                총납입금: parseAmount(row[5]),
                계약일자: fmtDateDot(normalizeDateStr(row[6], lib)),
                만기일자: fmtDateDot(normalizeDateStr(row[7], lib))
            });
        } else if (mode === "inv") {
            if (!b || b === "투자상품종류" || b === "총계") continue;
            investments.push({
                종류: b,
                금융사: String(row[2] ?? "").trim(),
                상품명: String(row[3] ?? "").trim(),
                투자원금: parseAmount(row[5]),
                평가금액: parseAmount(row[6]),
                수익률: Number(row[7]) || 0
            });
        } else if (mode === "loan") {
            if (!b || b === "대출종류" || b === "총계") continue;
            loans.push({
                대출종류: b,
                금융사: String(row[2] ?? "").trim(),
                상품명: String(row[3] ?? "").trim(),
                대출원금: parseAmount(row[5]),
                대출잔액: parseAmount(row[6]),
                대출금리: Number(row[7]) || 0,
                대출신규일: fmtDateDot(normalizeDateStr(row[8], lib)),
                대출만기일: fmtDateDot(normalizeDateStr(row[9], lib))
            });
        }
    }
    const today = new Date();
    const dateStr = `${today.getFullYear()}.${String(today.getMonth() + 1).padStart(2, "0")}.${String(today.getDate()).padStart(2, "0")}`;
    return {
        customer: { 기준일: dateStr },
        assets,
        insurances,
        investments,
        loans
    };
}

// XLSX 버퍼에서 가계부 내역과 뱅샐현황 시트를 한 번에 파싱
export function parseXlsxBuffer(arrayBuffer, xlsxLib) {
    const lib = xlsxLib || (typeof globalThis !== "undefined" ? globalThis.XLSX : null);
    if (!lib) throw new Error("엑셀 읽기 도구를 불러오지 못했어요. 인터넷 연결을 확인하거나 CSV 파일로 다시 올려 주세요.");
    const wb = lib.read(arrayBuffer, { type: "array" });
    if (!wb || !Array.isArray(wb.SheetNames) || !wb.SheetNames.length) {
        throw new Error("엑셀 파일 안에 시트가 없어요.");
    }
    const ledgerSheetName = wb.SheetNames.find((s) => s.includes("가계부")) || wb.SheetNames[wb.SheetNames.length - 1];
    const matrix = lib.utils.sheet_to_json(wb.Sheets[ledgerSheetName], { header: 1, raw: true });
    const parsedTxs = rowsToTransactions(matrix, lib);
    const statusSheetName = wb.SheetNames.find((s) => s.includes("뱅샐현황"));
    const newStatus = statusSheetName ? parseBankSaladStatusSheet(wb.Sheets[statusSheetName], lib) : null;
    return { parsedTxs, newStatus, sheetNames: wb.SheetNames };
}

// 레거시 HH:MM:SS 거래ID와 신규 HH:MM 거래ID를 동일 기준으로 비교하기 위한 정규화 호환 키 목록
function buildCanonicalKeyParts(r) {
    const d = normalizeDateStr(r.날짜);
    const t = String(normalizeTimeStr(r.시간) || "").slice(0, 5);
    const tp = String(r.타입 ?? "").trim();
    const amt = parseAmount(r.금액);
    const desc = String(r.내용 ?? "").trim();
    const pay = String(r.결제수단 ?? "").trim();
    return { d, t, tp, amt, desc, pay, base: `${d}|${t}|${tp}|${amt}|${desc}|${pay}` };
}

function hhmmToMins(hhmm) {
    const m = String(hhmm || "").match(/^(\d{2}):(\d{2})$/);
    return m ? (Number(m[1]) * 60 + Number(m[2])) % 1440 : null;
}

function minsToHhmm(totalMin) {
    const v = ((totalMin % 1440) + 1440) % 1440;
    return `${String(Math.floor(v / 60)).padStart(2, "0")}:${String(v % 60).padStart(2, "0")}`;
}

function buildCanonicalKeySet(rows) {
    const counter = new Map();
    const keys = new Set();
    for (const r of rows) {
        const { base } = buildCanonicalKeyParts(r);
        const occ = (counter.get(base) || 0) + 1;
        counter.set(base, occ);
        keys.add(`${base}|${occ}`);
    }
    return keys;
}

// 수동 업로드와 메일 자동 수신이 공유하는 사전 점검 요약 계산
export function inspectUploadRows(parsedTxs, existingTxs, overrides = {}, includeCoupang = true, closedMonths = []) {
    const safeExisting = Array.isArray(existingTxs) ? existingTxs : [];
    const safeParsed = Array.isArray(parsedTxs) ? parsedTxs : [];
    const existingIds = new Set(safeExisting.map((r) => r.거래ID));
    const existingCanonical = buildCanonicalKeySet(safeExisting);
    // 과거 +1분 반올림으로 저장된 기존 거래(prev_min = (new_min + 1) % 1440)를 1:1 소비 매칭으로 흡수
    const legacyPlusOnePool = new Map();
    for (const r of safeExisting) {
        const p = buildCanonicalKeyParts(r);
        legacyPlusOnePool.set(p.base, (legacyPlusOnePool.get(p.base) || 0) + 1);
    }
    const existingLoose = new Set(safeExisting.map((r) => `${r.날짜}|${r.금액}|${r.내용}`));
    const parsedCounter = new Map();
    const exactMatchedParsedBases = new Set();
    // 1차로 정확 거래ID 및 0분 차이 정규화 키가 일치하는 기존 행의 소비량을 먼저 차감
    const prePassFlags = safeParsed.map((r) => {
        const p = buildCanonicalKeyParts(r);
        const occ = (parsedCounter.get(p.base) || 0) + 1;
        parsedCounter.set(p.base, occ);
        const canonKey = `${p.base}|${occ}`;
        if (existingIds.has(r.거래ID) || existingCanonical.has(canonKey)) {
            const avail = legacyPlusOnePool.get(p.base) || 0;
            if (avail > 0) legacyPlusOnePool.set(p.base, avail - 1);
            exactMatchedParsedBases.add(p.base);
            return true;
        }
        return false;
    });
    const newRows = safeParsed.filter((r, idx) => {
        if (prePassFlags[idx]) return false;
        const p = buildCanonicalKeyParts(r);
        const mins = hhmmToMins(p.t);
        if (mins !== null) {
            const plusOneTime = minsToHhmm(mins + 1);
            const plusOneBase = `${p.d}|${plusOneTime}|${p.tp}|${p.amt}|${p.desc}|${p.pay}`;
            const avail = legacyPlusOnePool.get(plusOneBase) || 0;
            if (avail > 0) {
                legacyPlusOnePool.set(plusOneBase, avail - 1);
                return false;
            }
        }
        return true;
    });
    const dupCount = safeParsed.length - newRows.length;
    const looseDupCount = newRows.filter((r) => existingLoose.has(`${r.날짜}|${r.금액}|${r.내용}`)).length;
    const dupSuspectTotal = dupCount + looseDupCount;
    const monthsFound = Array.from(new Set(safeParsed.map((r) => String(r.날짜 || "").slice(0, 7)).filter((m) => /^\d{4}-\d{2}$/.test(m)))).sort();

    // 원본을 건드리지 않고 사본에만 분류 규칙을 시뮬레이션
    const simRows = newRows.map((r) => ({ ...r, 태그: Array.isArray(r.태그) ? r.태그.slice() : [] }));
    const ruleMatchedCnt = applyAllRulesToRows(simRows, overrides, true, closedMonths);
    const simClassified = classifyAll(simRows, {}, includeCoupang);
    const unclassCount = simClassified.filter((r) => r.실효대분류 === "미분류").length;
    const reviewCount = simClassified.filter((r) => Boolean(getReviewReason(r))).length;

    return {
        newRows,
        dupCount,
        looseDupCount,
        dupSuspectTotal,
        unclassCount,
        reviewCount,
        ruleMatchedCnt,
        totalRows: safeParsed.length,
        monthsFound
    };
}

// 입주 자금 트래커 연월 문자열 안전 추출 (index.html과 동일한 KST +9h 보정)
export function getSafeTrackerMonth(m) {
    if (!m) return "";
    if (typeof m === "string" && m.includes("T")) {
        const d = new Date(m);
        if (!Number.isNaN(d.getTime())) {
            const kst = new Date(d.getTime() + 9 * 60 * 60 * 1000);
            return `${kst.getUTCFullYear()}-${String(kst.getUTCMonth() + 1).padStart(2, "0")}`;
        }
    }
    const s = String(m).trim();
    const match = s.match(/^(\d{4})[.\-/](\d{1,2})/);
    if (match) return `${match[1]}-${match[2].padStart(2, "0")}`;
    return s.slice(0, 7);
}

function trackerMonthDiff(m1, m2) {
    const [y1, mo1] = String(m1).split("-").map(Number);
    const [y2, mo2] = String(m2).split("-").map(Number);
    return (y2 - y1) * 12 + (mo2 - mo1);
}

function trackerAddMonths(mStr, n) {
    const [y, mo] = String(mStr).split("-").map(Number);
    const d = new Date(y, mo - 1 + n, 1);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}

// 가계부 금융 총자산 → 입주 자금 트래커 '자원' 월말 스냅샷 동기화 계획 생성 (멱등 · 예인 기록 보존)
export function buildTrackerSyncPlan({ baseJawon = 0, records = [], targetMonth, targetAsset = 0 }) {
    const ym = getSafeTrackerMonth(targetMonth);
    if (!/^\d{4}-\d{2}$/.test(ym)) {
        throw new Error("올바른 기준 연월(YYYY-MM)을 찾지 못했어요.");
    }
    const safeTarget = Math.round(Number(targetAsset) || 0);
    const safeBase = Math.round(Number(baseJawon) || 0);
    const safeRecords = Array.isArray(records) ? records : [];
    const syncTag = `[가계부 ${ym.replace("-", ".")}]`;

    // 같은 기준월의 기존 가계부 자동 연동 기록만 제거해 재동기화 중복 적재를 원천 방지
    const kept = safeRecords.filter((r) => {
        if (!r || r.person !== "자원") return true;
        const memo = String(r.memo || "");
        return !memo.includes(syncTag);
    });

    const jawonKept = kept.filter((r) => r && r.person === "자원");
    const prevAsset = safeBase + jawonKept.reduce((s, r) => s + (parseInt(r.amount, 10) || 0), 0);
    const months = jawonKept
        .map((r) => getSafeTrackerMonth(r.month))
        .filter((m) => /^\d{4}-\d{2}$/.test(m))
        .sort();
    const latestMonth = months.length ? months[months.length - 1] : null;

    const rawGap = latestMonth ? trackerMonthDiff(latestMonth, ym) : 1;
    const gap = rawGap > 1 ? rawGap : 1;
    const totalDiff = safeTarget - prevAsset;
    const added = [];
    const nowId = Date.now();

    if (gap <= 1) {
        added.push({
            id: nowId,
            month: ym,
            amount: totalDiff,
            person: "자원",
            memo: `${totalDiff >= 0 ? "월간 자산 저축" : "월간 자산 감소"} ${syncTag}`
        });
    } else {
        const avgDiff = Math.round(totalDiff / gap);
        let accumulated = 0;
        for (let step = 1; step <= gap; step++) {
            const monthItem = trackerAddMonths(latestMonth, step);
            const isLast = step === gap;
            const stepAmount = isLast ? (totalDiff - accumulated) : avgDiff;
            accumulated += stepAmount;
            added.push({
                id: nowId + step,
                month: monthItem,
                amount: stepAmount,
                person: "자원",
                memo: `${gap}개월 평균 ${totalDiff >= 0 ? "저축" : "변동"} (${step}/${gap}) ${syncTag}`
            });
        }
    }

    return {
        nextRecords: [...kept, ...added],
        prevAsset,
        targetAsset: safeTarget,
        totalDiff,
        gap,
        targetMonth: ym,
        addedCount: added.length
    };
}
