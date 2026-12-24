import { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import {
  Upload, FileSpreadsheet, Search, Download, AlertTriangle,
  CheckCircle2, CircleHelp, Settings2, Package, Lock, Unlock
} from "lucide-react";
import { Analytics } from "@vercel/analytics/react";

type Field =
  | "invoice" | "date" | "recipient" | "address" | "zip"
  | "box" | "qty" | "shippingFee" | "workFee" | "remoteFee";

type Issue = {
  row: number;
  invoice: string;
  recipient: string;
  address: string;
  box: string;
  types: string[];
  charged: number;
  expected: number;
  excess: number;
  detail: string;
  confidence: "높음" | "검토 필요";
};

const FIELD_LABELS: Record<Field, string> = {
  invoice: "송장번호",
  date: "출고일",
  recipient: "수취인",
  address: "수취인 주소",
  zip: "우편번호",
  box: "박스 규격",
  qty: "수량",
  shippingFee: "청구 택배비",
  workFee: "청구 작업비",
  remoteFee: "도서산간 할증료",
};

const ALIASES: Record<Field, string[]> = {
  invoice: ["송장번호", "운송장번호", "운송장", "invoice", "tracking"],
  date: ["출고일", "발송일", "배송일", "작업일", "date"],
  recipient: ["수취인", "받는사람", "수령인", "수취인명", "recipient"],
  address: ["주소", "배송지", "수취인주소", "배송주소", "address"],
  zip: ["우편번호", "우편", "zipcode", "zip"],
  box: ["박스규격", "박스사이즈", "박스타입", "포장규격", "규격", "box"],
  qty: ["수량", "건수", "출고수량", "qty"],
  shippingFee: ["택배비", "배송비", "운임", "택배운임", "shippingfee"],
  workFee: ["작업비", "출고비", "물류비", "출고작업비", "workfee"],
  remoteFee: ["도서산간", "제주할증", "지역할증", "도서산간비", "remote"],
};

const EMPTY_MAP: Record<Field, string> = {
  invoice: "", date: "", recipient: "", address: "", zip: "",
  box: "", qty: "", shippingFee: "", workFee: "", remoteFee: "",
};

const INITIAL_RATES = {
  work: 500,
  tiny: 2500,
  small: 2800,
  medium: 3200,
  large: 4000,
  special: 6000,
  remote: 3000,
  extraPack: 500,
};

const REQUIRED_FIELDS: Field[] = ["date", "recipient", "address", "box", "shippingFee", "workFee"];

const UNLOCK_CODE = "3PL2701PRO3284";
const KAKAO_CHANNEL_URL = "https://open.kakao.com/o/sxoAMI2i";

function normalize(value: unknown) {
  return String(value ?? "").trim().replace(/\s+/g, "").toLowerCase();
}

function numberValue(value: unknown): number {
  if (typeof value === "number") return value;
  const parsed = Number(String(value ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(parsed) ? parsed : 0;
}

function money(value: number) {
  return `${Math.round(value).toLocaleString("ko-KR")}원`;
}

function detectColumns(headers: string[]): Record<Field, string> {
  const result = { ...EMPTY_MAP };
  const used = new Set<string>();
  const normalized = headers.map((raw) => ({ raw, norm: normalize(raw) }));

  // 1차: 열 이름이 별칭과 정확히 일치하는 경우 우선 매핑
  (Object.keys(ALIASES) as Field[]).forEach((field) => {
    const found = normalized.find(
      (h) => !used.has(h.raw) && ALIASES[field].some((a) => normalize(a) === h.norm)
    );
    if (found) {
      result[field] = found.raw;
      used.add(found.raw);
    }
  });

  // 2차: 정확히 일치한 열이 없던 필드만 부분 일치로 매핑 (가장 긴 별칭 우선)
  (Object.keys(ALIASES) as Field[]).forEach((field) => {
    if (result[field]) return;
    let bestRaw = "";
    let bestLen = 0;
    for (const h of normalized) {
      if (used.has(h.raw)) continue;
      for (const alias of ALIASES[field]) {
        const a = normalize(alias);
        if (a.length < 2 || !h.norm.includes(a)) continue;
        if (a.length > bestLen) {
          bestRaw = h.raw;
          bestLen = a.length;
        }
      }
    }
    if (bestRaw) {
      result[field] = bestRaw;
      used.add(bestRaw);
    }
  });

  return result;
}

function makeSample() {
  const headers = [
    "출고일", "송장번호", "수취인", "수취인주소", "우편번호",
    "박스규격", "수량", "청구택배비", "청구작업비", "도서산간할증료",
  ];
  const rows = [
    ["2026-12-01", "11100001", "김민수", "서울 강남구 테헤란로 10", "06234", "소", 1, 3500, 500, 0],
    ["2026-12-01", "11100002", "이서연", "경기 수원시 영통구 20", "16500", "중", 1, 3200, 500, 0],
    ["2026-12-01", "11100003", "박지훈", "제주 제주시 중앙로 30", "63100", "소", 1, 5800, 500, 3000],
    ["2026-12-01", "11100004", "최유진", "서울 마포구 월드컵로 40", "03900", "대", 1, 4000, 500, 0],
    ["2026-12-01", "11100005", "최유진", "서울 마포구 월드컵로 40", "03900", "대", 1, 4000, 500, 0],
  ];
  return { headers, rows };
}

export default function App() {
  const [rates, setRates] = useState(INITIAL_RATES);
  const [remotePrefixes, setRemotePrefixes] = useState("63,69");
  const [headers, setHeaders] = useState<string[]>([]);
  const [rawRows, setRawRows] = useState<Record<string, unknown>[]>([]);
  const [mapping, setMapping] = useState(EMPTY_MAP);
  const [fileName, setFileName] = useState("");
  const [issues, setIssues] = useState<Issue[]>([]);
  const [analyzed, setAnalyzed] = useState(false);
  const [error, setError] = useState("");
  const [unlocked, setUnlocked] = useState(false);
  const [unlockInput, setUnlockInput] = useState("");

  const fields = Object.keys(FIELD_LABELS) as Field[];

  function loadRows(fileHeaders: string[], rows: Record<string, unknown>[], name: string) {
    setHeaders(fileHeaders);
    setRawRows(rows);
    setMapping(detectColumns(fileHeaders));
    setFileName(name);
    setIssues([]);
    setAnalyzed(false);
    setError("");
  }

  async function handleFile(file?: File) {
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, {
        defval: "",
        raw: false,
      });
      if (!data.length) throw new Error("파일에 읽을 수 있는 데이터가 없습니다.");
      const fileHeaders = Object.keys(data[0]);
      loadRows(fileHeaders, data, file.name);
    } catch (e) {
      setError(e instanceof Error ? e.message : "파일을 읽지 못했습니다.");
    }
  }

  function loadSample() {
    const sample = makeSample();
    const rows = sample.rows.map((row) =>
      Object.fromEntries(sample.headers.map((header, i) => [header, row[i]]))
    );
    loadRows(sample.headers, rows, "3PL_샘플_정산서.xlsx");
  }

  function analyze() {
    setError("");
    const missing = REQUIRED_FIELDS.filter((field) => !mapping[field]);
    if (missing.length) {
      setError(`필수 컬럼을 매핑해 주세요: ${missing.map((f) => FIELD_LABELS[f]).join(", ")}`);
      return;
    }

    const prefixes = remotePrefixes
      .split(",")
      .map((p) => p.trim())
      .filter(Boolean);

    // 합포장 그룹: 동일 출고일·수채인·주소는 두 번째 행부터 묶음 배송으로 간주
    const bundleKeyOf = (raw: Record<string, unknown>) => {
      const get = (field: Field) => (mapping[field] ? raw[mapping[field]] : "");
      return [normalize(get("date")), normalize(get("recipient")), normalize(get("address"))].join("|");
    };
    const bundleCounts = new Map<string, number>();
    const bundleOccurrence = rawRows.map((raw) => {
      const key = bundleKeyOf(raw);
      const occurrence = bundleCounts.get(key) || 0;
      bundleCounts.set(key, occurrence + 1);
      return occurrence;
    });

    const parsed = rawRows.map((raw, index) => {
      const get = (field: Field) => (mapping[field] ? raw[mapping[field]] : "");

      const zip = normalize(get("zip"));
      const box = String(get("box") || "").trim();
      const qty = Math.max(1, numberValue(get("qty")) || 1);
      const shippingFee = numberValue(get("shippingFee"));
      const workFee = numberValue(get("workFee"));
      const remoteFee = numberValue(get("remoteFee"));
      const boxKey =
        box.includes("극소") ? "tiny" :
        box.includes("소") ? "small" :
        box.includes("중") ? "medium" :
        box.includes("대") ? "large" :
        box.includes("이형") ? "special" : "";

      const baseShipping = boxKey
        ? rates[boxKey as keyof typeof rates] * qty
        : 0;
      const expectedRemote = prefixes.some((p) => zip.startsWith(p))
        ? rates.remote * qty
        : 0;
      const occurrence = bundleOccurrence[index];
      const bundled = occurrence > 0;
      let expectedWork = rates.work * qty;
      if (bundled) {
        expectedWork = rates.extraPack * qty;
      } else if (qty > 1) {
        expectedWork += rates.extraPack * (qty - 1);
      }

      return {
        row: index + 2,
        invoice: String(get("invoice") || ""),
        date: String(get("date") || ""),
        recipient: String(get("recipient") || ""),
        address: String(get("address") || ""),
        zip,
        box,
        qty,
        bundled,
        shippingFee,
        workFee,
        remoteFee,
        baseShipping,
        expectedRemote,
        expectedWork,
        expectedTotal: baseShipping + expectedRemote + expectedWork,
        chargedTotal: shippingFee + workFee + remoteFee,
      };
    });

    const result: Issue[] = [];

    parsed.forEach((r, index) => {
      const types: string[] = [];
      const details: string[] = [];
      const excess = Math.max(0, r.chargedTotal - r.expectedTotal);
      let confidence: Issue["confidence"] = "높음";

      if (!r.baseShipping) {
        if (!r.box) {
          details.push("박스 규격이 비어 있어 택배 단가를 비교할 수 없습니다.");
        } else {
          details.push("등록되지 않은 박스 규격입니다. 계약 단가표를 확인하세요.");
        }
        confidence = "검토 필요";
      } else if (r.shippingFee > r.baseShipping) {
        types.push("택배 단가 초과");
        details.push(`계약 택배비 ${money(r.baseShipping)} / 청구 택배비 ${money(r.shippingFee)}`);
      }

      if (r.workFee > r.expectedWork) {
        types.push("작업비 초과");
        details.push(`계약 작업비 ${money(r.expectedWork)} / 청구 작업비 ${money(r.workFee)}`);
      }

      const isRemote = prefixes.some((p) => r.zip.startsWith(p));
      if (!isRemote && r.remoteFee > 0) {
        types.push("도서산간 할증 오적용");
        details.push(`일반 지역으로 설정한 우편번호에 할증료 ${money(r.remoteFee)} 청구`);
      } else if (isRemote && r.remoteFee < r.expectedRemote) {
        types.push("도서산간 할증 부족 청구");
        details.push(`설정 기준 할증료 ${money(r.expectedRemote)} / 청구 ${money(r.remoteFee)}`);
      }

      if (r.bundled) {
        types.push("합포장 중복 청구 의심");
        details.push("동일 출고일·수취인·주소가 반복됩니다. 실제 별도 주문인지 확인하세요.");
        confidence = "검토 필요";
      }

      if (types.length || details.length) {
        result.push({
          row: r.row,
          invoice: r.invoice,
          recipient: r.recipient,
          address: r.address,
          box: r.box,
          types,
          charged: r.chargedTotal,
          expected: r.expectedTotal,
          excess,
          detail: details.join(" / "),
          confidence,
        });
      }
    });

    setIssues(result);
    setAnalyzed(true);
  }

  function handleUnlockInput(value: string) {
    setUnlockInput(value);
    if (value.trim() === UNLOCK_CODE) setUnlocked(true);
  }

  const totalExcess = useMemo(
    () => issues.reduce((sum, issue) => sum + issue.excess, 0),
    [issues]
  );
  const confirmedCount = issues.filter((i) => i.confidence === "높음").length;
  const duplicateCount = issues.filter((i) => i.types.includes("합포장 중복 청구 의심")).length;

  function downloadReport() {
    const data = issues.map((i) => ({
      원본행: i.row,
      송장번호: i.invoice,
      수취인: i.recipient,
      주소: i.address,
      박스규격: i.box,
      탐지유형: i.types.join(", "),
      청구금액: i.charged,
      계약기준금액: i.expected,
      과다청구추정액: i.excess,
      신뢰도: i.confidence,
      확인사항: i.detail,
    }));
    const sheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, "이의제기 검토");
    XLSX.writeFile(workbook, "3PL_과다청구_검토리포트.xlsx");
  }

  return (
    <main className="min-h-screen bg-slate-50 text-slate-900">
      <div className="mx-auto max-w-7xl px-4 py-8 sm:px-6">
        <header className="mb-8 flex flex-col justify-between gap-4 sm:flex-row sm:items-center">
          <div>
            <div className="mb-2 flex items-center gap-2 text-sm font-semibold text-blue-700">
              <Package size={18} /> LOGISTICS AUDIT
            </div>
            <h1 className="text-3xl font-bold tracking-tight">3PL 정산 검증</h1>
            <p className="mt-2 text-sm text-slate-500">
              정산서 업로드 한 번으로 물류비 과다 청구를 찾아보세요.
            </p>
          </div>
          <div className="flex items-center gap-2 rounded-xl border bg-white px-4 py-3 text-xs text-slate-500">
            <CheckCircle2 className="text-emerald-600" size={16} />
            브라우저 내 파일 처리
          </div>
        </header>

        <section className="mb-6 grid gap-4 md:grid-cols-3">
          <div className="rounded-2xl border bg-white p-5">
            <p className="text-sm text-slate-500">탐지된 검토 항목</p>
            <p className="mt-2 text-3xl font-bold">
              {analyzed ? issues.length.toLocaleString() : "—"}
              <span className="ml-1 text-base font-medium">건</span>
            </p>
          </div>
          <div className="rounded-2xl border bg-white p-5">
            <p className="text-sm text-slate-500">과다 청구 추정 금액</p>
            <p className="mt-2 text-3xl font-bold text-rose-600">{analyzed ? money(totalExcess) : "—"}</p>
          </div>
          <div className="rounded-2xl border bg-white p-5">
            <p className="text-sm text-slate-500">중복 청구 의심</p>
            <p className="mt-2 text-3xl font-bold">
              {analyzed ? duplicateCount.toLocaleString() : "—"}
              <span className="ml-1 text-base font-medium">건</span>
            </p>
          </div>
        </section>

        <div className="grid gap-6 lg:grid-cols-[340px_1fr]">
          <aside className="space-y-6">
            <section className="rounded-2xl border bg-white p-5">
              <div className="mb-4 flex items-center gap-2 font-semibold">
                <Settings2 size={18} /> 내 계약 단가표
              </div>
              <div className="space-y-3">
                {([
                  ["work", "기본 출고 작업비"],
                  ["tiny", "극소 박스 택배비"],
                  ["small", "소 박스 택배비"],
                  ["medium", "중 박스 택배비"],
                  ["large", "대 박스 택배비"],
                  ["special", "이형 박스 택배비"],
                  ["remote", "도서산간 추가 할증"],
                  ["extraPack", "합포장 추가 작업비"],
                ] as const).map(([key, label]) => (
                  <label key={key} className="block">
                    <span className="mb-1 block text-xs text-slate-500">{label}</span>
                    <div className="relative">
                      <input
                        type="number"
                        min="0"
                        value={rates[key]}
                        onChange={(e) => setRates({ ...rates, [key]: Number(e.target.value) })}
                        className="w-full rounded-lg border px-3 py-2 pr-10 text-sm outline-none focus:border-blue-500"
                      />
                      <span className="absolute right-3 top-2 text-sm text-slate-400">원</span>
                    </div>
                  </label>
                ))}
              </div>
              <div className="mt-4 border-t pt-4">
                <label className="mb-1 block text-xs text-slate-500">
                  도서산간 우편번호 앞자리 (쉼표로 구분)
                </label>
                <input
                  value={remotePrefixes}
                  onChange={(e) => setRemotePrefixes(e.target.value)}
                  className="w-full rounded-lg border px-3 py-2 text-sm outline-none focus:border-blue-500"
                  placeholder="예: 63,69"
                />
                <p className="mt-2 text-xs leading-5 text-amber-700">
                  실제 계약 및 배송사 기준에 맞는 우편번호 목록으로 교체하세요.
                </p>
              </div>
            </section>

            <section className="rounded-2xl border bg-white p-5">
              <div className="mb-4 flex items-center gap-2 font-semibold">
                <Upload size={18} /> 정산서 업로드
              </div>
              <label className="flex cursor-pointer flex-col items-center rounded-xl border-2 border-dashed border-slate-200 px-4 py-8 text-center transition hover:border-blue-400 hover:bg-blue-50/40">
                <FileSpreadsheet size={30} className="mb-3 text-emerald-600" />
                <span className="text-sm font-semibold">엑셀 또는 CSV 선택</span>
                <span className="mt-1 text-xs text-slate-400">.xlsx / .xls / .csv</span>
                <input
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  className="hidden"
                  onChange={(e) => handleFile(e.target.files?.[0])}
                />
              </label>
              <button
                onClick={loadSample}
                className="mt-3 w-full rounded-lg border px-3 py-2 text-sm font-medium hover:bg-slate-50"
              >
                샘플 데이터로 테스트
              </button>
              {fileName && (
                <div className="mt-3 flex items-center gap-2 rounded-lg bg-emerald-50 p-3 text-xs text-emerald-800">
                  <FileSpreadsheet size={16} /> <span className="truncate">{fileName}</span>
                </div>
              )}
            </section>
          </aside>

          <div className="space-y-6">
            {headers.length > 0 && (
              <section className="rounded-2xl border bg-white p-5">
                <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="font-semibold">컬럼 자동 매핑 확인</h2>
                    <p className="mt-1 text-xs text-slate-500">파일의 열 이름을 확인하고 필요한 항목을 연결하세요.</p>
                  </div>
                  <span className="rounded-full bg-blue-50 px-3 py-1 text-xs font-medium text-blue-700">
                    {headers.length}개 컬럼 인식
                  </span>
                </div>
                <div className="grid gap-3 sm:grid-cols-2">
                  {fields.map((field) => (
                    <label key={field} className="block">
                      <span className="mb-1 block text-xs font-medium text-slate-600">
                        {FIELD_LABELS[field]}
                        {REQUIRED_FIELDS.includes(field) && (
                          <span className="ml-1 text-rose-500">*</span>
                        )}
                      </span>
                      <select
                        value={mapping[field]}
                        onChange={(e) => setMapping({ ...mapping, [field]: e.target.value })}
                        className="w-full rounded-lg border bg-white px-3 py-2 text-sm"
                      >
                        <option value="">매핑 안 함</option>
                        {headers.map((header) => (
                          <option key={header} value={header}>{header}</option>
                        ))}
                      </select>
                    </label>
                  ))}
                </div>
                <button
                  onClick={analyze}
                  className="mt-5 flex w-full items-center justify-center gap-2 rounded-xl bg-blue-600 px-4 py-3 text-sm font-semibold text-white hover:bg-blue-700"
                >
                  <Search size={17} /> 과다 청구 분석하기
                </button>
                {error && <p className="mt-3 text-sm text-rose-600">{error}</p>}
              </section>
            )}

            {analyzed && (
              <section className="overflow-hidden rounded-2xl border bg-white">
                <div className="flex flex-wrap items-center justify-between gap-3 border-b p-5">
                  <div>
                    <h2 className="font-semibold">검증 결과</h2>
                    <p className="mt-1 text-xs text-slate-500">
                      확정이 아닌 계약 기준상 검토가 필요한 항목입니다.
                    </p>
                  </div>
                  <button
                    onClick={downloadReport}
                    disabled={issues.length === 0 || !unlocked}
                    title={unlocked ? undefined : "잠금 해제 후 사용할 수 있습니다."}
                    className="flex items-center gap-2 rounded-lg bg-slate-900 px-4 py-2 text-sm font-semibold text-white hover:bg-slate-700 disabled:cursor-not-allowed disabled:opacity-40"
                  >
                    {unlocked ? <Download size={16} /> : <Lock size={16} />} 이의제기 검토 엑셀
                  </button>
                </div>

                <div className="grid gap-3 border-b bg-slate-50 p-4 sm:grid-cols-2">
                  <div className="flex items-center gap-2 text-xs text-slate-600">
                    <AlertTriangle size={15} className="text-rose-500" />
                    단가 초과 등 금액 차이가 확인된 항목: {confirmedCount}건
                  </div>
                  <div className="flex items-center gap-2 text-xs text-slate-600">
                    <CircleHelp size={15} className="text-amber-500" />
                    중복 가능성 등 추가 확인 항목: {issues.length - confirmedCount}건
                  </div>
                </div>

                {issues.length === 0 ? (
                  <div className="p-12 text-center">
                    <CheckCircle2 size={36} className="mx-auto mb-3 text-emerald-500" />
                    <p className="font-semibold">현재 설정한 기준에서 과다 청구 항목을 찾지 못했습니다.</p>
                    <p className="mt-2 text-xs text-slate-500">계약 단가와 컬럼 매핑이 정확한지 확인해 주세요.</p>
                  </div>
                ) : (
                  <div className="relative">
                    <div
                      className="overflow-x-auto pointer-events-none select-none"
                      style={{ filter: unlocked ? "none" : "blur(10px)", opacity: unlocked ? 1 : 0.55 }}
                      aria-hidden={!unlocked}
                    >
                    <table className="w-full min-w-[900px] text-left text-sm">
                      <thead className="bg-slate-50 text-xs text-slate-500">
                        <tr>
                          <th className="px-4 py-3">행 / 송장번호</th>
                          <th className="px-4 py-3">수취인</th>
                          <th className="px-4 py-3">탐지 유형</th>
                          <th className="px-4 py-3 text-right">청구액</th>
                          <th className="px-4 py-3 text-right">기준액</th>
                          <th className="px-4 py-3 text-right">차액</th>
                          <th className="px-4 py-3">판정</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {issues.map((issue, index) => (
                          <tr key={`${issue.row}-${index}`} className="hover:bg-slate-50">
                            <td className="px-4 py-3">
                              <div className="font-medium">#{issue.row}</div>
                              <div className="text-xs text-slate-400">{issue.invoice || "-"}</div>
                            </td>
                            <td className="px-4 py-3">
                              <div>{issue.recipient || "-"}</div>
                              <div className="max-w-[180px] truncate text-xs text-slate-400">{issue.address}</div>
                            </td>
                            <td className="px-4 py-3">
                              <div className="flex max-w-[240px] flex-wrap gap-1">
                                {issue.types.map((type) => (
                                  <span key={type} className="rounded-md bg-rose-50 px-2 py-1 text-xs text-rose-700">{type}</span>
                                ))}
                              </div>
                              <p className="mt-1 max-w-[260px] text-xs leading-5 text-slate-500">{issue.detail}</p>
                            </td>
                            <td className="px-4 py-3 text-right">{money(issue.charged)}</td>
                            <td className="px-4 py-3 text-right">{money(issue.expected)}</td>
                            <td className="px-4 py-3 text-right font-semibold text-rose-600">{money(issue.excess)}</td>
                            <td className="px-4 py-3">
                              <span className={`rounded-full px-2 py-1 text-xs ${issue.confidence === "높음" ? "bg-emerald-50 text-emerald-700" : "bg-amber-50 text-amber-700"}`}>
                                {issue.confidence}
                              </span>
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                    </div>
                    {!unlocked && (
                      <div className="absolute inset-0 z-10 flex items-center justify-center bg-slate-50/40 p-4">
                        <div className="w-full max-w-md rounded-2xl border bg-white p-6 text-center shadow-xl">
                          <div className="mx-auto mb-3 flex h-11 w-11 items-center justify-center rounded-full bg-blue-50 text-blue-600">
                            <Lock size={20} />
                          </div>
                          <p className="text-sm font-semibold leading-6 text-slate-900">
                            상세 오청구 송장 내역 및 이의제기용 엑셀 다운로드 잠금 해제 (월 39,000원)
                          </p>
                          <button
                            onClick={() => window.open(KAKAO_CHANNEL_URL, "_blank", "noopener,noreferrer")}
                            className="mt-4 flex w-full items-center justify-center gap-2 rounded-xl bg-blue-600 px-4 py-3 text-sm font-semibold text-white transition hover:bg-blue-700"
                          >
                            <Unlock size={16} /> 잠금 해제 코드 받기 (문의하기)
                          </button>
                          <div className="mt-4 border-t pt-4">
                            <label className="mb-2 block text-xs text-slate-500">잠금 해제 코드 입력</label>
                            <input
                              type="password"
                              value={unlockInput}
                              onChange={(e) => handleUnlockInput(e.target.value)}
                              placeholder="잠금 해제 코드"
                              className="w-full rounded-lg border px-3 py-2 text-center text-sm tracking-widest outline-none focus:border-blue-500"
                            />
                          </div>
                        </div>
                      </div>
                    )}
                  </div>
                )}
                <div className="border-t bg-slate-50 px-5 py-3 text-xs leading-5 text-slate-500">
                  * 이 결과는 입력한 계약 단가 및 우편번호 규칙에 따른 1차 검증입니다.
                  실제 환불 여부는 물류사 계약 조건, 주문 데이터, 배송 증빙을 함께 확인해야 합니다.
                </div>
              </section>
            )}

            {!headers.length && (
              <section className="flex min-h-[360px] flex-col items-center justify-center rounded-2xl border border-dashed bg-white p-8 text-center">
                <div className="mb-4 rounded-2xl bg-blue-50 p-4 text-blue-600">
                  <FileSpreadsheet size={34} />
                </div>
                <h2 className="text-lg font-semibold">정산서를 업로드해 시작하세요</h2>
                <p className="mt-2 max-w-md text-sm leading-6 text-slate-500">
                  파일을 올리거나 샘플 데이터를 불러오면 컬럼을 자동으로 인식하고,
                  계약 단가와 비교해 검토할 항목을 찾아줍니다.
                </p>
                <button onClick={loadSample} className="mt-5 rounded-lg bg-blue-600 px-5 py-2.5 text-sm font-semibold text-white hover:bg-blue-700">
                  샘플 데이터로 체험하기
                </button>
              </section>
            )}
          </div>
        </div>
        <footer className="mt-8 text-center text-xs text-slate-400">
          3PL Audit MVP · 파일은 현재 브라우저에서 처리됩니다.
        </footer>
      </div>
      <Analytics />
    </main>
  );
}
