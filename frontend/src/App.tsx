import { type ReactNode, useEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";

import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import {
  Card,
  CardContent,
  CardDescription,
  CardHeader,
  CardTitle,
} from "@/components/ui/card";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { ScrollArea } from "@/components/ui/scroll-area";
import { Separator } from "@/components/ui/separator";
import { cn } from "@/lib/utils";
import { acceptBridgeEvent } from "@/lib/bridge-events";
import { createLogBatch } from "@/lib/log-batch";
import { RunLog } from "@/components/run-log";

type ModuleKey = "lks" | "payslip" | "merge" | "pdf" | "history";
type FeatureKey = Exclude<ModuleKey, "history">;
type VendorProfile = {
  vendor_id: string;
  vendor_name: string;
  device_id: string;
  features: Record<FeatureKey, boolean>;
};

type PdfResult = {
  output_dir: string;
  summary_path: string;
  claim_path: string;
  attachment_paths: string[];
  summary_dates: number;
  claim_sos: number;
  attachment_sos: number;
};

type HistoryData = {
  pending_events?: number;
  review_events?: number;
  legacy_runs?: number;
  total_runs: number;
  unique_sos: number;
  error?: string;
  runs: Array<{
    id: string;
    created_at: string;
    operation: string;
    source_label: string;
    output_path: string;
    processed_sos: number;
    billable_sos: number;
    repeated_sos: number;
    delivery_state?: "pending" | "acknowledged" | "not_queued" | "review";
    review_reason?: string | null;
  }>;
};

type SyncStatus = {
  busy: boolean;
  access?: { enforced: boolean; allowed: boolean; state: string; message: string;
    days_remaining: number; expires_at: number | null; features: Record<FeatureKey, boolean> } | null;
  connection: {
    activated: boolean;
    state: string;
    message: string;
    last_success_at: string | null;
    next_attempt_at: string | null;
    token_expires_at: string | null;
    vendor_status: string | null;
  };
  background: { enabled: boolean; state: string; message: string };
};

type PayslipRunResult = Extract<
  DesktopEvent,
  { type: "runCompleted"; module: "payslip" }
>["result"];

type DesktopEvent =
  | { type: "snapshotLoaded"; requestId: string; status: SyncStatus; history: HistoryData | null }
  | { type: "snapshotFailed"; requestId: string }
  | { type: "syncChanged"; status: SyncStatus; error?: string; notify?: boolean; action?: string }
  | { type: "toast"; level?: "info" | "success" | "error"; message: string }
  | { type: "log"; module: ModuleKey; message: string }
  | { type: "runStarted"; module: ModuleKey }
  | { type: "status"; module: "lks"; value: string }
  | {
      type: "appendConfirmation";
      module: "lks";
      existingCount: number;
      newCount: number;
    }
  | {
      type: "runCompleted";
      module: "lks";
      result: {
        aborted: boolean;
        outputPath?: string;
        generatedInputPath?: string;
        summary?: Record<string, string | number>;
        trasByDate?: Record<string, number>;
        usage?: { billable_sos: number; repeated_sos: number };
        historyError?: string;
      };
    }
  | {
      type: "runCompleted";
      module: "payslip";
      result: {
        outputDir: string;
        generatedXlsxCount: number;
        generatedPdfCount: number;
        warnings: string[];
        pdfFailures: string[];
        calculationWorkbookPath?: string;
        claimSummary?: {
          sourceFiles: number;
          totalRows: number;
          countedRows: number;
          skippedRows: number;
          fileSummaries: Array<{
            fileName: string;
            totalRows: number;
            countedRows: number;
            skippedRows: number;
          }>;
        } | null;
      };
    }
  | {
      type: "runCompleted";
      module: "merge";
      result: { paths: string[]; backupPaths: string[]; uniqueSos: number; duplicatesSkipped: number; trasCount: number };
    }
  | { type: "runCompleted"; module: "pdf"; result: PdfResult }
  | { type: "runFailed"; module: ModuleKey; message: string };

type DesktopInitialState = {
  profile: VendorProfile | null;
  profileError: string;
  version: string;
  supportEmail: string;
  supportPhone: string;
  defaults: {
    lksTemplate?: string;
    calcPath?: string;
    masterPath?: string;
    outputDir?: string;
    mergeOutputDir?: string;
  };
};

type DesktopBridge = {
  eventEmitted: {
    connect: (handler: (payload: string) => void) => void;
    disconnect: (handler: (payload: string) => void) => void;
  };
  getInitialState: (callback: (value: string) => void) => void;
  uiReady: () => void;
  requestSnapshot: (requestId: string, includeHistory: boolean, legacy: boolean) => void;
  activateDevice: (payload: string) => void;
  syncUsageNow: () => void;
  setBackgroundSync: (enabled: boolean) => void;
  copyDeviceId: () => void;
  setupVendor: (payload: string, callback: (value: string) => void) => void;
  pickFile: (kind: string, callback: (value: string) => void) => void;
  pickLksFiles: (callback: (value: string) => void) => void;
  pickDirectory: (callback: (value: string) => void) => void;
  pickMergeDirectory: (callback: (value: string) => void) => void;
  openPath: (target: string) => void;
  checkUpdates: (module: string) => void;
  startLks: (payloadJson: string) => void;
  startPayslip: (payloadJson: string) => void;
  startMerge: (payloadJson: string) => void;
  startPdf: (payloadJson: string) => void;
  respondAppendConfirmation: (answer: boolean) => void;
};

declare global {
  interface Window {
    qt?: unknown;
    __tnbDispatchEvent?: (payload: string) => void;
    QWebChannel?: new (
      transport: unknown,
      callback: (channel: { objects: { bridge: DesktopBridge } }) => void,
    ) => void;
  }
}

type ToastState = {
  id: number;
  level: "info" | "success" | "error";
  message: string;
};

type LksState = {
  running: boolean;
  inputPath: string;
  outputPath: string;
  generatedInputPath: string;
  logLines: string[];
  summary: Record<string, string | number> | null;
  trasByDate: Record<string, number>;
  statusText: string;
};

type PayslipState = {
  running: boolean;
  calcPath: string;
  masterPath: string;
  outputDir: string;
  salaryMonth: string;
  paymentDate: string;
  lksPaths: string[];
  lastOutputDir: string;
  logLines: string[];
  summary: PayslipRunResult | null;
};

type MergeState = {
  running: boolean;
  previousPath: string;
  newPath: string;
  outputDir: string;
  paths: string[];
  backupPaths: string[];
  uniqueSos: number;
  duplicatesSkipped: number;
  trasCount: number;
  logLines: string[];
};

type PdfState = {
  running: boolean;
  inputPath: string;
  result: PdfResult | null;
  logLines: string[];
};

const moduleMeta: Record<
  ModuleKey,
  {
    label: string;
    title: string;
    description: string;
  }
> = {
  lks: {
    label: "Operations",
    title: "Create LKS",
    description: "Turn a 3MS export into an LKS workbook.",
  },
  payslip: {
    label: "Payroll",
    title: "Payslip Generator",
    description:
      "Generate salary workbooks and PDF payslips from the calculation workbook or from selected LKS CLAIM files.",
  },
  merge: {
    label: "Workbooks",
    title: "Combine LKS",
    description: "Merge completed LKS files and carry any balance into a separate file.",
  },
  pdf: {
    label: "Exports",
    title: "PDF Conversion",
    description: "Export a reviewed LKS workbook to SUMMARY + KPI, CLAIM, and four-page ATTACHMENT PDFs.",
  },
  history: {
    label: "Records",
    title: "History & Usage",
    description: "Local run history. An SO is counted once on this computer, even if processed again.",
  },
};

const lksSummarySchema: Array<{ key: string; label: string }> = [
  { key: "Processed SOs", label: "Processed SOs" },
  { key: "Added to template", label: "Added" },
  { key: "Duplicate SOs skipped", label: "Duplicate SOs" },
  { key: "SOs with duplicates", label: "Duplicate groups" },
  { key: "Rows needing review", label: "Need review" },
  { key: "Rows skipped for TRAS", label: "TRAS skipped" },
  { key: "Missing OLD meter", label: "Missing old" },
  { key: "Missing CARD", label: "Missing card" },
  { key: "Missing NEW meter", label: "Missing new" },
  { key: "Execution time", label: "Execution time" },
];

function App() {
  const seenEventIds = useRef(new Set<string>());
  const snapshotRequest = useRef(0);
  const snapshotSelection = useRef("");
  const filePickerOpen = useRef(false);
  const logBatch = useRef<ReturnType<typeof createLogBatch<Extract<DesktopEvent, { type: "log" }>>> | null>(null);
  if (!logBatch.current) logBatch.current = createLogBatch(deliverLogs);
  const [profile, setProfile] = useState<VendorProfile | null>(null);
  const [setupReady, setSetupReady] = useState(false);
  const [setupError, setSetupError] = useState("");
  const [profileError, setProfileError] = useState("");
  const [savingProfile, setSavingProfile] = useState(false);
  const [vendorId, setVendorId] = useState("");
  const [vendorName, setVendorName] = useState("");
  const [features, setFeatures] = useState<Record<FeatureKey, boolean>>({ lks: true, merge: true, pdf: true, payslip: false });
  const [legacyHistory, setLegacyHistory] = useState(false);
  const [bridge, setBridge] = useState<DesktopBridge | null>(null);
  const [activeModule, setActiveModule] = useState<ModuleKey>("lks");
  const [infoOpen, setInfoOpen] = useState(false);
  const [appendOpen, setAppendOpen] = useState(false);
  const [appendPrompt, setAppendPrompt] = useState({ existing: 0, incoming: 0 });
  const [version, setVersion] = useState("0.0.0");
  const [supportEmail, setSupportEmail] = useState("syahmi@nuaim.my");
  const [supportPhone, setSupportPhone] = useState("+60 18 2605 390");
  const [toasts, setToasts] = useState<ToastState[]>([]);
  const [history, setHistory] = useState<HistoryData | null>(null);
  const [historyRevision, setHistoryRevision] = useState(0);
  const [syncStatus, setSyncStatus] = useState<SyncStatus | null>(null);
  const [syncError, setSyncError] = useState("");
  const [activationOpen, setActivationOpen] = useState(false);
  const [activationCode, setActivationCode] = useState("");
  const [laptopLabel, setLaptopLabel] = useState("Office laptop");

  const [lks, setLks] = useState<LksState>({
    running: false,
    inputPath: "",
    outputPath: "",
    generatedInputPath: "",
    logLines: ["No run started yet."],
    summary: null,
    trasByDate: {},
    statusText: "Ready",
  });
  const [lksLogOpen, setLksLogOpen] = useState(false);
  const [lksNumbersOpen, setLksNumbersOpen] = useState(false);

  const [payslip, setPayslip] = useState<PayslipState>({
    running: false,
    calcPath: "",
    masterPath: "",
    outputDir: "",
    salaryMonth: formatMonthLabel(new Date()),
    paymentDate: formatDateInput(new Date()),
    lksPaths: [],
    lastOutputDir: "",
    logLines: ["No generation started yet."],
    summary: null,
  });

  const [merge, setMerge] = useState<MergeState>({
    running: false,
    previousPath: "",
    newPath: "",
    outputDir: "",
    paths: [],
    backupPaths: [],
    uniqueSos: 0,
    duplicatesSkipped: 0,
    trasCount: 0,
    logLines: ["No merge started yet."],
  });

  const [pdf, setPdf] = useState<PdfState>({
    running: false,
    inputPath: "",
    result: null,
    logLines: ["No conversion started yet."],
  });

  useEffect(() => {
    let cancelled = false;
    let attempts = 0;
    let eventSubscription: { bridge: DesktopBridge; handler: (payload: string) => void } | null = null;
    const handler = (payload: string) => {
      if (cancelled) return;
      try {
        handleBridgeEvent(payload);
      } catch (error) {
        addToast("error", `UI event error: ${String(error)}`);
      }
    };
    window.__tnbDispatchEvent = handler;

    const connectBridge = () => {
      if (cancelled) {
        return;
      }

      if (!window.qt || !window.QWebChannel) {
        attempts += 1;
        if (attempts > 40) {
          addToast("error", "Desktop bridge is not available. Open this UI from the desktop app.");
          return;
        }
        window.setTimeout(connectBridge, 100);
        return;
      }

      new window.QWebChannel(
        (window.qt as { webChannelTransport: unknown }).webChannelTransport,
        (channel) => {
          if (cancelled) {
            return;
          }

          const nextBridge = channel.objects.bridge;
          setBridge(nextBridge);
          nextBridge.eventEmitted.connect(handler);
          eventSubscription = { bridge: nextBridge, handler };
          bridgeCall<string>(nextBridge, "getInitialState")
            .then((raw) => {
              const initial = JSON.parse(raw) as DesktopInitialState;
              setProfile(initial.profile);
              setProfileError(initial.profileError || "");
              setSetupReady(true);
              if (initial.profile && !initial.profile.features.lks) setActiveModule("history");
              setVersion(initial.version || "0.0.0");
              setSupportEmail(initial.supportEmail || "syahmi@nuaim.my");
              setSupportPhone(initial.supportPhone || "+60 18 2605 390");
              setPayslip((current) => ({
                ...current,
                calcPath: initial.defaults.calcPath || "",
                masterPath: initial.defaults.masterPath || "",
                outputDir: initial.defaults.outputDir || "",
              }));
              setMerge((current) => ({ ...current, outputDir: initial.defaults.mergeOutputDir || "" }));
            })
            .catch((error) => addToast("error", String(error)));
        },
      );
    };

    connectBridge();

    return () => {
      cancelled = true;
      logBatch.current?.cancel();
      eventSubscription?.bridge.eventEmitted.disconnect(eventSubscription.handler);
      if (window.__tnbDispatchEvent === handler) delete window.__tnbDispatchEvent;
    };
  }, []);

  function refreshHistory() {
    bridge?.requestSnapshot(String(++snapshotRequest.current), activeModule === "history", legacyHistory);
  }

  useEffect(() => {
    if (!bridge || !setupReady) return;
    let secondFrame = 0;
    const firstFrame = requestAnimationFrame(() => {
      secondFrame = requestAnimationFrame(() => bridge.uiReady());
    });
    return () => { cancelAnimationFrame(firstFrame); cancelAnimationFrame(secondFrame); };
  }, [bridge, setupReady]);

  useEffect(() => {
    if (!bridge || !profile) return;
    const selection = `${profile.vendor_id}:${legacyHistory}`;
    if (snapshotSelection.current !== selection) {
      snapshotSelection.current = selection;
      setHistory(null);
    }
    refreshHistory();
    const timer = window.setInterval(refreshHistory, activeModule === "history" ? 10000 : 60000);
    return () => { window.clearInterval(timer); ++snapshotRequest.current; };
  }, [bridge, profile, activeModule, legacyHistory, historyRevision]);

  function deliverLogs(events: Array<Extract<DesktopEvent, { type: "log" }>>) {
    const append = (lines: string[], placeholder: string, messages: string[]) => {
      const next = [...trimPlaceholder(lines, placeholder)];
      for (const message of messages) if (next[next.length - 1] !== message) next.push(message);
      return next;
    };
    const groups = { lks: [] as string[], payslip: [] as string[], merge: [] as string[], pdf: [] as string[] };
    for (const event of events) if (event.module !== "history") groups[event.module].push(event.message);
    if (groups.lks.length) setLks(current => ({ ...current, logLines: append(current.logLines, "No run started yet.", groups.lks) }));
    if (groups.payslip.length) setPayslip(current => ({ ...current, logLines: append(current.logLines, "No generation started yet.", groups.payslip) }));
    if (groups.merge.length) setMerge(current => ({ ...current, logLines: append(current.logLines, "No merge started yet.", groups.merge) }));
    if (groups.pdf.length) setPdf(current => ({ ...current, logLines: append(current.logLines, "No conversion started yet.", groups.pdf) }));
  }

  function activateLaptop() {
    if (!bridge || syncStatus?.busy || !activationCode.trim()) return;
    setSyncError("");
    bridge.activateDevice(JSON.stringify({ code: activationCode.trim(), label: laptopLabel.trim() }));
    setActivationCode("");
  }

  async function saveVendorProfile() {
    if (!bridge || savingProfile) return;
    setSavingProfile(true);
    setSetupError("");
    try {
      const result = JSON.parse(await bridgeCall<string>(bridge, "setupVendor", JSON.stringify({ vendorId, vendorName, features })));
      if (result.error) throw new Error(result.error);
      setProfile(result.profile as VendorProfile);
      setActiveModule(result.profile.features.lks ? "lks" : "history");
    } catch (error) {
      setSetupError(String(error));
    } finally {
      setSavingProfile(false);
    }
  }

  function handleBridgeEvent(rawPayload: string) {
    const payload = JSON.parse(rawPayload) as DesktopEvent & { eventId?: string };
    if (!acceptBridgeEvent(seenEventIds.current, payload.eventId)) return;
    if (payload.type === "log") {
      logBatch.current?.push(payload);
      return;
    }
    // Finish pending log lines before a completion, failure, or next-run reset.
    if (["runStarted", "runCompleted", "runFailed"].includes(payload.type)) logBatch.current?.flush();
    if (payload.type === "snapshotLoaded") {
      if (payload.requestId !== String(snapshotRequest.current)) return;
      setSyncStatus(current => JSON.stringify(current) === JSON.stringify(payload.status) ? current : payload.status);
      if (payload.history) setHistory(current => JSON.stringify(current) === JSON.stringify(payload.history) ? current : payload.history);
      return;
    }
    if (payload.type === "snapshotFailed") return;
    if (payload.type === "runCompleted") setHistoryRevision((current) => current + 1);

    if (payload.type === "syncChanged") {
      setSyncStatus(payload.status);
      if (!payload.status.busy) {
        setSyncError(payload.error || "");
        setHistoryRevision((current) => current + 1);
        if (payload.action === "activate" && !payload.error && payload.status.connection.activated) setActivationOpen(false);
        if (payload.notify) addToast(payload.error ? "error" : "info", payload.error ||
          (payload.action === "background" ? payload.status.background.message : payload.status.connection.message));
      }
      return;
    }

    if (payload.type === "toast") {
      addToast(payload.level || "info", payload.message);
      return;
    }

    if (payload.type === "runStarted" && payload.module === "lks") {
      setLks((current) => ({
        ...current,
        running: true,
        outputPath: "",
        generatedInputPath: "",
        summary: null,
        trasByDate: {},
        statusText: "Running",
        logLines: ["Starting LKS automation..."],
      }));
      return;
    }

    if (payload.type === "runStarted" && payload.module === "payslip") {
      setPayslip((current) => ({
        ...current,
        running: true,
        lastOutputDir: "",
        summary: null,
        logLines: ["Starting payslip generation..."],
      }));
      return;
    }

    if (payload.type === "runStarted" && payload.module === "merge") {
      setMerge((current) => ({
        ...current,
        running: true,
        paths: [],
        backupPaths: [],
        uniqueSos: 0,
        duplicatesSkipped: 0,
        trasCount: 0,
        logLines: ["Starting merge..."],
      }));
      return;
    }

    if (payload.type === "runStarted" && payload.module === "pdf") {
      setPdf((current) => ({ ...current, running: true, result: null, logLines: ["Starting PDF conversion..."] }));
      return;
    }

    if (payload.type === "status") {
      setLks((current) => ({
        ...current,
        statusText: payload.value,
      }));
      return;
    }

    if (payload.type === "appendConfirmation") {
      setAppendPrompt({
        existing: payload.existingCount,
        incoming: payload.newCount,
      });
      setAppendOpen(true);
      return;
    }

    if (payload.type === "runCompleted" && payload.module === "lks") {
      setLks((current) => ({
        ...current,
        running: false,
        outputPath: payload.result.outputPath || "",
        generatedInputPath: payload.result.generatedInputPath || "",
        summary: payload.result.summary || null,
        trasByDate: payload.result.trasByDate || {},
        statusText: payload.result.aborted ? "Aborted" : "Completed",
        logLines: [
          ...trimPlaceholder(current.logLines, "No run started yet."),
          payload.result.aborted ? "Run aborted." : "Run completed.",
        ],
      }));
      addToast(payload.result.aborted ? "info" : "success", payload.result.aborted ? "LKS run was cancelled." : "LKS workbook generated.");
      if (payload.result.historyError) addToast("error", `Usage history was not saved: ${payload.result.historyError}`);
      return;
    }

    if (payload.type === "runCompleted" && payload.module === "payslip") {
      setPayslip((current) => ({
        ...current,
        running: false,
        lastOutputDir: payload.result.outputDir || "",
        summary: payload.result,
        logLines: [
          ...trimPlaceholder(current.logLines, "No generation started yet."),
          "Generation completed.",
        ],
      }));
      addToast("success", "Payslip generation completed.");
      return;
    }

    if (payload.type === "runCompleted" && payload.module === "merge") {
      setMerge((current) => ({
        ...current,
        running: false,
        paths: payload.result.paths,
        backupPaths: payload.result.backupPaths,
        uniqueSos: payload.result.uniqueSos,
        duplicatesSkipped: payload.result.duplicatesSkipped,
        trasCount: payload.result.trasCount,
        logLines: [...current.logLines, "Merge completed."],
      }));
      addToast("success", "LKS files combined.");
      return;
    }

    if (payload.type === "runCompleted" && payload.module === "pdf") {
      setPdf((current) => ({ ...current, running: false, result: payload.result, logLines: [...current.logLines, "PDF conversion completed."] }));
      addToast("success", "PDFs are ready.");
      return;
    }

    if (payload.type === "runFailed" && payload.module === "lks") {
      setLksLogOpen(true);
      setLks((current) => ({
        ...current,
        running: false,
        statusText: "Failed",
        logLines: [...trimPlaceholder(current.logLines, "No run started yet."), `Run failed: ${payload.message}`],
      }));
      addToast("error", payload.message);
      return;
    }

    if (payload.type === "runFailed" && payload.module === "payslip") {
      setPayslip((current) => ({
        ...current,
        running: false,
        logLines: [
          ...trimPlaceholder(current.logLines, "No generation started yet."),
          `Generation failed: ${payload.message}`,
        ],
      }));
      addToast("error", payload.message);
      return;
    }

    if (payload.type === "runFailed" && payload.module === "merge") {
      setMerge((current) => ({
        ...current,
        running: false,
        logLines: [...current.logLines, `Merge failed: ${payload.message}`],
      }));
      addToast("error", payload.message);
      return;
    }

    if (payload.type === "runFailed" && payload.module === "pdf") {
      setPdf((current) => ({ ...current, running: false, logLines: [...current.logLines, `Conversion failed: ${payload.message}`] }));
      addToast("error", payload.message);
      return;
    }
  }

  function addToast(level: ToastState["level"], message: string) {
    const id = Date.now() + Math.floor(Math.random() * 1000);
    setToasts((current) => [...current, { id, level, message }]);
    window.setTimeout(() => {
      setToasts((current) => current.filter((toast) => toast.id !== id));
    }, 4200);
  }

  async function browseFile(kind: "lksInput" | "calc" | "master" | "mergePrevious" | "mergeNew" | "pdfInput") {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    try {
      const selected = await bridgeCall<string>(bridge, "pickFile", kind);
      if (!selected) {
        return;
      }
      if (kind === "lksInput") {
        setLksNumbersOpen(false);
        setLks((current) => ({ ...current, inputPath: selected,
          outputPath: "", generatedInputPath: "", summary: null, trasByDate: {}, statusText: "Ready" }));
      }
      if (kind === "calc") {
        setPayslip((current) => ({ ...current, calcPath: selected }));
      }
      if (kind === "master") {
        setPayslip((current) => ({ ...current, masterPath: selected }));
      }
      if (kind === "mergePrevious") {
        setMerge((current) => ({ ...current, previousPath: selected }));
      }
      if (kind === "mergeNew") {
        setMerge((current) => ({ ...current, newPath: selected }));
      }
      if (kind === "pdfInput") {
        setPdf((current) => ({ ...current, inputPath: selected, result: null }));
      }
    } catch (error) {
      addToast("error", String(error));
    }
  }

  async function browsePayslipLksFiles() {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    try {
      const raw = await bridgeCall<string>(bridge, "pickLksFiles");
      if (!raw) {
        return;
      }
      const selected = JSON.parse(raw) as string[];
      setPayslip((current) => {
        const unique = new Map(current.lksPaths.map((value) => [value.toLowerCase(), value]));
        selected.forEach((value) => {
          unique.set(value.toLowerCase(), value);
        });
        return { ...current, lksPaths: [...unique.values()] };
      });
    } catch (error) {
      addToast("error", String(error));
    }
  }

  async function browseDirectory(target: "payslip" | "merge" = "payslip") {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    try {
      const selected = await bridgeCall<string>(bridge, target === "merge" ? "pickMergeDirectory" : "pickDirectory");
      if (!selected) {
        return;
      }
      if (target === "merge") {
        setMerge((current) => ({ ...current, outputDir: selected }));
      } else {
        setPayslip((current) => ({ ...current, outputDir: selected }));
      }
    } catch (error) {
      addToast("error", String(error));
    }
  }

  function startLksRun() {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    if (!lks.inputPath.trim()) {
      addToast("error", "Select the input Excel file first.");
      return;
    }
    setLksNumbersOpen(false);
    setLks((current) => ({
      ...current,
      running: true,
      outputPath: "",
      generatedInputPath: "",
      summary: null,
      trasByDate: {},
      statusText: "Starting",
      logLines: ["Starting LKS automation..."],
    }));
    bridge.startLks(JSON.stringify({ inputPath: lks.inputPath.trim() }));
  }

  function startPayslipRun() {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    if (!payslip.calcPath.trim()) {
      addToast("error", "Select the calculation workbook.");
      return;
    }
    if (!payslip.masterPath.trim()) {
      addToast("error", "Select the worker master file.");
      return;
    }
    if (!payslip.salaryMonth.trim()) {
      addToast("error", "Enter the salary month.");
      return;
    }
    if (!payslip.paymentDate.trim()) {
      addToast("error", "Select the payment date.");
      return;
    }
    setPayslip((current) => ({
      ...current,
      running: true,
      lastOutputDir: "",
      summary: null,
      logLines: ["Starting payslip generation..."],
    }));

    bridge.startPayslip(
      JSON.stringify({
        calcPath: payslip.calcPath.trim(),
        masterPath: payslip.masterPath.trim(),
        outputDir: payslip.outputDir.trim(),
        salaryMonth: payslip.salaryMonth.trim(),
        paymentDate: payslip.paymentDate.trim(),
        lksPaths: payslip.lksPaths,
      }),
    );
  }

  function startMergeRun() {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    if (!merge.previousPath || !merge.newPath || !merge.outputDir) {
      addToast("error", "Select both LKS files and an output folder.");
      return;
    }
    if (merge.previousPath.toLowerCase() === merge.newPath.toLowerCase()) {
      addToast("error", "Select two different LKS files.");
      return;
    }
    setMerge((current) => ({ ...current, running: true, paths: [], backupPaths: [], logLines: ["Starting merge..."] }));
    bridge.startMerge(JSON.stringify({
      previousPath: merge.previousPath,
      newPath: merge.newPath,
      outputDir: merge.outputDir,
    }));
  }

  function startPdfRun() {
    if (!bridge) {
      addToast("error", "Desktop bridge not ready.");
      return;
    }
    if (!pdf.inputPath.toLowerCase().endsWith(".xlsm")) {
      addToast("error", "Select a completed LKS .xlsm workbook.");
      return;
    }
    setPdf((current) => ({ ...current, running: true, result: null, logLines: ["Starting PDF conversion..."] }));
    bridge.startPdf(JSON.stringify({ inputPath: pdf.inputPath }));
  }

  function respondAppendConfirmation(answer: boolean) {
    setAppendOpen(false);
    bridge?.respondAppendConfirmation(answer);
  }

  const activeMeta = moduleMeta[activeModule];
  const access = syncStatus?.access;
  const accessBlocked = (feature: FeatureKey) => Boolean(access?.enforced && (!access.allowed || !access.features[feature]));
  const lksSummaryMetrics = useMemo(
    () => buildMetricItems(lksSummarySchema, lks.summary),
    [lks.summary],
  );
  const lksReviewCount = Number(lks.summary?.["Rows needing review"] ?? 0);
  const lksProgress = /duplicate/i.test(lks.statusText) ? "Checking duplicate SOs"
    : /image|attach/i.test(lks.statusText) ? "Adding images"
    : /sav|excel|workbook|template/i.test(lks.statusText) ? "Creating the workbook"
    : "Preparing your LKS";
  const payslipSummaryMetrics = useMemo(
    () => buildPayslipMetricItems(payslip.summary),
    [payslip.summary],
  );

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.repeat || document.querySelector('[role="dialog"]')) return;
      if (event.key === "F1") {
        event.preventDefault();
        setInfoOpen(true);
      }
      if (event.ctrlKey && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "o") {
        event.preventDefault();
        if (!bridge || !profile || filePickerOpen.current) return;
        const source = {
          lks: { kind: "lksInput", running: lks.running },
          payslip: { kind: "calc", running: payslip.running },
          merge: { kind: "mergePrevious", running: merge.running },
          pdf: { kind: "pdfInput", running: pdf.running },
        } as const;
        if (activeModule === "history" || source[activeModule].running) return;
        filePickerOpen.current = true;
        void browseFile(source[activeModule].kind).finally(() => { filePickerOpen.current = false; });
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [bridge, profile, activeModule, lks.running, payslip.running, merge.running, pdf.running]);

  return (
    <>
      <div className="flex h-full bg-background">
        <aside className="flex w-[200px] shrink-0 flex-col border-r border-border bg-card px-4 py-4">
          <div className="space-y-1">
            <p className="text-sm font-semibold tracking-tight">AutoLKS</p>
          </div>

          <Separator className="my-4" />

          <nav aria-label="Workspace" className="space-y-1">
            {Object.entries(moduleMeta).filter(([key]) => profile && (key === "history" || (profile.features[key as FeatureKey]
              && !(access?.enforced && access.allowed && !access.features[key as FeatureKey])))).map(([key, value]) => (
              <button
                key={key}
                type="button"
                aria-current={activeModule === key ? "page" : undefined}
                onClick={() => setActiveModule(key as ModuleKey)}
                className={cn(
                  "w-full rounded-md border px-3 py-2 text-left",
                  activeModule === key
                    ? "border-primary bg-primary text-primary-foreground"
                    : "border-transparent bg-transparent hover:bg-muted",
                )}
              >
                <span className="text-sm font-medium">{value.title}</span>
              </button>
            ))}
          </nav>

          <div className="mt-auto">
            <p className="text-xs text-muted-foreground">Version {version}</p>
          </div>
        </aside>

        <main className="flex min-w-0 flex-1 flex-col overflow-hidden px-4 py-4 xl:px-5">
          <header className="mb-3 flex items-start justify-between gap-4">
            <div className="space-y-2">
              <div className="space-y-1">
                <h2 className="text-xl font-semibold tracking-tight">{activeMeta.title}</h2>
                <p className="max-w-3xl text-sm text-muted-foreground">{activeMeta.description}</p>
              </div>
            </div>
            <div className="flex items-start gap-3">
              <Button
                variant="secondary"
                size="icon"
                onClick={() => setInfoOpen(true)}
                aria-label="Information"
                title="Information (F1)"
              >
                i
              </Button>
            </div>
          </header>

          {access?.enforced && activeModule !== "history" && (
            <div className={cn("mb-3 flex shrink-0 items-center justify-between gap-3 rounded-xl border px-3 py-2 text-xs",
              access.allowed && access.days_remaining > 2 ? "border-border text-muted-foreground" : "border-foreground text-foreground")}>
              <span>{accessBlocked(activeModule as FeatureKey) && access.allowed ? "This module is not enabled for your vendor." : access.message}</span>
              <Button variant="secondary" onClick={() => setActiveModule("history")}>Usage &amp; sync</Button>
            </div>
          )}

          <div className="min-h-0 flex-1 overflow-hidden">
            {!profile ? <p className="text-sm text-muted-foreground">Complete installation setup to continue.</p> : activeModule === "lks" ? (
              <div className="grid h-full grid-cols-1 gap-3 lg:grid-cols-[minmax(0,0.95fr)_minmax(0,1.05fr)]">
                <div className="flex min-h-0 flex-col gap-3">
                  <Card>
                    <CardHeader>
                      <CardTitle>1. Select your 3MS file</CardTitle>
                      <CardDescription>Choose the Excel file downloaded from 3MS.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-3">
                      <Field label="3MS Excel file">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={lks.inputPath} readOnly placeholder="No file selected" />
                          <Button variant="secondary" title="Select workbook (Ctrl+O)" onClick={() => browseFile("lksInput")} disabled={lks.running}>
                            Choose file
                          </Button>
                        </div>
                      </Field>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle>2. Create your LKS</CardTitle>
                      <CardDescription>Your original 3MS file will not be replaced.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-3">
                      <Button onClick={startLksRun} disabled={!lks.inputPath || lks.running || accessBlocked("lks")}>
                        {lks.running ? "Creating LKS..." : "Create LKS"}
                      </Button>
                      <div role="status" aria-live="polite" className="flex items-center gap-2 text-sm text-muted-foreground">
                        {lks.running ? <span aria-hidden="true" className="h-3 w-3 animate-spin rounded-full border-2 border-border border-t-foreground" /> : null}
                        <span>{lks.running ? lksProgress : lks.outputPath ? "LKS ready. Open it on the right." : lks.statusText === "Failed" ? "Could not create LKS. View details below." : "Ready when you are."}</span>
                      </div>
                    </CardContent>
                  </Card>

                  <Card className={cn("min-h-0 flex flex-col", lksLogOpen && "flex-1 overflow-hidden")}>
                    <CardHeader>
                      <button type="button" aria-expanded={lksLogOpen} aria-controls="lks-run-details"
                        className="flex w-full items-center justify-between text-left text-sm font-medium"
                        onClick={() => setLksLogOpen(open => !open)}>
                        <span>Run log</span><span aria-hidden="true">{lksLogOpen ? "-" : "+"}</span>
                      </button>
                      {!lksLogOpen && <CardDescription>Show detailed processing messages.</CardDescription>}
                    </CardHeader>
                    {lksLogOpen && <CardContent id="lks-run-details" className="min-h-0 flex-1 pb-4"><RunLog lines={lks.logLines} /></CardContent>}
                  </Card>
                </div>

                <div className="flex min-h-0 flex-col gap-3">
                  <Card className="min-h-0 flex flex-1 flex-col overflow-hidden">
                    <CardHeader>
                      <CardTitle>3. Review and open</CardTitle>
                      <CardDescription>{lks.outputPath ? "Your LKS is ready. Check anything that needs attention before submitting." : "Your results will appear here after the LKS is created."}</CardDescription>
                    </CardHeader>
                    <CardContent className="min-h-0 flex flex-1 flex-col gap-3 overflow-hidden">
                      {lks.outputPath ? <>
                        <div className="rounded-md border border-border bg-muted/30 p-3">
                          <p className="text-base font-semibold">LKS ready</p>
                          <p className="mt-1 truncate text-xs text-muted-foreground" title={lks.outputPath}>{basename(lks.outputPath)}</p>
                          <div className="mt-3 flex flex-wrap gap-2">
                            <Button onClick={() => bridge?.openPath(lks.outputPath)}>Open LKS</Button>
                            <Button variant="secondary" disabled={!lks.generatedInputPath} onClick={() => bridge?.openPath(lks.generatedInputPath)}>Open raw data</Button>
                            <Button variant="secondary" onClick={() => bridge?.openPath(directoryFromPath(lks.outputPath))}>Open folder</Button>
                          </div>
                        </div>
                        <div className="rounded-md border border-border p-3 text-sm">
                          <p className="font-medium">{lksReviewCount > 0 ? `${lksReviewCount} row${lksReviewCount === 1 ? "" : "s"} to review` : "No rows flagged for review"}</p>
                          <p className="mt-1 text-muted-foreground">Open the LKS to check highlighted rows and missing images.</p>
                        </div>
                      </> : null}
                      {lks.summary ? <div>
                        <p className="mb-2 text-sm font-medium">At a glance</p>
                        <MetricGrid items={lksSummaryMetrics.filter(item =>
                          ["Processed SOs", "Duplicate SOs skipped", "Rows skipped for TRAS"].includes(item.key))} />
                        <Button className="mt-3" variant="secondary" onClick={() => setLksNumbersOpen(true)}>
                          View all counts{Object.keys(lks.trasByDate).length > 0 ? " and TRAS dates" : ""}
                        </Button>
                      </div> : <div className="rounded-md border border-dashed border-border p-5 text-sm text-muted-foreground">
                        {lks.running ? "Creating your LKS. Results will appear here when it finishes." : "No LKS created yet. Select a 3MS file to get started."}
                      </div>}
                    </CardContent>
                  </Card>
                </div>
              </div>
            ) : activeModule === "payslip" ? (
              <div className="grid h-full grid-cols-1 gap-3 lg:grid-cols-[minmax(0,1fr)_minmax(0,1fr)]">
                <div className="flex min-h-0 flex-col gap-3">
                  <Card className="min-h-0 flex flex-1 flex-col overflow-hidden">
                    <CardHeader>
                      <CardTitle>Generation Inputs</CardTitle>
                      <CardDescription>Use the calculation workbook directly or attach LKS files for auto-fill.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-3">
                      <Field label="Calculation workbook">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.calcPath} readOnly placeholder="Select the filled TNB calculation workbook" />
                          <Button variant="secondary" onClick={() => browseFile("calc")} disabled={payslip.running}>
                            Browse
                          </Button>
                        </div>
                      </Field>

                      <Field label="Worker master file">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.masterPath} readOnly placeholder="Select the worker master workbook" />
                          <Button variant="secondary" onClick={() => browseFile("master")} disabled={payslip.running}>
                            Browse
                          </Button>
                        </div>
                      </Field>

                      <Field label="LKS files (optional)">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input
                            value={
                              payslip.lksPaths.length === 0
                                ? ""
                                : payslip.lksPaths.length === 1
                                  ? payslip.lksPaths[0]
                                  : `${payslip.lksPaths.length} files selected`
                            }
                            readOnly
                            placeholder="No LKS files selected"
                          />
                          <Button variant="secondary" onClick={browsePayslipLksFiles} disabled={payslip.running}>
                            Add Files
                          </Button>
                        </div>
                        {payslip.lksPaths.length > 0 && (
                          <div className="mt-2 flex flex-wrap gap-2">
                            {payslip.lksPaths.map((value) => (
                              <Badge key={value} variant="secondary" className="max-w-full truncate px-3 py-1.5 text-xs">
                                {basename(value)}
                              </Badge>
                            ))}
                          </div>
                        )}
                        <div className="mt-2">
                          <Button
                            variant="ghost"
                            onClick={() => setPayslip((current) => ({ ...current, lksPaths: [] }))}
                            disabled={payslip.running || payslip.lksPaths.length === 0}
                          >
                            Clear LKS Files
                          </Button>
                        </div>
                      </Field>

                      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                        <Field label="Salary month">
                          <Input
                            value={payslip.salaryMonth}
                            onChange={(event) =>
                              setPayslip((current) => ({ ...current, salaryMonth: event.target.value }))
                            }
                            placeholder="Example: May 2026"
                            disabled={payslip.running}
                          />
                        </Field>
                        <Field label="Payment date">
                          <Input
                            type="date"
                            className="calendar-input"
                            value={payslip.paymentDate}
                            onChange={(event) =>
                              setPayslip((current) => ({ ...current, paymentDate: event.target.value }))
                            }
                            disabled={payslip.running}
                          />
                        </Field>
                      </div>

                      <Field label="Output folder">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.outputDir} readOnly placeholder="Select the output folder" />
                          <Button variant="secondary" onClick={() => browseDirectory()} disabled={payslip.running}>
                            Browse
                          </Button>
                        </div>
                      </Field>

                      <div className="grid grid-cols-1 gap-3 pt-2 md:grid-cols-2">
                        <Button onClick={startPayslipRun} disabled={payslip.running || accessBlocked("payslip")}>
                          Generate Payslips
                        </Button>
                        <Button
                          variant="secondary"
                          disabled={payslip.running || !payslip.lastOutputDir}
                          onClick={() => bridge?.openPath(payslip.lastOutputDir)}
                        >
                          Open Output Folder
                        </Button>
                      </div>
                    </CardContent>
                  </Card>
                </div>

                <div className="flex min-h-0 flex-col gap-3">
                  <Card className="min-h-0 flex flex-1 flex-col overflow-hidden">
                    <CardHeader>
                      <CardTitle>Generation Summary</CardTitle>
                      <CardDescription>Results from the current payslip run.</CardDescription>
                    </CardHeader>
                    <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                      <MetricGrid items={payslipSummaryMetrics} />

                      {payslip.summary && (
                        <div className="space-y-3 rounded-lg border border-border bg-muted/40 p-3.5">
                          <div>
                            <p className="text-sm font-semibold">Generation details</p>
                            <p className="text-sm text-muted-foreground">
                              Output folder, warnings, PDF failures, and generated calculation workbook.
                            </p>
                          </div>

                          <div className="grid gap-2">
                            <DetailRow label="Output folder" value={payslip.summary.outputDir} />
                            {payslip.summary.calculationWorkbookPath ? (
                              <DetailRow
                                label="Calculation workbook"
                                value={payslip.summary.calculationWorkbookPath}
                              />
                            ) : null}
                            {payslip.summary.claimSummary ? (
                              <DetailRow
                                label="LKS files used"
                                value={String(payslip.summary.claimSummary.sourceFiles)}
                              />
                            ) : null}
                            {payslip.summary.warnings.map((warning) => (
                              <DetailRow key={`warning-${warning}`} label="Warning" value={warning} />
                            ))}
                            {payslip.summary.pdfFailures.map((failure) => (
                              <DetailRow key={`pdf-${failure}`} label="PDF failure" value={failure} />
                            ))}
                          </div>
                        </div>
                      )}
                    </CardContent>
                  </Card>

                  <Card className="min-h-0 flex flex-1 flex-col overflow-hidden">
                    <CardHeader className="flex-row items-center justify-between space-y-0">
                      <div className="space-y-1">
                        <CardTitle>Generation Log</CardTitle>
                        <CardDescription>Live activity messages from the payslip workflow.</CardDescription>
                      </div>
                      <Button
                        variant="ghost"
                        onClick={() =>
                          setPayslip((current) => ({
                            ...current,
                            logLines: ["No generation started yet."],
                          }))
                        }
                      >
                        Clear
                      </Button>
                    </CardHeader>
                    <CardContent className="min-h-0 flex-1">
                      <RunLog lines={payslip.logLines} />
                    </CardContent>
                  </Card>
                </div>
              </div>
            ) : activeModule === "merge" ? (
              <div className="grid h-full grid-cols-1 gap-3 lg:grid-cols-[minmax(0,1fr)_minmax(0,1fr)]">
                <div className="flex min-h-0 flex-col gap-3">
                  <Card>
                    <CardHeader>
                      <CardTitle>Source Workbooks</CardTitle>
                      <CardDescription>Select the previous balance first, then the new LKS. Both files are backed up before merging.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-4">
                      <Field label="Previous balance LKS">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={merge.previousPath} readOnly placeholder="Select previous balance .xlsm" />
                          <Button variant="secondary" onClick={() => browseFile("mergePrevious")} disabled={merge.running}>Browse</Button>
                        </div>
                      </Field>
                      <Field label="New LKS">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={merge.newPath} readOnly placeholder="Select new .xlsm" />
                          <Button variant="secondary" onClick={() => browseFile("mergeNew")} disabled={merge.running}>Browse</Button>
                        </div>
                      </Field>
                      <Field label="Output folder">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={merge.outputDir} readOnly placeholder="Select output folder" />
                          <Button variant="secondary" onClick={() => browseDirectory("merge")} disabled={merge.running}>Browse</Button>
                        </div>
                      </Field>
                      <div className="flex flex-wrap gap-3 pt-2">
                        <Button onClick={startMergeRun} disabled={merge.running || accessBlocked("merge")}>Combine LKS</Button>
                        <Button variant="secondary" disabled={merge.running || merge.paths.length === 0} onClick={() => bridge?.openPath(merge.outputDir)}>
                          Open Output Folder
                        </Button>
                        <Button variant="secondary" disabled={merge.running || merge.backupPaths.length === 0} onClick={() => bridge?.openPath(directoryFromPath(merge.backupPaths[0]))}>
                          Open Backup Folder
                        </Button>
                      </div>
                    </CardContent>
                  </Card>
                  <Card className="min-h-0 flex flex-1 flex-col overflow-hidden">
                    <CardHeader><CardTitle>Merge Log</CardTitle></CardHeader>
                    <CardContent className="min-h-0 flex-1">
                      <RunLog lines={merge.logLines} />
                    </CardContent>
                  </Card>
                </div>
                <Card className="min-h-0 flex flex-col overflow-hidden">
                  <CardHeader>
                    <CardTitle>Merge Summary</CardTitle>
                    <CardDescription>Each file holds up to 1,000 unique SOs. The first copy of a duplicate is kept.</CardDescription>
                  </CardHeader>
                  <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                    <MetricGrid items={[
                      { key: "unique", label: "Unique SOs", value: merge.paths.length ? String(merge.uniqueSos) : "--" },
                      { key: "duplicates", label: "Duplicates skipped", value: merge.paths.length ? String(merge.duplicatesSkipped) : "--" },
                      { key: "tras", label: "TRAS combined", value: merge.paths.length ? String(merge.trasCount) : "--" },
                      { key: "files", label: "Files created", value: merge.paths.length ? String(merge.paths.length) : "--" },
                      { key: "backups", label: "Source backups", value: merge.backupPaths.length ? String(merge.backupPaths.length) : "--" },
                    ]} />
                    {merge.paths.length > 0 && (
                      <div className="space-y-2">
                        {merge.paths.map((path, index) => (
                          <div key={path} className="flex min-w-0 items-center justify-between gap-3 rounded-lg border border-border bg-muted/40 px-4 py-3">
                            <div className="min-w-0">
                              <p className="text-sm font-medium">{index === 0 ? "Combined LKS" : `Balance ${index}`}</p>
                              <p className="truncate text-xs text-muted-foreground" title={path}>{basename(path)}</p>
                            </div>
                            <Button variant="secondary" onClick={() => bridge?.openPath(path)}>Open</Button>
                          </div>
                        ))}
                      </div>
                    )}
                  </CardContent>
                </Card>
              </div>
            ) : activeModule === "pdf" ? (
              <div className="grid h-full grid-cols-1 gap-3 lg:grid-cols-[minmax(0,0.9fr)_minmax(0,1.1fr)]">
                <div className="flex min-h-0 flex-col gap-3">
                  <Card>
                    <CardHeader>
                      <CardTitle>Completed LKS Workbook</CardTitle>
                      <CardDescription>Save your manual edits, then select the completed .xlsm file.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-4">
                      <Field label="LKS workbook">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={pdf.inputPath} readOnly placeholder="Select completed .xlsm" />
                          <Button variant="secondary" onClick={() => browseFile("pdfInput")} disabled={pdf.running}>Browse</Button>
                        </div>
                      </Field>
                      <div className="flex flex-wrap gap-2.5">
                        <Button onClick={startPdfRun} disabled={pdf.running || accessBlocked("pdf")}>Convert to PDF</Button>
                        <Button variant="secondary" disabled={!pdf.result || pdf.running} onClick={() => bridge?.openPath(pdf.result?.output_dir || "")}>Open Output Folder</Button>
                      </div>
                      <p className="text-xs text-muted-foreground">The original workbook is opened read-only. PDFs are saved beside it in a PDF Exports folder.</p>
                    </CardContent>
                  </Card>
                  <Card className="flex min-h-0 flex-1 flex-col overflow-hidden">
                    <CardHeader><CardTitle>Conversion Log</CardTitle></CardHeader>
                    <CardContent className="min-h-0 flex-1">
                      <RunLog lines={pdf.logLines} />
                    </CardContent>
                  </Card>
                </div>
                <Card className="flex min-h-0 flex-col overflow-hidden">
                  <CardHeader>
                    <CardTitle>Generated PDFs</CardTitle>
                    <CardDescription>SUMMARY and KPI together, CLAIM, and ATTACHMENT in four-page parts.</CardDescription>
                  </CardHeader>
                  <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                    <MetricGrid items={[
                      { key: "dates", label: "Summary dates", value: pdf.result ? String(pdf.result.summary_dates) : "--" },
                      { key: "claim", label: "CLAIM SOs", value: pdf.result ? String(pdf.result.claim_sos) : "--" },
                      { key: "attachment", label: "ATTACHMENT SOs", value: pdf.result ? String(pdf.result.attachment_sos) : "--" },
                      { key: "parts", label: "ATTACHMENT PDFs", value: pdf.result ? String(pdf.result.attachment_paths.length) : "--" },
                    ]} />
                    {pdf.result && [
                      { label: "SUMMARY + KPI", path: pdf.result.summary_path },
                      { label: "CLAIM", path: pdf.result.claim_path },
                      ...pdf.result.attachment_paths.map((path, index) => ({ label: `ATTACHMENT Part ${index + 1}`, path })),
                    ].map((item) => (
                      <div key={item.path} className="flex min-w-0 items-center justify-between gap-3 rounded-xl border border-border px-4 py-3">
                        <div className="min-w-0"><p className="text-sm font-medium">{item.label}</p><p className="truncate text-xs text-muted-foreground" title={item.path}>{basename(item.path)}</p></div>
                        <Button variant="secondary" onClick={() => bridge?.openPath(item.path)}>Open</Button>
                      </div>
                    ))}
                  </CardContent>
                </Card>
              </div>
            ) : (
              <Card className="flex h-full min-h-0 flex-col overflow-hidden">
                <CardHeader className="flex-row items-center justify-between space-y-0">
                  <div>
                    <CardTitle>Run History</CardTitle>
                    <CardDescription>Local history and observation-only usage sync. Workbooks and images stay on this laptop.</CardDescription>
                  </div>
                  <Button variant="secondary" onClick={refreshHistory}>Refresh</Button>
                </CardHeader>
                <CardContent className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto">
                  <div className="shrink-0 rounded-xl border border-border bg-muted/20 p-3">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-medium">{syncStatus?.busy ? "Connection task running..." : syncStatus?.connection.activated ? "Usage connection" : "Connect this laptop"}</p>
                        <p className="mt-1 text-xs text-muted-foreground" role="status">{syncStatus?.connection.message || "Checking connection settings..."}</p>
                        {access && <p className={cn("mt-1 text-xs", access.enforced && !access.allowed ? "text-destructive" : "text-muted-foreground")}>{access.message}</p>}
                        {syncError && <p className="mt-1 text-xs text-destructive" role="alert">{syncError}</p>}
                      </div>
                      <div className="flex flex-wrap gap-2">
                        <Button variant="secondary" disabled={!bridge || syncStatus?.busy} onClick={() => { setSyncError(""); setActivationOpen(true); }}>{syncStatus?.connection.activated ? "Reactivate" : "Activate laptop"}</Button>
                        <Button disabled={!syncStatus?.connection.activated || syncStatus.busy} onClick={() => bridge?.syncUsageNow()}>Sync now</Button>
                      </div>
                    </div>
                    <div className="mt-3 flex flex-wrap items-center justify-between gap-3 border-t border-border pt-3">
                      <div className="min-w-0 flex-1 text-xs text-muted-foreground">
                        <p>{syncStatus?.background.message || "Background task not enabled."}</p>
                        {syncStatus?.connection.last_success_at && <p className="mt-1">Last successful sync: {new Date(syncStatus.connection.last_success_at).toLocaleString()}</p>}
                        {syncStatus?.connection.next_attempt_at && <p className="mt-1">Retry no earlier than: {new Date(syncStatus.connection.next_attempt_at).toLocaleString()}</p>}
                        {syncStatus?.connection.vendor_status === "suspended" && <p className="mt-1">Server account is suspended. Backlog sync remains allowed, but offline access will not renew.</p>}
                      </div>
                      <Button variant="secondary" disabled={syncStatus?.busy || (!syncStatus?.background.enabled && !syncStatus?.connection.activated)}
                        onClick={() => bridge?.setBackgroundSync(!syncStatus?.background.enabled)}>
                        {syncStatus?.background.enabled ? "Disable background sync" : syncStatus?.background.state === "repair_needed" ? "Repair background sync" : "Enable background sync"}
                      </Button>
                    </div>
                  </div>
                  {(Boolean(history?.legacy_runs) || legacyHistory) && <label className="flex items-center gap-2 text-sm"><input type="checkbox" checked={legacyHistory} onChange={(event) => { setHistory(null); setLegacyHistory(event.target.checked); }} />Show legacy history (unassigned, not this vendor's usage)</label>}
                  {history?.error && <p className="text-sm text-destructive">History unavailable: {history.error}</p>}
                  <div className="grid grid-cols-3 gap-3">
                    <div className="rounded-xl border border-border p-4"><p className="text-xs text-muted-foreground">Runs recorded</p><p className="text-2xl font-semibold">{history?.total_runs ?? "--"}</p></div>
                    <div className="rounded-xl border border-border p-4"><p className="text-xs text-muted-foreground">New unique SOs</p><p className="text-2xl font-semibold">{history?.unique_sos ?? "--"}</p></div>
                    <div className="rounded-xl border border-border p-4"><p className="text-xs text-muted-foreground">Pending sync</p><p className="text-2xl font-semibold">{history?.pending_events ?? "--"}</p><p className="text-xs text-muted-foreground">Job events, not SOs{history?.review_events ? ` / ${history.review_events} need review` : ""}</p></div>
                  </div>
                  <p className="text-xs text-muted-foreground">{legacyHistory ? "Historical runs are preserved without changing their vendor. They are excluded from the new vendor totals." : "Vendor counts start at setup. Legacy SOs are not deduplicated against new runs. Counts are local, not verified billing totals across devices."}</p>
                  <ScrollArea className="min-h-0 flex-1 rounded-xl border border-border">
                    <div className="divide-y divide-border">
                      {history?.runs.length === 0 && <p className="p-4 text-sm text-muted-foreground">No runs recorded yet.</p>}
                      {history?.runs.map((run) => (
                        <div key={run.id} className="grid grid-cols-[minmax(0,1fr)_auto] items-center gap-3 p-4">
                          <div className="min-w-0">
                            <p className="truncate text-sm font-medium" title={run.source_label}>{run.operation.toUpperCase()} · {run.source_label}</p>
                            <p className="text-xs text-muted-foreground">{new Date(run.created_at).toLocaleString()} · Processed {run.processed_sos} · New {run.billable_sos} · Repeated {run.repeated_sos}</p>
                          </div>
                          <Button variant="secondary" disabled={!run.output_path} onClick={() => bridge?.openPath(run.output_path)}>Open</Button>
                          <p className={cn("col-span-2 text-xs", run.delivery_state === "review" ? "text-destructive" : "text-muted-foreground")}>{run.delivery_state === "pending" ? "Queued for sync" : run.delivery_state === "acknowledged" ? "Acknowledged by server - not billed" : run.delivery_state === "review" ? `Needs review: ${run.review_reason || "Contact support. Event preserved locally."}` : "Local history only - not queued"}</p>
                        </div>
                      ))}
                    </div>
                  </ScrollArea>
                </CardContent>
              </Card>
            )}
          </div>
        </main>
      </div>

      <Dialog open={setupReady && !profile}>
        <DialogContent onEscapeKeyDown={(event) => event.preventDefault()} onPointerDownOutside={(event) => event.preventDefault()}>
          <DialogHeader>
            <DialogTitle>Set up this installation</DialogTitle>
            <DialogDescription>Installer setup. Use the same vendor ID on every laptop belonging to the company. Each installation gets its own device ID.</DialogDescription>
          </DialogHeader>
          {profileError ? <p role="alert" className="text-sm text-destructive">{profileError} Contact support before continuing; existing data has not been reset.</p> : <>
            <Field label="Vendor ID"><Input value={vendorId} onChange={(event) => setVendorId(event.target.value)} placeholder="e.g. bs-global" maxLength={64} disabled={savingProfile} /></Field>
            <Field label="Vendor name"><Input value={vendorName} onChange={(event) => setVendorName(event.target.value)} placeholder="e.g. BS Global Ventures" maxLength={120} disabled={savingProfile} /></Field>
            <fieldset className="space-y-2"><legend className="mb-2 text-sm font-medium">Enabled features</legend>{(Object.keys(features) as FeatureKey[]).map((key) => <label key={key} className="flex items-center gap-2 text-sm"><input type="checkbox" checked={features[key]} disabled={savingProfile} onChange={(event) => setFeatures((current) => ({ ...current, [key]: event.target.checked }))} />{moduleMeta[key].label}</label>)}</fieldset>
            <p className="text-xs text-muted-foreground">Payslip is off by default. Enable it for BS Global. Existing history stays unassigned and is not billed or transferred. This profile is local configuration, not online activation.</p>
            {setupError && <p role="alert" className="text-sm text-destructive">{setupError}</p>}
            <Button disabled={savingProfile || !vendorId.trim() || !vendorName.trim()} onClick={saveVendorProfile}>{savingProfile ? "Saving..." : "Save installation profile"}</Button>
          </>}
        </DialogContent>
      </Dialog>

      <Dialog open={activationOpen} onOpenChange={(open) => { setActivationOpen(open); if (!open) setActivationCode(""); }}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Activate this laptop</DialogTitle>
            <DialogDescription>In the admin dashboard, open {profile?.vendor_name || "your vendor"}, then issue an activation code for this device ID.</DialogDescription>
          </DialogHeader>
          <div className="grid gap-3">
            <Field label="Vendor ID"><Input readOnly value={profile?.vendor_id || ""} /></Field>
            <Field label="Device ID"><div className="flex gap-2"><Input readOnly value={profile?.device_id || ""} /><Button variant="secondary" onClick={() => bridge?.copyDeviceId()}>Copy</Button></div></Field>
            <Field label="Laptop label"><Input value={laptopLabel} onChange={(event) => setLaptopLabel(event.target.value)} maxLength={100} /></Field>
            <Field label="One-time activation code"><Input type="password" autoComplete="off" value={activationCode} onChange={(event) => setActivationCode(event.target.value)} maxLength={100} /></Field>
            <p className="text-xs text-muted-foreground">Activation sends queued job metadata and protected SO fingerprints to lks-api.nuaim.my. No files, images, filenames or raw SO numbers are uploaded. Existing profile and history are preserved. Licensed builds require a successful sync at least every seven days. No billing is enabled.</p>
            {syncError && <p role="alert" className="text-sm text-destructive">{syncError}</p>}
          </div>
          <DialogFooter className="gap-2">
            <Button variant="secondary" onClick={() => setActivationOpen(false)}>Close</Button>
            <Button disabled={!activationCode.trim() || !laptopLabel.trim() || syncStatus?.busy} onClick={activateLaptop}>{syncStatus?.busy ? "Connecting..." : "Activate and sync"}</Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      <Dialog open={lksNumbersOpen} onOpenChange={setLksNumbersOpen}>
        <DialogContent className="max-w-2xl">
          <DialogHeader>
            <DialogTitle>LKS run counts</DialogTitle>
            <DialogDescription>Full results from the latest LKS run.</DialogDescription>
          </DialogHeader>
          <MetricGrid items={lksSummaryMetrics} />
          {Object.keys(lks.trasByDate).length > 0 && <div>
            <p className="mb-1 text-sm font-medium">TRAS by date</p>
            <p className="mb-2 text-xs text-muted-foreground">These rows were excluded from the LKS output.</p>
            <div className="grid gap-1.5 sm:grid-cols-2">
              {Object.entries(lks.trasByDate).map(([label, value]) => (
                <div key={label} className="flex items-center justify-between rounded-md border border-border px-3 py-2 text-sm">
                  <span>{label}</span><span className="font-medium">{value}</span>
                </div>
              ))}
            </div>
          </div>}
          <DialogFooter><Button onClick={() => setLksNumbersOpen(false)}>Done</Button></DialogFooter>
        </DialogContent>
      </Dialog>

      <Dialog open={infoOpen} onOpenChange={setInfoOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>App Information</DialogTitle>
            <DialogDescription>
              Version, installation and support.
            </DialogDescription>
          </DialogHeader>
          <div className="grid gap-3">
            <InfoRow label="Version" value={version} />
            <InfoRow label="Vendor" value={profile?.vendor_name || "Not assigned"} />
            <InfoRow label="Vendor ID" value={profile?.vendor_id || "--"} />
            <InfoRow label="Device ID" value={profile?.device_id || "--"} />
            <InfoRow label="Support Email" value={supportEmail} />
            <InfoRow label="Support Phone" value={supportPhone} />
          </div>
          <DialogFooter className="gap-2 pt-2">
            {profile && <Button variant="secondary" onClick={() => { setInfoOpen(false); setActiveModule("history"); }}>Usage connection</Button>}
            <Button variant="secondary" onClick={() => bridge?.checkUpdates(activeModule)}>
              Check Updates
            </Button>
            <Button onClick={() => setInfoOpen(false)}>Done</Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      <Dialog open={appendOpen} onOpenChange={setAppendOpen}>
        <DialogContent>
          <DialogHeader>
            <p className="eyebrow">Existing Data Found</p>
            <DialogTitle>Append to the current template?</DialogTitle>
            <DialogDescription>
              The template already has {appendPrompt.existing} SOs. The current run will add {appendPrompt.incoming} new SOs.
            </DialogDescription>
          </DialogHeader>
          <DialogFooter className="gap-2 pt-2">
            <Button variant="secondary" onClick={() => respondAppendConfirmation(false)}>
              Cancel Run
            </Button>
            <Button onClick={() => respondAppendConfirmation(true)}>Continue</Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      {createPortal(<div className="pointer-events-none fixed bottom-6 right-6 z-[60] flex flex-col gap-3" role="status" aria-live="polite">
        {toasts.map((toast) => (
          <div
            key={toast.id}
            className={cn(
              "w-[320px] rounded-lg border bg-card px-4 py-3",
              toast.level === "error" && "border-destructive/20",
              toast.level === "success" && "border-success/20",
            )}
          >
            <p className="text-sm font-semibold">
              {toast.level === "error" ? "Action failed" : toast.level === "success" ? "Done" : "Notice"}
            </p>
            <p className="mt-1 text-sm text-muted-foreground">{toast.message}</p>
          </div>
        ))}
      </div>, document.body)}
    </>
  );
}

function Field({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="space-y-2">
      <label className="text-sm font-medium text-foreground">{label}</label>
      {children}
    </div>
  );
}

function MetricGrid({
  items,
}: {
  items: Array<{ key: string; label: string; value: string }>;
}) {
  return (
    <div className="grid grid-cols-2 gap-2 lg:grid-cols-3">
      {items.map((item) => (
        <div key={item.key} className="min-w-0 rounded-lg border border-border bg-background px-3 py-2.5">
          <p className="text-[10px] font-semibold uppercase tracking-[0.14em] text-muted-foreground">
            {item.label}
          </p>
          <p className="mt-1 text-base font-semibold tracking-tight text-foreground break-words">
            {item.value}
          </p>
        </div>
      ))}
    </div>
  );
}

function buildMetricItems(
  schema: Array<{ key: string; label: string }>,
  summary: Record<string, string | number> | null,
) {
  return schema.map((item) => ({
    key: item.key,
    label: item.label,
    value:
      summary && Object.prototype.hasOwnProperty.call(summary, item.key)
        ? String(summary[item.key])
        : "--",
  }));
}

function buildPayslipMetricItems(summary: PayslipRunResult | null) {
  const items: Array<{ key: string; label: string; value: string }> = [
    {
      key: "total-sos",
      label: "Total SOs",
      value: summary?.claimSummary ? String(summary.claimSummary.countedRows) : "--",
    },
  ];

  const fileSummaries = summary?.claimSummary?.fileSummaries ?? [];
  fileSummaries.forEach((fileSummary, index) => {
    items.push({
      key: `${fileSummary.fileName}-${index}`,
      label: simplifyLksFileLabel(fileSummary.fileName, index),
      value: String(fileSummary.countedRows),
    });
  });

  return items;
}

function simplifyLksFileLabel(fileName: string, index: number) {
  const match = fileName.match(/lks\s*(\d+)/i);
  if (match) {
    return `LKS ${match[1]} SOs`;
  }
  return `LKS ${index + 1} SOs`;
}

function DetailRow({ label, value }: { label: string; value: string }) {
  return (
    <div className="rounded-xl bg-background px-3 py-3">
      <p className="text-xs font-semibold uppercase tracking-[0.14em] text-muted-foreground">{label}</p>
      <p className="mt-1 break-all text-sm font-medium text-foreground">{value}</p>
    </div>
  );
}

function InfoRow({ label, value }: { label: string; value: string }) {
  return (
    <div className="grid grid-cols-[100px_minmax(0,1fr)] items-baseline gap-4 border-b border-border py-2 last:border-0">
      <p className="text-xs text-muted-foreground">{label}</p>
      <p className="break-words text-sm text-foreground">{value}</p>
    </div>
  );
}

function bridgeCall<T>(
  bridge: DesktopBridge,
  methodName: keyof DesktopBridge,
  ...args: (string | boolean)[]
): Promise<T> {
  return new Promise((resolve, reject) => {
    const candidate = bridge[methodName];
    if (typeof candidate !== "function") {
      reject(new Error(`Bridge method not found: ${String(methodName)}`));
      return;
    }

    try {
      (candidate as (...callArgs: unknown[]) => void)(...args, (value: T) => resolve(value));
    } catch (error) {
      reject(error);
    }
  });
}

function trimPlaceholder(values: string[], placeholder: string) {
  return values.length === 1 && values[0] === placeholder ? [] : values;
}

function basename(path: string) {
  const parts = path.split(/[\\/]/);
  return parts[parts.length - 1] || path;
}

function directoryFromPath(path: string) {
  const parts = path.split(/[\\/]/);
  parts.pop();
  return parts.join("\\");
}

function formatMonthLabel(value: Date) {
  return value.toLocaleDateString("en-GB", { month: "long", year: "numeric" });
}

function formatDateInput(value: Date) {
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, "0");
  const day = String(value.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

export default App;
