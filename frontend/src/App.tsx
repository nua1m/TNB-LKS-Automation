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
import { MonthPicker } from "@/components/month-picker";
import { AutoLKSLogo } from "@/components/autolks-logo";
import { ActionPicker } from "@/components/action-picker";
import { PaymentDatePicker } from "@/components/payment-date-picker";

type ModuleKey = "lks" | "payslip" | "merge" | "pdf" | "history" | "account";
type FeatureKey = Exclude<ModuleKey, "history" | "account">;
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
    summary?: Record<string, string | number> | null;
    tras_by_date?: Record<string, number> | null;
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
  requestSnapshot: (requestId: string, includeHistory: boolean, legacy: boolean, month: string) => void;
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
    title: "Create Payslips",
    description: "Create monthly payslips for your workers.",
  },
  merge: {
    label: "Workbooks",
    title: "Combine LKS",
    description: "Bring a previous balance and a new LKS together.",
  },
  pdf: {
    label: "Exports",
    title: "Export PDFs",
    description: "Turn your reviewed LKS into upload-ready PDF files.",
  },
  history: {
    label: "Records",
    title: "Activity",
    description: "Find past runs and open their results.",
  },
  account: {
    label: "Settings",
    title: "Account",
    description: "Manage this laptop's connection and access.",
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
  const nextToastId = useRef(0);
  const recentToasts = useRef(new Map<string, number>());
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
  const [payslipMode, setPayslipMode] = useState<"workbook" | "lks">("workbook");
  const [defaultCalcPath, setDefaultCalcPath] = useState("");
  const [legacyHistory, setLegacyHistory] = useState(false);
  const [activityType, setActivityType] = useState("all");
  const [activityMonth, setActivityMonth] = useState(() => {
    const today = new Date();
    return `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}`;
  });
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
  const [expandedRunId, setExpandedRunId] = useState<string | null>(null);
  const [historyNumbersOpen, setHistoryNumbersOpen] = useState(false);
  const [historyRevision, setHistoryRevision] = useState(0);
  const [syncStatus, setSyncStatus] = useState<SyncStatus | null>(null);
  const [syncError, setSyncError] = useState("");
  const [runFailure, setRunFailure] = useState<string | null>(null);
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
  const [payslipLogOpen, setPayslipLogOpen] = useState(false);
  const [mergeLogOpen, setMergeLogOpen] = useState(false);
  const [pdfLogOpen, setPdfLogOpen] = useState(false);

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
              if (initial.profile && !initial.profile.features.lks) setActiveModule("account");
              setVersion(initial.version || "0.0.0");
              setSupportEmail(initial.supportEmail || "syahmi@nuaim.my");
              setSupportPhone(initial.supportPhone || "+60 18 2605 390");
              setDefaultCalcPath(initial.defaults.calcPath || "");
              setPayslip((current) => ({
                ...current,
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
    bridge?.requestSnapshot(String(++snapshotRequest.current), activeModule === "history" || activeModule === "account",
      legacyHistory, activeModule === "history" ? activityMonth : "");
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
    const selection = `${profile.vendor_id}:${legacyHistory}:${activeModule === "history" ? activityMonth : ""}`;
    if (snapshotSelection.current !== selection) {
      snapshotSelection.current = selection;
      setHistory(null);
    }
    refreshHistory();
    const timer = window.setInterval(refreshHistory, activeModule === "history" || activeModule === "account" ? 10000 : 60000);
    return () => { window.clearInterval(timer); ++snapshotRequest.current; };
  }, [bridge, profile, activeModule, legacyHistory, activityMonth, historyRevision]);

  function deliverLogs(events: Array<Extract<DesktopEvent, { type: "log" }>>) {
    const append = (lines: string[], placeholder: string, messages: string[]) => {
      const next = [...trimPlaceholder(lines, placeholder)];
      for (const message of messages) if (next[next.length - 1] !== message) next.push(message);
      return next;
    };
    const groups = { lks: [] as string[], payslip: [] as string[], merge: [] as string[], pdf: [] as string[] };
    for (const event of events) if (event.module !== "history" && event.module !== "account") groups[event.module].push(event.message);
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
      setActiveModule(result.profile.features.lks ? "lks" : "account");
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
    if (payload.type === "runFailed") setRunFailure(payload.message);
    if (payload.type === "runStarted") setRunFailure(null);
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
      return;
    }

    if (payload.type === "runFailed" && payload.module === "payslip") {
      setPayslipLogOpen(true);
      setPayslip((current) => ({
        ...current,
        running: false,
        logLines: [
          ...trimPlaceholder(current.logLines, "No generation started yet."),
          `Generation failed: ${payload.message}`,
        ],
      }));
      return;
    }

    if (payload.type === "runFailed" && payload.module === "merge") {
      setMergeLogOpen(true);
      setMerge((current) => ({
        ...current,
        running: false,
        logLines: [...current.logLines, `Merge failed: ${payload.message}`],
      }));
      return;
    }

    if (payload.type === "runFailed" && payload.module === "pdf") {
      setPdfLogOpen(true);
      setPdf((current) => ({ ...current, running: false, logLines: [...current.logLines, `Conversion failed: ${payload.message}`] }));
      return;
    }
  }

  function addToast(level: ToastState["level"], message: string) {
    const now = Date.now();
    const key = `${level}:${message}`;
    if (now - (recentToasts.current.get(key) || 0) < 1500) return;
    recentToasts.current.set(key, now);
    for (const [entry, at] of recentToasts.current) if (now - at > 1500) recentToasts.current.delete(entry);
    const id = ++nextToastId.current;
    setToasts((current) => {
      const next = [...current, { id, level, message }];
      if (next.length > 2) {
        const replace = next.findIndex((toast) => toast.level !== "error");
        next.splice(replace < 0 ? 0 : replace, 1);
      }
      return next;
    });
    window.setTimeout(() => {
      setToasts((current) => current.filter((toast) => toast.id !== id));
    }, level === "error" ? 10000 : 4200);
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
        setPayslip((current) => ({ ...current, calcPath: selected, summary: null, lastOutputDir: "" }));
      }
      if (kind === "master") {
        setPayslip((current) => ({ ...current, masterPath: selected, summary: null, lastOutputDir: "" }));
      }
      if (kind === "mergePrevious") {
        setMerge((current) => ({ ...current, previousPath: selected, paths: [], backupPaths: [] }));
      }
      if (kind === "mergeNew") {
        setMerge((current) => ({ ...current, newPath: selected, paths: [], backupPaths: [] }));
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
        return { ...current, lksPaths: [...unique.values()], summary: null, lastOutputDir: "" };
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
        setMerge((current) => ({ ...current, outputDir: selected, paths: [], backupPaths: [] }));
      } else {
        setPayslip((current) => ({ ...current, outputDir: selected, summary: null, lastOutputDir: "" }));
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
    const calcPath = payslipMode === "lks" ? defaultCalcPath : payslip.calcPath.trim();
    if (!calcPath) {
      addToast("error", payslipMode === "lks" ? "The bundled calculation template is missing. Contact support." : "Select the calculation workbook.");
      return;
    }
    if (payslipMode === "lks" && payslip.lksPaths.length === 0) {
      addToast("error", "Add at least one LKS file.");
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
        calcPath,
        masterPath: payslip.masterPath.trim(),
        outputDir: payslip.outputDir.trim(),
        salaryMonth: payslip.salaryMonth.trim(),
        paymentDate: payslip.paymentDate.trim(),
        lksPaths: payslipMode === "lks" ? payslip.lksPaths : [],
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
  const filteredRuns = useMemo(() =>
    (history?.runs || []).filter(run => activityType === "all" || run.operation === activityType),
  [history?.runs, activityType]);
  const selectedRun = filteredRuns.find(run => run.id === expandedRunId) || filteredRuns[0];
  const selectedRunMetrics = selectedRun?.summary
    ? Object.entries(selectedRun.summary).map(([key, value]) => ({ key, label: key, value: String(value) }))
    : selectedRun?.operation === "lks" ? [
      { key: "processed", label: "SOs in this run", value: String(selectedRun.processed_sos) },
      { key: "new", label: "New on this laptop", value: String(selectedRun.billable_sos) },
      { key: "repeated", label: "Seen before here", value: String(selectedRun.repeated_sos) },
    ] : [];
  const selectedRunAtGlance = selectedRun?.operation === "lks" && selectedRun?.summary
    ? selectedRunMetrics.filter(item => ["Processed SOs", "Duplicate SOs skipped", "Rows needing review"].includes(item.key))
    : selectedRunMetrics.slice(0, 3);
  const groupedRuns = useMemo(() => {
    const groups = new Map<string, HistoryData["runs"]>();
    for (const run of filteredRuns) {
      const date = new Date(run.created_at).toLocaleDateString("en-GB", {
        weekday: "short", day: "numeric", month: "short", year: "numeric",
      });
      groups.set(date, [...(groups.get(date) || []), run]);
    }
    return [...groups.entries()];
  }, [filteredRuns]);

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
        if (activeModule === "history" || activeModule === "account" || source[activeModule].running) return;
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
        <aside className="flex w-[156px] shrink-0 flex-col overflow-y-auto border-r border-border bg-card px-3 py-3 lg:w-[200px] lg:px-4 lg:py-4">
          <AutoLKSLogo />

          <Separator className="my-3 lg:my-4" />

          <nav aria-label="Workspace" className="space-y-1">
            {Object.entries(moduleMeta).filter(([key]) => profile && key !== "account" && (key === "history" || (profile.features[key as FeatureKey]
              && !(access?.enforced && access.allowed && !access.features[key as FeatureKey])))).map(([key, value]) => (
              <button
                key={key}
                type="button"
                aria-current={activeModule === key ? "page" : undefined}
                onClick={() => setActiveModule(key as ModuleKey)}
                className={cn(
                  "w-full rounded-md border px-3 py-1.5 text-left lg:py-2",
                  activeModule === key
                    ? "border-primary/10 bg-accent text-accent-foreground"
                    : "border-transparent bg-transparent hover:bg-muted",
                )}
              >
                <span className="text-sm font-medium">{value.title}</span>
              </button>
            ))}
          </nav>

          <div className="mt-auto">
            <Separator className="my-3" />
            <button type="button" aria-current={activeModule === "account" ? "page" : undefined}
              onClick={() => setActiveModule("account")}
              className={cn("flex w-full items-center gap-2.5 rounded-md border px-3 py-1.5 text-left text-sm font-medium lg:py-2",
                activeModule === "account" ? "border-primary/10 bg-accent text-accent-foreground" : "border-transparent hover:bg-muted")}>
              <svg aria-hidden="true" className="h-4 w-4 shrink-0" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.6">
                <circle cx="10" cy="6.5" r="3" />
                <path d="M3.5 17c.3-3.1 2.7-5 6.5-5s6.2 1.9 6.5 5" strokeLinecap="round" />
              </svg>
              Account
            </button>
          </div>
        </aside>

        <main className="flex min-w-0 flex-1 flex-col overflow-hidden px-3 py-3 lg:px-4 lg:py-4 xl:px-5">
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

          {access?.enforced && activeModule !== "history" && activeModule !== "account" && (
            <div className={cn("mb-3 flex shrink-0 items-center justify-between gap-3 rounded-xl border px-3 py-2 text-xs",
              access.allowed && access.days_remaining > 2 ? "border-border text-muted-foreground" : "border-foreground text-foreground")}>
              <span>{accessBlocked(activeModule as FeatureKey) && access.allowed ? "This module is not enabled for your vendor." : access.message}</span>
              <Button variant="secondary" onClick={() => setActiveModule("account")}>Open account</Button>
            </div>
          )}

          <div className="min-h-0 min-w-0 flex-1 overflow-y-auto lg:overflow-hidden">
            {!profile ? <p className="text-sm text-muted-foreground">Complete installation setup to continue.</p> : activeModule === "lks" ? (
              <div className="grid grid-cols-1 gap-3 lg:h-full lg:grid-cols-[minmax(0,0.95fr)_minmax(0,1.05fr)]">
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

                  <Card className={cn("min-h-0 flex flex-col", lksLogOpen && "min-h-[180px] flex-1 overflow-hidden lg:min-h-0")}>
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
                  <Card className="flex min-h-[180px] flex-1 flex-col overflow-hidden lg:min-h-0">
                    <CardHeader>
                      <CardTitle>3. Review and open</CardTitle>
                      <CardDescription>{lks.outputPath ? "Your LKS is ready. Check anything that needs attention before submitting." : "Your results will appear here after the LKS is created."}</CardDescription>
                    </CardHeader>
                    <CardContent className="min-h-0 flex flex-1 flex-col gap-3 overflow-auto lg:overflow-hidden">
                      {lks.outputPath ? <>
                        <div className="rounded-md bg-muted/30 p-3">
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
                        <Button className="mt-3" variant="soft" onClick={() => setLksNumbersOpen(true)}>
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
              <div className="grid grid-cols-1 gap-3 lg:h-full lg:grid-cols-[minmax(0,1fr)_minmax(0,1fr)]">
                <div className="flex min-h-0 flex-col gap-3">
                  <Card className="min-h-0 flex flex-1 flex-col overflow-y-auto">
                    <CardHeader>
                      <CardTitle>1. Choose your source files</CardTitle>
                      <CardDescription>Choose how to prepare the salary figures.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-3">
                      <div role="group" aria-label="Payslip source" className="grid grid-cols-2 gap-1 rounded-lg border border-border bg-muted/40 p-1">
                        <button type="button" aria-pressed={payslipMode === "workbook"} disabled={payslip.running}
                          onClick={() => { setPayslipMode("workbook"); setPayslip(current => ({ ...current, summary: null, lastOutputDir: "" })); }}
                          className={cn("min-h-9 rounded-md px-2 py-1 text-xs font-medium leading-tight hover:bg-card focus-visible:ring-2 focus-visible:ring-ring disabled:opacity-50", payslipMode === "workbook" && "border border-border bg-card")}>Use calculation workbook</button>
                        <button type="button" aria-pressed={payslipMode === "lks"} disabled={payslip.running}
                          onClick={() => { setPayslipMode("lks"); setPayslip(current => ({ ...current, summary: null, lastOutputDir: "" })); }}
                          className={cn("min-h-9 rounded-md px-2 py-1 text-xs font-medium leading-tight hover:bg-card focus-visible:ring-2 focus-visible:ring-ring disabled:opacity-50", payslipMode === "lks" && "border border-border bg-card")}>Calculate from LKS</button>
                      </div>
                      <p className="text-xs text-muted-foreground">{payslipMode === "workbook" ? "Use salary figures already entered in a calculation workbook." : "Select LKS files. The app will fill its bundled calculation template."}</p>

                      {payslipMode === "workbook" ? <Field label="Filled calculation workbook">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.calcPath} readOnly placeholder="Select the filled TNB calculation workbook" />
                          <Button variant="secondary" onClick={() => browseFile("calc")} disabled={payslip.running}>
                            Browse
                          </Button>
                        </div>
                      </Field> : <Field label="LKS files">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.lksPaths.length === 0 ? "" : payslip.lksPaths.length === 1 ? payslip.lksPaths[0] : `${payslip.lksPaths.length} files selected`}
                            readOnly placeholder="No LKS files selected" />
                          <Button variant="secondary" onClick={browsePayslipLksFiles} disabled={payslip.running}>Add files</Button>
                        </div>
                        {payslip.lksPaths.length > 0 && <div className="mt-2 flex flex-wrap gap-2">
                          {payslip.lksPaths.map(value => <Badge key={value} variant="secondary" className="max-w-full truncate px-3 py-1.5 text-xs">{basename(value)}</Badge>)}
                        </div>}
                        {payslip.lksPaths.length > 0 && <Button variant="ghost" className="mt-1" onClick={() => setPayslip(current => ({ ...current, lksPaths: [], summary: null, lastOutputDir: "" }))} disabled={payslip.running}>Clear LKS files</Button>}
                      </Field>}

                      <Field label="Worker master file">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={payslip.masterPath} readOnly placeholder="Select the worker master workbook" />
                          <Button variant="secondary" onClick={() => browseFile("master")} disabled={payslip.running}>
                            Browse
                          </Button>
                        </div>
                      </Field>

                      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                        <Field label="Salary month">
                          <Input
                            value={payslip.salaryMonth}
                            onChange={(event) =>
                              setPayslip((current) => ({ ...current, salaryMonth: event.target.value, summary: null, lastOutputDir: "" }))
                            }
                            placeholder="Example: May 2026"
                            disabled={payslip.running}
                          />
                        </Field>
                        <Field label="Payment date">
                          <PaymentDatePicker value={payslip.paymentDate} disabled={payslip.running}
                            onChange={date => setPayslip(current => ({ ...current, paymentDate: date, summary: null, lastOutputDir: "" }))} />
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

                      <p className="text-sm font-medium">2. Create payslips</p>
                      <div className="grid grid-cols-1 gap-3 pt-1 md:grid-cols-2">
                        <Button onClick={startPayslipRun} disabled={payslip.running || accessBlocked("payslip")}>
                          {payslip.running ? "Creating payslips..." : "Create payslips"}
                        </Button>
                        <Button
                          variant="secondary"
                          disabled={payslip.running || !payslip.lastOutputDir}
                          onClick={() => bridge?.openPath(payslip.lastOutputDir)}
                        >
                          Open payslip folder
                        </Button>
                      </div>
                      <p role="status" className="text-xs text-muted-foreground">{payslip.running ? "Creating salary files and PDFs..." : payslip.summary ? "Payslips ready. Open the folder or review the results." : "Choose your files and dates. Open payslip folder becomes available after generation."}</p>
                    </CardContent>
                  </Card>
                </div>

                <div className="flex min-h-0 flex-col gap-3">
                  <Card className="flex min-h-[180px] flex-1 flex-col overflow-hidden lg:min-h-0">
                    <CardHeader>
                      <CardTitle>3. Review your payslips</CardTitle>
                      <CardDescription>{payslip.summary ? "Your files are ready. Check warnings before sharing." : "Results will appear here after generation."}</CardDescription>
                    </CardHeader>
                    <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                      {payslip.summary ? <>
                        <div className="rounded-md bg-muted/30 p-3">
                          <p className="text-base font-semibold">Payslips ready</p>
                          <p className="text-sm text-muted-foreground">{payslip.summary.generatedXlsxCount} Excel files and {payslip.summary.generatedPdfCount} PDFs created.</p>
                          <Button className="mt-3" onClick={() => bridge?.openPath(payslip.summary?.outputDir || "")}>Open payslip folder</Button>
                        </div>
                        {(payslip.summary.warnings.length > 0 || payslip.summary.pdfFailures.length > 0) && <p role="status" className="rounded-md border border-border p-3 text-sm font-medium">
                          {payslip.summary.warnings.length + payslip.summary.pdfFailures.length} item(s) need attention. See details below.
                        </p>}
                        <MetricGrid items={payslipSummaryMetrics} />
                      </> : <p className="rounded-md border border-dashed border-border p-5 text-sm text-muted-foreground">No payslips created yet.</p>}

                      {payslip.summary && (
                        <div className="space-y-3 rounded-lg bg-muted/40 p-3.5">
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

                  <LogCard open={payslipLogOpen} onToggle={() => setPayslipLogOpen(value => !value)} lines={payslip.logLines} />
                </div>
              </div>
            ) : activeModule === "merge" ? (
              <div className={cn("grid grid-cols-1 gap-3 lg:h-full", merge.paths.length ? "lg:grid-cols-[minmax(0,1fr)_minmax(0,1fr)]" : "lg:grid-cols-[minmax(0,1.4fr)_minmax(280px,0.6fr)]")}>
                <div className="flex min-h-0 flex-col gap-3">
                  <Card>
                    <CardHeader>
                      <CardTitle>1. Choose two LKS files</CardTitle>
                      <CardDescription>Select the previous balance first, then the new file. Both are backed up before combining.</CardDescription>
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
                      <p className="text-sm font-medium">2. Combine files</p>
                      <div className="flex flex-wrap gap-3 pt-1">
                        <Button onClick={startMergeRun} disabled={merge.running || accessBlocked("merge")}>{merge.running ? "Combining..." : "Combine LKS"}</Button>
                        <Button variant="secondary" disabled={merge.running || merge.paths.length === 0} onClick={() => bridge?.openPath(merge.outputDir)}>
                          Open result folder
                        </Button>
                        <Button variant="secondary" disabled={merge.running || merge.backupPaths.length === 0} onClick={() => bridge?.openPath(directoryFromPath(merge.backupPaths[0]))}>
                          Open backups
                        </Button>
                      </div>
                      <p role="status" className="text-xs text-muted-foreground">{merge.running ? "Combining files and preserving source backups..." : merge.paths.length ? "Combined files ready on the right." : "Choose both files and an output folder. Result and backup folders become available after a successful run."}</p>
                    </CardContent>
                  </Card>
                </div>
                <div className="flex min-h-0 flex-col gap-3">
                  <Card className={cn("min-h-0 flex flex-col overflow-hidden", merge.paths.length ? "min-h-[180px] flex-1 lg:min-h-0" : "shrink-0")}>
                  <CardHeader>
                    <CardTitle>3. Review and open</CardTitle>
                    <CardDescription>{merge.paths.length ? "Your combined files and backups are ready." : "Results will appear here after combining."}</CardDescription>
                  </CardHeader>
                  <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                    {merge.paths.length ? <><div className="rounded-md bg-muted/30 p-3">
                      <p className="text-base font-semibold">Combined LKS ready</p>
                      <p className="text-sm text-muted-foreground">Each output holds up to 1,000 unique SOs. Repeated SOs are kept once.</p>
                      <Button className="mt-3" onClick={() => bridge?.openPath(merge.paths[0])}>Open combined LKS</Button>
                    </div><MetricGrid items={[
                      { key: "unique", label: "Unique SOs", value: merge.paths.length ? String(merge.uniqueSos) : "--" },
                      { key: "duplicates", label: "Duplicates skipped", value: merge.paths.length ? String(merge.duplicatesSkipped) : "--" },
                      { key: "tras", label: "TRAS combined", value: merge.paths.length ? String(merge.trasCount) : "--" },
                      { key: "files", label: "Files created", value: merge.paths.length ? String(merge.paths.length) : "--" },
                      { key: "backups", label: "Source backups", value: merge.backupPaths.length ? String(merge.backupPaths.length) : "--" },
                    ]} /></> : <p className="rounded-md border border-dashed border-border p-5 text-sm text-muted-foreground">No files combined yet.</p>}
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
                  <LogCard open={mergeLogOpen} onToggle={() => setMergeLogOpen(value => !value)} lines={merge.logLines} />
                </div>
              </div>
            ) : activeModule === "pdf" ? (
              <div className={cn("grid grid-cols-1 gap-3 lg:h-full", pdf.result ? "lg:grid-cols-[minmax(0,0.9fr)_minmax(0,1.1fr)]" : "lg:grid-cols-[minmax(0,1.4fr)_minmax(280px,0.6fr)]")}>
                <div className="flex min-h-0 flex-col gap-3">
                  <Card>
                    <CardHeader>
                      <CardTitle>1. Choose your reviewed LKS</CardTitle>
                      <CardDescription>Save your manual edits, then select the completed .xlsm file.</CardDescription>
                    </CardHeader>
                    <CardContent className="space-y-4">
                      <Field label="LKS workbook">
                        <div className="grid grid-cols-[minmax(0,1fr)_auto] gap-3">
                          <Input value={pdf.inputPath} readOnly placeholder="Select completed .xlsm" />
                          <Button variant="secondary" onClick={() => browseFile("pdfInput")} disabled={pdf.running}>Browse</Button>
                        </div>
                      </Field>
                      <p className="text-sm font-medium">2. Create PDFs</p>
                      <div className="flex flex-wrap gap-2.5">
                        <Button onClick={startPdfRun} disabled={pdf.running || accessBlocked("pdf")}>{pdf.running ? "Creating PDFs..." : "Create PDFs"}</Button>
                        <Button variant="secondary" disabled={!pdf.result || pdf.running} onClick={() => bridge?.openPath(pdf.result?.output_dir || "")}>Open PDF folder</Button>
                      </div>
                      <p role="status" className="text-xs text-muted-foreground">{pdf.running ? "Preparing the PDF files..." : pdf.result ? "PDFs ready on the right." : "Choose your reviewed LKS. Open PDF folder becomes available after a successful export."}</p>
                      <p className="text-xs text-muted-foreground">The original workbook is opened read-only. PDFs are saved beside it in a PDF Exports folder.</p>
                    </CardContent>
                  </Card>
                  <LogCard open={pdfLogOpen} onToggle={() => setPdfLogOpen(value => !value)} lines={pdf.logLines} />
                </div>
                <Card className={cn("flex min-h-0 flex-col overflow-hidden", pdf.result ? "min-h-[180px] lg:min-h-0" : "self-start")}>
                  <CardHeader>
                    <CardTitle>3. Review and open</CardTitle>
                    <CardDescription>{pdf.result ? "Your PDFs are ready for upload." : "Results will appear here after conversion."}</CardDescription>
                  </CardHeader>
                  <CardContent className="min-h-0 flex-1 space-y-4 overflow-auto">
                    {pdf.result ? <><div className="rounded-md bg-muted/30 p-3">
                      <p className="text-base font-semibold">PDFs ready</p>
                      <p className="text-sm text-muted-foreground">Summary + KPI, Claim and {pdf.result.attachment_paths.length} attachment part(s).</p>
                      <Button className="mt-3" onClick={() => bridge?.openPath(pdf.result?.output_dir || "")}>Open PDF folder</Button>
                    </div><MetricGrid items={[
                      { key: "dates", label: "Summary dates", value: pdf.result ? String(pdf.result.summary_dates) : "--" },
                      { key: "claim", label: "CLAIM SOs", value: pdf.result ? String(pdf.result.claim_sos) : "--" },
                      { key: "attachment", label: "ATTACHMENT SOs", value: pdf.result ? String(pdf.result.attachment_sos) : "--" },
                      { key: "parts", label: "ATTACHMENT PDFs", value: pdf.result ? String(pdf.result.attachment_paths.length) : "--" },
                    ]} /></> : <p className="rounded-md border border-dashed border-border p-5 text-sm text-muted-foreground">No PDFs created yet.</p>}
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
            ) : activeModule === "history" ? (
              <Card className="flex min-h-[600px] flex-col overflow-hidden lg:h-full lg:min-h-0">
                <CardHeader className="shrink-0 flex-row items-center justify-between gap-3 space-y-0 border-b border-border py-4">
                  <div className="min-w-0">
                    <CardTitle>Run history</CardTitle>
                    <CardDescription className="mt-1">Past work saved on this laptop.</CardDescription>
                  </div>
                  <Button variant="secondary" size="sm" onClick={refreshHistory}>Refresh</Button>
                </CardHeader>
                <CardContent className="flex min-h-0 flex-1 flex-col gap-3 p-4">
                  <div className="flex shrink-0 flex-wrap items-center gap-2">
                    <MonthPicker value={activityMonth} onChange={month => { setActivityMonth(month); setHistory(null); setExpandedRunId(null); }} />
                    <ActionPicker value={activityType} onChange={action => { setActivityType(action); setExpandedRunId(null); }} />
                    {(Boolean(history?.legacy_runs) || legacyHistory) && <label className="ml-auto flex items-center gap-2 text-xs text-muted-foreground"><input type="checkbox" checked={legacyHistory} onChange={(event) => { setHistory(null); setLegacyHistory(event.target.checked); setExpandedRunId(null); }} />Include runs from before vendor setup</label>}
                  </div>
                  {history?.error && <p className="text-sm text-destructive">History unavailable: {history.error}</p>}
                  <div className="grid shrink-0 grid-cols-2 divide-x divide-border rounded-lg border border-border">
                    <div className="px-4 py-3"><p className="text-xs text-muted-foreground">Runs this month</p><p className="mt-1 text-xl font-semibold tabular-nums">{history?.total_runs ?? "--"}</p></div>
                    <div className="px-4 py-3"><p className="text-xs text-muted-foreground">New SOs this month</p><p className="mt-1 text-xl font-semibold tabular-nums">{history?.unique_sos ?? "--"}</p></div>
                  </div>
                  {legacyHistory && <p className="shrink-0 text-xs text-muted-foreground">These runs were saved before a vendor was assigned. They appear here, but do not count toward this vendor's totals.</p>}
                  <div className="grid min-h-0 flex-1 grid-cols-1 grid-rows-[minmax(180px,1fr)_minmax(200px,1fr)] overflow-hidden rounded-lg border border-border lg:grid-cols-[minmax(240px,42%)_minmax(0,1fr)] lg:grid-rows-1">
                    <div className="flex min-h-0 flex-col border-b border-border lg:border-b-0 lg:border-r">
                      <div className="shrink-0 border-b border-border px-3 py-2 text-xs font-medium text-muted-foreground">
                        {filteredRuns.length} {filteredRuns.length === 1 ? "result" : "results"}{history && history.total_runs > history.runs.length ? ` | latest ${history.runs.length} runs loaded` : ""}
                      </div>
                      <ScrollArea className="min-h-0 flex-1">
                        {history?.runs.length === 0 && <p className="p-5 text-sm text-muted-foreground">No runs in this month. Choose another month.</p>}
                        {history && history.runs.length > 0 && filteredRuns.length === 0 && <p className="p-5 text-sm text-muted-foreground">No runs match this action.</p>}
                        {groupedRuns.map(([date, runs]) => <section key={date} aria-label={date}>
                          <h3 className="border-b border-border bg-muted/40 px-3 py-2 text-xs font-medium text-muted-foreground">{date}</h3>
                          {runs.map(run => <button type="button" key={run.id} onClick={() => setExpandedRunId(run.id)}
                            aria-label={`View summary for ${run.source_label}`} aria-current={selectedRun?.id === run.id ? "true" : undefined}
                            className={cn("flex w-full min-w-0 items-start gap-3 border-b border-l-2 border-b-border border-l-transparent px-3 py-3 text-left hover:bg-muted/40 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ring", selectedRun?.id === run.id && "border-l-blue-300 bg-blue-50") }>
                            <span className="min-w-0 flex-1">
                              <span className="block truncate text-sm font-medium" title={run.source_label}>{run.source_label}</span>
                              <span className="mt-1 block text-xs text-muted-foreground">{run.operation.toUpperCase()} | {new Date(run.created_at).toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" })}{run.processed_sos > 0 ? ` | ${run.processed_sos} SOs` : ""}</span>
                            </span>
                            <span aria-hidden="true" className="pt-1 text-muted-foreground">&gt;</span>
                          </button>)}
                        </section>)}
                      </ScrollArea>
                    </div>
                    <div className="flex min-h-0 min-w-0 flex-col">
                      {selectedRun ? <>
                        <div className="shrink-0 border-b border-border px-5 py-4">
                          <p className="text-xs font-medium uppercase tracking-wide text-muted-foreground">{selectedRun.operation} run</p>
                          <h3 className="mt-1 truncate text-base font-semibold" title={selectedRun.source_label}>{selectedRun.source_label}</h3>
                          <p className="mt-1 text-xs text-muted-foreground">{new Date(selectedRun.created_at).toLocaleString("en-MY", { dateStyle: "medium", timeStyle: "short" })}</p>
                          <Button className="mt-3" size="sm" disabled={!selectedRun.output_path} onClick={() => bridge?.openPath(selectedRun.output_path)}>Open result</Button>
                          {!selectedRun.output_path && <p className="mt-2 text-xs text-muted-foreground">No output file was recorded for this run.</p>}
                        </div>
                        <ScrollArea className="min-h-0 flex-1">
                          <div className="p-5">
                            <h4 className="mb-3 text-sm font-semibold">At a glance</h4>
                            {selectedRunAtGlance.length > 0 ? <>
                              {!selectedRun.summary && <p className="mb-3 text-xs text-muted-foreground">A full summary was not saved for this older run. These local counts are still available:</p>}
                              <MetricGrid items={selectedRunAtGlance} />
                              <Button className="mt-3" variant="soft" onClick={() => setHistoryNumbersOpen(true)}>
                                View all counts{selectedRun.tras_by_date && Object.keys(selectedRun.tras_by_date).length > 0 ? " and TRAS dates" : ""}
                              </Button>
                            </> : <p className="text-xs text-muted-foreground">This older run has no saved summary. Open its result to see the files.</p>}
                            {selectedRun.delivery_state === "review" && <p className="mt-4 text-xs text-destructive">Sync needs attention: {selectedRun.review_reason || "Contact support. This run remains saved locally."}</p>}
                            <p className="mt-4 border-t border-border pt-3 text-xs text-muted-foreground">Local counts only. This is not a bill.</p>
                          </div>
                        </ScrollArea>
                      </> : <div className="flex flex-1 items-center justify-center p-6 text-center text-sm text-muted-foreground">Select a run to see its summary.</div>}
                    </div>
                  </div>
                </CardContent>
              </Card>
            ) : (
              <Card className="flex min-h-0 flex-col overflow-hidden lg:h-full">
                <CardHeader><CardTitle>Connection &amp; access</CardTitle><CardDescription>{profile?.vendor_name || "This laptop"}</CardDescription></CardHeader>
                <CardContent className="flex min-h-0 flex-1 flex-col gap-4 overflow-auto">
                  <div className="shrink-0 rounded-xl border border-border bg-muted/20 p-3">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-medium">{syncStatus?.busy ? "Connection task running..." : syncStatus?.connection.activated ? "Usage connection" : "Connect this laptop"}</p>
                        <p className="mt-1 text-xs text-muted-foreground" role="status">{syncStatus?.connection.message || "Checking connection settings..."}</p>
                        {syncError && <SyncErrorNotice message={syncError} />}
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
                        {syncStatus?.connection.next_attempt_at && <p className="mt-1">Next connection attempt: {new Date(syncStatus.connection.next_attempt_at).toLocaleString()}</p>}
                        {syncStatus?.connection.vendor_status === "suspended" && <p className="mt-1">Your account is paused. Saved activity can still sync, but access cannot be extended. Contact support.</p>}
                      </div>
                      <Button variant="secondary" disabled={syncStatus?.busy || (!syncStatus?.background.enabled && !syncStatus?.connection.activated)}
                        onClick={() => bridge?.setBackgroundSync(!syncStatus?.background.enabled)}>
                        {syncStatus?.background.enabled ? "Disable background sync" : syncStatus?.background.state === "repair_needed" ? "Repair background sync" : "Enable background sync"}
                      </Button>
                    </div>
                  </div>
                  <div className="grid gap-3 sm:grid-cols-2">
                    <div className="rounded-md border border-border p-4"><p className="text-sm font-medium">Pending activity</p><p className="mt-1 text-2xl font-semibold">{history?.pending_events ?? "--"}</p><p className="text-xs text-muted-foreground">Runs waiting to sync{history?.review_events ? `; ${history.review_events} need support review` : ""}.</p></div>
                    <div className="rounded-md border border-border p-4"><p className="text-sm font-medium">Offline access</p><p className="mt-1 text-sm text-muted-foreground">{access?.message || "Checking access..."}</p></div>
                  </div>
                  <p className="text-xs text-muted-foreground">Workbooks and images stay on this laptop. Synced activity is for tracking only; you are not charged from these counts.</p>
                  <Button variant="secondary" className="self-start" onClick={() => setInfoOpen(true)}>App information and support</Button>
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
            {syncError && <SyncErrorNotice message={syncError} />}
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

      <Dialog open={historyNumbersOpen} onOpenChange={setHistoryNumbersOpen}>
        <DialogContent className="max-w-2xl">
          <DialogHeader>
            <DialogTitle>Run counts</DialogTitle>
            <DialogDescription>{selectedRun?.source_label || "Past run"}</DialogDescription>
          </DialogHeader>
          {!selectedRun?.summary && <p className="text-xs text-muted-foreground">A full summary was not saved for this older run.</p>}
          <MetricGrid items={selectedRunMetrics} />
          {selectedRun?.tras_by_date && Object.keys(selectedRun.tras_by_date).length > 0 && <div>
            <p className="mb-2 text-sm font-medium">TRAS by date</p>
            <div className="grid gap-1.5 sm:grid-cols-2">
              {Object.entries(selectedRun.tras_by_date).map(([label, value]) => (
                <div key={label} className="flex items-center justify-between rounded-md border border-border px-3 py-2 text-sm">
                  <span>{label}</span><span className="font-medium">{value}</span>
                </div>
              ))}
            </div>
          </div>}
          {selectedRun?.operation === "lks" && !selectedRun.tras_by_date && <p className="text-xs text-muted-foreground">TRAS dates were not saved for this older run.</p>}
          <DialogFooter><Button onClick={() => setHistoryNumbersOpen(false)}>Done</Button></DialogFooter>
        </DialogContent>
      </Dialog>

      <Dialog open={runFailure !== null} onOpenChange={open => { if (!open) setRunFailure(null); }}>
        <DialogContent>
          <DialogHeader><DialogTitle>We couldn't finish this run</DialogTitle>
            <DialogDescription>Check the selected files and output folder before trying again. If the problem continues, contact support with the details below.</DialogDescription></DialogHeader>
          <p className="break-words text-sm text-destructive">{runFailure}</p>
          <DialogFooter className="gap-2">
            <Button variant="soft" onClick={() => { setRunFailure(null); setInfoOpen(true); }}>Contact support</Button>
            <Button onClick={() => setRunFailure(null)}>Review inputs</Button>
          </DialogFooter>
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
            {profile && <Button variant="secondary" onClick={() => { setInfoOpen(false); setActiveModule("account"); }}>Account &amp; connection</Button>}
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
          <div role={toast.level === "error" ? "alert" : undefined}
            key={toast.id}
            className={cn(
              "w-[320px] rounded-lg border bg-card px-4 py-3",
              toast.level === "error" && "border-destructive/30 bg-red-50",
              toast.level === "success" && "border-success/30 bg-emerald-50",
            )}
          >
            <p className={cn("text-sm font-semibold", toast.level === "error" && "text-destructive", toast.level === "success" && "text-success")}>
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

function LogCard({ open, onToggle, lines }: { open: boolean; onToggle: () => void; lines: string[] }) {
  return <Card className={cn("min-h-0 flex flex-col", open && "min-h-[180px] flex-1 overflow-hidden lg:min-h-0")}>
    <CardHeader>
      <button type="button" aria-expanded={open} onClick={onToggle}
        className="flex w-full items-center justify-between text-left text-sm font-medium">
        <span>Run log</span><span aria-hidden="true">{open ? "-" : "+"}</span>
      </button>
      {!open && <CardDescription>Show detailed processing messages.</CardDescription>}
    </CardHeader>
    {open && <CardContent className="min-h-0 flex-1"><RunLog lines={lines} /></CardContent>}
  </Card>;
}

function MetricGrid({
  items,
}: {
  items: Array<{ key: string; label: string; value: string }>;
}) {
  return (
    <div className="grid grid-cols-2 gap-2 lg:grid-cols-3">
      {items.map((item) => (
        <div key={item.key} className="min-w-0 rounded-lg bg-muted/60 px-3 py-2.5">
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

function SyncErrorNotice({ message }: { message: string }) {
  return <div role="alert" className="mt-2 space-y-1 text-xs">
    <p className="font-medium text-destructive">We couldn't complete the connection.</p>
    <p className="text-muted-foreground">Check your internet connection. Try Sync now when the retry time has passed. If your account is paused or access is denied, contact support instead.</p>
    <details><summary className="cursor-pointer text-muted-foreground">Technical details for support</summary><p className="mt-1 break-words">{message}</p></details>
  </div>;
}
