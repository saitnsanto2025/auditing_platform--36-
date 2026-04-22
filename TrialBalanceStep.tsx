import { useState, useRef } from "react";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../../convex/_generated/api";
import { Id } from "../../../convex/_generated/dataModel";
import { toast } from "sonner";
import { DocumentUpload } from "../DocumentUpload";
import * as XLSX from "xlsx";

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface TrialBalanceStepProps {
  project: Project;
  onGoToNextStep?: () => void;
}

interface TrialBalanceEntry {
  _id?: Id<"trialBalanceEntries">;
  accountCode?: string;
  accountName: string;
  debitAmount?: number;
  creditAmount?: number;
  adjustmentDebit?: number;
  adjustmentCredit?: number;
  lineItem?: string;
  notes?: string;
  priorYearBalance?: number;
}

interface PriorYearRow {
  accountCode?: string;
  accountName: string;
  priorYearBalance?: number;
}

const emptyEntry: TrialBalanceEntry = {
  accountCode: "",
  accountName: "",
  debitAmount: undefined,
  creditAmount: undefined,
  adjustmentDebit: undefined,
  adjustmentCredit: undefined,
  lineItem: "",
  notes: "",
};

const LINE_ITEMS = [
  { value: "Fixed Assets", label: "Fixed Assets", category: "Asset" },
  { value: "Current Assets", label: "Current Assets", category: "Asset" },
  { value: "Fixed Liabilities", label: "Fixed Liabilities", category: "Liabilities" },
  { value: "Current Liabilities", label: "Current Liabilities", category: "Liabilities" },
  { value: "Administrative Expenses", label: "Administrative Expenses", category: "Expense" },
  { value: "Operating Expense", label: "Operating Expense", category: "Expense" },
  { value: "Financial Cost", label: "Financial Cost", category: "Expense" },
  { value: "Direct Cost", label: "Direct Cost", category: "Expense" },
  { value: "Revenue", label: "Revenue", category: "Revenue" },
  { value: "Equity", label: "Equity", category: "Equity" },
];

export function TrialBalanceStep({ project, onGoToNextStep }: TrialBalanceStepProps) {
  const [activeTab, setActiveTab] = useState("entries");
  const [newEntry, setNewEntry] = useState<TrialBalanceEntry>(emptyEntry);
  const [editingEntry, setEditingEntry] = useState<Id<"trialBalanceEntries"> | null>(null);
  const [csvData, setCsvData] = useState("");
  const [counterEntryId, setCounterEntryId] = useState<Id<"trialBalanceEntries"> | "">("");
  const [counterEntryNote, setCounterEntryNote] = useState("");
  const [importPreview, setImportPreview] = useState<TrialBalanceEntry[] | null>(null);
  const [importFileName, setImportFileName] = useState<string>("");
  const [importError, setImportError] = useState<string>("");
  const [lineItemSearch, setLineItemSearch] = useState("");
  const [lineItemDropdownOpen, setLineItemDropdownOpen] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const xlsxFileInputRef = useRef<HTMLInputElement>(null);

  // Prior year state
  const [showPriorYearModal, setShowPriorYearModal] = useState(false);
  const [priorYearEdits, setPriorYearEdits] = useState<Record<string, string>>({});
  const [priorYearImportPreview, setPriorYearImportPreview] = useState<PriorYearRow[] | null>(null);
  const [priorYearImportFileName, setPriorYearImportFileName] = useState("");
  const [priorYearImportError, setPriorYearImportError] = useState("");
  const [priorYearImportMatches, setPriorYearImportMatches] = useState<{ row: PriorYearRow; matched: boolean }[]>([]);
  const priorYearFileInputRef = useRef<HTMLInputElement>(null);
  const priorYearImportFileRef = useRef<HTMLInputElement>(null);

  const entries = useQuery(api.trialBalance.getEntries, { auditProjectId: project._id });
  const addEntry = useMutation(api.trialBalance.addEntry);
  const updateEntry = useMutation(api.trialBalance.updateEntry);
  const deleteEntry = useMutation(api.trialBalance.deleteEntry);
  const importFromCSV = useMutation(api.trialBalance.importFromCSV);
  const updatePriorYearBalance = useMutation(api.trialBalance.updatePriorYearBalance);
  const bulkUpdatePriorYearBalances = useMutation(api.trialBalance.bulkUpdatePriorYearBalances);

  const adjustmentDebit = newEntry.adjustmentDebit || 0;
  const adjustmentCredit = newEntry.adjustmentCredit || 0;
  const hasAdjustment = adjustmentDebit > 0 || adjustmentCredit > 0;

  const handleAddEntry = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newEntry.accountName.trim()) {
      toast.error("Account name is required");
      return;
    }

    if (adjustmentDebit > 0 && adjustmentCredit > 0) {
      toast.error("Use only one adjustment side (Adj. Dr or Adj. Cr)");
      return;
    }

    if (hasAdjustment && !counterEntryId) {
      toast.error("Please select where the counter entry should be posted");
      return;
    }

    if (counterEntryId && editingEntry && counterEntryId === editingEntry) {
      toast.error("Counter entry must be a different account");
      return;
    }

    try {
      let sourceEntryId: Id<"trialBalanceEntries">;

      if (editingEntry) {
        await updateEntry({
          entryId: editingEntry,
          accountCode: newEntry.accountCode || undefined,
          accountName: newEntry.accountName,
          debitAmount: newEntry.debitAmount || undefined,
          creditAmount: newEntry.creditAmount || undefined,
          adjustmentDebit: newEntry.adjustmentDebit || undefined,
          adjustmentCredit: newEntry.adjustmentCredit || undefined,
          lineItem: newEntry.lineItem || undefined,
          notes: newEntry.notes || undefined,
        });
        sourceEntryId = editingEntry;
        toast.success("Entry updated successfully");
        setEditingEntry(null);
      } else {
        const createdEntryId = await addEntry({
          auditProjectId: project._id,
          accountCode: newEntry.accountCode || undefined,
          accountName: newEntry.accountName,
          debitAmount: newEntry.debitAmount || undefined,
          creditAmount: newEntry.creditAmount || undefined,
          adjustmentDebit: newEntry.adjustmentDebit || undefined,
          adjustmentCredit: newEntry.adjustmentCredit || undefined,
          lineItem: newEntry.lineItem || undefined,
          notes: newEntry.notes || undefined,
        });
        sourceEntryId = createdEntryId;
        toast.success("Entry added successfully");
      }

      if (hasAdjustment && counterEntryId && entries) {
        const sourceEntry = entries.find((entry) => entry._id === sourceEntryId);
        const counterEntry = entries.find((entry) => entry._id === counterEntryId);

        if (!counterEntry) {
          toast.error("Counter entry account no longer exists");
        } else {
          const counterAmount = adjustmentDebit > 0 ? adjustmentDebit : adjustmentCredit;
          const updatedCounterAdjDebit = adjustmentCredit > 0
            ? (counterEntry.adjustmentDebit || 0) + counterAmount
            : counterEntry.adjustmentDebit;
          const updatedCounterAdjCredit = adjustmentDebit > 0
            ? (counterEntry.adjustmentCredit || 0) + counterAmount
            : counterEntry.adjustmentCredit;

          const adjustmentDirection = adjustmentDebit > 0 ? "Dr" : "Cr";
          const sourceAccountName = sourceEntry?.accountName || newEntry.accountName;
          const generatedCounterNote = `Counter for ${sourceAccountName} (${adjustmentDirection} ${counterAmount})`;
          const combinedCounterNote = [counterEntry.notes, generatedCounterNote, counterEntryNote.trim() || undefined]
            .filter(Boolean)
            .join(" | ");

          await updateEntry({
            entryId: counterEntryId,
            accountCode: counterEntry.accountCode,
            accountName: counterEntry.accountName,
            debitAmount: counterEntry.debitAmount,
            creditAmount: counterEntry.creditAmount,
            adjustmentDebit: updatedCounterAdjDebit,
            adjustmentCredit: updatedCounterAdjCredit,
            lineItem: counterEntry.lineItem,
            notes: combinedCounterNote,
          });

          toast.success("Counter entry posted successfully");
        }
      }

      setNewEntry(emptyEntry);
      setCounterEntryId("");
      setCounterEntryNote("");
    } catch (error) {
      toast.error("Failed to save entry");
      console.error(error);
    }
  };

  const handleEditEntry = (entry: any) => {
    setNewEntry({
      accountCode: entry.accountCode || "",
      accountName: entry.accountName,
      debitAmount: entry.debitAmount,
      creditAmount: entry.creditAmount,
      adjustmentDebit: entry.adjustmentDebit,
      adjustmentCredit: entry.adjustmentCredit,
      lineItem: entry.lineItem || "",
      notes: entry.notes || "",
    });
    setEditingEntry(entry._id);
    setCounterEntryId("");
    setCounterEntryNote("");
    // Scroll to form
    window.scrollTo({ top: 0, behavior: "smooth" });
  };

  const handleDeleteEntry = async (entryId: Id<"trialBalanceEntries">) => {
    if (confirm("Are you sure you want to delete this entry?")) {
      try {
        await deleteEntry({ entryId });
        toast.success("Entry deleted successfully");
      } catch (error) {
        toast.error("Failed to delete entry");
        console.error(error);
      }
    }
  };

  const handleCSVImport = async () => {
    if (!csvData.trim()) {
      toast.error("Please paste CSV data");
      return;
    }

    try {
      // Helper: parse a single CSV line respecting quoted fields
      const parseCSVLine = (line: string): string[] => {
        const result: string[] = [];
        let current = '';
        let inQuotes = false;
        for (let ci = 0; ci < line.length; ci++) {
          const ch = line[ci];
          if (ch === '"') {
            if (inQuotes && line[ci + 1] === '"') {
              current += '"';
              ci++; // skip escaped quote
            } else {
              inQuotes = !inQuotes;
            }
          } else if (ch === ',' && !inQuotes) {
            result.push(current.trim());
            current = '';
          } else {
            current += ch;
          }
        }
        result.push(current.trim());
        return result;
      };

      // Strip UTF-8 BOM and normalise CRLF → LF
      const normalizedCsv = csvData.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      const lines = normalizedCsv.trim().split('\n');
      const headers = parseCSVLine(lines[0]).map(h => h.toLowerCase());

      const entriesToImport: TrialBalanceEntry[] = [];

      for (let i = 1; i < lines.length; i++) {
        if (!lines[i].trim()) continue; // skip blank lines
        const values = parseCSVLine(lines[i]);
        const entry: TrialBalanceEntry = { ...emptyEntry };

        headers.forEach((header, index) => {
          const value = values[index];
          if (!value) return;

          switch (header) {
            case 'account code':
            case 'accountcode':
            case 'code':
              entry.accountCode = value;
              break;
            case 'account name':
            case 'accountname':
            case 'account':
            case 'name':
              entry.accountName = value;
              break;
            case 'debit':
            case 'debit amount':
            case 'debitamount':
              entry.debitAmount = parseFloat(value) || undefined;
              break;
            case 'credit':
            case 'credit amount':
            case 'creditamount':
              entry.creditAmount = parseFloat(value) || undefined;
              break;
            case 'adjustment debit':
            case 'adjustmentdebit':
            case 'adj debit':
            case 'adj dr':
              entry.adjustmentDebit = parseFloat(value) || undefined;
              break;
            case 'adjustment credit':
            case 'adjustmentcredit':
            case 'adj credit':
            case 'adj cr':
              entry.adjustmentCredit = parseFloat(value) || undefined;
              break;
            case 'line item':
            case 'lineitem':
            case 'line':
            case 'statement line item':
              entry.lineItem = value;
              break;
            case 'notes':
            case 'note':
            case 'comments':
              entry.notes = value;
              break;
          }
        });

        if (entry.accountName) {
          entriesToImport.push(entry);
        }
      }

      if (entriesToImport.length === 0) {
        toast.error("No valid entries found in CSV data");
        return;
      }

      await importFromCSV({
        auditProjectId: project._id,
        entries: entriesToImport,
      });

      toast.success(`Imported ${entriesToImport.length} entries successfully`);
      setCsvData("");
    } catch (error) {
      toast.error("Failed to import CSV data");
      console.error(error);
    }
  };

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target?.result as string;
      setCsvData(text);
    };
    reader.readAsText(file);
  };

  // Maps Excel template column headers to entry fields
  const EXCEL_COLUMN_MAP: Record<string, keyof TrialBalanceEntry> = {
    "account name": "accountName",
    "account": "accountName",
    "name": "accountName",
    "type": "lineItem",
    "unadjusted debit": "debitAmount",
    "debit": "debitAmount",
    "debitamount": "debitAmount",
    "debit amount": "debitAmount",
    "unadjusted credit": "creditAmount",
    "credit": "creditAmount",
    "creditamount": "creditAmount",
    "credit amount": "creditAmount",
    "adjustments debit": "adjustmentDebit",
    "adjustment debit": "adjustmentDebit",
    "adj debit": "adjustmentDebit",
    "adj dr": "adjustmentDebit",
    "adjustmentdebit": "adjustmentDebit",
    "adjustments credit": "adjustmentCredit",
    "adjustment credit": "adjustmentCredit",
    "adj credit": "adjustmentCredit",
    "adj cr": "adjustmentCredit",
    "adjustmentcredit": "adjustmentCredit",
    "notes": "notes",
    "note": "notes",
    "comments": "notes",
    "account code": "accountCode",
    "accountcode": "accountCode",
    "code": "accountCode",
    "statement line item": "lineItem",
    "line item": "lineItem",
    "lineitem": "lineItem",
    "line": "lineItem",
  };

  const parseXlsxFile = (file: File) => {
    setImportError("");
    setImportPreview(null);
    setImportFileName(file.name);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: "array" });

        // Use first sheet
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        // Convert to array of arrays to handle merged cells / header rows
        const rawRows: any[][] = XLSX.utils.sheet_to_json(worksheet, {
          header: 1,
          defval: null,
        });

        // Find the header row — the row that contains "Account Name" or similar
        let headerRowIndex = -1;
        let headers: string[] = [];

        for (let i = 0; i < rawRows.length; i++) {
          const row = rawRows[i];
          const normalized = row.map((cell: any) =>
            typeof cell === "string" ? cell.trim().toLowerCase() : ""
          );
          // Look for a row that has at least "account name" or "debit"
          if (
            normalized.some((h) => h === "account name" || h === "account") &&
            normalized.some((h) => h.includes("debit"))
          ) {
            headerRowIndex = i;
            headers = normalized;
            break;
          }
        }

        if (headerRowIndex === -1) {
          setImportError(
            "Could not find a header row. Make sure the file has columns like 'Account Name', 'Unadjusted Debit', etc."
          );
          return;
        }

        const parsed: TrialBalanceEntry[] = [];

        for (let i = headerRowIndex + 1; i < rawRows.length; i++) {
          const row = rawRows[i];
          if (!row || row.every((cell: any) => cell === null || cell === "")) continue;

          const entry: TrialBalanceEntry = { ...emptyEntry };

          headers.forEach((header, colIndex) => {
            const mappedField = EXCEL_COLUMN_MAP[header];
            if (!mappedField) return;

            const rawValue = row[colIndex];
            if (rawValue === null || rawValue === undefined || rawValue === "") return;

            if (
              mappedField === "debitAmount" ||
              mappedField === "creditAmount" ||
              mappedField === "adjustmentDebit" ||
              mappedField === "adjustmentCredit"
            ) {
              const num = typeof rawValue === "number" ? rawValue : parseFloat(String(rawValue).replace(/[^0-9.-]/g, ""));
              if (!isNaN(num) && num !== 0) {
                (entry as any)[mappedField] = num;
              }
            } else {
              (entry as any)[mappedField] = String(rawValue).trim();
            }
          });

          // Skip rows that are totals rows (contain "total" in account name) or have no account name
          const accountNameLower = (entry.accountName || "").toLowerCase();
          if (!entry.accountName || accountNameLower.includes("total") || accountNameLower.includes("difference")) {
            continue;
          }

          parsed.push(entry);
        }

        if (parsed.length === 0) {
          setImportError("No valid data rows found after the header row.");
          return;
        }

        setImportPreview(parsed);
      } catch (err) {
        console.error(err);
        setImportError("Failed to parse the Excel file. Please make sure it is a valid .xlsx file.");
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleXlsxFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    parseXlsxFile(file);
  };

  const handleConfirmXlsxImport = async () => {
    if (!importPreview || importPreview.length === 0) return;
    try {
      await importFromCSV({
        auditProjectId: project._id,
        entries: importPreview,
      });
      toast.success(`Imported ${importPreview.length} entries from ${importFileName}`);
      setImportPreview(null);
      setImportFileName("");
      if (xlsxFileInputRef.current) xlsxFileInputRef.current.value = "";
    } catch (err) {
      toast.error("Failed to import entries.");
      console.error(err);
    }
  };

  // ── Prior Year Handlers ──────────────────────────────────────────────

  const openPriorYearModal = () => {
    if (!entries || entries.length === 0) {
      toast.error("Add trial balance entries first before setting prior year information");
      return;
    }
    // Seed modal with existing priorYearBalance values
    const initial: Record<string, string> = {};
    entries.forEach((e) => {
      if (e._id && (e as any).priorYearBalance !== undefined) {
        initial[e._id] = String((e as any).priorYearBalance);
      }
    });
    setPriorYearEdits(initial);
    setPriorYearImportPreview(null);
    setPriorYearImportError("");
    setPriorYearImportMatches([]);
    setShowPriorYearModal(true);
  };

  const handleSavePriorYearModal = async () => {
    if (!entries) return;
    try {
      const updates = entries.filter((e) => e._id && priorYearEdits[e._id!] !== undefined);
      for (const entry of updates) {
        const raw = priorYearEdits[entry._id!];
        const val = raw === "" ? undefined : parseFloat(raw);
        await updatePriorYearBalance({
          entryId: entry._id!,
          priorYearBalance: isNaN(val as number) ? undefined : val,
        });
      }
      toast.success("Prior year balances saved successfully");
      setShowPriorYearModal(false);
    } catch (err) {
      toast.error("Failed to save prior year balances");
      console.error(err);
    }
  };

  // Parse a prior year Excel file and preview matches
  const parsePriorYearFile = (file: File) => {
    setPriorYearImportError("");
    setPriorYearImportPreview(null);
    setPriorYearImportMatches([]);
    setPriorYearImportFileName(file.name);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: "array" });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        const rawRows: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null });

        // Find header row containing account name + some balance column
        let headerRowIndex = -1;
        let headers: string[] = [];

        for (let i = 0; i < rawRows.length; i++) {
          const row = rawRows[i];
          const normalized = row.map((c: any) => (typeof c === "string" ? c.trim().toLowerCase() : ""));
          if (
            normalized.some((h) => h.includes("account")) &&
            normalized.some((h) => h.includes("debit") || h.includes("credit") || h.includes("balance") || h.includes("amount"))
          ) {
            headerRowIndex = i;
            headers = normalized;
            break;
          }
        }

        if (headerRowIndex === -1) {
          setPriorYearImportError("Could not find a header row. The file should have columns like 'Account Name' and 'Balance' / 'Debit' / 'Credit'.");
          return;
        }

        // Column mapping for prior year file
        const colMap: Record<string, "accountCode" | "accountName" | "balance" | "debit" | "credit"> = {};
        headers.forEach((h, i) => {
          if (h.includes("code")) colMap[i] = "accountCode";
          else if (h.includes("account") || h.includes("name")) colMap[i] = "accountName";
          else if (h.includes("balance") || h.includes("amount")) colMap[i] = "balance";
          else if (h.includes("debit")) colMap[i] = "debit";
          else if (h.includes("credit")) colMap[i] = "credit";
        });

        const parsed: PriorYearRow[] = [];

        for (let i = headerRowIndex + 1; i < rawRows.length; i++) {
          const row = rawRows[i];
          if (!row || row.every((c: any) => c === null || c === "")) continue;

          let accountCode: string | undefined;
          let accountName = "";
          let balance: number | undefined;
          let debit: number | undefined;
          let credit: number | undefined;

          Object.entries(colMap).forEach(([idxStr, field]) => {
            const idx = Number(idxStr);
            const raw = row[idx];
            if (raw === null || raw === undefined || raw === "") return;

            if (field === "accountCode") accountCode = String(raw).trim();
            else if (field === "accountName") accountName = String(raw).trim();
            else if (field === "balance") balance = typeof raw === "number" ? raw : parseFloat(String(raw).replace(/[^0-9.-]/g, ""));
            else if (field === "debit") debit = typeof raw === "number" ? raw : parseFloat(String(raw).replace(/[^0-9.-]/g, ""));
            else if (field === "credit") credit = typeof raw === "number" ? raw : parseFloat(String(raw).replace(/[^0-9.-]/g, ""));
          });

          if (!accountName) continue;
          const nameLower = accountName.toLowerCase();
          if (nameLower.includes("total") || nameLower.includes("difference")) continue;

          // Prior year balance: use balance column, or debit - credit, or debit or credit
          let pyBalance: number | undefined;
          if (balance !== undefined && !isNaN(balance)) pyBalance = balance;
          else if (debit !== undefined && credit !== undefined && !isNaN(debit) && !isNaN(credit)) pyBalance = debit - credit;
          else if (debit !== undefined && !isNaN(debit)) pyBalance = debit;
          else if (credit !== undefined && !isNaN(credit)) pyBalance = credit;

          parsed.push({ accountCode, accountName, priorYearBalance: pyBalance });
        }

        if (parsed.length === 0) {
          setPriorYearImportError("No valid rows found in the file.");
          return;
        }

        // Pre-check matches against current entries
        const normalize = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, "");
        const matchResults = parsed.map((row) => {
          const found = entries?.find((e) => {
            if (row.accountCode && e.accountCode) return e.accountCode.trim() === row.accountCode.trim();
            return normalize(e.accountName) === normalize(row.accountName);
          });
          return { row, matched: !!found };
        });

        setPriorYearImportPreview(parsed);
        setPriorYearImportMatches(matchResults);

        // Pre-populate the manual edit fields with imported values
        const newEdits = { ...priorYearEdits };
        matchResults.forEach(({ row, matched }) => {
          if (matched && row.priorYearBalance !== undefined) {
            const found = entries?.find((e) => {
              if (row.accountCode && e.accountCode) return e.accountCode.trim() === row.accountCode.trim();
              return normalize(e.accountName) === normalize(row.accountName);
            });
            if (found?._id) newEdits[found._id] = String(row.priorYearBalance);
          }
        });
        setPriorYearEdits(newEdits);

      } catch (err) {
        console.error(err);
        setPriorYearImportError("Failed to parse the file. Please ensure it is a valid .xlsx file.");
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleConfirmPriorYearImport = async () => {
    if (!priorYearImportPreview) return;
    try {
      const result = await bulkUpdatePriorYearBalances({
        auditProjectId: project._id,
        priorYearData: priorYearImportPreview.map((r) => ({
          accountCode: r.accountCode,
          accountName: r.accountName,
          priorYearBalance: r.priorYearBalance,
        })),
      });
      toast.success(`Prior year balances imported: ${result.matched} of ${result.total} accounts matched and updated`);
      setPriorYearImportPreview(null);
      setPriorYearImportMatches([]);
      setShowPriorYearModal(false);
    } catch (err) {
      toast.error("Failed to import prior year balances");
      console.error(err);
    }
  };

  // ── End Prior Year Handlers ──────────────────────────────────────────

  const handleProceedToPlanning = () => {
    if (!entries || entries.length === 0) {
      toast.error("Please add at least one trial balance entry before proceeding");
      return;
    }
    onGoToNextStep?.();
  };

  const formatCurrency = (amount: number | undefined) => {
    if (amount === undefined || amount === null) return "-";
    return new Intl.NumberFormat('en-US', {
      style: 'currency',
      currency: 'USD',
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(amount);
  };

  const calculateTotals = () => {
    if (!entries) return { debit: 0, credit: 0, adjDebit: 0, adjCredit: 0 };
    return entries.reduce((totals, entry) => ({
      debit: totals.debit + (entry.debitAmount || 0),
      credit: totals.credit + (entry.creditAmount || 0),
      adjDebit: totals.adjDebit + (entry.adjustmentDebit || 0),
      adjCredit: totals.adjCredit + (entry.adjustmentCredit || 0),
    }), { debit: 0, credit: 0, adjDebit: 0, adjCredit: 0 });
  };

  const totals = calculateTotals();

  const tabs = [
    { id: "entries", label: "Trial Balance Entries", count: entries?.length || 0 },
    { id: "import", label: "Import Data" },
    { id: "import_prior_year", label: "Import Prior Year" },
    { id: "documents", label: "Documents" },
  ];

  return (
    <div className="p-6">
      <div className="mb-6">
        <h2 className="text-xl font-semibold text-gray-900 mb-2">
          Step 1: Trial Balance
        </h2>
        <p className="text-gray-600">
          Enter or import trial balance data for the audit engagement.
        </p>
      </div>

      {/* Tab Navigation */}
      <div className="border-b border-gray-200 mb-6">
        <nav className="-mb-px flex space-x-8">
          {tabs.map((tab) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`py-2 px-1 border-b-2 font-medium text-sm ${
                activeTab === tab.id
                  ? "border-blue-500 text-blue-600"
                  : "border-transparent text-gray-500 hover:text-gray-700 hover:border-gray-300"
              }`}
            >
              {tab.label}
              {tab.count !== undefined && (
                <span className="ml-2 bg-gray-100 text-gray-600 py-0.5 px-2 rounded-full text-xs">
                  {tab.count}
                </span>
              )}
            </button>
          ))}
        </nav>
      </div>

      {/* Entries Tab */}
      {activeTab === "entries" && (
        <div className="space-y-6">
          {/* Add/Edit Entry Form */}
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">
              {editingEntry ? "Edit Entry" : "Add New Entry"}
            </h3>
            <form onSubmit={handleAddEntry}>

              {/* Row 1: Account Code + Account Name */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Account Code
                  </label>
                  <input
                    type="text"
                    value={newEntry.accountCode || ""}
                    onChange={(e) => setNewEntry({ ...newEntry, accountCode: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="e.g., 1000"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Account Name *
                  </label>
                  <input
                    type="text"
                    value={newEntry.accountName}
                    onChange={(e) => setNewEntry({ ...newEntry, accountName: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="e.g., Cash and Cash Equivalents"
                    required
                  />
                </div>
              </div>

              {/* Row 2: Debit + Credit + Adj Dr + Adj Cr */}
              <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Debit Amount
                  </label>
                  <input
                    type="text"

                    inputMode="decimal"
                    step="0.01"
                    value={newEntry.debitAmount ?? ""}
                    onChange={(e) => setNewEntry({ ...newEntry, debitAmount: e.target.value ? parseFloat(e.target.value) : undefined })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="0.00"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Credit Amount
                  </label>
                  <input
                    type="text"

                    inputMode="decimal"
                    step="0.01"
                    value={newEntry.creditAmount ?? ""}
                    onChange={(e) => setNewEntry({ ...newEntry, creditAmount: e.target.value ? parseFloat(e.target.value) : undefined })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="0.00"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Adj. Dr
                  </label>
                  <input
                    type="text"

                    inputMode="decimal"
                    step="0.01"
                    value={newEntry.adjustmentDebit ?? ""}
                    onChange={(e) => {
                      const value = e.target.value ? parseFloat(e.target.value) : undefined;
                      setNewEntry({
                        ...newEntry,
                        adjustmentDebit: value,
                        adjustmentCredit: value ? undefined : newEntry.adjustmentCredit,
                      });
                    }}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="0.00"
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Adj. Cr
                  </label>
                  <input
                    type="text"

                    inputMode="decimal"
                    step="0.01"
                    value={newEntry.adjustmentCredit ?? ""}
                    onChange={(e) => {
                      const value = e.target.value ? parseFloat(e.target.value) : undefined;
                      setNewEntry({
                        ...newEntry,
                        adjustmentCredit: value,
                        adjustmentDebit: value ? undefined : newEntry.adjustmentDebit,
                      });
                    }}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="0.00"
                  />
                </div>
              </div>

              {hasAdjustment && (
                <div className="bg-blue-50 border border-blue-200 rounded-lg p-4 mb-4 space-y-4">
                  <div className="text-sm font-medium text-blue-900">
                    Where should the counter entry be posted?
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">
                        Counter Entry Account *
                      </label>
                      <select
                        value={counterEntryId}
                        onChange={(e) => setCounterEntryId((e.target.value || "") as Id<"trialBalanceEntries"> | "")}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                        required={hasAdjustment}
                      >
                        <option value="">Select an account</option>
                        {entries
                          ?.filter((entry) => !editingEntry || entry._id !== editingEntry)
                          .map((entry) => (
                            <option key={entry._id} value={entry._id}>
                              {entry.accountCode ? `${entry.accountCode} - ` : ""}{entry.accountName}
                            </option>
                          ))}
                      </select>
                    </div>

                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">
                        Counter Entry Note
                      </label>
                      <input
                        type="text"
                        value={counterEntryNote}
                        onChange={(e) => setCounterEntryNote(e.target.value)}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                        placeholder="Why this counter adjustment was posted"
                      />
                    </div>
                  </div>
                </div>
              )}

              {/* Row 3: Notes + Statement Line Item */}
              <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Notes
                  </label>
                  <input
                    type="text"
                    value={newEntry.notes || ""}
                    onChange={(e) => setNewEntry({ ...newEntry, notes: e.target.value })}
                    className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="Additional notes..."
                  />
                </div>

                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">
                    Statement Line Item
                  </label>
                  <div className="relative">
                    <input
                      type="text"
                      value={lineItemDropdownOpen ? lineItemSearch : (newEntry.lineItem || "")}
                      onChange={(e) => {
                        setLineItemSearch(e.target.value);
                        setLineItemDropdownOpen(true);
                        if (!e.target.value) {
                          setNewEntry({ ...newEntry, lineItem: "" });
                        }
                      }}
                      onFocus={() => {
                        setLineItemSearch(newEntry.lineItem || "");
                        setLineItemDropdownOpen(true);
                      }}
                      onBlur={() => setTimeout(() => setLineItemDropdownOpen(false), 150)}
                      className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 pr-8"
                      placeholder="Select or type a line item..."
                    />
                    <span className="absolute right-2 top-1/2 -translate-y-1/2 text-gray-400 pointer-events-none">▾</span>
                    {lineItemDropdownOpen && (
                      <div className="absolute z-50 w-full mt-1 bg-white border border-gray-200 rounded-md shadow-lg max-h-60 overflow-y-auto">
                        {LINE_ITEMS.filter(item =>
                          !lineItemSearch || item.label.toLowerCase().includes(lineItemSearch.toLowerCase()) || item.category.toLowerCase().includes(lineItemSearch.toLowerCase())
                        ).length === 0 ? (
                          <div className="px-3 py-2 text-sm text-gray-500">No matches. Press Enter to use custom value.</div>
                        ) : null}
                        {LINE_ITEMS.filter(item =>
                          !lineItemSearch || item.label.toLowerCase().includes(lineItemSearch.toLowerCase()) || item.category.toLowerCase().includes(lineItemSearch.toLowerCase())
                        ).map(item => (
                          <button
                            key={item.value}
                            type="button"
                            className={`w-full text-left px-3 py-2 hover:bg-blue-50 flex items-center justify-between ${newEntry.lineItem === item.value ? "bg-blue-50 font-medium" : ""}`}
                            onMouseDown={() => {
                              setNewEntry({ ...newEntry, lineItem: item.value });
                              setLineItemSearch("");
                              setLineItemDropdownOpen(false);
                            }}
                          >
                            <span className="text-sm text-gray-900">{item.label}</span>
                            <span className={`text-xs px-1.5 py-0.5 rounded ${
                              item.category === "Asset" ? "bg-blue-100 text-blue-700" :
                              item.category === "Liabilities" ? "bg-red-100 text-red-700" :
                              item.category === "Expense" ? "bg-orange-100 text-orange-700" :
                              item.category === "Equity" ? "bg-indigo-100 text-indigo-700" :
                              "bg-green-100 text-green-700"
                            }`}>{item.category}</span>
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </div>

              {/* Buttons */}
              <div className="flex gap-2">
                <button
                  type="submit"
                  className="bg-blue-600 text-white px-6 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  {editingEntry ? "Update Entry" : "Add Entry"}
                </button>
                {editingEntry && (
                  <button
                    type="button"
                    onClick={() => {
                      setEditingEntry(null);
                      setNewEntry(emptyEntry);
                      setCounterEntryId("");
                      setCounterEntryNote("");
                    }}
                    className="bg-gray-500 text-white px-6 py-2 rounded-md hover:bg-gray-600 transition-colors"
                  >
                    Cancel
                  </button>
                )}
              </div>
            </form>
          </div>

          {/* Entries Table */}
          <div className="bg-white rounded-lg border overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead className="bg-gray-50">
                  <tr>
                    <th className="px-4 py-3 text-left font-medium text-gray-700">Account Code</th>
                    <th className="px-4 py-3 text-left font-medium text-gray-700">Account Name</th>
                    <th className="px-4 py-3 text-right font-medium text-gray-700">Debit</th>
                    <th className="px-4 py-3 text-right font-medium text-gray-700">Credit</th>
                    <th className="px-4 py-3 text-right font-medium text-gray-700">Adj. Dr</th>
                    <th className="px-4 py-3 text-right font-medium text-gray-700">Adj. Cr</th>
                    <th className="px-4 py-3 text-left font-medium text-gray-700">Notes</th>
                    <th className="px-4 py-3 text-left font-medium text-gray-700">Statement Line Item</th>
                    <th className="px-4 py-3 text-center font-medium text-gray-700">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-100">
                  {entries?.map((entry) => (
                    <tr key={entry._id} className="hover:bg-gray-50">
                      <td className="px-4 py-3 text-gray-700">{entry.accountCode || "-"}</td>
                      <td className="px-4 py-3 text-gray-900 font-medium">{entry.accountName}</td>
                      <td className="px-4 py-3 text-right text-gray-700">{formatCurrency(entry.debitAmount)}</td>
                      <td className="px-4 py-3 text-right text-gray-700">{formatCurrency(entry.creditAmount)}</td>
                      <td className="px-4 py-3 text-right text-gray-700">{formatCurrency(entry.adjustmentDebit)}</td>
                      <td className="px-4 py-3 text-right text-gray-700">{formatCurrency(entry.adjustmentCredit)}</td>
                      <td className="px-4 py-3 text-gray-600 max-w-[150px] truncate">{(entry as any).notes || "-"}</td>
                      <td className="px-4 py-3 text-gray-700">{(entry as any).lineItem || "-"}</td>
                      <td className="px-4 py-3 text-center">
                        <div className="flex justify-center gap-3">
                          <button
                            onClick={() => handleEditEntry(entry)}
                            className="text-blue-600 hover:text-blue-800 font-medium"
                          >
                            Edit
                          </button>
                          <button
                            onClick={() => handleDeleteEntry(entry._id!)}
                            className="text-red-600 hover:text-red-800 font-medium"
                          >
                            Delete
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
                {entries && entries.length > 0 && (
                  <tfoot className="bg-gray-50 border-t-2 border-gray-200">
                    <tr>
                      <td className="px-4 py-3 font-semibold text-gray-900" colSpan={2}>Totals</td>
                      <td className="px-4 py-3 text-right font-semibold text-gray-900">{formatCurrency(totals.debit)}</td>
                      <td className="px-4 py-3 text-right font-semibold text-gray-900">{formatCurrency(totals.credit)}</td>
                      <td className="px-4 py-3 text-right font-semibold text-gray-900">{formatCurrency(totals.adjDebit)}</td>
                      <td className="px-4 py-3 text-right font-semibold text-gray-900">{formatCurrency(totals.adjCredit)}</td>
                      <td colSpan={3}></td>
                    </tr>
                  </tfoot>
                )}
              </table>

              {(!entries || entries.length === 0) && (
                <div className="text-center py-12 text-gray-500">
                  No trial balance entries yet. Add entries using the form above or import from an Excel file.
                </div>
              )}
            </div>
          </div>

          {/* Add Prior Year Information Button */}
          {entries && entries.length > 0 && (
            <div className="flex justify-start pt-2">
              <button
                type="button"
                onClick={openPriorYearModal}
                className="flex items-center gap-2 px-5 py-2.5 rounded-lg border-2 border-indigo-300 text-indigo-700 bg-indigo-50 hover:bg-indigo-100 hover:border-indigo-400 transition-colors font-medium text-sm"
              >
                <span className="text-lg">📅</span>
                Add Prior Year Information
                {entries.some((e) => (e as any).priorYearBalance !== undefined && (e as any).priorYearBalance !== null) && (
                  <span className="ml-1 bg-indigo-200 text-indigo-800 text-xs px-2 py-0.5 rounded-full">
                    {entries.filter((e) => (e as any).priorYearBalance !== undefined && (e as any).priorYearBalance !== null).length} filled
                  </span>
                )}
              </button>
            </div>
          )}

          {/* Prior Year Inline Table — shown when modal is open or entries exist */}
          {showPriorYearModal && entries && entries.length > 0 && (
            <div className="mt-2 bg-white rounded-lg border-2 border-indigo-200 overflow-hidden">
              {/* Header */}
              <div className="flex items-center justify-between px-4 py-3 bg-indigo-50 border-b border-indigo-200">
                <div>
                  <h3 className="font-semibold text-indigo-900 text-sm">Prior Year Trial Balance</h3>
                  <p className="text-xs text-indigo-600 mt-0.5">
                    Fill in prior year balances for comparison. This is optional — leave blank to exclude an account.
                  </p>
                </div>
                <div className="flex items-center gap-3">
                  {/* Quick import inside inline panel */}
                  <label className="flex items-center gap-1.5 cursor-pointer text-xs font-medium text-indigo-700 bg-indigo-100 hover:bg-indigo-200 px-3 py-1.5 rounded border border-indigo-300 transition-colors">
                    <span>⬆ Import .xlsx</span>
                    <input
                      ref={priorYearFileInputRef}
                      type="file"
                      accept=".xlsx"
                      className="hidden"
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (file) parsePriorYearFile(file);
                      }}
                    />
                  </label>
                  {priorYearImportPreview && (
                    <span className="text-xs text-green-700 font-medium bg-green-50 border border-green-200 px-2 py-1 rounded">
                      ✓ {priorYearImportMatches.filter(m => m.matched).length}/{priorYearImportPreview.length} matched
                    </span>
                  )}
                  <button
                    onClick={() => setShowPriorYearModal(false)}
                    className="text-gray-400 hover:text-gray-600 text-xl leading-none"
                    title="Close prior year panel"
                  >
                    ×
                  </button>
                </div>
              </div>

              {/* Import match summary (if file was uploaded) */}
              {priorYearImportMatches.length > 0 && (
                <div className="px-4 py-2 bg-blue-50 border-b border-blue-100 flex items-center justify-between">
                  <div className="flex items-center gap-3 text-xs">
                    <span className="text-green-700 font-medium">
                      ✓ {priorYearImportMatches.filter(m => m.matched).length} matched
                    </span>
                    <span className="text-red-600 font-medium">
                      ✗ {priorYearImportMatches.filter(m => !m.matched).length} unmatched
                    </span>
                    <span className="text-gray-500">from {priorYearImportFileName}</span>
                  </div>
                  <button
                    onClick={handleConfirmPriorYearImport}
                    className="text-xs bg-indigo-600 text-white px-3 py-1 rounded hover:bg-indigo-700 font-medium"
                  >
                    Apply Matched Balances
                  </button>
                </div>
              )}

              {/* Prior Year Table */}
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead className="bg-gray-50">
                    <tr>
                      <th className="px-4 py-3 text-left font-medium text-gray-700">Account Code</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-700">Account Name</th>
                      <th className="px-4 py-3 text-right font-medium text-gray-700">Current Yr Balance</th>
                      <th className="px-4 py-3 text-right font-medium text-indigo-700">Prior Year Balance</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-100">
                    {entries.map((entry) => {
                      const currentBalance = (entry.debitAmount || 0) - (entry.creditAmount || 0);
                      const isImportMatched = priorYearImportMatches.some(
                        m => m.matched && (m.row.accountCode === entry.accountCode ||
                          m.row.accountName.toLowerCase().replace(/[^a-z0-9]/g,'') ===
                          entry.accountName.toLowerCase().replace(/[^a-z0-9]/g,''))
                      );
                      return (
                        <tr key={entry._id} className={`hover:bg-indigo-50/40 ${isImportMatched ? 'bg-blue-50/40' : ''}`}>
                          <td className="px-4 py-3 text-gray-500 text-sm">{entry.accountCode || "—"}</td>
                          <td className="px-4 py-3 text-gray-900 font-medium">{entry.accountName}</td>
                          <td className="px-4 py-3 text-right text-gray-500 text-sm">
                            {formatCurrency(Math.abs(currentBalance))}
                          </td>
                          <td className="px-4 py-3 text-right">
                            <input
                              type="number"
                              step="0.01"
                              value={priorYearEdits[entry._id!] ?? ((entry as any).priorYearBalance !== undefined ? String((entry as any).priorYearBalance) : "")}
                              onChange={(e) =>
                                setPriorYearEdits((prev) => ({ ...prev, [entry._id!]: e.target.value }))
                              }
                              placeholder="0.00"
                              className="w-36 px-3 py-1.5 text-right border border-gray-200 rounded-md focus:outline-none focus:ring-2 focus:ring-indigo-400 focus:border-indigo-400 text-indigo-700 font-medium text-sm"
                            />
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot className="bg-gray-50 border-t-2 border-gray-200">
                    <tr>
                      <td className="px-4 py-3 font-semibold text-gray-900" colSpan={2}>Totals</td>
                      <td className="px-4 py-3 text-right font-semibold text-gray-500">
                        {formatCurrency(Math.abs(entries.reduce((sum, e) => sum + (e.debitAmount || 0) - (e.creditAmount || 0), 0)))}
                      </td>
                      <td className="px-4 py-3 text-right font-semibold text-indigo-700">
                        {formatCurrency(
                          entries.reduce((sum, entry) => {
                            const val = priorYearEdits[entry._id!];
                            if (val !== undefined) return sum + (parseFloat(val) || 0);
                            return sum + ((entry as any).priorYearBalance || 0);
                          }, 0)
                        )}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>

              {/* Footer actions */}
              <div className="px-4 py-3 bg-gray-50 border-t flex justify-between items-center">
                <p className="text-xs text-gray-400">
                  Leave blank to exclude an account from prior year comparison.
                </p>
                <div className="flex gap-2">
                  <button
                    onClick={() => setShowPriorYearModal(false)}
                    className="px-4 py-2 rounded-md border border-gray-300 text-gray-600 hover:bg-gray-100 text-sm"
                  >
                    Cancel
                  </button>
                  <button
                    onClick={handleSavePriorYearModal}
                    className="px-5 py-2 rounded-md bg-blue-600 text-white hover:bg-blue-700 text-sm font-medium"
                  >
                    Save Prior Year Balances
                  </button>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Import Tab */}
      {activeTab === "import" && (
        <div className="space-y-6">
          {/* Notice banner */}
          <div className="flex items-start gap-3 bg-amber-50 border border-amber-200 rounded-lg p-4">
            <span className="text-amber-500 text-xl mt-0.5">⚠️</span>
            <div>
              <p className="font-semibold text-amber-900 text-sm">Excel files only (.xlsx)</p>
              <p className="text-amber-800 text-sm mt-0.5">
                Only <strong>Microsoft Excel workbooks (.xlsx)</strong> are accepted for import. CSV and other formats are not supported. Please ensure your trial balance is saved as an <strong>.xlsx</strong> file before uploading.
              </p>
            </div>
          </div>

          {/* XLSX Import */}
          <div className="bg-gray-50 rounded-lg p-5">
            <h3 className="font-semibold text-gray-900 mb-1">Import from Excel File (.xlsx)</h3>
            <p className="text-sm text-gray-500 mb-4">
              Upload your Excel workbook. The first sheet will be used. The file must contain columns for
              <strong> Account Name</strong> and <strong>Debit / Credit</strong>.
            </p>
            <input
              ref={xlsxFileInputRef}
              type="file"
              accept=".xlsx"
              onChange={handleXlsxFileChange}
              className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-medium file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100 cursor-pointer"
            />
            {importError && (
              <p className="text-sm text-red-600 mt-3 flex items-center gap-1">
                <span>❌</span> {importError}
              </p>
            )}
            {importPreview && importPreview.length > 0 && (
              <div className="mt-4">
                <p className="text-sm text-green-700 font-medium mb-2">
                  ✓ {importPreview.length} rows ready to import from <em>{importFileName}</em>
                </p>
                <div className="overflow-x-auto max-h-48 border border-gray-200 rounded">
                  <table className="w-full text-xs">
                    <thead className="bg-gray-100 sticky top-0">
                      <tr>
                        <th className="px-2 py-1 text-left">Account Name</th>
                        <th className="px-2 py-1 text-right">Debit</th>
                        <th className="px-2 py-1 text-right">Credit</th>
                      </tr>
                    </thead>
                    <tbody>
                      {importPreview.slice(0, 10).map((row, i) => (
                        <tr key={i} className="border-t border-gray-100">
                          <td className="px-2 py-1">{row.accountName}</td>
                          <td className="px-2 py-1 text-right">{row.debitAmount ?? "-"}</td>
                          <td className="px-2 py-1 text-right">{row.creditAmount ?? "-"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {importPreview.length > 10 && (
                  <p className="text-xs text-gray-400 mt-1">…and {importPreview.length - 10} more rows</p>
                )}
                <button
                  onClick={handleConfirmXlsxImport}
                  className="mt-3 bg-indigo-600 text-white px-6 py-2 rounded-md hover:bg-indigo-700 transition-colors"
                >
                  Confirm Import ({importPreview.length} rows)
                </button>
              </div>
            )}
          </div>

          {/* Column guide */}
          <div className="bg-indigo-50 rounded-lg p-4">
            <h4 className="font-semibold text-indigo-900 mb-2">Supported Column Headers</h4>
            <p className="text-sm text-indigo-700 mb-3">Column order doesn't matter — headers are matched automatically:</p>
            <div className="text-sm text-indigo-800 grid grid-cols-2 gap-x-6 gap-y-1">
              <div>• <strong>Account Code</strong></div>
              <div>• <strong>Account Name</strong> <span className="text-indigo-500">(required)</span></div>
              <div>• <strong>Debit</strong> / <strong>Unadjusted Debit</strong></div>
              <div>• <strong>Credit</strong> / <strong>Unadjusted Credit</strong></div>
              <div>• <strong>Adj Dr</strong></div>
              <div>• <strong>Adj Cr</strong></div>
              <div>• <strong>Notes</strong></div>
              <div>• <strong>Statement Line Item</strong></div>
            </div>
          </div>
        </div>
      )}

      {/* Import Prior Year Tab */}
      {activeTab === "import_prior_year" && (
        <div className="space-y-6">
          <div className="flex items-start gap-3 bg-indigo-50 border border-indigo-200 rounded-lg p-4">
            <span className="text-indigo-500 text-xl mt-0.5">📅</span>
            <div>
              <p className="font-semibold text-indigo-900 text-sm">Import Prior Year Trial Balance</p>
              <p className="text-indigo-800 text-sm mt-0.5">
                Upload last year's Excel trial balance. Accounts will be automatically matched to your current year entries by <strong>account code</strong> (preferred) or <strong>account name</strong>, and the prior year balance will be populated for use in comparison reports.
              </p>
            </div>
          </div>

          {/* File Upload */}
          <div className="bg-gray-50 rounded-lg p-5">
            <h3 className="font-semibold text-gray-900 mb-1">Upload Prior Year Excel File (.xlsx)</h3>
            <p className="text-sm text-gray-500 mb-4">
              The file should contain <strong>Account Name</strong> (or Account Code) and a <strong>Balance</strong>, <strong>Debit</strong>, or <strong>Credit</strong> column. Totals rows are automatically skipped.
            </p>
            <input
              ref={priorYearImportFileRef}
              type="file"
              accept=".xlsx"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) parsePriorYearFile(file);
              }}
              className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-medium file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100 cursor-pointer"
            />
            {priorYearImportError && (
              <p className="text-sm text-red-600 mt-3 flex items-center gap-1">
                <span>❌</span> {priorYearImportError}
              </p>
            )}
          </div>

          {/* Match Preview */}
          {priorYearImportMatches.length > 0 && (
            <div className="bg-white rounded-lg border overflow-hidden">
              <div className="px-4 py-3 bg-gray-50 border-b flex items-center justify-between">
                <div>
                  <h4 className="font-semibold text-gray-900 text-sm">
                    Account Matching Preview — {priorYearImportFileName}
                  </h4>
                  <p className="text-xs text-gray-500 mt-0.5">
                    {priorYearImportMatches.filter(m => m.matched).length} of {priorYearImportMatches.length} accounts matched to current year entries
                  </p>
                </div>
                <div className="flex gap-2">
                  <span className="text-xs bg-green-100 text-green-700 px-2 py-1 rounded-full font-medium">
                    ✓ {priorYearImportMatches.filter(m => m.matched).length} matched
                  </span>
                  <span className="text-xs bg-red-100 text-red-700 px-2 py-1 rounded-full font-medium">
                    ✗ {priorYearImportMatches.filter(m => !m.matched).length} unmatched
                  </span>
                </div>
              </div>
              <div className="overflow-x-auto max-h-72">
                <table className="w-full text-sm">
                  <thead className="bg-gray-50 sticky top-0">
                    <tr>
                      <th className="px-4 py-2 text-left font-medium text-gray-700">Status</th>
                      <th className="px-4 py-2 text-left font-medium text-gray-700">Account Code</th>
                      <th className="px-4 py-2 text-left font-medium text-gray-700">Account Name (Prior Year File)</th>
                      <th className="px-4 py-2 text-right font-medium text-gray-700">Prior Year Balance</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-100">
                    {priorYearImportMatches.map(({ row, matched }, i) => (
                      <tr key={i} className={matched ? "bg-green-50" : "bg-red-50"}>
                        <td className="px-4 py-2">
                          {matched
                            ? <span className="text-green-700 text-xs font-medium">✓ Matched</span>
                            : <span className="text-red-600 text-xs font-medium">✗ No match</span>}
                        </td>
                        <td className="px-4 py-2 text-gray-600 text-xs">{row.accountCode || "—"}</td>
                        <td className="px-4 py-2 text-gray-900">{row.accountName}</td>
                        <td className="px-4 py-2 text-right font-medium text-indigo-700">
                          {row.priorYearBalance !== undefined ? formatCurrency(row.priorYearBalance) : "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              <div className="px-4 py-3 bg-gray-50 border-t flex justify-end">
                <button
                  onClick={handleConfirmPriorYearImport}
                  className="bg-indigo-600 text-white px-6 py-2 rounded-md hover:bg-indigo-700 transition-colors font-medium text-sm"
                >
                  Confirm Import ({priorYearImportMatches.filter(m => m.matched).length} accounts)
                </button>
              </div>
            </div>
          )}

          {/* Column guide */}
          <div className="bg-indigo-50 rounded-lg p-4">
            <h4 className="font-semibold text-indigo-900 mb-2">How Matching Works</h4>
            <div className="text-sm text-indigo-800 space-y-1">
              <p>1. <strong>Account Code match</strong> — if both the prior year file and your current entries have an account code, they are matched exactly.</p>
              <p>2. <strong>Account Name match</strong> — if no code is available, names are compared after stripping spaces and punctuation (case-insensitive).</p>
              <p>3. Unmatched rows are shown in red and are skipped — only matched accounts are updated.</p>
            </div>
          </div>
        </div>
      )}

      {/* Documents Tab */}
      {activeTab === "documents" && (
        <DocumentUpload projectId={project._id} step="trial_balance" />
      )}


            {/* Navigation Button */}
      <div className="mt-8 flex justify-end">
        <button
          onClick={handleProceedToPlanning}
          disabled={!entries || entries.length === 0}
          className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
        >
          Proceed to Planning ?
        </button>
      </div>
    </div>
  );
}