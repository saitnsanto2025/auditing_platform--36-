import { Fragment, useEffect, useState, useRef } from "react";
import { applyWorksheetFormatting, sheetFormattingMap } from "../../lib/worksheetFormatting";
import { useQuery, useMutation } from "convex/react";
import { api } from "../../../convex/_generated/api";
import { Id } from "../../../convex/_generated/dataModel";
import { toast } from "sonner";
import { DocumentUpload } from "../DocumentUpload";

declare const ExcelJS: any;

interface Project {
  _id: Id<"auditProjects">;
  name: string;
  clientName: string;
  auditPeriod: string;
  status: string;
}

interface ReportingStepProps {
  project: Project;
  onGoToPreviousStep?: () => void;
  onGoToNextStep?: () => void;
}

interface EditableAccount {
  id: Id<"trialBalanceEntries">;
  name: string;
  amount: number;
  originalAmount: number;
  isEditing?: boolean;
  tempAmount?: number;
  adjustmentNotes?: string;
}

interface CompanyInfoContext {
  id: string;
  subtitle: string;
  rows: string[];
}

interface DirectorsReportSection {
  id: string;
  subtitle: string;
  rows: string[];
}

interface Note25Line {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
  isItalic?: boolean;
  indentLevel?: number;
}

interface Note25Section {
  id: string;
  title: string;
  showYearColumns?: boolean;
  showShsRow?: boolean;
  rows: Note25Line[];
}

interface OperatingExpenseLine {
  id: string;
  label: string;
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
}

interface OperatingExpenseSection {
  id: string;
  title: string;
  rows: OperatingExpenseLine[];
}

interface Note68Line {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
  indentLevel?: number;
}

interface Note68Section {
  id: string;
  title: string;
  showYearColumns?: boolean;
  currentColumnLabel?: string;
  previousColumnLabel?: string;
  showShsRow?: boolean;
  rows: Note68Line[];
}

interface TaxCompLine {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
  indentLevel?: number;
}

interface TaxCompSection {
  id: string;
  title: string;
  showYearColumns?: boolean;
  showShsRow?: boolean;
  rows: TaxCompLine[];
}

interface JournalLine {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  debit: number | null;
  credit: number | null;
  isBold?: boolean;
  indentLevel?: number;
}

interface JournalSection {
  id: string;
  title: string;
  rows: JournalLine[];
}

interface OpeningBalTestLine {
  id: string;
  code: string;
  label: string;
  rowType?: "amount" | "text";
  debit: number | null;
  credit: number | null;
  initialBalance: number | null;
  auditedAccounts: number | null;
  variance: number | null;
  isBold?: boolean;
}

interface OpeningBalTestSection {
  id: string;
  title: string;
  rows: OpeningBalTestLine[];
}

interface Note911Line {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
  indentLevel?: number;
}

interface Note911Section {
  id: string;
  title: string;
  showYearColumns?: boolean;
  showShsRow?: boolean;
  rows: Note911Line[];
}

interface Note1213Line {
  id: string;
  label: string;
  rowType?: "amount" | "text";
  currentAmount: number | null;
  previousAmount: number | null;
  isBold?: boolean;
  indentLevel?: number;
}

interface Note1213Section {
  id: string;
  title: string;
  showYearColumns?: boolean;
  showShsRow?: boolean;
  rows: Note1213Line[];
}

type CompanyInfoSectionId =
  | "board_of_directors"
  | "registered_office"
  | "auditor"
  | "principal_bankers";

export function ReportingStep({ project, onGoToPreviousStep, onGoToNextStep }: ReportingStepProps) {
  const [activeTab, setActiveTab] = useState("working_trial_balance");
  const [reportYear, setReportYear] = useState(new Date().getFullYear().toString());
  const [comparisonYear, setComparisonYear] = useState((new Date().getFullYear() - 1).toString());
  const [reportDate, setReportDate] = useState(new Date().toISOString().split('T')[0]);
  const [fiscalYearEnd, setFiscalYearEnd] = useState("June 30, 2023");
  const [fundNumber, setFundNumber] = useState("XXXX");
  const [fundType, setFundType] = useState("GENERAL");
  const [fundName, setFundName] = useState(project.clientName.toUpperCase());
  const [preparedBy, setPreparedBy] = useState("AUDITOR");
  const [customReportName, setCustomReportName] = useState("");
  const [reportNotes, setReportNotes] = useState("");
  const [isEditMode, setIsEditMode] = useState(false);
  const [isTextEditMode, setIsTextEditMode] = useState(false);
  const [isComparisonEditMode, setIsComparisonEditMode] = useState(false);
  const [isCoverTextEditMode, setIsCoverTextEditMode] = useState(false);
  const [isCompanyInfoTextEditMode, setIsCompanyInfoTextEditMode] = useState(false);
  const [isDirectorsReportTextEditMode, setIsDirectorsReportTextEditMode] = useState(false);
  const [isDirectorsResponsibilityTextEditMode, setIsDirectorsResponsibilityTextEditMode] = useState(false);
  const [isAuditorsReport1TextEditMode, setIsAuditorsReport1TextEditMode] = useState(false);
  const [isAuditorsReport2TextEditMode, setIsAuditorsReport2TextEditMode] = useState(false);
  const [isContentsTextEditMode, setIsContentsTextEditMode] = useState(false);
  const [isBalanceSheetTextEditMode, setIsBalanceSheetTextEditMode] = useState(false);
  const [isStatementOfEquityTextEditMode, setIsStatementOfEquityTextEditMode] = useState(false);
  const [isCashFlowTextEditMode, setIsCashFlowTextEditMode] = useState(false);
  const [isCashFlowAmountEditMode, setIsCashFlowAmountEditMode] = useState(false);
  const [isNote1TextEditMode, setIsNote1TextEditMode] = useState(false);
  const [isNote2TextEditMode, setIsNote2TextEditMode] = useState(false);
  const [isNote25TextEditMode, setIsNote25TextEditMode] = useState(false);
  const [isNote68TextEditMode, setIsNote68TextEditMode] = useState(false);
  const [isNote911TextEditMode, setIsNote911TextEditMode] = useState(false);
  const [isNote1213TextEditMode, setIsNote1213TextEditMode] = useState(false);
  const [isOperatingExpensesTextEditMode, setIsOperatingExpensesTextEditMode] = useState(false);
  const [isTaxCompTextEditMode, setIsTaxCompTextEditMode] = useState(false);
  const [isJournalsTextEditMode, setIsJournalsTextEditMode] = useState(false);
  const [isOpeningBalTestTextEditMode, setIsOpeningBalTestTextEditMode] = useState(false);
  const [hasManualJournalEdits, setHasManualJournalEdits] = useState(false);
  const [hasManualOpeningBalTestEdits, setHasManualOpeningBalTestEdits] = useState(false);
  const [hasManualNote25Edits, setHasManualNote25Edits] = useState(false);
  const [hasManualNote68Edits, setHasManualNote68Edits] = useState(false);
  const [hasManualNote911Edits, setHasManualNote911Edits] = useState(false);
  const [hasManualNote1213Edits, setHasManualNote1213Edits] = useState(false);
  const [hasManualOperatingExpensesEdits, setHasManualOperatingExpensesEdits] = useState(false);
  const [corporateTaxRate, setCorporateTaxRate] = useState(0.30); // configurable tax rate (default 30%)
  const [taxRateRaw, setTaxRateRaw] = useState("30"); // raw string for the tax rate input field
  const [isWTBTextEditMode, setIsWTBTextEditMode] = useState(false);
  const [isWTBPriorYearEditMode, setIsWTBPriorYearEditMode] = useState(false);
  const [companyInfoContexts, setCompanyInfoContexts] = useState<CompanyInfoContext[]>([]);
  const [companyInfoSectionExtraRows, setCompanyInfoSectionExtraRows] = useState<Record<string, string[]>>({});
  const [directorsReportSections, setDirectorsReportSections] = useState<DirectorsReportSection[]>([
    {
      id: "directors_report_default_1",
      subtitle: "Directors",
      rows: ["The directors who held office during the year are listed on page 1."],
    },
    {
      id: "directors_report_default_2",
      subtitle: "Principal activity",
      rows: ["The principal activity of the company is as stated in the company information section."],
    },
    {
      id: "directors_report_default_3",
      subtitle: "Results",
      rows: ["The results for the year are set out in the statement of profit or loss."],
    },
    {
      id: "directors_report_default_4",
      subtitle: "Auditor",
      rows: ["The auditor, MGN Associates LLP, continues in office in accordance with applicable regulations."],
    },
  ]);
  const [directorsResponsibilitySections, setDirectorsResponsibilitySections] = useState<DirectorsReportSection[]>([
    {
      id: "directors_responsibility_default_1",
      subtitle: "Responsibility for financial statements",
      rows: [
        "The directors are responsible for preparing financial statements that give a true and fair view of the state of affairs of the company.",
        "The directors are also responsible for maintaining adequate accounting records and internal controls.",
      ],
    },
    {
      id: "directors_responsibility_default_2",
      subtitle: "Going concern",
      rows: [
        "The directors have assessed the company's ability to continue as a going concern and are satisfied that the basis remains appropriate.",
      ],
    },
  ]);
  const [auditorsReport1Sections, setAuditorsReport1Sections] = useState<DirectorsReportSection[]>([
    {
      id: "auditors_report_1_default_1",
      subtitle: "Opinion",
      rows: [
        "We have audited the financial statements of the company, which comprise the statement of financial position and related statements for the year ended.",
        "In our opinion, the accompanying financial statements give a true and fair view in accordance with the applicable financial reporting framework.",
      ],
    },
    {
      id: "auditors_report_1_default_2",
      subtitle: "Basis for opinion",
      rows: [
        "We conducted our audit in accordance with International Standards on Auditing and our responsibilities under those standards are further described below.",
      ],
    },
    {
      id: "auditors_report_1_default_3",
      subtitle: "Responsibilities of directors",
      rows: [
        "The directors are responsible for the preparation of financial statements and for such internal control as they determine is necessary.",
      ],
    },
    {
      id: "auditors_report_1_default_4",
      subtitle: "Auditor's responsibilities",
      rows: [
        "Our objectives are to obtain reasonable assurance about whether the financial statements are free from material misstatement and to issue an auditor's report.",
      ],
    },
  ]);
  const [auditorsReport2Sections, setAuditorsReport2Sections] = useState<DirectorsReportSection[]>([
    {
      id: "auditors_report_2_default_1",
      subtitle: "Report on other legal and regulatory requirements",
      rows: [
        "As required by applicable laws and regulations, we also report on the matters specified in those requirements.",
      ],
    },
    {
      id: "auditors_report_2_default_2",
      subtitle: "Other information",
      rows: [
        "Management is responsible for the other information included in the annual report and our opinion does not cover such information.",
      ],
    },
    {
      id: "auditors_report_2_default_3",
      subtitle: "Use of this report",
      rows: [
        "This report is intended solely for the members of the company and should not be used for any other purpose without our prior written consent.",
      ],
    },
  ]);
  const [note1Sections, setNote1Sections] = useState<DirectorsReportSection[]>([
    {
      id: "note1_default_1",
      subtitle: "Basis of preparation",
      rows: [
        "The financial statements have been prepared in accordance with the applicable financial reporting framework.",
      ],
    },
    {
      id: "note1_default_2",
      subtitle: "Significant accounting policies",
      rows: [
        "Accounting policies have been applied consistently throughout the period presented unless otherwise stated.",
      ],
    },
  ]);
  const [note2Sections, setNote2Sections] = useState<DirectorsReportSection[]>([
    {
      id: "note2_default_1",
      subtitle: "Property, plant and equipment",
      rows: [
        "Property, plant and equipment are stated at cost less accumulated depreciation and impairment losses.",
      ],
    },
    {
      id: "note2_default_2",
      subtitle: "Depreciation",
      rows: [
        "Depreciation is charged to profit or loss on a straight-line basis over the estimated useful lives of the assets.",
      ],
    },
  ]);
  const [note25Sections, setNote25Sections] = useState<Note25Section[]>([
    {
      id: "note25_default_1",
      title: "2.  Basis of preparation and summary of significant accounting policies (continued)",
      rows: [
        {
          id: "n25_1_1",
          label: "Financial liabilities",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
          isItalic: true,
        },
        {
          id: "n25_1_2",
          label: "Financial liabilities are initially recognised at the transaction price (less transaction costs).",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_1_3",
          label: "Trade payables are obligations on the basis of normal credit terms and do not bear interest.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_1_4",
          label: "Interest bearing liabilities are subsequently measured at cost.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
    {
      id: "note25_default_2",
      title: "3.  Judgements and key sources of estimation uncertainty",
      rows: [
        {
          id: "n25_2_1",
          label:
            "In the process of applying the accounting policies adopted by the company, management makes certain estimates and judgements that may affect the carrying values of assets and liabilities in the next financial period.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_2_2",
          label:
            "Such estimates and judgements are based on historical experience and other factors, including expectations of future events that are believed to be reasonable under the current circumstances.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_2_3",
          label:
            "Management evaluates such estimates and judgements at each financial reporting date to ensure that they are still believed to be reasonable under the prevailing circumstances based on the information available.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_2_4",
          label: "a) Significant judgements made in applying the company's accounting policies",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
        {
          id: "n25_2_5",
          label:
            "The judgements made by the directors in the process of applying the company's accounting policies that have the most significant effect on the amounts recognised in the financial statements include:",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n25_2_6",
          label: "b) Income taxes",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
        {
          id: "n25_2_7",
          label: "Whether it is probable that future taxable profits will be available against which temporary differences can be utilised.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
    {
      id: "note25_default_3",
      title: "4  Revenue",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "n25_3_1", label: "Sales of services", currentAmount: null, previousAmount: null },
        { id: "n25_3_2", label: "Grant income", currentAmount: null, previousAmount: null },
        { id: "n25_3_3", label: "Intercompany Revenue", currentAmount: null, previousAmount: null },
        { id: "n25_3_4", label: "Total revenue", currentAmount: null, previousAmount: null, isBold: true },
      ],
    },
    {
      id: "note25_default_4",
      title: "5  Other income",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "n25_4_1", label: "Interest income", currentAmount: null, previousAmount: null },
        { id: "n25_4_2", label: "Investment income", currentAmount: null, previousAmount: null },
        { id: "n25_4_3", label: "Total other income", currentAmount: null, previousAmount: null, isBold: true },
      ],
    },
  ]);
  const [note68Sections, setNote68Sections] = useState<Note68Section[]>([
    {
      id: "note68_default_1",
      title: "6  Profit before tax",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "n68_1_0", label: "Items charged", rowType: "text", currentAmount: null, previousAmount: null, isBold: true },
        {
          id: "n68_1_1",
          label: "The following items have been charged in arriving at profit before tax:",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        { id: "n68_1_2", label: "Audit fees", currentAmount: null, previousAmount: null },
      ],
    },
    {
      id: "note68_default_2",
      title: "7  Tax",
      rows: [
        { id: "n68_2_1", label: "Current income tax", currentAmount: null, previousAmount: null },
        { id: "n68_2_2", label: "Income tax expense", currentAmount: null, previousAmount: null, isBold: true },
        {
          id: "n68_2_3",
          label:
            "The tax on the company's profit differs from the theoretical amount that would arise using the basic rate as follows:",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        { id: "n68_2_4", label: "Profit before tax", currentAmount: null, previousAmount: null },
        { id: "n68_2_5", label: "Tax calculated at the rate of 30%", currentAmount: null, previousAmount: null },
        { id: "n68_2_6", label: "Tax effect of:", rowType: "text", currentAmount: null, previousAmount: null },
        {
          id: "n68_2_7",
          label: "Expenses not deductible for tax purposes",
          currentAmount: null,
          previousAmount: null,
          indentLevel: 1,
        },
        { id: "n68_2_8", label: "Tax expense", currentAmount: null, previousAmount: null, isBold: true },
        { id: "n68_2_9", label: "Balance as at 1 January", currentAmount: null, previousAmount: null, isBold: true },
        { id: "n68_2_10", label: "Current tax provision", currentAmount: null, previousAmount: null },
        { id: "n68_2_11", label: "Less payments", currentAmount: null, previousAmount: null },
        { id: "n68_2_12", label: "Balance as at 31 December", currentAmount: null, previousAmount: null, isBold: true },
      ],
    },
    {
      id: "note68_default_3",
      title: "8  Share capital",
      currentColumnLabel: "No. of ordinary shares",
      previousColumnLabel: "Share Capital",
      showShsRow: true,
      rows: [
        { id: "n68_3_1", label: "Issued for cash", currentAmount: null, previousAmount: null },
        { id: "n68_3_2", label: "At 31st December 2024", currentAmount: null, previousAmount: null, isBold: true },
        {
          id: "n68_3_3",
          label: "The total number of authorised ordinary shares is 1,000 with a par value of Shs. 100 each.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
  ]);
  const [note911Sections, setNote911Sections] = useState<Note911Section[]>([
    {
      id: "note911_default_1",
      title: "9  Investments",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "n911_1_1", label: "Balance brought forward", currentAmount: null, previousAmount: null },
        { id: "n911_1_2", label: "Investment during the period", currentAmount: null, previousAmount: null },
        { id: "n911_1_3", label: "Divestment during the period", currentAmount: null, previousAmount: null },
        { id: "n911_1_4", label: "Income from investments", currentAmount: null, previousAmount: null },
        { id: "n911_1_5", label: "At end of the period", currentAmount: null, previousAmount: null, isBold: true },
        {
          id: "n911_1_6",
          label:
            "The investment is in the money market fund administered by Nabo Capital Ltd which is regulated by the Capital Markets Authority. The interest earned is stated net of investors fees and withholding tax. The average yield in the period was 4% percent per annum.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n911_1_7",
          label: "During the year the company also invested with Enwealth Capital Ltd.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
    {
      id: "note911_default_2",
      title: "10  Trade and other receivables",
      rows: [
        { id: "n911_2_1", label: "Trade receivables", currentAmount: null, previousAmount: null },
        { id: "n911_2_2", label: "Loan to related parties", currentAmount: null, previousAmount: null },
        { id: "n911_2_3", label: "Other receivables from related parties", currentAmount: null, previousAmount: null },
        { id: "n911_2_4", label: "Total trade and other receivables", currentAmount: null, previousAmount: null, isBold: true },
        {
          id: "n911_2_5",
          label: "The loan to related party is payable by 1st February 2025 at an interest rate of 3% for one month as per the loan agreement.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
    {
      id: "note911_default_3",
      title: "11  Cash and cash equivalents",
      rows: [
        { id: "n911_3_1", label: "Cash at bank and in hand", currentAmount: null, previousAmount: null },
        {
          id: "n911_3_2",
          label: "For the purposes of the statement of cash flows, cash and cash equivalents comprise the following:",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        { id: "n911_3_3", label: "Cash at bank and in hand", currentAmount: null, previousAmount: null },
      ],
    },
  ]);
  const [note1213Sections, setNote1213Sections] = useState<Note1213Section[]>([
    {
      id: "note1213_default_1",
      title: "12  Trade and other payables",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "n1213_1_1", label: "Trade and other payables", currentAmount: null, previousAmount: null },
        { id: "n1213_1_2", label: "Other payables", currentAmount: null, previousAmount: null },
        { id: "n1213_1_3", label: "Related party (Note 16)", currentAmount: null, previousAmount: null },
        { id: "n1213_1_4", label: "Grant Income Deferred", currentAmount: null, previousAmount: null },
        { id: "n1213_1_5", label: "Total trade and other payables", currentAmount: null, previousAmount: null, isBold: true },
      ],
    },
    {
      id: "note1213_default_2",
      title: "13  Related party transactions",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        {
          id: "n1213_2_1",
          label: "The following transactions were carried out with related parties, which are related through common shareholding and directorship.",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
        },
        {
          id: "n1213_2_2",
          label: "i) Outstanding balances arising from sales and purchases of services",
          rowType: "text",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
        {
          id: "n1213_2_3",
          label: "a) Trade receivables from related parties (Note 10)",
          currentAmount: null,
          previousAmount: null,
        },
      ],
    },
  ]);
  const [operatingExpensesSections, setOperatingExpensesSections] = useState<OperatingExpenseSection[]>([
    {
      id: "operating_expenses_default_1",
      title: "1 OPERATING EXPENSES",
      rows: [
        { id: "opex_1_1", label: "Project expenses", currentAmount: null, previousAmount: null },
        { id: "opex_1_2", label: "Staff cost", currentAmount: null, previousAmount: null },
        { id: "opex_1_3", label: "Other Staff cost", currentAmount: null, previousAmount: null },
        { id: "opex_1_4", label: "Subcontractors payments", currentAmount: null, previousAmount: null },
        {
          id: "opex_1_total",
          label: "Total operating expenses",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
      ],
    },
    {
      id: "operating_expenses_default_2",
      title: "2 ADMINISTRATIVE EXPENSES",
      rows: [
        { id: "opex_2_1", label: "Audit fees", currentAmount: null, previousAmount: null },
        { id: "opex_2_2", label: "Accounting fees", currentAmount: null, previousAmount: null },
        { id: "opex_2_3", label: "Bank service charges", currentAmount: null, previousAmount: null },
        { id: "opex_2_4", label: "Consultancy", currentAmount: null, previousAmount: null },
        { id: "opex_2_5", label: "Donations", currentAmount: null, previousAmount: null },
        { id: "opex_2_6", label: "Foreign exchange differences", currentAmount: null, previousAmount: null },
        { id: "opex_2_7", label: "Office expenses", currentAmount: null, previousAmount: null },
        { id: "opex_2_8", label: "Travel cost", currentAmount: null, previousAmount: null },
        { id: "opex_2_9", label: "Staff welfare", currentAmount: null, previousAmount: null },
        { id: "opex_2_10", label: "Legal and professional fees", currentAmount: null, previousAmount: null },
        { id: "opex_2_11", label: "Global IT cost", currentAmount: null, previousAmount: null },
        { id: "opex_2_12", label: "Business Development", currentAmount: null, previousAmount: null },
        { id: "opex_2_13", label: "Management Meetings", currentAmount: null, previousAmount: null },
        { id: "opex_2_14", label: "Penalties", currentAmount: null, previousAmount: null },
        { id: "opex_2_15", label: "Software expenses", currentAmount: null, previousAmount: null },
        { id: "opex_2_16", label: "Telephone Expenses", currentAmount: null, previousAmount: null },
        {
          id: "opex_2_total",
          label: "Total administrative expenses",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
        { id: "opex_2_grand_total", label: "TOTAL", currentAmount: null, previousAmount: null, isBold: true },
      ],
    },
    {
      id: "operating_expenses_default_3",
      title: "3 ESTABLISHMENT EXPENSES",
      rows: [
        { id: "opex_3_1", label: "Rent", currentAmount: null, previousAmount: null },
        { id: "opex_3_2", label: "Repairs and Maintenance", currentAmount: null, previousAmount: null },
        { id: "opex_3_3", label: "Insurance", currentAmount: null, previousAmount: null },
        { id: "opex_3_4", label: "Electricity", currentAmount: null, previousAmount: null },
        {
          id: "opex_3_total",
          label: "Total establishment expenses",
          currentAmount: null,
          previousAmount: null,
          isBold: true,
        },
      ],
    },
  ]);
  const [taxCompSections, setTaxCompSections] = useState<TaxCompSection[]>([
    {
      id: "tax_comp_default_1",
      title: "TAX COMPUTATION",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "tax_1_1", label: "Profit before tax as per financial statements", currentAmount: 120305900, previousAmount: null },
        { id: "tax_1_2", label: "Add:", rowType: "text", currentAmount: null, previousAmount: null, isBold: true },
        { id: "tax_1_3", label: "Donations", currentAmount: 1197334, previousAmount: null, indentLevel: 1 },
        { id: "tax_1_4", label: "Penalties", currentAmount: 318209, previousAmount: null, indentLevel: 1 },
        { id: "tax_1_5", label: "Unrealised Exchange loss", currentAmount: 1804811, previousAmount: 527989, indentLevel: 1 },
        { id: "tax_1_6", label: "Less:", rowType: "text", currentAmount: null, previousAmount: null, isBold: true },
        { id: "tax_1_7", label: "Interest income", currentAmount: -10180911, previousAmount: -1818838, indentLevel: 1 },
        { id: "tax_1_8", label: "Taxable business profit", currentAmount: 112917354, previousAmount: null, isBold: true },
        { id: "tax_1_9", label: "Tax @ 10%", currentAmount: 11291735, previousAmount: null, isBold: true },
        { id: "tax_1_10", label: "Instalment taxes paid", currentAmount: -3977623, previousAmount: null },
        { id: "tax_1_11", label: "Withholding taxes as per schedule", currentAmount: 0, previousAmount: 0 },
        { id: "tax_1_12", label: "Tax payable", currentAmount: 7314112, previousAmount: 0, isBold: true },
      ],
    },
    {
      id: "tax_comp_default_2",
      title: "FINAL TAX ON INTEREST INCOME",
      showYearColumns: true,
      showShsRow: true,
      rows: [
        { id: "tax_2_1", label: "Interest income", currentAmount: 10180911, previousAmount: 1818838 },
        { id: "tax_2_2", label: "Tax @ 10%", currentAmount: 1018091, previousAmount: 181884 },
        { id: "tax_2_3", label: "Withholding tax", currentAmount: 0, previousAmount: 0 },
        { id: "tax_2_4", label: "Tax payable", currentAmount: 1018091, previousAmount: 181884, isBold: true },
      ],
    },
  ]);
  const [journalSections, setJournalSections] = useState<JournalSection[]>([
    {
      id: "journal_default_1",
      title: "1",
      rows: [
        { id: "j1_1", label: "Accounts Receivable External", debit: 2003361.7, credit: null },
        { id: "j1_2", label: "Accounts Receivable Intercompany", debit: 7348601, credit: null },
        { id: "j1_3", label: "Loans Receivable Axum Firms", debit: null, credit: 5462930.9 },
        { id: "j1_4", label: "Accounts Payable External", debit: 6115770.22, credit: null },
        { id: "j1_5", label: "Account Payable Intercompany", debit: null, credit: 10616584.93 },
        { id: "j1_6", label: "Deferred Revenue", debit: 826503.06, credit: null },
        { id: "j1_7", label: "Corporate Tax Payable", debit: 318209.5, credit: null },
        { id: "j1_8", label: "Dividends Declared", debit: null, credit: 1422237.77 },
        { id: "j1_9", label: "Opening Balance Equity", debit: null, credit: 942752.28 },
      ],
    },
    {
      id: "journal_default_2",
      title: "2",
      rows: [
        { id: "j2_1", label: "Corporate Tax Payable", debit: null, credit: 318209 },
        { id: "j2_2", label: "Penalties", debit: 318209, credit: null },
        {
          id: "j2_3",
          label: "To record interest and penalties for late payments in 2025",
          rowType: "text",
          debit: null,
          credit: null,
        },
      ],
    },
    {
      id: "journal_default_3",
      title: "3",
      rows: [
        { id: "j3_1", label: "Audit fees", debit: 410000, credit: null },
        { id: "j3_2", label: "Accruals", debit: null, credit: 410000 },
        { id: "j3_3", label: "2024 Audit fees over provision", debit: 350000, credit: null },
        { id: "j3_4", label: "Audit fees", debit: null, credit: 350000 },
      ],
    },
    {
      id: "journal_default_4",
      title: "4",
      rows: [
        { id: "j4_1", label: "WHT", debit: null, credit: null },
        { id: "j4_2", label: "Receivables", debit: null, credit: null },
        {
          id: "j4_3",
          label: "To record WHT not booked in the accounts",
          rowType: "text",
          debit: null,
          credit: null,
        },
      ],
    },
    {
      id: "journal_default_5",
      title: "5",
      rows: [
        { id: "j5_1", label: "Other staff costs", debit: 271783, credit: null },
        { id: "j5_2", label: "Salaries", debit: null, credit: 271783 },
      ],
    },
  ]);
  const [openingBalTestSections, setOpeningBalTestSections] = useState<OpeningBalTestSection[]>([
    {
      id: "opening_bal_test_default_1",
      title: "Initial Balance",
      rows: [
        { id: "obt_1", code: "110000", label: "Accounts Receivable External", debit: 11311826.3, credit: 0, initialBalance: 11311826.3, auditedAccounts: 13315188, variance: -2003361.7 },
        { id: "obt_2", code: "110010", label: "Accounts Receivable Intercompany", debit: 0, credit: 0, initialBalance: 0, auditedAccounts: 7348601, variance: -7348601 },
        { id: "obt_3", code: "110090", label: "Loans Receivable Axum Firms", debit: 5462930.9, credit: 0, initialBalance: 5462930.9, auditedAccounts: 0, variance: 5462930.9 },
        { id: "obt_4", code: "120012", label: "NCBA USD-9357100032", debit: 26609793.03, credit: 0, initialBalance: 26609793.03, auditedAccounts: 26609793, variance: 0.03 },
        { id: "obt_5", code: "125001", label: "NABO Capital MMF", debit: 223820989.63, credit: 0, initialBalance: 223820989.63, auditedAccounts: 223820989, variance: 0.63 },
        { id: "obt_6", code: "210000", label: "Accounts Payable External", debit: 0, credit: 12712709.22, initialBalance: -12712709.22, auditedAccounts: -6596939, variance: -6115770.22 },
        { id: "obt_7", code: "210010", label: "Account Payable Intercompany", debit: 0, credit: 4394967.07, initialBalance: -4394967.07, auditedAccounts: -15011552, variance: 10616584.93 },
        { id: "obt_8", code: "210201", label: "Deferred Revenue", debit: 0, credit: 226102788.06, initialBalance: -226102788.06, auditedAccounts: -225276285, variance: -826503.06 },
        { id: "obt_9", code: "224000", label: "Corporate Tax Payable", debit: 0, credit: 5621702, initialBalance: -5621702, auditedAccounts: -5303492.5, variance: -318209.5 },
        { id: "obt_10", code: "302100", label: "Dividends Declared", debit: 1422237.77, credit: 0, initialBalance: 1422237.77, auditedAccounts: 0, variance: 1422237.77 },
        { id: "obt_11", code: "303000", label: "Opening Balance Equity", debit: 942752.28, credit: 0, initialBalance: 942752.28, auditedAccounts: 0, variance: 942752.28 },
        { id: "obt_12", code: "304000", label: "Share Capital", debit: 0, credit: 100000, initialBalance: -100000, auditedAccounts: -100000, variance: 0 },
        { id: "obt_13", code: "305000", label: "Retained Earnings", debit: 22630091.82, credit: 0, initialBalance: 22630091.82, auditedAccounts: 22630092, variance: -0.18 },
        { id: "obt_14", code: "999999", label: "Undistributed Profits/Losses", debit: 0, credit: 49208515.57, initialBalance: -49208515.57, auditedAccounts: -47376405, variance: -1832110.57 },
        { id: "obt_15", code: "", label: "Total", debit: 298140681.92, credit: 298140681.92, initialBalance: 0, auditedAccounts: -1.5, variance: 1.5, isBold: true },
      ],
    },
  ]);
  const [editingAccounts, setEditingAccounts] = useState<Record<string, EditableAccount>>({});
  const [editableText, setEditableText] = useState<Record<string, string>>({});
  const [comparisonYearData, setComparisonYearData] = useState<Record<string, number>>({});
  const [isExcelGenerating, setIsExcelGenerating] = useState(false);
  const [balanceAdjustmentAccountId, setBalanceAdjustmentAccountId] = useState<Id<"trialBalanceEntries"> | "">("");
  const [balanceAdjustmentSide, setBalanceAdjustmentSide] = useState<"debit" | "credit">("credit");
  const [balanceAdjustmentAmount, setBalanceAdjustmentAmount] = useState<string>("");
  const [balanceAdjustmentNote, setBalanceAdjustmentNote] = useState("");
  const printRef = useRef<HTMLDivElement>(null);
  const companyInfoSectionTitles: Record<CompanyInfoSectionId, string> = {
    board_of_directors: "Board of directors",
    registered_office: "Registered office",
    auditor: "Auditor",
    principal_bankers: "Principal bankers",
  };

  const workingTrialBalanceData = useQuery(api.auditReports.generateWorkingTrialBalance, {
    auditProjectId: project._id,
    fiscalYearEnd,
    fundNumber,
    fundType,
    fundName,
    preparedBy,
  });

  const profitLossData = useQuery(api.auditReports.generateProfitLossReport, {
    auditProjectId: project._id,
    reportYear,
    comparisonYear,
  });

  const balanceSheetData = useQuery(api.auditReports.generateBalanceSheetReport, {
    auditProjectId: project._id,
    reportDate,
  });

  const auditSummaryData = useQuery(api.auditReports.generateAuditSummaryReport, {
    auditProjectId: project._id,
  });

  const cashFlowData = useQuery(api.auditReports.generateCashFlowReport, {
    auditProjectId: project._id,
    reportYear,
    comparisonYear,
  });

  const statementOfEquityData = useQuery(api.auditReports.generateStatementOfEquity, {
    auditProjectId: project._id,
    reportYear,
    reportDate,
  });

  const savedReports = useQuery(api.auditReports.getReports, {
    auditProjectId: project._id,
  });
  const trialBalanceEntries = useQuery(api.trialBalance.getEntries, {
    auditProjectId: project._id,
  });

  const saveReport = useMutation(api.auditReports.saveReport);
  const updateProjectStatus = useMutation(api.auditProjects.updateAuditProject);
  const updateProfitLossAdjustment = useMutation(api.auditReports.updateProfitLossAdjustment);
  const reclassifyAccount = useMutation(api.auditReports.reclassifyAccount);
  const updateTrialBalanceEntry = useMutation(api.trialBalance.updateEntry);

  const formatNumber = (amount: number) => {
    return new Intl.NumberFormat('en-US', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.abs(amount));
  };

  const formatOptionalAmount = (amount: number | null) => {
    if (amount === null || amount === undefined) return "-";
    if (amount < 0) return `(${formatNumber(Math.abs(amount))})`;
    return formatNumber(amount);
  };

  const formatStatementAmount = (amount: number) => {
    const formatted = new Intl.NumberFormat('en-US', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 0,
    }).format(Math.abs(amount));
    return amount < 0 ? `(${formatted})` : formatted;
  };

  const formatCashFlowAmount = (amount: number) => {
    return amount >= 0 ? formatNumber(amount) : `(${formatNumber(Math.abs(amount))})`;
  };

  const toNumber = (value: unknown) => Number(value || 0);
  const toNet = (debit: unknown, credit: unknown) => toNumber(debit) - toNumber(credit);
  const toWtbObj = (entry: any) =>
    Number(comparisonYearData[`wtb_obj_${entry._id}`] ?? "");

  const buildTbAxumRows = () =>
    (workingTrialBalanceData?.entries ?? []).map((entry: any) => ({
      code: String(entry.accountCode || ""),
      account: String(entry.accountName || entry.accountCode || ""),
      obj: toWtbObj(entry),
      debit: toNumber(entry.unadjustedDebit),
      credit: toNumber(entry.unadjustedCredit),
      clientTb: toNet(entry.unadjustedDebit, entry.unadjustedCredit),
      jv: String(entry.adjustingJournalNumber || entry.accrualJournalNumber || ""),
      jvDr: toNumber(entry.adjustmentDebit),
      jvCr: toNumber(entry.adjustmentCredit),
      finalTb: toNet(entry.adjustedDebit, entry.adjustedCredit),
    }));

  const buildJournalSectionsFromTrialBalance = (entries: any[]): JournalSection[] => {
    const grouped = new Map<string, JournalLine[]>();
    entries.forEach((entry) => {
      const debit = toNumber(entry.adjustmentDebit);
      const credit = toNumber(entry.adjustmentCredit);
      if (debit === 0 && credit === 0) return;
      const key = String(entry.adjustingJournalNumber || entry.accrualJournalNumber || "Unreferenced");
      const lines = grouped.get(key) || [];
      lines.push({
        id: `journal_tb_${key}_${entry._id}`,
        label: String(entry.accountName || entry.accountCode || "Account"),
        rowType: "amount",
        debit: debit === 0 ? null : debit,
        credit: credit === 0 ? null : credit,
      });
      grouped.set(key, lines);
    });

    if (grouped.size === 0) {
      return [
        {
          id: "journal_tb_default",
          title: "Unreferenced",
          rows: [
            {
              id: "journal_tb_default_row",
              label: "No adjustment journals found in trial balance",
              rowType: "text",
              debit: null,
              credit: null,
            },
          ],
        },
      ];
    }

    return Array.from(grouped.entries()).map(([title, rows], index) => ({
      id: `journal_tb_section_${index}`,
      title,
      rows,
    }));
  };

  const buildOpeningBalTestSectionsFromTrialBalance = (entries: any[]): OpeningBalTestSection[] => {
    const rows: OpeningBalTestLine[] = entries.map((entry) => {
      const debit = toNumber(entry.unadjustedDebit);
      const credit = toNumber(entry.unadjustedCredit);
      const initialBalance = debit - credit;
      const auditedAccounts = toNumber(entry.priorYearBalance);
      return {
        id: `opening_bal_tb_${entry._id}`,
        code: String(entry.accountCode || ""),
        label: String(entry.accountName || entry.accountCode || "Account"),
        rowType: "amount",
        debit,
        credit,
        initialBalance,
        auditedAccounts,
        variance: initialBalance - auditedAccounts,
      };
    });

    const totals = rows.reduce(
      (acc, row) => ({
        debit: acc.debit + toNumber(row.debit),
        credit: acc.credit + toNumber(row.credit),
        initialBalance: acc.initialBalance + toNumber(row.initialBalance),
        auditedAccounts: acc.auditedAccounts + toNumber(row.auditedAccounts),
        variance: acc.variance + toNumber(row.variance),
      }),
      { debit: 0, credit: 0, initialBalance: 0, auditedAccounts: 0, variance: 0 }
    );

    return [
      {
        id: "opening_bal_tb_section_1",
        title: "Initial Balance",
        rows: [
          ...rows,
          {
            id: "opening_bal_tb_total",
            code: "",
            label: "Total",
            rowType: "amount",
            debit: totals.debit,
            credit: totals.credit,
            initialBalance: totals.initialBalance,
            auditedAccounts: totals.auditedAccounts,
            variance: totals.variance,
            isBold: true,
          },
        ],
      },
    ];
  };


  // ─── TB-driven builder helpers ────────────────────────────────────────────

  /** Net adjusted balance for a TB entry (positive = debit-heavy) */
  const tbNet = (entry: any): number => {
    const debit  = (entry.unadjustedDebit  ?? 0) + (entry.adjustmentDebit  ?? 0);
    const credit = (entry.unadjustedCredit ?? 0) + (entry.adjustmentCredit ?? 0);
    return debit - credit;
  };

  /** Prior-year balance stored on the entry */
  const tbPrior = (entry: any): number | null => {
    const v = entry.priorYearBalance;
    return (v !== undefined && v !== null && v !== 0) ? Number(v) : null;
  };

  const nameIncludes = (entry: any, ...terms: string[]) => {
    const n = String(entry.accountName || "").toLowerCase();
    return terms.some(t => n.includes(t));
  };

  /**
   * Merge a list of TB amounts into a single Note row that already has a label.
   * Text rows (rowType === "text") pass through untouched.
   */
  const mergeAmount = (
    row: any,
    entries: any[],
    matchFn: (e: any) => boolean,
    negate = false,
  ): any => {
    if (row.rowType === "text") return row;
    const matched = entries.filter(matchFn);
    if (!matched.length) return row;
    const current = matched.reduce((s, e) => s + tbNet(e), 0) * (negate ? -1 : 1);
    const previous = matched.reduce((s: number, e: any) => {
      const p = tbPrior(e);
      return p !== null ? s + p : s;
    }, null as number | null);
    return {
      ...row,
      currentAmount: current || row.currentAmount,
      previousAmount: previous !== null ? previous * (negate ? -1 : 1) : row.previousAmount,
    };
  };

  // ──────────────────────────────────────────────────────────────────────────
  // NOTE 2-5 builder
  // ──────────────────────────────────────────────────────────────────────────
  const buildNote25SectionsFromTrialBalance = (entries: any[], sections = note25Sections): Note25Section[] => {
    if (!entries.length) return sections;

    // Credit-net helper (positive = revenue/income)
    const creditNet = (e: any) => {
      const d = (e.unadjustedDebit ?? 0) + (e.adjustmentDebit ?? 0);
      const c = (e.unadjustedCredit ?? 0) + (e.adjustmentCredit ?? 0);
      return c - d;
    };
    const sumC = (arr: any[]) => arr.length ? arr.reduce((s, e) => s + creditNet(e), 0) : null;
    const sumPrior = (arr: any[]): number | null => {
      if (!arr.length) return null;
      let tot: number | null = null;
      arr.forEach(e => { const p = tbPrior(e); if (p !== null) tot = (tot ?? 0) + p; });
      return tot;
    };

    // Reliable revenue classification: lineItem first, then accountType, then name hints
    const isRevenue = (e: any) => {
      const li = String(e.lineItem || "").toLowerCase();
      if (li.includes("revenue")) return true;
      if (e.accountType === "revenue") return true;
      if (!e.accountType && !e.lineItem &&
        nameIncludes(e, "revenue", "sales", "income", "grant", "turnover", "fee income", "service income"))
        return true;
      return false;
    };

    return sections.map(section => {
      // Sections 1 & 2 are pure narrative — nothing to compute
      if (!section.showYearColumns) return section;

      // ── Note 4: Revenue — enumerate every revenue account separately ─────────
      if (section.title.startsWith("4")) {
        const revenueEntries = entries.filter(isRevenue);

        // Categorise by common revenue types
        const salesEntries   = revenueEntries.filter(e => nameIncludes(e, "sales", "service", "fee income", "service income", "consulting", "management fee"));
        const grantEntries   = revenueEntries.filter(e => nameIncludes(e, "grant"));
        const icRevEntries   = revenueEntries.filter(e => nameIncludes(e, "intercompany", "intra-company", "intracompany"));
        const otherRevEntries = revenueEntries.filter(e =>
          !salesEntries.includes(e) && !grantEntries.includes(e) && !icRevEntries.includes(e)
        );

        const allRevTotal  = revenueEntries.length ? revenueEntries.reduce((s, e) => s + creditNet(e), 0) : null;
        const allRevPrior  = sumPrior(revenueEntries);

        // Build dynamic rows per-account for each category; only include categories that have TB data
        const buildRevRows = (arr: any[], fallbackId: string, fallbackLabel: string) => {
          if (!arr.length) return [];
          if (arr.length === 1) return [{
            id: `n25_4_dyn_${arr[0]._id}`,
            label: arr[0].accountName,
            currentAmount: creditNet(arr[0]),
            previousAmount: tbPrior(arr[0]),
          }];
          return [
            ...arr.map((e, i) => ({
              id: `n25_4_dyn_${e._id ?? i}`,
              label: e.accountName,
              currentAmount: creditNet(e),
              previousAmount: tbPrior(e),
            })),
            {
              id: `${fallbackId}_sub`,
              label: `Total ${fallbackLabel.toLowerCase()}`,
              currentAmount: sumC(arr),
              previousAmount: sumPrior(arr),
              isBold: false,
            },
          ];
        };

        return {
          ...section,
          rows: [
            ...buildRevRows(salesEntries,   "n25_4_sales",  "Sales of services"),
            ...buildRevRows(grantEntries,   "n25_4_grant",  "Grant income"),
            ...buildRevRows(icRevEntries,   "n25_4_ic",     "Intercompany revenue"),
            ...buildRevRows(otherRevEntries,"n25_4_other",  "Other revenue"),
            {
              id: "n25_4_total",
              label: "Total revenue",
              currentAmount: allRevTotal,
              previousAmount: allRevPrior,
              isBold: true,
            },
          ],
        };
      }

      // ── Note 5: Other income — enumerate every other-income account ──────────
      if (section.title.startsWith("5")) {
        // "Other income" = income accounts that are NOT primary revenue
        const otherIncomeEntries = entries.filter(e => {
          const li = String(e.lineItem || "").toLowerCase();
          // Must be revenue-type but NOT the main sales/grant/intercompany revenue
          if (!isRevenue(e)) return false;
          // Exclude primary revenue accounts already counted in Note 4
          if (nameIncludes(e, "sales", "grant", "intercompany", "service income", "fee income",
            "consulting", "management fee", "turnover")) return false;
          return true;
        });

        // Also pick up explicit other-income account names regardless of type
        const explicitOtherIncome = entries.filter(e =>
          nameIncludes(e, "interest income", "investment income", "income from investment",
            "dividend income", "rental income", "other income", "sundry income",
            "foreign exchange gain", "fx gain", "gain on disposal", "miscellaneous income")
        );

        // Merge and deduplicate
        const allOtherIncome = [
          ...otherIncomeEntries,
          ...explicitOtherIncome.filter(e => !otherIncomeEntries.includes(e)),
        ];

        // Sub-classify
        const interestEntries    = allOtherIncome.filter(e => nameIncludes(e, "interest income"));
        const investmentEntries  = allOtherIncome.filter(e => nameIncludes(e, "investment income", "income from investment", "dividend"));
        const rentalEntries      = allOtherIncome.filter(e => nameIncludes(e, "rental income", "rent income"));
        const fxGainEntries      = allOtherIncome.filter(e => nameIncludes(e, "foreign exchange gain", "fx gain", "exchange gain"));
        const otherMiscEntries   = allOtherIncome.filter(e =>
          !interestEntries.includes(e) && !investmentEntries.includes(e) &&
          !rentalEntries.includes(e) && !fxGainEntries.includes(e)
        );

        const grandTotal  = allOtherIncome.length ? allOtherIncome.reduce((s, e) => s + creditNet(e), 0) : null;
        const grandPrior  = sumPrior(allOtherIncome);

        const buildIncomeRows = (arr: any[], fallbackId: string, fallbackLabel: string) => {
          if (!arr.length) return [];
          if (arr.length === 1) return [{
            id: `n25_5_dyn_${arr[0]._id}`,
            label: arr[0].accountName,
            currentAmount: creditNet(arr[0]),
            previousAmount: tbPrior(arr[0]),
          }];
          return [
            ...arr.map((e, i) => ({
              id: `n25_5_dyn_${e._id ?? i}`,
              label: e.accountName,
              currentAmount: creditNet(e),
              previousAmount: tbPrior(e),
            })),
            {
              id: `${fallbackId}_sub`,
              label: `Total ${fallbackLabel.toLowerCase()}`,
              currentAmount: sumC(arr),
              previousAmount: sumPrior(arr),
              isBold: false,
            },
          ];
        };

        return {
          ...section,
          rows: [
            ...buildIncomeRows(interestEntries,   "n25_5_int",    "Interest income"),
            ...buildIncomeRows(investmentEntries, "n25_5_inv",    "Investment income"),
            ...buildIncomeRows(rentalEntries,     "n25_5_rent",   "Rental income"),
            ...buildIncomeRows(fxGainEntries,     "n25_5_fx",     "Foreign exchange gains"),
            ...buildIncomeRows(otherMiscEntries,  "n25_5_other",  "Other income"),
            {
              id: "n25_5_total",
              label: "Total other income",
              currentAmount: grandTotal,
              previousAmount: grandPrior,
              isBold: true,
            },
          ],
        };
      }

      return section;
    });
  };

  // ──────────────────────────────────────────────────────────────────────────
  // NOTE 6-8 builder
  // ──────────────────────────────────────────────────────────────────────────
  const buildNote68SectionsFromTrialBalance = (entries: any[], sections = note68Sections): Note68Section[] => {
    if (!entries.length) return sections;

    const sumNet   = (arr: any[]) => arr.reduce((s, e) => s + tbNet(e), 0);
    const sumPrior = (arr: any[]): number | null => {
      if (!arr.length) return null;
      let tot: number | null = null;
      arr.forEach(e => { const p = tbPrior(e); if (p !== null) tot = (tot ?? 0) + p; });
      return tot;
    };
    const creditNet = (e: any) => {
      const d = (e.unadjustedDebit ?? 0) + (e.adjustmentDebit ?? 0);
      const c = (e.unadjustedCredit ?? 0) + (e.adjustmentCredit ?? 0);
      return c - d; // positive = credit-heavy (revenue/liability)
    };

    return sections.map(section => {
      // ── Note 6: Profit before tax — list ALL expense items charged ───────────
      if (section.title.startsWith("6")) {
        // Collect every expense-type entry from the TB
        const expenseEntries = entries.filter(e =>
          e.accountType === "operating_expense" ||
          e.accountType === "administrative_expense" ||
          (e.lineItem && (
            String(e.lineItem).toLowerCase().includes("operating expense") ||
            String(e.lineItem).toLowerCase().includes("administrative") ||
            String(e.lineItem).toLowerCase().includes("direct cost") ||
            String(e.lineItem).toLowerCase().includes("financial cost")
          )) ||
          (!e.accountType && !e.lineItem && nameIncludes(e,
            "expense", "cost", "fee", "salary", "wage", "rent", "depreciation",
            "amortisation", "amortization", "audit", "insurance", "utilities", "travel"
          ))
        );

        // Build dynamic rows — one per TB expense account
        const dynamicRows = expenseEntries.map((e, idx) => ({
          id: `n68_1_dyn_${e._id ?? idx}`,
          label: e.accountName,
          currentAmount: tbNet(e),
          previousAmount: tbPrior(e),
        }));

        // Preserve any existing text rows (descriptions) from the section template
        const textRows = section.rows.filter(r => r.rowType === "text");

        const totalCurrent = expenseEntries.length ? sumNet(expenseEntries) : null;
        const totalPrior   = sumPrior(expenseEntries);

        return {
          ...section,
          rows: [
            ...textRows,
            ...dynamicRows,
            ...(dynamicRows.length > 0
              ? [{ id: "n68_1_total", label: "Total items charged", currentAmount: totalCurrent, previousAmount: totalPrior, isBold: true }]
              : []),
          ],
        };
      }

      // ── Note 7: Tax — uses configurable rate, all revenue/expense types ──────
      if (section.title.startsWith("7")) {
        // Classify using lineItem first (most reliable), then accountType, then name hints
        const revenueEntries = entries.filter(e => {
          const li = String(e.lineItem || "").toLowerCase();
          if (li.includes("revenue")) return true;
          if (e.accountType === "revenue") return true;
          if (!e.accountType && !e.lineItem && nameIncludes(e, "revenue", "sales", "income", "grant")) return true;
          return false;
        });
        const expenseEntries = entries.filter(e => {
          const li = String(e.lineItem || "").toLowerCase();
          if (li.includes("operating expense") || li.includes("administrative") ||
              li.includes("direct cost") || li.includes("financial cost")) return true;
          if (e.accountType === "operating_expense" || e.accountType === "administrative_expense") return true;
          if (!e.accountType && !e.lineItem && nameIncludes(e,
            "expense", "cost", "fee", "salary", "wage", "rent", "depreciation",
            "amortisation", "amortization"
          )) return true;
          return false;
        });

        const totalRevenue    = revenueEntries.reduce((s, e) => s + creditNet(e), 0);
        const totalExpenses   = expenseEntries.reduce((s, e) => s + tbNet(e), 0);
        const profitBeforeTax = totalRevenue - totalExpenses;
        const taxCalc         = Math.round(profitBeforeTax * corporateTaxRate);
        const taxRatePct      = Math.round(corporateTaxRate * 100);

        // Tax payable/liability from BS: look by accountType=liability or name
        const taxPayableEntries = entries.filter(e =>
          nameIncludes(e, "tax payable", "corporate tax", "income tax payable", "income tax provision")
        );
        const taxBalance = taxPayableEntries.length
          ? taxPayableEntries.reduce((s, e) => s + Math.abs(tbNet(e)), 0)
          : Math.abs(taxCalc);
        const taxPrior = sumPrior(taxPayableEntries);

        // Opening balance from TB prior year
        const openingBalance = taxPayableEntries.length ? sumPrior(taxPayableEntries) : null;

        return {
          ...section,
          rows: section.rows.map(row => {
            if (row.rowType === "text") return row;
            const lbl = row.label.toLowerCase();
            if (lbl.includes("current income tax"))
              return { ...row, currentAmount: taxBalance, previousAmount: taxPrior };
            if (lbl === "income tax expense")
              return { ...row, currentAmount: taxBalance, previousAmount: taxPrior };
            if (lbl.includes("profit before tax"))
              return { ...row, currentAmount: profitBeforeTax, previousAmount: row.previousAmount };
            if (lbl.includes("tax calculated") || lbl.includes(`tax calculated at the rate of ${taxRatePct}%`) || lbl.match(/tax calculated.*rate/))
              return { ...row, label: `Tax calculated at the rate of ${taxRatePct}%`, currentAmount: taxCalc, previousAmount: row.previousAmount };
            if (lbl.includes("tax expense") && row.isBold)
              return { ...row, currentAmount: taxBalance, previousAmount: taxPrior };
            if (lbl.includes("balance as at 1") || lbl.includes("balance as at 01") || lbl.includes("balance brought forward"))
              return { ...row, currentAmount: openingBalance ?? 0, previousAmount: row.previousAmount };
            if (lbl.includes("current tax provision") || lbl.includes("tax provision"))
              return { ...row, currentAmount: taxCalc, previousAmount: row.previousAmount };
            if (lbl.includes("balance as at 31") || lbl.includes("balance as at december") || lbl.includes("closing balance"))
              return { ...row, currentAmount: taxBalance, previousAmount: taxPrior };
            return row;
          }),
        };
      }

      // ── Note 8: Share capital — split shares count vs. share capital value ───
      if (section.title.startsWith("8")) {
        // Share count entries (ordinary shares issued/authorised)
        const shareCountEntries = entries.filter(e =>
          e.accountType === "equity" ||
          nameIncludes(e, "ordinary share", "issued share", "share capital", "called up", "paid up capital")
        );
        // Total share capital value (credit-heavy = amount received)
        const shareCapitalValue = shareCountEntries.length
          ? shareCountEntries.reduce((s, e) => s + Math.abs(creditNet(e)), 0)
          : null;
        // Share count (no. of shares) — use credit net as number of shares if column label indicates
        const shareCount = shareCapitalValue;
        const sharesPrior = sumPrior(shareCountEntries);

        return {
          ...section,
          rows: section.rows.map(row => {
            if (row.rowType === "text") return row;
            const lbl = row.label.toLowerCase();
            // "No. of shares" column gets count, "Share Capital" column gets value
            if (lbl.includes("issued for cash") || lbl.includes("at 31") || lbl.includes("at end") || lbl.includes("balance"))
              return { ...row, currentAmount: shareCount, previousAmount: sharesPrior };
            return { ...row, currentAmount: shareCount, previousAmount: sharesPrior };
          }),
        };
      }

      return section;
    });
  };

  const buildNote911SectionsFromTrialBalance = (entries: any[], sections = note911Sections): Note911Section[] => {
    if (!entries.length) return sections;

    const sumPrior = (arr: any[]): number | null => {
      if (!arr.length) return null;
      let tot: number | null = null;
      arr.forEach(e => { const p = tbPrior(e); if (p !== null) tot = (tot ?? 0) + p; });
      return tot;
    };
    const sumC = (arr: any[]) => arr.reduce((s, e) => s + tbNet(e), 0);

    // Reliable asset detection: lineItem first, then accountType, then name hints
    const isAsset = (e: any) => {
      const li = String(e.lineItem || "").toLowerCase();
      if (li.includes("current asset") || li.includes("fixed asset") || li.includes("asset")) return true;
      if (e.accountType === "asset") return true;
      if (!e.accountType && !e.lineItem && nameIncludes(e,
        "cash", "bank", "receivable", "investment", "loan to", "deposit", "prepaid",
        "equipment", "property", "plant", "vehicle", "asset", "nabo", "enwealth", "mmf"
      )) return true;
      return false;
    };

    return sections.map(section => {
      // ── Note 9: Investments — enumerate each investment account separately ──
      if (section.title.startsWith("9")) {
        const investEntries = entries.filter(e =>
          isAsset(e) && nameIncludes(e,
            "investment", "nabo", "mmf", "money market", "enwealth",
            "fund", "securities", "treasury", "t-bill", "bond"
          )
        );
        const incomeEntries = entries.filter(e =>
          nameIncludes(e, "investment income", "income from investment", "interest income", "dividend income")
        );

        const investTotal = investEntries.length ? sumC(investEntries) : null;
        const investPrior = sumPrior(investEntries);
        const incomeCurrent = incomeEntries.length
          ? incomeEntries.reduce((s, e) => {
              const d = (e.unadjustedDebit ?? 0) + (e.adjustmentDebit ?? 0);
              const c = (e.unadjustedCredit ?? 0) + (e.adjustmentCredit ?? 0);
              return s + (c - d);
            }, 0)
          : null;

        // Build dynamic rows — one per investment account
        const dynamicInvestRows = investEntries.map((e, idx) => ({
          id: `n911_1_dyn_${e._id ?? idx}`,
          label: e.accountName,
          currentAmount: tbNet(e),
          previousAmount: tbPrior(e),
        }));

        // Preserve text rows from template
        const textRows = section.rows.filter(r => r.rowType === "text");

        return {
          ...section,
          rows: [
            // Opening balance = prior year total
            { id: "n911_1_open", label: "Balance brought forward", currentAmount: investPrior ?? 0, previousAmount: null },
            // Individual investment accounts
            ...dynamicInvestRows,
            // Income from investments
            ...(incomeEntries.length ? [{
              id: "n911_1_income", label: "Income from investments",
              currentAmount: incomeCurrent, previousAmount: null,
            }] : []),
            // Closing total
            { id: "n911_1_close", label: "At end of the period", currentAmount: investTotal, previousAmount: investPrior, isBold: true },
            // Preserve descriptive text rows
            ...textRows,
          ],
        };
      }

      // ── Note 10: Trade & other receivables — enumerate every receivable ─────
      if (section.title.startsWith("10")) {
        const allRecEntries = entries.filter(e => isAsset(e) && nameIncludes(e,
          "receivable", "loan to", "loan receivable", "loans receivable",
          "intercompany", "other receivable", "prepaid", "deposit receivable"
        ));

        // Categorise
        const tradeRec   = allRecEntries.filter(e => nameIncludes(e, "trade receivable", "accounts receivable external", "accounts receivable"));
        const relatedRec = allRecEntries.filter(e => nameIncludes(e, "intercompany", "related party", "receivable intercompany"));
        const loanRec    = allRecEntries.filter(e => nameIncludes(e, "loan to", "loan receivable", "loans receivable"));
        const otherRec   = allRecEntries.filter(e =>
          !nameIncludes(e, "trade receivable", "accounts receivable", "intercompany", "related party", "loan to", "loan receivable")
        );

        const totalCurrent = allRecEntries.length ? sumC(allRecEntries) : null;
        const totalPrior   = sumPrior(allRecEntries);

        // Build dynamic rows for each category if it has TB entries, else keep template row
        const buildRecRows = (arr: any[], fallbackId: string, fallbackLabel: string) => {
          if (!arr.length) return [{ id: fallbackId, label: fallbackLabel, currentAmount: null as number | null, previousAmount: null as number | null }];
          if (arr.length === 1) return [{ id: `n911_2_dyn_${arr[0]._id}`, label: arr[0].accountName, currentAmount: tbNet(arr[0]), previousAmount: tbPrior(arr[0]) }];
          return [
            ...arr.map((e, i) => ({ id: `n911_2_dyn_${e._id ?? i}`, label: e.accountName, currentAmount: tbNet(e), previousAmount: tbPrior(e) })),
            { id: `${fallbackId}_sub`, label: `Total ${fallbackLabel.toLowerCase()}`, currentAmount: sumC(arr), previousAmount: sumPrior(arr), isBold: false },
          ];
        };

        const textRows = section.rows.filter(r => r.rowType === "text");

        return {
          ...section,
          rows: [
            ...buildRecRows(tradeRec, "n911_2_trade", "Trade receivables"),
            ...buildRecRows(loanRec, "n911_2_loan", "Loan to related parties"),
            ...buildRecRows(relatedRec, "n911_2_related", "Other receivables from related parties"),
            ...buildRecRows(otherRec, "n911_2_other", "Other receivables"),
            { id: "n911_2_total", label: "Total trade and other receivables", currentAmount: totalCurrent, previousAmount: totalPrior, isBold: true },
            ...textRows,
          ],
        };
      }

      // ── Note 11: Cash & cash equivalents — list every bank/cash account ─────
      if (section.title.startsWith("11")) {
        const cashEntries = entries.filter(e =>
          isAsset(e) && nameIncludes(e, "cash", "bank", "petty cash", "mpesa", "mobile money", "float")
        );

        const cashTotal = cashEntries.length ? sumC(cashEntries) : null;
        const cashPrior = sumPrior(cashEntries);

        // Build one row per bank/cash account
        const dynamicCashRows = cashEntries.map((e, idx) => ({
          id: `n911_3_dyn_${e._id ?? idx}`,
          label: e.accountName,
          currentAmount: tbNet(e),
          previousAmount: tbPrior(e),
        }));

        const textRows = section.rows.filter(r => r.rowType === "text");

        return {
          ...section,
          rows: [
            ...dynamicCashRows,
            { id: "n911_3_total", label: "Total cash and cash equivalents", currentAmount: cashTotal, previousAmount: cashPrior, isBold: true },
            ...textRows,
            // Restate total for cash flow note
            { id: "n911_3_cf", label: "Cash and cash equivalents per cash flow statement", currentAmount: cashTotal, previousAmount: cashPrior, isBold: true },
          ],
        };
      }

      return section;
    });
  };

  // ──────────────────────────────────────────────────────────────────────────
  // NOTE 12-13 builder — robust version
  // ──────────────────────────────────────────────────────────────────────────
  const buildNote1213SectionsFromTrialBalance = (entries: any[], sections = note1213Sections): Note1213Section[] => {
    if (!entries.length) return sections;

    // Reliable liability detection: lineItem first, then accountType, then name hints
    const isLiability = (e: any) => {
      const li = String(e.lineItem || "").toLowerCase();
      if (li.includes("current liabilit") || li.includes("fixed liabilit") || li.includes("liabilit")) return true;
      if (e.accountType === "liability") return true;
      if (!e.accountType && !e.lineItem && nameIncludes(e,
        "payable", "accrued", "accrual", "overdraft", "liability", "provision",
        "deferred", "tax payable", "vat payable", "withholding"
      )) return true;
      return false;
    };
    const isAsset = (e: any) => {
      const li = String(e.lineItem || "").toLowerCase();
      if (li.includes("current asset") || li.includes("fixed asset") || li.includes("asset")) return true;
      if (e.accountType === "asset") return true;
      if (!e.accountType && !e.lineItem && nameIncludes(e,
        "receivable", "cash", "bank", "investment", "loan to", "prepaid", "deposit"
      )) return true;
      return false;
    };

    // Liabilities are credit-heavy, so negate tbNet to show positive amounts
    const sumC = (arr: any[]) => arr.length ? arr.reduce((s, e) => s + (tbNet(e) * -1), 0) : null;
    const sumP = (arr: any[]): number | null => {
      if (!arr.length) return null;
      let tot: number | null = null;
      arr.forEach(e => { const p = tbPrior(e); if (p !== null) tot = (tot ?? 0) + p; });
      return tot;
    };

    return sections.map(section => {
      // ── Note 12: Trade & other payables — enumerate every payable account ──
      if (section.title.startsWith("12")) {
        const tradePayEntries   = entries.filter(e => isLiability(e) && nameIncludes(e,
          "accounts payable external", "trade payable", "trade and other payable", "creditors"
        ));
        const accrualEntries    = entries.filter(e => isLiability(e) && nameIncludes(e,
          "accrual", "accrued expense", "accrued liability", "accrued charges"
        ));
        const relatedPayEntries = entries.filter(e => isLiability(e) && nameIncludes(e,
          "intercompany", "related party", "payable intercompany", "account payable intercompany"
        ));
        const deferredEntries   = entries.filter(e => isLiability(e) && nameIncludes(e,
          "deferred revenue", "deferred income", "grant income deferred", "unearned"
        ));
        const vatEntries        = entries.filter(e => isLiability(e) && nameIncludes(e,
          "vat", "value added tax", "withholding tax payable", "tax payable", "paye"
        ));
        // "Other" = any liability not captured above
        const otherPayEntries   = entries.filter(e => isLiability(e) &&
          !tradePayEntries.includes(e) && !accrualEntries.includes(e) &&
          !relatedPayEntries.includes(e) && !deferredEntries.includes(e) && !vatEntries.includes(e)
        );
        const allPayEntries     = entries.filter(e => isLiability(e));

        const totalCurrent = allPayEntries.length
          ? allPayEntries.reduce((s, e) => s + (tbNet(e) * -1), 0) : null;
        const totalPrior   = sumP(allPayEntries);

        // Build dynamic rows for each payable category
        const buildPayRows = (arr: any[], fallbackId: string, fallbackLabel: string) => {
          if (!arr.length) return [];
          if (arr.length === 1) return [{ id: `n1213_1_dyn_${arr[0]._id}`, label: arr[0].accountName, currentAmount: tbNet(arr[0]) * -1, previousAmount: tbPrior(arr[0]) }];
          return [
            ...arr.map((e, i) => ({ id: `n1213_1_dyn_${e._id ?? i}`, label: e.accountName, currentAmount: tbNet(e) * -1, previousAmount: tbPrior(e) })),
            { id: `${fallbackId}_sub`, label: `Total ${fallbackLabel.toLowerCase()}`, currentAmount: sumC(arr), previousAmount: sumP(arr), isBold: false },
          ];
        };

        const textRows = section.rows.filter(r => r.rowType === "text");

        return {
          ...section,
          rows: [
            ...buildPayRows(tradePayEntries,   "n12_trade",   "Trade payables"),
            ...buildPayRows(accrualEntries,    "n12_accrual", "Accruals"),
            ...buildPayRows(relatedPayEntries, "n12_related", "Related party payables"),
            ...buildPayRows(deferredEntries,   "n12_deferred","Deferred income"),
            ...buildPayRows(vatEntries,        "n12_vat",     "Tax payables"),
            ...buildPayRows(otherPayEntries,   "n12_other",   "Other payables"),
            { id: "n1213_1_total", label: "Total trade and other payables", currentAmount: totalCurrent, previousAmount: totalPrior, isBold: true },
            ...textRows,
          ],
        };
      }

      // ── Note 13: Related party transactions — both receivables and payables ─
      if (section.title.startsWith("13")) {
        // Related-party receivables (asset side)
        const relatedRecEntries = entries.filter(e =>
          isAsset(e) && nameIncludes(e, "intercompany", "related party", "receivable intercompany", "loan to related")
        );
        const relatedRecCurrent = relatedRecEntries.length
          ? relatedRecEntries.reduce((s, e) => s + tbNet(e), 0) : null;
        const relatedRecPrior   = sumP(relatedRecEntries);

        // Related-party payables (liability side)
        const relatedPayEntries = entries.filter(e =>
          isLiability(e) && nameIncludes(e, "intercompany", "related party", "payable intercompany", "account payable intercompany")
        );
        const relatedPayCurrent = relatedPayEntries.length
          ? relatedPayEntries.reduce((s, e) => s + (tbNet(e) * -1), 0) : null;
        const relatedPayPrior   = sumP(relatedPayEntries);

        // Related-party revenue transactions
        const relatedRevEntries = entries.filter(e =>
          (e.accountType === "revenue" || String(e.lineItem || "").toLowerCase().includes("revenue")) &&
          nameIncludes(e, "intercompany", "related party", "related")
        );
        const relatedRevCurrent = relatedRevEntries.length
          ? relatedRevEntries.reduce((s, e) => {
              const d = (e.unadjustedDebit ?? 0) + (e.adjustmentDebit ?? 0);
              const c = (e.unadjustedCredit ?? 0) + (e.adjustmentCredit ?? 0);
              return s + (c - d);
            }, 0)
          : null;

        // Preserve existing text rows
        const textRows = section.rows.filter(r => r.rowType === "text");

        // Build dynamic rows for related party receivables per account
        const dynamicRecRows = relatedRecEntries.map((e, idx) => ({
          id: `n1213_2_rec_${e._id ?? idx}`,
          label: e.accountName,
          currentAmount: tbNet(e),
          previousAmount: tbPrior(e),
        }));
        // Build dynamic rows for related party payables per account
        const dynamicPayRows = relatedPayEntries.map((e, idx) => ({
          id: `n1213_2_pay_${e._id ?? idx}`,
          label: e.accountName,
          currentAmount: tbNet(e) * -1,
          previousAmount: tbPrior(e),
        }));

        return {
          ...section,
          rows: [
            ...textRows.slice(0, 2), // opening description text rows
            // Receivables sub-section
            { id: "n1213_2_rec_hdr", label: "a) Trade receivables from related parties (Note 10)", rowType: "text" as const, currentAmount: null, previousAmount: null, isBold: true },
            ...dynamicRecRows,
            ...(relatedRecEntries.length > 0 ? [{ id: "n1213_2_rec_total", label: "Total related party receivables", currentAmount: relatedRecCurrent, previousAmount: relatedRecPrior, isBold: true }] : [
              { id: "n1213_2_rec_none", label: "Trade receivables from related parties", currentAmount: null, previousAmount: null }
            ]),
            // Payables sub-section
            { id: "n1213_2_pay_hdr", label: "b) Trade payables to related parties (Note 12)", rowType: "text" as const, currentAmount: null, previousAmount: null, isBold: true },
            ...dynamicPayRows,
            ...(relatedPayEntries.length > 0 ? [{ id: "n1213_2_pay_total", label: "Total related party payables", currentAmount: relatedPayCurrent, previousAmount: relatedPayPrior, isBold: true }] : [
              { id: "n1213_2_pay_none", label: "Trade payables to related parties", currentAmount: null, previousAmount: null }
            ]),
            // Revenue transactions (if any)
            ...(relatedRevEntries.length > 0 ? [
              { id: "n1213_2_rev_hdr", label: "c) Revenue transactions with related parties", rowType: "text" as const, currentAmount: null, previousAmount: null, isBold: true },
              ...relatedRevEntries.map((e, idx) => ({
                id: `n1213_2_rev_${e._id ?? idx}`,
                label: e.accountName,
                currentAmount: (() => { const d=(e.unadjustedDebit??0)+(e.adjustmentDebit??0); const c=(e.unadjustedCredit??0)+(e.adjustmentCredit??0); return c-d; })(),
                previousAmount: tbPrior(e),
              })),
              { id: "n1213_2_rev_total", label: "Total related party revenue", currentAmount: relatedRevCurrent, previousAmount: null, isBold: true },
            ] : []),
          ],
        };
      }

      return section;
    });
  };

  // ──────────────────────────────────────────────────────────────────────────
  // OPERATING EXPENSES builder
  // ──────────────────────────────────────────────────────────────────────────
  const buildOperatingExpensesSectionsFromTrialBalance = (entries: any[], _sections = operatingExpensesSections): OperatingExpenseSection[] => {
    if (!entries.length) return _sections;

    // Net amount for an entry using the working-trial-balance field names
    const entryNet = (e: any): number => {
      const debit  = (e.unadjustedDebit  ?? e.debitAmount  ?? 0) + (e.adjustmentDebit  ?? 0);
      const credit = (e.unadjustedCredit ?? e.creditAmount ?? 0) + (e.adjustmentCredit ?? 0);
      return debit - credit;        // expenses are debit-heavy → positive
    };

    const entryPrior = (e: any): number | null => {
      const v = e.priorYearBalance;
      return (v !== undefined && v !== null && v !== 0) ? Number(v) : null;
    };

    const sumNet   = (arr: any[]) => arr.reduce((s, e) => s + entryNet(e), 0);
    const sumPrior = (arr: any[]): number | null => {
      if (!arr.length) return null;
      let tot: number | null = null;
      arr.forEach(e => { const p = entryPrior(e); if (p !== null) tot = (tot ?? 0) + p; });
      return tot;
    };

    // Classify each entry using lineItem first, then accountType, then name hints
    const classify = (e: any): "operating" | "administrative" | "financial" | "direct" | null => {
      const li = String(e.lineItem || "").toLowerCase().trim();
      if (li.includes("operating expense")) return "operating";
      if (li.includes("administrative"))    return "administrative";
      if (li.includes("financial cost"))    return "financial";
      if (li.includes("direct cost"))       return "direct";
      // accountType fallback (set via reclassify)
      const at = String(e.accountType || "").toLowerCase();
      if (at === "operating_expense")       return "operating";
      if (at === "administrative_expense")  return "administrative";
      if (at === "finance_expense")         return "financial";
      // name-based fallback so legacy data still shows up
      const n = String(e.accountName || "").toLowerCase();
      if (n.includes("expense") || n.includes("cost") || n.includes("fee") ||
          n.includes("salary")  || n.includes("wage") || n.includes("depreciation")) return "administrative";
      return null;
    };

    const opEntries    = entries.filter(e => classify(e) === "operating");
    const adminEntries = entries.filter(e => classify(e) === "administrative");
    const finEntries   = entries.filter(e => classify(e) === "financial");
    const directEntries = entries.filter(e => classify(e) === "direct");

    // Combine direct cost into operating section (Direct Cost = Cost of Sales / Operating)
    const sec1Entries = [...opEntries, ...directEntries];

    // Build a set of dynamic rows for a section: one row per account + bold total
    const buildRows = (sectionEntries: any[], totalLabel: string, totalId: string): OperatingExpenseLine[] => {
      const dataRows: OperatingExpenseLine[] = sectionEntries.map((e, idx) => ({
        id: `tb_${totalId}_${e._id ?? idx}`,
        label: e.accountName,
        currentAmount: entryNet(e),
        previousAmount: entryPrior(e),
      }));
      const total      = sectionEntries.length ? sumNet(sectionEntries) : null;
      const totalPrior = sumPrior(sectionEntries);
      return [
        ...dataRows,
        { id: totalId, label: totalLabel, currentAmount: total, previousAmount: totalPrior, isBold: true },
      ];
    };

    const allExpenseEntries = [...sec1Entries, ...adminEntries, ...finEntries];
    const grandTotal      = allExpenseEntries.length ? sumNet(allExpenseEntries) : null;
    const grandTotalPrior = sumPrior(allExpenseEntries);

    const adminTotal      = adminEntries.length ? sumNet(adminEntries) : null;
    const adminTotalPrior = sumPrior(adminEntries);

    return [
      {
        id: "operating_expenses_default_1",
        title: "1 OPERATING EXPENSES",
        rows: buildRows(sec1Entries, "Total operating expenses", "opex_1_total"),
      },
      {
        id: "operating_expenses_default_2",
        title: "2 ADMINISTRATIVE EXPENSES",
        rows: [
          ...adminEntries.map((e, idx) => ({
            id: `tb_opex_2_${e._id ?? idx}`,
            label: e.accountName,
            currentAmount: entryNet(e),
            previousAmount: entryPrior(e),
          })),
          { id: "opex_2_total",       label: "Total administrative expenses", currentAmount: adminTotal,      previousAmount: adminTotalPrior, isBold: true },
          { id: "opex_2_grand_total", label: "TOTAL",                         currentAmount: grandTotal,      previousAmount: grandTotalPrior, isBold: true },
        ],
      },
      {
        id: "operating_expenses_default_3",
        title: "3 FINANCIAL COSTS",
        rows: buildRows(finEntries, "Total financial costs", "opex_3_total"),
      },
    ];
  };


  useEffect(() => {
    const entries = workingTrialBalanceData?.entries ?? [];
    if (!entries.length) return;

    if (!hasManualJournalEdits) {
      setJournalSections(buildJournalSectionsFromTrialBalance(entries));
    }
    if (!hasManualOpeningBalTestEdits) {
      setOpeningBalTestSections(buildOpeningBalTestSectionsFromTrialBalance(entries));
    }
    if (!hasManualNote25Edits) {
      setNote25Sections(buildNote25SectionsFromTrialBalance(entries));
    }
    if (!hasManualNote68Edits) {
      setNote68Sections(buildNote68SectionsFromTrialBalance(entries));
    }
    if (!hasManualNote911Edits) {
      setNote911Sections(buildNote911SectionsFromTrialBalance(entries));
    }
    if (!hasManualNote1213Edits) {
      setNote1213Sections(buildNote1213SectionsFromTrialBalance(entries));
    }
    if (!hasManualOperatingExpensesEdits) {
      setOperatingExpensesSections(buildOperatingExpensesSectionsFromTrialBalance(entries));
    }
  }, [
    workingTrialBalanceData,
    corporateTaxRate,
    hasManualJournalEdits,
    hasManualOpeningBalTestEdits,
    hasManualNote25Edits,
    hasManualNote68Edits,
    hasManualNote911Edits,
    hasManualNote1213Edits,
    hasManualOperatingExpensesEdits,
  ]);

  // Seed comparisonYearData with priorYearBalance from trial balance entries
  // so that the WTB "Obj" prior year column and all comparison columns
  // are pre-populated automatically from what was entered/imported in the Trial Balance step.
  useEffect(() => {
    const entries = workingTrialBalanceData?.entries ?? [];
    if (!entries.length) return;

    setComparisonYearData(prev => {
      const seeded: Record<string, number> = {};

      entries.forEach((entry: any) => {
        const py = entry.priorYearBalance;
        if (py === undefined || py === null || py === 0) return;
        const val = Number(py);
        if (isNaN(val)) return;
        const absVal = Math.abs(val);

        // ── 1. WTB "Obj" column ─────────────────────────────────────────
        const wtbKey = `wtb_obj_${entry._id}`;
        if (prev[wtbKey] === undefined) {
          seeded[wtbKey] = val;
        }

        // ── 2. Balance Sheet prior year section ─────────────────────────
        // Keys used: bs_prior_asset_${_id}, bs_prior_liability_${_id}, bs_prior_equity_${_id}
        const accountType = String(entry.accountType || "").toLowerCase();
        const lineItem    = String(entry.lineItem    || "").toLowerCase().trim();
        const accountName = String(entry.accountName || "").toLowerCase();

        const isAsset =
          accountType === "asset" ||
          lineItem.includes("asset") ||
          accountName.includes("asset") ||
          accountName.includes("cash") ||
          accountName.includes("receivable") ||
          accountName.includes("inventory") ||
          accountName.includes("prepaid") ||
          accountName.includes("equipment") ||
          accountName.includes("bank");

        const isLiability =
          accountType === "liability" ||
          lineItem.includes("liabilit") ||
          accountName.includes("liabilit") ||
          accountName.includes("payable") ||
          accountName.includes("accrued") ||
          accountName.includes("loan") ||
          accountName.includes("debt");

        const isEquity =
          accountType === "equity" ||
          lineItem.includes("equity") ||
          accountName.includes("equity") ||
          accountName.includes("capital") ||
          accountName.includes("retained");

        const isRevenue =
          accountType === "revenue" ||
          lineItem.includes("revenue") ||
          accountName.includes("revenue") ||
          accountName.includes("sales") ||
          accountName.includes("income");

        const isOperatingExpense =
          accountType === "operating_expense" ||
          lineItem.includes("operating expense");

        const isAdminExpense =
          accountType === "administrative_expense" ||
          lineItem.includes("administrative");

        const isFinancialCost =
          lineItem.includes("financial cost");

        const isDirectCost =
          lineItem.includes("direct cost");

        if (isAsset) {
          const bsKey = `bs_prior_asset_${entry._id}`;
          if (prev[bsKey] === undefined) seeded[bsKey] = absVal;
        } else if (isLiability) {
          const bsKey = `bs_prior_liability_${entry._id}`;
          if (prev[bsKey] === undefined) seeded[bsKey] = absVal;
        } else if (isEquity) {
          const bsKey = `bs_prior_equity_${entry._id}`;
          if (prev[bsKey] === undefined) seeded[bsKey] = absVal;
        }

        // ── 3. P&L comparison column ─────────────────────────────────────
        // Keys used: pl_${category}_${_id}
        // category strings match what renderEditableAccountRow receives:
        // 'revenue' | 'operating_expense' | 'administrative_expense' | 'finance_expense'
        let plKey: string | null = null;
        if (isRevenue)               plKey = `pl_revenue_${entry._id}`;
        else if (isOperatingExpense) plKey = `pl_operating_expense_${entry._id}`;
        else if (isAdminExpense)     plKey = `pl_administrative_expense_${entry._id}`;
        else if (isFinancialCost)    plKey = `pl_finance_expense_${entry._id}`;
        else if (isDirectCost)       plKey = `pl_finance_expense_${entry._id}`;

        if (plKey && prev[plKey] === undefined) {
          seeded[plKey] = absVal;
        }
      });

      // Only update state if there is anything new to add
      if (Object.keys(seeded).length === 0) return prev;
      return { ...seeded, ...prev }; // prev wins — never overwrite manual edits
    });
  }, [workingTrialBalanceData]);

  const TEMPLATE_WORKBOOK_URL_CANDIDATES = [
    "/templates/audit-report-template.xlsx",
    "/templates/XXXXXX%202025%20.xlsx",
    "/XXXXXX%202025%20.xlsx",
  ];

  const parseCellText = (value: any): string => {
    if (value === null || value === undefined) return "";
    if (typeof value === "string" || typeof value === "number") return String(value);
    if (typeof value === "object") {
      if (typeof value.text === "string") return value.text;
      if (Array.isArray(value.richText)) {
        return value.richText.map((part: any) => part?.text || "").join("");
      }
      if (value.result !== undefined && value.result !== null) return String(value.result);
      if (typeof value.formula === "string") return value.formula;
    }
    return String(value);
  };

  const normalizeKey = (value: string) => value.toLowerCase().replace(/[^a-z0-9]/g, "");

  const normalizeCode = (value: string) => {
    const trimmed = value.trim();
    if (!trimmed) return "";
    return trimmed.replace(/[^0-9a-z]/gi, "");
  };

  // ── shadeUnusedCells: greys out all rows/cols outside the filled area ──────
  // Matches the template technique: sets a column-level default style on all
  // unused columns (ExcelJS writes <col min=lastCol+1 max=16384 style=greyXfIdx>)
  // so the grey fills the full screen width — not just a fixed cell range.
  const shadeUnusedCells = (ws: any): void => {
    const GREY = "FFA5A5A5";
    const greyFill = { type: "pattern", pattern: "solid", fgColor: { argb: GREY } };

    // ── 1. Find last used row and column ─────────────────────────────────────
    let lastRow = 1;
    let lastCol = 2;
    ws.eachRow((row: any, rowNum: number) => {
      let hasContent = false;
      row.eachCell({ includeEmpty: false }, (cell: any, colNum: number) => {
        if (cell.value !== null && cell.value !== undefined && cell.value !== "") {
          hasContent = true;
          if (colNum > lastCol) lastCol = colNum;
        }
      });
      if (hasContent && rowNum > lastRow) lastRow = rowNum;
    });

    // ── 2. Set grey as the default style on every column beyond lastCol ───────
    // ExcelJS translates ws.getColumn(n).style into a <col> element with a
    // style index, which Excel applies to the entire column — same as template.
    for (let c = lastCol + 1; c <= 30; c++) {
      const col = ws.getColumn(c);
      col.style = { fill: greyFill, alignment: { wrapText: false } };
      col.width = 8.44;
    }

    // ── 3. Also grey used-range cells in those columns (rows 1..lastRow) ─────
    // Belt-and-suspenders: ensures cells already touched by ExcelJS get the fill
    for (let r = 1; r <= lastRow; r++) {
      for (let c = lastCol + 1; c <= 30; c++) {
        const cell = ws.getRow(r).getCell(c);
        if (!cell.value) cell.fill = greyFill;
      }
    }

    // ── 4. Grey out all rows below lastRow across ALL columns ─────────────────
    const SHADE_TO_ROW = Math.min(lastRow + 100, 300);
    for (let r = lastRow + 1; r <= SHADE_TO_ROW; r++) {
      const row = ws.getRow(r);
      row.height = 14;
      for (let c = 1; c <= 30; c++) {
        row.getCell(c).fill = greyFill;
      }
    }
  };
  // ── End shadeUnusedCells ─────────────────────────────────────────────────

  const downloadWorkbook = async (workbook: any, filename: string) => {
    const workbookBuffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([workbookBuffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  const loadTemplateWorkbook = async (Excel: any) => {
    for (const templateUrl of TEMPLATE_WORKBOOK_URL_CANDIDATES) {
      try {
        const response = await fetch(templateUrl, { cache: "no-store" });
        if (!response.ok) continue;
        const buffer = await response.arrayBuffer();
        const workbook = new Excel.Workbook();
        await workbook.xlsx.load(buffer);
        return workbook;
      } catch {
        continue;
      }
    }
    return null;
  };

  const setWorksheetCell = (workbook: any, sheetName: string, cell: string, value: string | number) => {
    const ws = workbook.getWorksheet(sheetName);
    if (!ws) return;
    ws.getCell(cell).value = value;
  };

  const setWorksheetTextCell = (workbook: any, sheetName: string, cell: string, value: string) => {
    const ws = workbook.getWorksheet(sheetName);
    if (!ws) return;
    const c = ws.getCell(cell);
    c.value = value;
    c.alignment = { ...(c.alignment || {}), wrapText: true, vertical: "top" };
  };

  const mapWorkingTrialBalanceToTemplate = (workbook: any) => {
    const ws = workbook.getWorksheet("TB Axum ");
    if (!ws || !workingTrialBalanceData?.entries?.length) return;

    const byCode = new Map<string, any>();
    const byName = new Map<string, any>();
    workingTrialBalanceData.entries.forEach((entry: any) => {
      const code = normalizeCode(String(entry.accountCode || ""));
      if (code) byCode.set(code, entry);
      const nameKey = normalizeKey(String(entry.accountName || ""));
      if (nameKey) byName.set(nameKey, entry);
    });

    const maxRows = Math.max(ws.rowCount || 0, 300);
    for (let row = 3; row <= maxRows; row += 1) {
      const codeText = parseCellText(ws.getCell(`A${row}`).value);
      const nameText = parseCellText(ws.getCell(`B${row}`).value);
      const codeKey = normalizeCode(codeText);
      const nameKey = normalizeKey(nameText);
      const matchedEntry = (codeKey && byCode.get(codeKey)) || (nameKey && byName.get(nameKey));
      if (!matchedEntry) continue;

      ws.getCell(`D${row}`).value = toNumber(matchedEntry.unadjustedDebit);
      ws.getCell(`E${row}`).value = toNumber(matchedEntry.unadjustedCredit);
      ws.getCell(`H${row}`).value = toNumber(matchedEntry.adjustmentDebit);
      ws.getCell(`I${row}`).value = toNumber(matchedEntry.adjustmentCredit);
    }
  };

  /**
   * Apply all sheet-level formatting from sheetFormattingMap to every matching
   * worksheet in the workbook.  The heavy lifting is done by the reusable
   * applyWorksheetFormatting() helper imported from lib/worksheetFormatting.
   */
  const applyWorkbookFormatting = (workbook: any): void => {
    Object.entries(sheetFormattingMap).forEach(([sheetName, spec]) => {
      const ws = workbook.getWorksheet(sheetName);
      if (!ws) return;
      applyWorksheetFormatting(ws, spec);
    });
  };

  const tryBuildTemplateWorkbook = async (Excel: any) => {
    const workbook = await loadTemplateWorkbook(Excel);
    if (!workbook) return null;

    const periodText = `For the period ended 31st December ${reportYear}`;
    const reportTitle = editableText.contentsReportTitle || "Annual report and financial statements";
    const clientUpper = (project.clientName || "").toUpperCase();
    const periodLine = editableText.contentsPeriod || periodText;

    setWorksheetCell(workbook, "Cover", "A13", clientUpper);
    setWorksheetCell(workbook, "Cover", "C17", periodText);
    setWorksheetCell(workbook, "Contents", "A1", editableText.contentsClientName || clientUpper);
    setWorksheetCell(workbook, "Contents", "A2", reportTitle);
    setWorksheetCell(workbook, "Contents", "A3", periodLine);
    setWorksheetCell(workbook, "Company Info", "A1", editableText.companyInfoClientName || clientUpper);
    setWorksheetCell(workbook, "Company Info", "A2", editableText.companyInfoReportTitle || reportTitle);
    setWorksheetCell(workbook, "Company Info", "A3", editableText.companyInfoPeriod || periodLine);
    setWorksheetCell(workbook, "Company Info", "A4", editableText.companyInfoHeading || "COMPANY INFORMATION");
    setWorksheetCell(workbook, "Company Info", "E7", editableText.companyInfoDirector1 || "JONE DOE");
    setWorksheetCell(workbook, "Company Info", "E8", editableText.companyInfoDirector2 || "JANE DOE");
    setWorksheetCell(workbook, "Company Info", "E9", editableText.companyInfoDirector3 || "JILLIAN DOE");
    setWorksheetCell(workbook, "Company Info", "E10", editableText.companyInfoDirector4 || "JOY DOE");
    const directorsReportSheet = workbook.getWorksheet("Directors Report");
    if (directorsReportSheet) {
      directorsReportSheet.getCell("A1").value =
        editableText.directorsReportClientName || clientUpper;
      directorsReportSheet.getCell("A2").value =
        editableText.directorsReportTitle || "DIRECTORS REPORT";
      directorsReportSheet.getCell("A3").value =
        editableText.directorsReportPeriod || periodLine;

      let drRowPointer = 6;
      directorsReportSections.forEach((section) => {
        if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
        directorsReportSheet.getCell(`A${drRowPointer}`).value = section.subtitle || "New Section";
        const cleanRows = section.rows.filter((row) => row.trim().length > 0);
        cleanRows.forEach((line, idx) => {
          const cell = directorsReportSheet.getCell(`A${drRowPointer + idx}`);
          cell.value = line;
          cell.alignment = { wrapText: true, vertical: "top" };
        });
        drRowPointer += Math.max(1, cleanRows.length) + 1;
      });
    }
    const directorsResponsibilitySheet =
      workbook.getWorksheet("Dir Responsibility") ||
      workbook.getWorksheet("Directors Responsibility") ||
      workbook.getWorksheet("Statement of Directors Responsibilities");
    if (directorsResponsibilitySheet) {
      directorsResponsibilitySheet.getCell("A1").value =
        editableText.directorsResponsibilityClientName || clientUpper;
      directorsResponsibilitySheet.getCell("A2").value =
        editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES";
      directorsResponsibilitySheet.getCell("A3").value =
        editableText.directorsResponsibilityPeriod || periodLine;

      let drsRowPointer = 6;
      directorsResponsibilitySections.forEach((section) => {
        if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
        directorsResponsibilitySheet.getCell(`A${drsRowPointer}`).value = section.subtitle || "New Section";
        const cleanRows = section.rows.filter((row) => row.trim().length > 0);
        cleanRows.forEach((line, idx) => {
          const cell = directorsResponsibilitySheet.getCell(`A${drsRowPointer + idx}`);
          cell.value = line;
          cell.alignment = { wrapText: true, vertical: "top" };
        });
        drsRowPointer += Math.max(1, cleanRows.length) + 1;
      });
    }
    const auditorsReport1Sheet =
      workbook.getWorksheet("Auditors Report 1") ||
      workbook.getWorksheet("Independent Auditors Report");
    if (auditorsReport1Sheet) {
      auditorsReport1Sheet.getCell("A1").value =
        editableText.auditorsReport1ClientName || clientUpper;
      auditorsReport1Sheet.getCell("A2").value =
        editableText.auditorsReport1Title || "AUDITORS REPORT 1";
      auditorsReport1Sheet.getCell("A3").value =
        editableText.auditorsReport1Period || periodLine;

      let ar1RowPointer = 6;
      auditorsReport1Sections.forEach((section) => {
        if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
        auditorsReport1Sheet.getCell(`A${ar1RowPointer}`).value = section.subtitle || "New Section";
        const cleanRows = section.rows.filter((row) => row.trim().length > 0);
        cleanRows.forEach((line, idx) => {
          const cell = auditorsReport1Sheet.getCell(`A${ar1RowPointer + idx}`);
          cell.value = line;
          cell.alignment = { wrapText: true, vertical: "top" };
        });
        ar1RowPointer += Math.max(1, cleanRows.length) + 1;
      });
    }
    const auditorsReport2Sheet =
      workbook.getWorksheet("Auditors Report 2") ||
      workbook.getWorksheet("Independent Auditors Report 2");
    if (auditorsReport2Sheet) {
      auditorsReport2Sheet.getCell("A1").value =
        editableText.auditorsReport2ClientName || clientUpper;
      auditorsReport2Sheet.getCell("A2").value =
        editableText.auditorsReport2Title || "AUDITORS REPORT 2";
      auditorsReport2Sheet.getCell("A3").value =
        editableText.auditorsReport2Period || periodLine;

      let ar2RowPointer = 6;
      auditorsReport2Sections.forEach((section) => {
        if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
        auditorsReport2Sheet.getCell(`A${ar2RowPointer}`).value = section.subtitle || "New Section";
        const cleanRows = section.rows.filter((row) => row.trim().length > 0);
        cleanRows.forEach((line, idx) => {
          const cell = auditorsReport2Sheet.getCell(`A${ar2RowPointer + idx}`);
          cell.value = line;
          cell.alignment = { wrapText: true, vertical: "top" };
        });
        ar2RowPointer += Math.max(1, cleanRows.length) + 1;
      });
    }
    const hasSectionExtras = Object.values(companyInfoSectionExtraRows).some((rows) =>
      rows.some((r) => r.trim().length > 0)
    );
    if (hasSectionExtras || companyInfoContexts.length > 0) {
      const companyInfoSheet = workbook.getWorksheet("Company Info");
      if (companyInfoSheet) {
        let rowPointer = 37;
        (Object.keys(companyInfoSectionTitles) as CompanyInfoSectionId[]).forEach((sectionId) => {
          const cleanRows = (companyInfoSectionExtraRows[sectionId] || []).filter((r) => r.trim().length > 0);
          if (cleanRows.length === 0) return;
          companyInfoSheet.getCell(`A${rowPointer}`).value = companyInfoSectionTitles[sectionId];
          cleanRows.forEach((line, idx) => {
            companyInfoSheet.getCell(`E${rowPointer + idx}`).value = line;
          });
          rowPointer += cleanRows.length + 1;
        });
        companyInfoContexts.forEach((ctx) => {
          if (!ctx.subtitle.trim() && ctx.rows.every((r) => !r.trim())) return;
          companyInfoSheet.getCell(`A${rowPointer}`).value = ctx.subtitle || "New Sub-title";
          const cleanedRows = ctx.rows.filter((r) => r.trim().length > 0);
          if (cleanedRows.length === 0) {
            companyInfoSheet.getCell(`E${rowPointer}`).value = "";
            rowPointer += 1;
            return;
          }
          cleanedRows.forEach((line, idx) => {
            companyInfoSheet.getCell(`E${rowPointer + idx}`).value = line;
          });
          rowPointer += Math.max(1, cleanedRows.length) + 1;
        });
      }
    }

    if (auditSummaryData) {
      const notesSummary = workbook.getWorksheet("Notes");
      if (notesSummary) {
        notesSummary.getCell("A3").value = `a) Risks identified: ${toNumber(auditSummaryData.summary?.totalRisksIdentified)}`;
        notesSummary.getCell("A4").value = `b) Risks confirmed: ${toNumber(auditSummaryData.summary?.totalRisksConfirmed)}`;
        notesSummary.getCell("A5").value = `c) Risks pending: ${toNumber(auditSummaryData.summary?.totalRisksPending)}`;
        ["A3", "A4", "A5"].forEach((cell) => {
          notesSummary.getCell(cell).alignment = { wrapText: true, vertical: "top" };
        });
      }

      // Add a dedicated Audit Summary sheet with full data and wrapText
      const summaryWs = workbook.addWorksheet("Audit Summary");
      summaryWs.columns = [
        { width: 40, style: { alignment: { wrapText: true, vertical: "top" } } },
        { width: 22, style: { alignment: { wrapText: true, vertical: "top" } } },
      ];
      summaryWs.mergeCells("A1:B1");
      summaryWs.getCell("A1").value = auditSummaryData.clientName?.toUpperCase() || "";
      summaryWs.getCell("A1").font = { bold: true, size: 14 };
      summaryWs.getCell("A1").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };
      summaryWs.getRow(1).height = 28;

      summaryWs.mergeCells("A2:B2");
      summaryWs.getCell("A2").value = `Audit Period: ${auditSummaryData.auditPeriod || ""}`;
      summaryWs.getCell("A2").font = { italic: true, size: 11 };
      summaryWs.getCell("A2").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };

      summaryWs.mergeCells("A3:B3");
      summaryWs.getCell("A3").value = `Project: ${auditSummaryData.projectName || ""}`;
      summaryWs.getCell("A3").font = { italic: true, size: 11 };
      summaryWs.getCell("A3").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };

      summaryWs.addRow([]);

      const headerRow = summaryWs.addRow(["Metric", "Value"]);
      headerRow.font = { bold: true };
      headerRow.eachCell((cell) => {
        cell.alignment = { wrapText: true, vertical: "top" };
      });

      const metricRows: Array<[string, string | number]> = [
        ["Total Risks Identified", toNumber(auditSummaryData.summary?.totalRisksIdentified)],
        ["Risks Confirmed", toNumber(auditSummaryData.summary?.totalRisksConfirmed)],
        ["Risks Pending", toNumber(auditSummaryData.summary?.totalRisksPending)],
        ["Total Documents", toNumber(auditSummaryData.summary?.totalDocuments)],
        ["Completed Brainstorming Sessions", toNumber(auditSummaryData.summary?.completedBrainstormingSessions)],
        ["Total Selected Risks", toNumber(auditSummaryData.summary?.totalSelectedRisks)],
        ["Project Status", auditSummaryData.projectStatus || ""],
      ];
      metricRows.forEach(([label, value]) => {
        const r = summaryWs.addRow([label, value]);
        r.eachCell((cell) => {
          cell.alignment = { wrapText: true, vertical: "top" };
        });
      });

      if (auditSummaryData.identifiedRisks?.length) {
        summaryWs.addRow([]);
        const risksHeaderRow = summaryWs.addRow(["Identified Risks", ""]);
        risksHeaderRow.font = { bold: true };
        risksHeaderRow.eachCell((cell) => {
          cell.alignment = { wrapText: true, vertical: "top" };
        });
        auditSummaryData.identifiedRisks.forEach((risk: any, idx: number) => {
          const r = summaryWs.addRow([`${idx + 1}. ${risk.riskName || risk.name || ""}`, risk.status || ""]);
          r.eachCell((cell) => {
            cell.alignment = { wrapText: true, vertical: "top" };
          });
        });
      }
      // Shade unused cells so only the filled area is visible
      shadeUnusedCells(summaryWs);
    }

    mapWorkingTrialBalanceToTemplate(workbook);
    applyWorkbookFormatting(workbook);
    return workbook;
  };

  const workingTrialBalanceAxumTotals = (workingTrialBalanceData?.entries ?? []).reduce(
    (totals, entry: any) => {
      const objValue = toWtbObj(entry);
      return {
        obj: totals.obj + objValue,
        debit: totals.debit + toNumber(entry.unadjustedDebit),
        credit: totals.credit + toNumber(entry.unadjustedCredit),
        clientTb: totals.clientTb + toNet(entry.unadjustedDebit, entry.unadjustedCredit),
        jvDr: totals.jvDr + toNumber(entry.adjustmentDebit),
        jvCr: totals.jvCr + toNumber(entry.adjustmentCredit),
        finalTb: totals.finalTb + toNet(entry.adjustedDebit, entry.adjustedCredit),
      };
    },
    { obj: 0, debit: 0, credit: 0, clientTb: 0, jvDr: 0, jvCr: 0, finalTb: 0 }
  );

  const handleSaveReport = async (reportType: string, reportData: any) => {
    if (!customReportName.trim()) {
      toast.error("Please enter a report name");
      return;
    }

    try {
      await saveReport({
        auditProjectId: project._id,
        reportType: reportType as any,
        reportData,
        reportName: customReportName,
        notes: reportNotes,
      });
      
      toast.success("Report saved successfully");
      setCustomReportName("");
      setReportNotes("");
    } catch (error) {
      toast.error("Failed to save report");
      console.error(error);
    }
  };

  const handleDownloadActiveTabExcel = async () => {
    try {
      const Excel = await ensureExcelJs();
      const workbook = new Excel.Workbook();
      workbook.creator = "Audit Platform";
      workbook.created = new Date();

      if (activeTab === "cover") {
        const ws = workbook.addWorksheet("Cover");
        ws.mergeCells("A1:F1");
        ws.mergeCells("A3:F3");
        ws.mergeCells("A5:F5");
        ws.getCell("A1").value = editableText.coverClientName || project.clientName.toUpperCase();
        ws.getCell("A3").value = editableText.coverTitle || "ANNUAL REPORT AND FINANCIAL STATEMENTS";
        ws.getCell("A5").value = editableText.coverPeriod || `FOR THE PERIOD ENDED 31ST DECEMBER ${reportYear}`;
        ws.getColumn(1).width = 22;
        ws.getColumn(2).width = 22;
        ws.getColumn(3).width = 22;
        ws.getColumn(4).width = 22;
        ws.getColumn(5).width = 22;
        ws.getColumn(6).width = 22;
        ws.getRow(1).font = { bold: true, size: 18 };
        ws.getRow(3).font = { bold: true, size: 14 };
        ws.getRow(5).font = { size: 12 };
        ws.getRow(1).alignment = { horizontal: "center", vertical: "middle" };
        ws.getRow(3).alignment = { horizontal: "center", vertical: "middle" };
        ws.getRow(5).alignment = { horizontal: "center", vertical: "middle" };
        ws.getRow(1).height = 32;
        ws.getRow(3).height = 28;
        ws.getRow(5).height = 24;
      } else if (activeTab === "company_info") {
        const ws = workbook.addWorksheet("Company Info");
        ws.columns = [{ width: 30 }, { width: 2 }, { width: 2 }, { width: 2 }, { width: 52, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([editableText.companyInfoClientName || project.clientName.toUpperCase()]);
        ws.addRow([editableText.companyInfoReportTitle || "Annual report and financial statements"]);
        ws.addRow([editableText.companyInfoPeriod || `For the period ended 31st December ${reportYear}`]);
        ws.addRow([editableText.companyInfoHeading || "COMPANY INFORMATION"]);
        ws.addRow([]);
        ws.addRow(["Board of directors", "", "", "", editableText.companyInfoDirector1 || "JONE DOE"]);
        ws.addRow(["", "", "", "", editableText.companyInfoDirector2 || "JANE DOE"]);
        ws.addRow(["", "", "", "", editableText.companyInfoDirector3 || "JILLIAN DOE"]);
        ws.addRow(["", "", "", "", editableText.companyInfoDirector4 || "JOY DOE"]);
        (companyInfoSectionExtraRows.board_of_directors || [])
          .filter((r) => r.trim().length > 0)
          .forEach((line) => ws.addRow(["", "", "", "", line]));
        ws.addRow([]);
        ws.addRow(["Registered office", "", "", "", editableText.companyInfoRegOffice1 || "Two Rivers International Finance and Innovation Centre,"]);
        ws.addRow(["", "", "", "", editableText.companyInfoRegOffice2 || "North Tower, Second Floor"]);
        ws.addRow(["", "", "", "", editableText.companyInfoRegOffice3 || "Special Economic Zone, Two Rivers, Limuru Road"]);
        ws.addRow(["", "", "", "", editableText.companyInfoRegOffice4 || "P.O.Box 0000- 00101"]);
        ws.addRow(["", "", "", "", editableText.companyInfoRegOffice5 || "Nairobi - Kenya"]);
        (companyInfoSectionExtraRows.registered_office || [])
          .filter((r) => r.trim().length > 0)
          .forEach((line) => ws.addRow(["", "", "", "", line]));
        ws.addRow([]);
        ws.addRow(["Auditor", "", "", "", editableText.companyInfoAuditor1 || "MGN Associates LLP"]);
        ws.addRow(["", "", "", "", editableText.companyInfoAuditor2 || "Certified Public Accountants"]);
        ws.addRow(["", "", "", "", editableText.companyInfoAuditor3 || "Gallant Mall, 5th Floor, Suite 4,"]);
        ws.addRow(["", "", "", "", editableText.companyInfoAuditor4 || "P.O. Box 857- 00606"]);
        ws.addRow(["", "", "", "", editableText.companyInfoAuditor5 || "Nairobi - Kenya"]);
        (companyInfoSectionExtraRows.auditor || [])
          .filter((r) => r.trim().length > 0)
          .forEach((line) => ws.addRow(["", "", "", "", line]));
        ws.addRow([]);
        ws.addRow(["Principal bankers", "", "", "", editableText.companyInfoBank1 || "KCB Bank"]);
        ws.addRow(["", "", "", "", editableText.companyInfoBank2 || "Nairobi"]);
        ws.addRow(["", "", "", "", editableText.companyInfoBank3 || "Kenya"]);
        ws.addRow([]);
        ws.addRow(["", "", "", "", editableText.companyInfoBank4 || "NCBA Bank"]);
        ws.addRow(["", "", "", "", editableText.companyInfoBank5 || "Nairobi"]);
        ws.addRow(["", "", "", "", editableText.companyInfoBank6 || "Kenya"]);
        (companyInfoSectionExtraRows.principal_bankers || [])
          .filter((r) => r.trim().length > 0)
          .forEach((line) => ws.addRow(["", "", "", "", line]));
        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { size: 12 };
        ws.getRow(4).font = { bold: true, size: 12 };
        ws.getColumn(1).font = { bold: true };
        if (companyInfoContexts.length > 0) {
          ws.addRow([]);
          companyInfoContexts.forEach((ctx) => {
            if (!ctx.subtitle.trim() && ctx.rows.every((r) => !r.trim())) return;
            const cleanRows = ctx.rows.filter((r) => r.trim().length > 0);
            ws.addRow([ctx.subtitle || "New Sub-title"]);
            if (cleanRows.length === 0) {
              ws.addRow(["", "", "", "", ""]);
            } else {
              cleanRows.forEach((line) => { const r = ws.addRow(["", "", "", "", line]); r.getCell(5).alignment = { wrapText: true, vertical: "top" }; });
            }
            ws.addRow([]);
          });
        }
      } else if (activeTab === "directors_report") {
        const ws = workbook.addWorksheet("Directors Report");
        ws.columns = [{ width: 32 }, { width: 6 }, { width: 70, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([editableText.directorsReportClientName || project.clientName.toUpperCase(), "", ""]);
        ws.addRow([editableText.directorsReportTitle || "DIRECTORS REPORT", "", ""]);
        ws.addRow([
          editableText.directorsReportPeriod || `For the year ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([]);

        directorsReportSections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        const reportDateText = new Date().toLocaleDateString();
        ws.addRow(["Signed on behalf of the Board", "", ""]);
        ws.addRow(["", "", ""]);
        ws.addRow([editableText.directorsReportSignatory || "Director", "", ""]);
        ws.addRow([`Date: ${editableText.directorsReportDate || reportDateText}`, "", ""]);

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { bold: true, size: 12 };
        ws.getRow(3).font = { size: 11 };
      } else if (activeTab === "directors_responsibility") {
        const ws = workbook.addWorksheet("Directors Responsibility");
        ws.columns = [{ width: 32 }, { width: 6 }, { width: 70, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([
          editableText.directorsResponsibilityClientName || project.clientName.toUpperCase(),
          "",
          "",
        ]);
        ws.addRow([
          editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES",
          "",
          "",
        ]);
        ws.addRow([
          editableText.directorsResponsibilityPeriod || `For the year ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([]);

        directorsResponsibilitySections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        const responsibilityDateText = new Date().toLocaleDateString();
        ws.addRow(["Approved by the Board of Directors", "", ""]);
        ws.addRow(["", "", ""]);
        ws.addRow([editableText.directorsResponsibilitySignatory || "Director", "", ""]);
        ws.addRow([
          `Date: ${editableText.directorsResponsibilityDate || responsibilityDateText}`,
          "",
          "",
        ]);

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { bold: true, size: 12 };
        ws.getRow(3).font = { size: 11 };
      } else if (activeTab === "auditors_report_1") {
        const ws = workbook.addWorksheet("Auditors Report 1");
        ws.columns = [{ width: 32 }, { width: 6 }, { width: 70, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([
          editableText.auditorsReport1ClientName || project.clientName.toUpperCase(),
          "",
          "",
        ]);
        ws.addRow([editableText.auditorsReport1Title || "AUDITORS REPORT 1", "", ""]);
        ws.addRow([
          editableText.auditorsReport1Period || `For the year ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([]);

        auditorsReport1Sections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        const auditorsReport1DateText = new Date().toLocaleDateString();
        ws.addRow(["Signed by Independent Auditor", "", ""]);
        ws.addRow(["", "", ""]);
        ws.addRow([editableText.auditorsReport1Signatory || "Independent Auditor", "", ""]);
        ws.addRow([`Date: ${editableText.auditorsReport1Date || auditorsReport1DateText}`, "", ""]);

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { bold: true, size: 12 };
        ws.getRow(3).font = { size: 11 };
      } else if (activeTab === "auditors_report_2") {
        const ws = workbook.addWorksheet("Auditors Report 2");
        ws.columns = [{ width: 32 }, { width: 6 }, { width: 70, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([
          editableText.auditorsReport2ClientName || project.clientName.toUpperCase(),
          "",
          "",
        ]);
        ws.addRow([editableText.auditorsReport2Title || "AUDITORS REPORT 2", "", ""]);
        ws.addRow([
          editableText.auditorsReport2Period || `For the year ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([]);

        auditorsReport2Sections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        const auditorsReport2DateText = new Date().toLocaleDateString();
        ws.addRow(["Signed by Independent Auditor", "", ""]);
        ws.addRow(["", "", ""]);
        ws.addRow([editableText.auditorsReport2Signatory || "Independent Auditor", "", ""]);
        ws.addRow([`Date: ${editableText.auditorsReport2Date || auditorsReport2DateText}`, "", ""]);

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { bold: true, size: 12 };
        ws.getRow(3).font = { size: 11 };
      } else if (activeTab === "contents") {
        const ws = workbook.addWorksheet("Contents");
        ws.columns = [{ width: 48 }, { width: 12 }];
        ws.addRow([editableText.contentsClientName || project.clientName.toUpperCase(), ""]);
        ws.addRow([editableText.contentsReportTitle || "Annual report and financial statements", ""]);
        ws.addRow([editableText.contentsPeriod || `For the period ended 31st December ${reportYear}`, ""]);
        ws.addRow(["", ""]);
        ws.addRow([editableText.contentsHeading || "Contents", ""]);
        ws.addRow([editableText.contentsItem1 || "Company Information", editableText.contentsPage1 || "1"]);
        ws.addRow([editableText.contentsItem2 || "Directors Report", editableText.contentsPage2 || "2"]);
        ws.addRow([editableText.contentsItem3 || "Statement of Directors Responsibilities", editableText.contentsPage3 || "3"]);
        ws.addRow([editableText.contentsItem4 || "Independent Auditors Report", editableText.contentsPage4 || "4"]);
        ws.addRow([editableText.contentsItem5 || "Profit and Loss", editableText.contentsPage5 || "5"]);
        ws.addRow([editableText.contentsItem6 || "Balance Sheet", editableText.contentsPage6 || "6"]);
        ws.addRow([editableText.contentsItem7 || "Statement of Changes in Equity", editableText.contentsPage7 || "7"]);
        ws.addRow([editableText.contentsItem8 || "Cashflow Statement", editableText.contentsPage8 || "8"]);
        ws.addRow([editableText.contentsItem9 || "Notes to the Financial Statements", editableText.contentsPage9 || "9"]);
        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { size: 12 };
        ws.getRow(5).font = { bold: true, size: 12 };
        for (let r = 6; r <= 14; r += 1) {
          ws.getCell(`B${r}`).alignment = { horizontal: "right" };
        }
      } else if (activeTab === "note_1") {
        const ws = workbook.addWorksheet("Note 1");
        ws.columns = [{ width: 38 }, { width: 6 }, { width: 78, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([editableText.note1ClientName || project.clientName.toUpperCase(), "", ""]);
        ws.addRow([editableText.note1ReportTitle || "Financial statements", "", ""]);
        ws.addRow([
          editableText.note1Period || `For the period ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([editableText.note1Heading || "NOTE 1: SIGNIFICANT ACCOUNTING POLICIES", "", ""]);
        ws.addRow([]);

        note1Sections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { italic: true, size: 12 };
        ws.getRow(3).font = { italic: true, size: 12 };
        ws.getRow(4).font = { bold: true, size: 13 };
      } else if (activeTab === "note_2") {
        const ws = workbook.addWorksheet("Note 2");
        ws.columns = [{ width: 38 }, { width: 6 }, { width: 78, style: { alignment: { wrapText: true, vertical: "top" } } }];
        ws.addRow([editableText.note2ClientName || project.clientName.toUpperCase(), "", ""]);
        ws.addRow([editableText.note2ReportTitle || "Financial statements", "", ""]);
        ws.addRow([
          editableText.note2Period || `For the period ended 31st December ${reportYear}`,
          "",
          "",
        ]);
        ws.addRow([editableText.note2Heading || "NOTE 2: PROPERTY, PLANT AND EQUIPMENT", "", ""]);
        ws.addRow([]);

        note2Sections.forEach((section) => {
          if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
          ws.addRow([section.subtitle || "New Section", "", ""]);
          const cleanRows = section.rows.filter((row) => row.trim().length > 0);
          if (cleanRows.length === 0) {
            ws.addRow(["", "", ""]);
          } else {
            cleanRows.forEach((line) => { const r = ws.addRow(["", "", line]); r.getCell(3).alignment = { wrapText: true, vertical: "top" }; });
          }
          ws.addRow([]);
        });

        ws.getRow(1).font = { bold: true, size: 14 };
        ws.getRow(2).font = { italic: true, size: 12 };
        ws.getRow(3).font = { italic: true, size: 12 };
        ws.getRow(4).font = { bold: true, size: 13 };
      } else if (activeTab === "note_2_5") {
        const ws = workbook.addWorksheet("Note 2 - 5");
        ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
        ws.addRow([editableText.note25ClientName || project.clientName.toUpperCase(), "", "", ""]);
        ws.addRow([editableText.note25ReportTitle || "Annual report and financial statements", "", "", ""]);
        ws.addRow([editableText.note25Period || `For the period ended 31st December ${reportYear}`, "", "", ""]);
        ws.addRow([editableText.note25Heading || "NOTES (CONTINUED)", "", "", ""]);
        ws.addRow([]);

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.mergeCells("A4:D4");
        ws.getCell("A1").font = { italic: true, size: 16 };
        ws.getCell("A2").font = { italic: true, size: 14 };
        ws.getCell("A3").font = { italic: true, size: 14 };
        ws.getCell("A4").font = { bold: true, size: 16 };

        const yearCurrent = reportYear || String(new Date().getFullYear());
        const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
        const numFmt = '#,##0;(#,##0);"-"';
        let rowPointer = 6;

        note25Sections.forEach((section) => {
          ws.getCell(`A${rowPointer}`).value = section.title;
          ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
          ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
          rowPointer += 1;

          if (section.showYearColumns) {
            ws.getCell(`C${rowPointer}`).value = yearCurrent;
            ws.getCell(`D${rowPointer}`).value = yearPrior;
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          if (section.showYearColumns && section.showShsRow) {
            ws.getCell(`C${rowPointer}`).value = "Shs";
            ws.getCell(`D${rowPointer}`).value = "Shs";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          section.rows.forEach((line) => {
            const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
            if (line.rowType === "text") {
              ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
              ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
              if (line.isBold || line.isItalic) {
                ws.getCell(`B${rowPointer}`).font = { bold: !!line.isBold, italic: !!line.isItalic, size: 12 };
              }
              rowPointer += 1;
              return;
            }

            ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
            ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
            ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
            if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
            if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
            if (line.isBold) {
              ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
            }
            rowPointer += 1;
          });

          rowPointer += 1;
        });
      } else if (activeTab === "note_6_8") {
        const ws = workbook.addWorksheet("Note 6 - 8");
        ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
        ws.addRow([editableText.note68ClientName || project.clientName.toUpperCase(), "", "", ""]);
        ws.addRow([editableText.note68ReportTitle || "Annual report and financial statements", "", "", ""]);
        ws.addRow([editableText.note68Period || `For the period ended 31st December ${reportYear}`, "", "", ""]);
        ws.addRow([editableText.note68Heading || "NOTES (CONTINUED)", "", "", ""]);
        ws.addRow([]);

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.mergeCells("A4:D4");
        ws.getCell("A1").font = { italic: true, size: 16 };
        ws.getCell("A2").font = { italic: true, size: 14 };
        ws.getCell("A3").font = { italic: true, size: 14 };
        ws.getCell("A4").font = { bold: true, size: 16 };

        const yearCurrent = reportYear || String(new Date().getFullYear());
        const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
        const numFmt = '#,##0;(#,##0);"-"';
        let rowPointer = 6;

        note68Sections.forEach((section) => {
          ws.getCell(`A${rowPointer}`).value = section.title;
          ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
          ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
          rowPointer += 1;

          if (section.showYearColumns) {
            ws.getCell(`C${rowPointer}`).value = yearCurrent;
            ws.getCell(`D${rowPointer}`).value = yearPrior;
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          } else if (section.currentColumnLabel || section.previousColumnLabel) {
            ws.getCell(`C${rowPointer}`).value = section.currentColumnLabel || "";
            ws.getCell(`D${rowPointer}`).value = section.previousColumnLabel || "";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center", wrapText: true };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center", wrapText: true };
            rowPointer += 1;
          }

          if (section.showShsRow) {
            ws.getCell(`C${rowPointer}`).value =
              section.currentColumnLabel && section.currentColumnLabel.toLowerCase().includes("shares")
                ? ""
                : "Shs";
            ws.getCell(`D${rowPointer}`).value = "Shs";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          section.rows.forEach((line) => {
            const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
            if (line.rowType === "text") {
              ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
              ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
              if (line.isBold) ws.getCell(`B${rowPointer}`).font = { bold: true, size: 12 };
              rowPointer += 1;
              return;
            }

            ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
            ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
            ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
            if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
            if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
            if (line.isBold) {
              ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
            }
            rowPointer += 1;
          });

          rowPointer += 1;
        });
      } else if (activeTab === "note_9_11") {
        const ws = workbook.addWorksheet("Note 9 - 11");
        ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
        ws.addRow([editableText.note911ClientName || project.clientName.toUpperCase(), "", "", ""]);
        ws.addRow([editableText.note911ReportTitle || "Annual report and financial statements", "", "", ""]);
        ws.addRow([editableText.note911Period || `For the period ended 31st December ${reportYear}`, "", "", ""]);
        ws.addRow([]);

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.getCell("A1").font = { italic: true, size: 16 };
        ws.getCell("A2").font = { italic: true, size: 14 };
        ws.getCell("A3").font = { italic: true, size: 14 };

        const yearCurrent = reportYear || String(new Date().getFullYear());
        const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
        const numFmt = '#,##0;(#,##0);"-"';
        let rowPointer = 5;

        note911Sections.forEach((section) => {
          ws.getCell(`A${rowPointer}`).value = section.title;
          ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
          ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
          rowPointer += 1;

          if (section.showYearColumns) {
            ws.getCell(`C${rowPointer}`).value = yearCurrent;
            ws.getCell(`D${rowPointer}`).value = yearPrior;
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          if (section.showShsRow) {
            ws.getCell(`C${rowPointer}`).value = "Shs";
            ws.getCell(`D${rowPointer}`).value = "Shs";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          section.rows.forEach((line) => {
            const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
            if (line.rowType === "text") {
              ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
              ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
              if (line.isBold) ws.getCell(`B${rowPointer}`).font = { bold: true, size: 12 };
              rowPointer += 1;
              return;
            }

            ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
            ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
            ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
            if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
            if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
            if (line.isBold) {
              ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
            }
            rowPointer += 1;
          });

          rowPointer += 1;
        });
      } else if (activeTab === "note_12_13") {
        const ws = workbook.addWorksheet("Note 12 - 13");
        ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
        ws.addRow([editableText.note1213ClientName || project.clientName.toUpperCase(), "", "", ""]);
        ws.addRow([editableText.note1213ReportTitle || "Annual report and financial statements", "", "", ""]);
        ws.addRow([editableText.note1213Period || `For the period ended 31st December ${reportYear}`, "", "", ""]);
        ws.addRow([]);

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.getCell("A1").font = { italic: true, size: 16 };
        ws.getCell("A2").font = { italic: true, size: 14 };
        ws.getCell("A3").font = { italic: true, size: 14 };

        const yearCurrent = reportYear || String(new Date().getFullYear());
        const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
        const numFmt = '#,##0;(#,##0);"-"';
        let rowPointer = 5;

        note1213Sections.forEach((section) => {
          ws.getCell(`A${rowPointer}`).value = section.title;
          ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
          ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
          rowPointer += 1;

          if (section.showYearColumns) {
            ws.getCell(`C${rowPointer}`).value = yearCurrent;
            ws.getCell(`D${rowPointer}`).value = yearPrior;
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          if (section.showShsRow) {
            ws.getCell(`C${rowPointer}`).value = "Shs";
            ws.getCell(`D${rowPointer}`).value = "Shs";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          section.rows.forEach((line) => {
            const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
            if (line.rowType === "text") {
              ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
              ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
              if (line.isBold) ws.getCell(`B${rowPointer}`).font = { bold: true, size: 12 };
              rowPointer += 1;
              return;
            }

            ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
            ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
            ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
            if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
            if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
            if (line.isBold) {
              ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
            }
            rowPointer += 1;
          });

          rowPointer += 1;
        });
      } else if (activeTab === "operating_expenses") {
        const ws = workbook.addWorksheet("Operating Expenses");
        ws.columns = [{ width: 4 }, { width: 54 }, { width: 18 }, { width: 18 }];
        ws.addRow([editableText.operatingExpensesClientName || project.clientName.toUpperCase(), "", "", ""]);
        ws.addRow([editableText.operatingExpensesReportTitle || "Schedule of operating expenditure", "", "", ""]);
        ws.addRow([editableText.operatingExpensesPeriod || `For the period ended 31st December ${reportYear}`, "", "", ""]);
        ws.addRow([]);

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.getCell("A1").font = { italic: true, size: 16 };
        ws.getCell("A2").font = { italic: true, size: 14 };
        ws.getCell("A3").font = { italic: true, size: 14 };

        const yearCurrent = reportYear || String(new Date().getFullYear());
        const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
        const numFmt = '#,##0;(#,##0);"-"';
        let rowPointer = 5;

        operatingExpensesSections.forEach((section, sectionIndex) => {
          ws.getCell(`A${rowPointer}`).value = section.title;
          ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
          ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
          rowPointer += 1;

          if (sectionIndex === 0) {
            ws.getCell(`C${rowPointer}`).value = yearCurrent;
            ws.getCell(`D${rowPointer}`).value = yearPrior;
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
            ws.getCell(`C${rowPointer}`).value = "Shs";
            ws.getCell(`D${rowPointer}`).value = "Shs";
            ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
            rowPointer += 1;
          }

          section.rows.forEach((line) => {
            ws.getCell(`B${rowPointer}`).value = line.label;
            ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
            ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
            ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
            ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
            if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
            if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
            if (line.isBold) {
              ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
              ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
            }
            rowPointer += 1;
          });

          rowPointer += 2;
        });
      } else if (activeTab === "tax_comp") {
        addTaxCompDownloadSheet(workbook, "Tax Comp");
      } else if (activeTab === "journals") {
        addJournalsDownloadSheet(workbook, "Journals");
      } else if (activeTab === "opening_bal_test") {
        addOpeningBalTestDownloadSheet(workbook, "Opening Bal Test");
      } else if (activeTab === "working_trial_balance") {
        if (!workingTrialBalanceData) {
          toast.error("Working trial balance data is not loaded");
          return;
        }
        addTbAxumSheet(workbook, "TB Axum", buildTbAxumRows());
      } else if (activeTab === "profit_loss") {
        if (!profitLossData) {
          toast.error("Profit and loss data is not loaded");
          return;
        }
        addProfitLossDownloadSheet(workbook);
      } else if (activeTab === "revenue_expense_calculator") {
        const rows = [
          ...revenueCalculatorEntries.map((entry: any) => [
            "Revenue",
            String(entry.accountCode || entry.accountName || ""),
            toNumber(entry.unadjustedDebit),
            toNumber(entry.unadjustedCredit),
            toNumber(entry.adjustedCredit) - toNumber(entry.adjustedDebit),
          ]),
          ...expenseCalculatorEntries.map((entry: any) => [
            "Expenses",
            String(entry.accountCode || entry.accountName || ""),
            toNumber(entry.unadjustedDebit),
            toNumber(entry.unadjustedCredit),
            toNumber(entry.adjustedDebit) - toNumber(entry.adjustedCredit),
          ]),
        ];
        addSimpleReportSheet(
          workbook,
          "Revenue Expense Calc",
          ["Class", "Sub-class / Account", "Unadjusted Dr", "Unadjusted Cr", "Total"],
          rows,
          [3, 4, 5]
        );
      } else if (activeTab === "balance_sheet") {
        addBalanceSheetDownloadSheet(workbook);
      } else if (activeTab === "statement_of_equity") {
        if (!statementOfEquityData) {
          toast.error("Statement of equity data is not loaded");
          return;
        }
        if (!statementOfEquityMatrix) {
          toast.error("Statement of equity matrix could not be generated");
          return;
        }
        const ws = workbook.addWorksheet("Statement of Equity");
        ws.columns = [{ width: 42 }, { width: 18 }, { width: 22 }, { width: 22 }];

        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.mergeCells("A5:D5");
        ws.getCell("A1").value =
          editableText.statementOfEquityClientName || statementOfEquityData.clientName.toUpperCase();
        ws.getCell("A2").value =
          editableText.statementOfEquityReportTitle || "Financial statements";
        ws.getCell("A3").value =
          editableText.statementOfEquityPeriod ||
          `For the period ended 31st December ${statementOfEquityReportYear}`;
        ws.getCell("A5").value =
          editableText.statementOfEquityTitle || "Statement of Changes in Equity";
        ws.getCell("A1").font = { bold: true, size: 14 };
        ws.getCell("A2").font = { italic: true, size: 12 };
        ws.getCell("A3").font = { italic: true, size: 12 };
        ws.getCell("A5").font = { bold: true, size: 13 };

        ws.getCell("B7").value = "Share capital";
        ws.getCell("C7").value = "Retained earnings";
        ws.getCell("D7").value = "Total";
        ws.getCell("B8").value = "Shs";
        ws.getCell("C8").value = "Shs";
        ws.getCell("D8").value = "Shs";
        ["B7", "C7", "D7", "B8", "C8", "D8"].forEach((cell) => {
          ws.getCell(cell).font = { bold: true };
          ws.getCell(cell).alignment = { horizontal: "center" };
        });

        const numFmt = '#,##0;(#,##0);"-"';
        const setNumeric = (cell: string, value: number | string, bold = false) => {
          ws.getCell(cell).value = value;
          ws.getCell(cell).alignment = { horizontal: "right" };
          if (typeof value === "number") ws.getCell(cell).numFmt = numFmt;
          if (bold) ws.getCell(cell).font = { bold: true };
        };

        ws.mergeCells("A10:D10");
        ws.getCell("A10").value = `Period ended 31st December ${statementOfEquityReportYear}`;
        ws.getCell("A10").font = { bold: true, size: 12 };
        ws.getCell("A12").value = "At the start of the year";
        setNumeric("B12", statementOfEquityMatrix.current.startShare);
        setNumeric("C12", statementOfEquityMatrix.current.startRetained);
        setNumeric("D12", statementOfEquityMatrix.current.startTotal);

        ws.getCell("A14").value = "Profit for the year";
        setNumeric("B14", statementOfEquityMatrix.current.profitShare);
        setNumeric("C14", statementOfEquityMatrix.current.profitRetained);
        setNumeric(
          "D14",
          statementOfEquityMatrix.current.profitShare + statementOfEquityMatrix.current.profitRetained
        );

        ws.getCell("A16").value = "Interim dividends paid";
        setNumeric("B16", statementOfEquityMatrix.current.dividendsShare);
        setNumeric("C16", statementOfEquityMatrix.current.dividendsRetained);
        setNumeric(
          "D16",
          statementOfEquityMatrix.current.dividendsShare +
            statementOfEquityMatrix.current.dividendsRetained
        );

        ws.getCell("A18").value = "At end of period";
        ws.getCell("A18").font = { bold: true };
        setNumeric("B18", statementOfEquityMatrix.current.endShare, true);
        setNumeric("C18", statementOfEquityMatrix.current.endRetained, true);
        setNumeric("D18", statementOfEquityMatrix.current.endTotal, true);

        ws.mergeCells("A20:D20");
        ws.getCell("A20").value = `Period ended 31st December ${statementOfEquityPriorYear}`;
        ws.getCell("A20").font = { bold: true, size: 12 };

        ws.getCell("A22").value = "Issued during the year";
        setNumeric("B22", statementOfEquityMatrix.prior.issuedShare);
        setNumeric("C22", statementOfEquityMatrix.prior.issuedRetained);
        setNumeric(
          "D22",
          statementOfEquityMatrix.prior.issuedShare + statementOfEquityMatrix.prior.issuedRetained
        );

        ws.getCell("A24").value = "Profit for the year";
        setNumeric("B24", statementOfEquityMatrix.prior.profitShare);
        setNumeric("C24", statementOfEquityMatrix.prior.profitRetained);
        setNumeric(
          "D24",
          statementOfEquityMatrix.prior.profitShare + statementOfEquityMatrix.prior.profitRetained
        );

        ws.getCell("A26").value = "Interim dividends paid";
        setNumeric("B26", statementOfEquityMatrix.prior.dividendsShare);
        setNumeric("C26", statementOfEquityMatrix.prior.dividendsRetained);
        setNumeric(
          "D26",
          statementOfEquityMatrix.prior.dividendsShare +
            statementOfEquityMatrix.prior.dividendsRetained
        );

        ws.getCell("A28").value = "At end of period";
        ws.getCell("A28").font = { bold: true };
        setNumeric("B28", statementOfEquityMatrix.prior.endShare, true);
        setNumeric("C28", statementOfEquityMatrix.prior.endRetained, true);
        setNumeric("D28", statementOfEquityMatrix.prior.endTotal, true);
      } else if (activeTab === "cash_flow") {
        if (!cashFlowData) {
          toast.error("Cash flow data is not loaded");
          return;
        }
        addCashFlowDownloadSheet(workbook, "Cash Flow Statement");
      } else if (activeTab === "audit_summary") {
        await handleDownloadConsolidatedWorkbook();
        return;
      } else {
        toast.error("Excel export is not available for this tab");
        return;
      }

      await downloadWorkbook(
        workbook,
        `${activeTab}_${project.clientName.replace(/\s+/g, "_")}_${reportYear}.xlsx`
      );
      toast.success("Excel file downloaded");
    } catch (error) {
      console.error(error);
      toast.error("Failed to export Excel");
    }
  };

  const handlePrint = async () => {
    const exportExcel = confirm("Press OK to save this report as Excel, or Cancel to continue printing/PDF.");
    if (exportExcel) {
      await handleDownloadActiveTabExcel();
      return;
    }

    if (!printRef.current) return;

    // Inject a temporary <style> that hides everything except the report area,
    // then call window.print() directly — no popup, no reload, no navigation away.
    const styleEl = document.createElement("style");
    styleEl.id = "__print_override__";
    styleEl.innerHTML = `
      @media print {
        body > * { display: none !important; }
        #__print_root__ { display: block !important; }
      }
    `;
    document.head.appendChild(styleEl);

    const printRoot = document.createElement("div");
    printRoot.id = "__print_root__";
    printRoot.style.display = "none";
    printRoot.innerHTML = printRef.current.innerHTML;
    document.body.appendChild(printRoot);

    window.print();

    // Clean up after the print dialog closes
    document.head.removeChild(styleEl);
    document.body.removeChild(printRoot);
  };;

  const ensureExcelJs = async () => {
    if (typeof (window as any).ExcelJS !== "undefined") {
      return (window as any).ExcelJS;
    }

    if (typeof ExcelJS !== "undefined") {
      return ExcelJS;
    }

    await new Promise<void>((resolve, reject) => {
      const script = document.createElement("script");
      script.src = "https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";
      script.onload = () => resolve();
      script.onerror = () => reject(new Error("Failed to load ExcelJS"));
      document.head.appendChild(script);
    });

    return (window as any).ExcelJS;
  };

  const addTbAxumSheet = (
    workbook: any,
    sheetName: string,
    rows: Array<{
      code: string;
      account: string;
      obj: number;
      debit: number;
      credit: number;
      clientTb: number;
      jv: string;
      jvDr: number;
      jvCr: number;
      finalTb: number;
    }>
  ) => {
    const ws = workbook.addWorksheet(sheetName);
    ws.addRow(["", "", "", "", "", "", "", "", "", "Final TB"]);
    ws.addRow(["Code", "Account", "OBJ", "Debit", "Credit", "Client TB DR/CR", "JV", "Dr", "Cr", "Dr/Cr"]);

    rows.forEach((row) => {
      ws.addRow([
        row.code,
        row.account,
        row.obj,
        row.debit,
        row.credit,
        row.clientTb,
        row.jv,
        row.jvDr,
        row.jvCr,
        row.finalTb,
      ]);
    });

    ws.columns = [
      { width: 12 },
      { width: 36 },
      { width: 14 },
      { width: 14 },
      { width: 14 },
      { width: 18 },
      { width: 12 },
      { width: 12 },
      { width: 14 },
      { width: 14 },
      { width: 14 },
    ];

    const border = {
      top: { style: "thin" as const },
      left: { style: "thin" as const },
      bottom: { style: "thin" as const },
      right: { style: "thin" as const },
    };
    ws.getRow(1).font = { bold: true };
    ws.getRow(2).font = { bold: true };
    ws.getRow(1).alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(2).alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    ws.getCell("J1").font = { bold: true, size: 12 };

    ws.eachRow((row: any, rowNumber: number) => {
      row.eachCell((cell: any, colNumber: number) => {
        cell.border = border;
        if (rowNumber > 2 && [3, 4, 5, 6, 8, 9, 10].includes(colNumber)) {
          cell.numFmt = '#,##0.00;(#,##0.00);"-"';
          cell.alignment = { horizontal: "right" };
        }
      });
    });
  };

  const addSimpleReportSheet = (
    workbook: any,
    sheetName: string,
    headers: string[],
    rows: Array<Array<string | number>>,
    numericColumns: number[]
  ) => {
    const ws = workbook.addWorksheet(sheetName);
    ws.addRow(headers);
    rows.forEach((row) => ws.addRow(row));

    ws.columns = headers.map((_, index) => ({ width: index < 2 ? 28 : 16 }));

    const border = {
      top: { style: "thin" as const },
      left: { style: "thin" as const },
      bottom: { style: "thin" as const },
      right: { style: "thin" as const },
    };

    ws.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
    ws.getRow(1).alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    ws.getRow(1).height = 24;

    ws.eachRow((row: any, rowNumber: number) => {
      row.eachCell((cell: any, colNumber: number) => {
        cell.border = border;
        if (rowNumber > 1 && numericColumns.includes(colNumber)) {
          cell.numFmt = '#,##0.00;(#,##0.00);"-"';
          cell.alignment = { horizontal: "right" };
        }
      });
    });
  };

  const addCoverDownloadSheet = (workbook: any, sheetName = "Cover") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.mergeCells("A1:F1");
    ws.mergeCells("A3:F3");
    ws.mergeCells("A5:F5");
    ws.getCell("A1").value = editableText.coverClientName || project.clientName.toUpperCase();
    ws.getCell("A3").value = editableText.coverTitle || "ANNUAL REPORT AND FINANCIAL STATEMENTS";
    ws.getCell("A5").value = editableText.coverPeriod || `FOR THE PERIOD ENDED 31ST DECEMBER ${reportYear}`;
    ws.getColumn(1).width = 22;
    ws.getColumn(2).width = 22;
    ws.getColumn(3).width = 22;
    ws.getColumn(4).width = 22;
    ws.getColumn(5).width = 22;
    ws.getColumn(6).width = 22;
    ws.getRow(1).font = { bold: true, size: 18 };
    ws.getRow(3).font = { bold: true, size: 14 };
    ws.getRow(5).font = { size: 12 };
    ws.getRow(1).alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(3).alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(5).alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(1).height = 32;
    ws.getRow(3).height = 28;
    ws.getRow(5).height = 24;
  };

  const addContentsDownloadSheet = (workbook: any, sheetName = "Contents") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 48 }, { width: 12 }];
    ws.addRow([editableText.contentsClientName || project.clientName.toUpperCase(), ""]);
    ws.addRow([editableText.contentsReportTitle || "Annual report and financial statements", ""]);
    ws.addRow([editableText.contentsPeriod || `For the period ended 31st December ${reportYear}`, ""]);
    ws.addRow(["", ""]);
    ws.addRow([editableText.contentsHeading || "Contents", ""]);
    ws.addRow([editableText.contentsItem1 || "Company Information", editableText.contentsPage1 || "1"]);
    ws.addRow([editableText.contentsItem2 || "Directors Report", editableText.contentsPage2 || "2"]);
    ws.addRow([editableText.contentsItem3 || "Statement of Directors Responsibilities", editableText.contentsPage3 || "3"]);
    ws.addRow([editableText.contentsItem4 || "Independent Auditors Report", editableText.contentsPage4 || "4"]);
    ws.addRow([editableText.contentsItem5 || "Profit and Loss", editableText.contentsPage5 || "5"]);
    ws.addRow([editableText.contentsItem6 || "Balance Sheet", editableText.contentsPage6 || "6"]);
    ws.addRow([editableText.contentsItem7 || "Statement of Changes in Equity", editableText.contentsPage7 || "7"]);
    ws.addRow([editableText.contentsItem8 || "Cashflow Statement", editableText.contentsPage8 || "8"]);
    ws.addRow([editableText.contentsItem9 || "Notes to the Financial Statements", editableText.contentsPage9 || "9"]);
    ws.getRow(1).font = { bold: true, size: 14 };
    ws.getRow(2).font = { size: 12 };
    ws.getRow(5).font = { bold: true, size: 12 };
    for (let r = 6; r <= 14; r += 1) {
      ws.getCell(`B${r}`).alignment = { horizontal: "right" };
    }
  };

  const addCompanyInfoDownloadSheet = (workbook: any, sheetName = "Company Info") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 30 }, { width: 2 }, { width: 2 }, { width: 2 }, { width: 52, style: { alignment: { wrapText: true, vertical: "top" } } }];
    ws.addRow([editableText.companyInfoClientName || project.clientName.toUpperCase()]);
    ws.addRow([editableText.companyInfoReportTitle || "Annual report and financial statements"]);
    ws.addRow([editableText.companyInfoPeriod || `For the period ended 31st December ${reportYear}`]);
    ws.addRow([editableText.companyInfoHeading || "COMPANY INFORMATION"]);
    ws.addRow([]);
    ws.addRow(["Board of directors", "", "", "", editableText.companyInfoDirector1 || "JONE DOE"]);
    ws.addRow(["", "", "", "", editableText.companyInfoDirector2 || "JANE DOE"]);
    ws.addRow(["", "", "", "", editableText.companyInfoDirector3 || "JILLIAN DOE"]);
    ws.addRow(["", "", "", "", editableText.companyInfoDirector4 || "JOY DOE"]);
    (companyInfoSectionExtraRows.board_of_directors || [])
      .filter((r) => r.trim().length > 0)
      .forEach((line) => ws.addRow(["", "", "", "", line]));
    ws.addRow([]);
    ws.addRow(["Registered office", "", "", "", editableText.companyInfoRegOffice1 || "Two Rivers International Finance and Innovation Centre,"]);
    ws.addRow(["", "", "", "", editableText.companyInfoRegOffice2 || "North Tower, Second Floor"]);
    ws.addRow(["", "", "", "", editableText.companyInfoRegOffice3 || "Special Economic Zone, Two Rivers, Limuru Road"]);
    ws.addRow(["", "", "", "", editableText.companyInfoRegOffice4 || "P.O.Box 0000- 00101"]);
    ws.addRow(["", "", "", "", editableText.companyInfoRegOffice5 || "Nairobi - Kenya"]);
    (companyInfoSectionExtraRows.registered_office || [])
      .filter((r) => r.trim().length > 0)
      .forEach((line) => ws.addRow(["", "", "", "", line]));
    ws.addRow([]);
    ws.addRow(["Auditor", "", "", "", editableText.companyInfoAuditor1 || "MGN Associates LLP"]);
    ws.addRow(["", "", "", "", editableText.companyInfoAuditor2 || "Certified Public Accountants"]);
    ws.addRow(["", "", "", "", editableText.companyInfoAuditor3 || "Gallant Mall, 5th Floor, Suite 4,"]);
    ws.addRow(["", "", "", "", editableText.companyInfoAuditor4 || "P.O. Box 857- 00606"]);
    ws.addRow(["", "", "", "", editableText.companyInfoAuditor5 || "Nairobi - Kenya"]);
    (companyInfoSectionExtraRows.auditor || [])
      .filter((r) => r.trim().length > 0)
      .forEach((line) => ws.addRow(["", "", "", "", line]));
    ws.addRow([]);
    ws.addRow(["Principal bankers", "", "", "", editableText.companyInfoBank1 || "KCB Bank"]);
    ws.addRow(["", "", "", "", editableText.companyInfoBank2 || "Nairobi"]);
    ws.addRow(["", "", "", "", editableText.companyInfoBank3 || "Kenya"]);
    ws.addRow([]);
    ws.addRow(["", "", "", "", editableText.companyInfoBank4 || "NCBA Bank"]);
    ws.addRow(["", "", "", "", editableText.companyInfoBank5 || "Nairobi"]);
    ws.addRow(["", "", "", "", editableText.companyInfoBank6 || "Kenya"]);
    (companyInfoSectionExtraRows.principal_bankers || [])
      .filter((r) => r.trim().length > 0)
      .forEach((line) => ws.addRow(["", "", "", "", line]));
    ws.getRow(1).font = { bold: true, size: 14 };
    ws.getRow(2).font = { size: 12 };
    ws.getRow(4).font = { bold: true, size: 12 };
    ws.getColumn(1).font = { bold: true };

    if (companyInfoContexts.length > 0) {
      ws.addRow([]);
      companyInfoContexts.forEach((ctx) => {
        if (!ctx.subtitle.trim() && ctx.rows.every((r) => !r.trim())) return;
        const cleanRows = ctx.rows.filter((r) => r.trim().length > 0);
        ws.addRow([ctx.subtitle || "New Sub-title"]);
        if (cleanRows.length === 0) {
          ws.addRow(["", "", "", "", ""]);
        } else {
          cleanRows.forEach((line) => { const r = ws.addRow(["", "", "", "", line]); r.getCell(5).alignment = { wrapText: true, vertical: "top" }; });
        }
        ws.addRow([]);
      });
    }
  };

  const addNarrativeSectionsDownloadSheet = (
    workbook: any,
    sheetName: string,
    clientName: string,
    title: string,
    period: string,
    sections: DirectorsReportSection[],
    closingLabel: string,
    signatory: string,
    signatureDate: string
  ) => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 32 }, { width: 6 }, { width: 70, style: { alignment: { wrapText: true, vertical: "top" } } }];
    ws.addRow([clientName, "", ""]);
    ws.addRow([title, "", ""]);
    ws.addRow([period, "", ""]);
    ws.addRow([]);

    sections.forEach((section) => {
      if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
      ws.addRow([section.subtitle || "New Section", "", ""]);
      const cleanRows = section.rows.filter((row) => row.trim().length > 0);
      if (cleanRows.length === 0) {
        ws.addRow(["", "", ""]);
      } else {
        cleanRows.forEach((line) => {
          const r = ws.addRow(["", "", line]);
          r.getCell(3).alignment = { wrapText: true, vertical: "top" };
        });
      }
      ws.addRow([]);
    });

    ws.addRow([closingLabel, "", ""]);
    ws.addRow(["", "", ""]);
    ws.addRow([signatory, "", ""]);
    ws.addRow([`Date: ${signatureDate}`, "", ""]);

    ws.getRow(1).font = { bold: true, size: 14 };
    ws.getRow(2).font = { bold: true, size: 12 };
    ws.getRow(3).font = { size: 11 };
  };

  const addSimpleNarrativeNoteSheet = (
    workbook: any,
    sheetName: string,
    clientName: string,
    reportTitle: string,
    period: string,
    heading: string,
    sections: DirectorsReportSection[]
  ) => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 38 }, { width: 6 }, { width: 78, style: { alignment: { wrapText: true, vertical: "top" } } }];
    ws.addRow([clientName, "", ""]);
    ws.addRow([reportTitle, "", ""]);
    ws.addRow([period, "", ""]);
    ws.addRow([heading, "", ""]);
    ws.addRow([]);

    sections.forEach((section) => {
      if (!section.subtitle.trim() && section.rows.every((row) => !row.trim())) return;
      ws.addRow([section.subtitle || "New Section", "", ""]);
      const cleanRows = section.rows.filter((row) => row.trim().length > 0);
      if (cleanRows.length === 0) {
        ws.addRow(["", "", ""]);
      } else {
        cleanRows.forEach((line) => {
          const r = ws.addRow(["", "", line]);
          r.getCell(3).alignment = { wrapText: true, vertical: "top" };
        });
      }
      ws.addRow([]);
    });

    ws.getRow(1).font = { bold: true, size: 14 };
    ws.getRow(2).font = { italic: true, size: 12 };
    ws.getRow(3).font = { italic: true, size: 12 };
    ws.getRow(4).font = { bold: true, size: 13 };
  };

  const addAmountNotesDownloadSheet = (
    workbook: any,
    sheetName: string,
    clientName: string,
    reportTitle: string,
    period: string,
    heading: string,
    sections: Array<{
      title: string;
      showYearColumns?: boolean;
      currentColumnLabel?: string;
      previousColumnLabel?: string;
      showShsRow?: boolean;
      rows: Array<{
        label: string;
        rowType?: "amount" | "text";
        currentAmount: number | null;
        previousAmount: number | null;
        isBold?: boolean;
        isItalic?: boolean;
        indentLevel?: number;
      }>;
    }>
  ) => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
    ws.addRow([clientName, "", "", ""]);
    ws.addRow([reportTitle, "", "", ""]);
    ws.addRow([period, "", "", ""]);
    if (heading) ws.addRow([heading, "", "", ""]);
    ws.addRow([]);

    ws.mergeCells("A1:D1");
    ws.mergeCells("A2:D2");
    ws.mergeCells("A3:D3");
    if (heading) ws.mergeCells("A4:D4");
    ws.getCell("A1").font = { italic: true, size: 16 };
    ws.getCell("A2").font = { italic: true, size: 14 };
    ws.getCell("A3").font = { italic: true, size: 14 };
    if (heading) ws.getCell("A4").font = { bold: true, size: 16 };

    const yearCurrent = reportYear || String(new Date().getFullYear());
    const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
    const numFmt = '#,##0;(#,##0);"-"';
    let rowPointer = heading ? 6 : 5;

    sections.forEach((section) => {
      ws.getCell(`A${rowPointer}`).value = section.title;
      ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
      ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
      rowPointer += 1;

      if (section.showYearColumns) {
        ws.getCell(`C${rowPointer}`).value = yearCurrent;
        ws.getCell(`D${rowPointer}`).value = yearPrior;
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
      } else if (section.currentColumnLabel || section.previousColumnLabel) {
        ws.getCell(`C${rowPointer}`).value = section.currentColumnLabel || "";
        ws.getCell(`D${rowPointer}`).value = section.previousColumnLabel || "";
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center", wrapText: true };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center", wrapText: true };
        rowPointer += 1;
      }

      if (section.showShsRow) {
        ws.getCell(`C${rowPointer}`).value =
          section.currentColumnLabel && section.currentColumnLabel.toLowerCase().includes("shares")
            ? ""
            : "Shs";
        ws.getCell(`D${rowPointer}`).value = "Shs";
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
      }

      section.rows.forEach((line) => {
        const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
        if (line.rowType === "text") {
          ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
          ws.getCell(`B${rowPointer}`).alignment = { wrapText: true, vertical: "top" };
          ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
          if (line.isBold || line.isItalic) {
            ws.getCell(`B${rowPointer}`).font = { bold: !!line.isBold, italic: !!line.isItalic, size: 12 };
          }
          rowPointer += 1;
          return;
        }

        ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
        ws.getCell(`B${rowPointer}`).alignment = { wrapText: true, vertical: "top" };
        ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
        ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
        if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
        if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
        if (line.isBold) {
          ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
          ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
          ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
        }
        rowPointer += 1;
      });

      rowPointer += 1;
    });
  };

  const addOperatingExpensesDownloadSheet = (workbook: any, sheetName = "Operating Expenses") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 4 }, { width: 54 }, { width: 18 }, { width: 18 }];
    ws.addRow([editableText.operatingExpensesClientName || project.clientName.toUpperCase(), "", "", ""]);
    ws.addRow([editableText.operatingExpensesReportTitle || "Schedule of operating expenditure", "", "", ""]);
    ws.addRow([editableText.operatingExpensesPeriod || `For the period ended 31st December ${reportYear}`, "", "", ""]);
    ws.addRow([]);

    ws.mergeCells("A1:D1");
    ws.mergeCells("A2:D2");
    ws.mergeCells("A3:D3");
    ws.getCell("A1").font = { italic: true, size: 16 };
    ws.getCell("A2").font = { italic: true, size: 14 };
    ws.getCell("A3").font = { italic: true, size: 14 };

    const yearCurrent = reportYear || String(new Date().getFullYear());
    const yearPrior = comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
    const numFmt = '#,##0;(#,##0);"-"';
    let rowPointer = 5;

    operatingExpensesSections.forEach((section, sectionIndex) => {
      ws.getCell(`A${rowPointer}`).value = section.title;
      ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
      ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
      rowPointer += 1;

      if (sectionIndex === 0) {
        ws.getCell(`C${rowPointer}`).value = yearCurrent;
        ws.getCell(`D${rowPointer}`).value = yearPrior;
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
        ws.getCell(`C${rowPointer}`).value = "Shs";
        ws.getCell(`D${rowPointer}`).value = "Shs";
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
      }

      section.rows.forEach((line) => {
        ws.getCell(`B${rowPointer}`).value = line.label;
        ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
        ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
        if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
        if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
        if (line.isBold) {
          ws.getCell(`B${rowPointer}`).font = { bold: true, size: 13 };
          ws.getCell(`C${rowPointer}`).font = { bold: true, size: 13 };
          ws.getCell(`D${rowPointer}`).font = { bold: true, size: 13 };
        }
        rowPointer += 1;
      });

      rowPointer += 2;
    });
  };

  const addTaxCompDownloadSheet = (workbook: any, sheetName = "Tax Comp") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 6 }, { width: 62 }, { width: 20 }, { width: 20 }];
    ws.addRow([editableText.taxCompClientName || project.clientName.toUpperCase(), "", "", ""]);
    ws.addRow([editableText.taxCompReportTitle || "TAX COMPUTATION", "", "", ""]);
    ws.addRow([editableText.taxCompPeriod || `For the period ended 31st December ${reportYear}`, "", "", ""]);
    ws.addRow([]);

    ws.mergeCells("A1:D1");
    ws.mergeCells("A2:D2");
    ws.mergeCells("A3:D3");
    ws.getCell("A1").font = { italic: true, size: 16 };
    ws.getCell("A2").font = { bold: true, size: 14 };
    ws.getCell("A3").font = { italic: true, size: 12 };

    const yearCurrent = reportYear || String(new Date().getFullYear());
    const yearPrior =
      comparisonYear || String((Number.parseInt(yearCurrent, 10) || new Date().getFullYear()) - 1);
    const numFmt = '#,##0;(#,##0);"-"';
    let rowPointer = 5;

    taxCompSections.forEach((section) => {
      ws.getCell(`A${rowPointer}`).value = section.title;
      ws.getCell(`A${rowPointer}`).font = { bold: true, size: 13 };
      ws.mergeCells(`A${rowPointer}:B${rowPointer}`);
      rowPointer += 1;

      if (section.showYearColumns) {
        ws.getCell(`C${rowPointer}`).value = yearCurrent;
        ws.getCell(`D${rowPointer}`).value = yearPrior;
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
      }

      if (section.showShsRow) {
        ws.getCell(`C${rowPointer}`).value = "Shs";
        ws.getCell(`D${rowPointer}`).value = "Shs";
        ws.getCell(`C${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`D${rowPointer}`).font = { bold: true, size: 11 };
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "center" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "center" };
        rowPointer += 1;
      }

      section.rows.forEach((line) => {
        const indentPrefix = " ".repeat((line.indentLevel || 0) * 2);
        if (line.rowType === "text") {
          ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
          ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
          if (line.isBold) ws.getCell(`B${rowPointer}`).font = { bold: true, size: 12 };
          rowPointer += 1;
          return;
        }

        ws.getCell(`B${rowPointer}`).value = `${indentPrefix}${line.label}`;
        ws.getCell(`C${rowPointer}`).value = line.currentAmount === null ? "-" : line.currentAmount;
        ws.getCell(`D${rowPointer}`).value = line.previousAmount === null ? "-" : line.previousAmount;
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
        if (typeof line.currentAmount === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
        if (typeof line.previousAmount === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
        if (line.isBold) {
          ws.getCell(`B${rowPointer}`).font = { bold: true, size: 12 };
          ws.getCell(`C${rowPointer}`).font = { bold: true, size: 12 };
          ws.getCell(`D${rowPointer}`).font = { bold: true, size: 12 };
        }
        rowPointer += 1;
      });

      rowPointer += 1;
    });
  };

  const addJournalsDownloadSheet = (workbook: any, sheetName = "Journals") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [{ width: 8 }, { width: 56 }, { width: 20 }, { width: 20 }];
    ws.addRow([editableText.journalsTitle || `PROPOSED JOURNALS-${reportYear}`, "", "", ""]);
    ws.addRow([]);
    ws.addRow(["", "Account", "Debit", "Credit"]);
    ws.getCell("A1").font = { bold: true, size: 14 };
    ws.mergeCells("A1:D1");
    ws.getRow(3).font = { bold: true };
    ws.getCell("C3").alignment = { horizontal: "center" };
    ws.getCell("D3").alignment = { horizontal: "center" };

    const numFmt = '#,##0;(#,##0);"-"';
    let rowPointer = 4;

    journalSections.forEach((section) => {
      ws.getCell(`A${rowPointer}`).value = section.title;
      ws.getCell(`A${rowPointer}`).font = { bold: true };
      rowPointer += 1;

      section.rows.forEach((line) => {
        if (line.rowType === "text") {
          ws.getCell(`B${rowPointer}`).value = line.label;
          ws.mergeCells(`B${rowPointer}:D${rowPointer}`);
          rowPointer += 1;
          return;
        }
        ws.getCell(`B${rowPointer}`).value = line.label;
        ws.getCell(`C${rowPointer}`).value = line.debit === null ? "-" : line.debit;
        ws.getCell(`D${rowPointer}`).value = line.credit === null ? "-" : line.credit;
        if (typeof line.debit === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
        if (typeof line.credit === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
        ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
        ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
        rowPointer += 1;
      });

      const debitTotal = section.rows.reduce((sum, row) => sum + Number(row.debit || 0), 0);
      const creditTotal = section.rows.reduce((sum, row) => sum + Number(row.credit || 0), 0);
      ws.getCell(`B${rowPointer}`).value = "Total";
      ws.getCell(`B${rowPointer}`).font = { bold: true };
      ws.getCell(`C${rowPointer}`).value = debitTotal;
      ws.getCell(`D${rowPointer}`).value = creditTotal;
      ws.getCell(`C${rowPointer}`).numFmt = numFmt;
      ws.getCell(`D${rowPointer}`).numFmt = numFmt;
      ws.getCell(`C${rowPointer}`).font = { bold: true };
      ws.getCell(`D${rowPointer}`).font = { bold: true };
      ws.getCell(`C${rowPointer}`).alignment = { horizontal: "right" };
      ws.getCell(`D${rowPointer}`).alignment = { horizontal: "right" };
      rowPointer += 2;
    });
  };

  const addOpeningBalTestDownloadSheet = (workbook: any, sheetName = "Opening Bal Test") => {
    const ws = workbook.addWorksheet(sheetName);
    ws.columns = [
      { width: 12 },
      { width: 42 },
      { width: 16 },
      { width: 16 },
      { width: 18 },
      { width: 18 },
      { width: 16 },
    ];

    ws.addRow(["", "", editableText.openingBalTestTitle || "Initial Balance", "", "", "", ""]);
    ws.addRow(["", "", "", "", "", "Audited Accounts", "Variance"]);
    ws.addRow(["Code", "Account Name", "Debit", "Credit", "Initial Balance", "", ""]);

    ws.getCell("C1").font = { bold: true, size: 13 };
    ws.getCell("F2").font = { bold: true };
    ws.getCell("G2").font = { bold: true };
    ws.getRow(3).font = { bold: true };

    const numFmt = '#,##0;(#,##0);"-"';
    let rowPointer = 4;
    openingBalTestSections.forEach((section) => {
      ws.getCell(`A${rowPointer}`).value = section.title;
      ws.getCell(`A${rowPointer}`).font = { bold: true };
      rowPointer += 1;

      section.rows.forEach((line) => {
        if (line.rowType === "text") {
          ws.getCell(`B${rowPointer}`).value = line.label;
          ws.mergeCells(`B${rowPointer}:G${rowPointer}`);
          rowPointer += 1;
          return;
        }

        ws.getCell(`A${rowPointer}`).value = line.code;
        ws.getCell(`B${rowPointer}`).value = line.label;
        ws.getCell(`C${rowPointer}`).value = line.debit === null ? "-" : line.debit;
        ws.getCell(`D${rowPointer}`).value = line.credit === null ? "-" : line.credit;
        ws.getCell(`E${rowPointer}`).value = line.initialBalance === null ? "-" : line.initialBalance;
        ws.getCell(`F${rowPointer}`).value = line.auditedAccounts === null ? "-" : line.auditedAccounts;
        ws.getCell(`G${rowPointer}`).value = line.variance === null ? "-" : line.variance;
        if (typeof line.debit === "number") ws.getCell(`C${rowPointer}`).numFmt = numFmt;
        if (typeof line.credit === "number") ws.getCell(`D${rowPointer}`).numFmt = numFmt;
        if (typeof line.initialBalance === "number") ws.getCell(`E${rowPointer}`).numFmt = numFmt;
        if (typeof line.auditedAccounts === "number") ws.getCell(`F${rowPointer}`).numFmt = numFmt;
        if (typeof line.variance === "number") ws.getCell(`G${rowPointer}`).numFmt = numFmt;
        ["C", "D", "E", "F", "G"].forEach((col) => {
          ws.getCell(`${col}${rowPointer}`).alignment = { horizontal: "right" };
        });
        if (line.isBold) {
          ws.getCell(`A${rowPointer}`).font = { bold: true };
          ws.getCell(`B${rowPointer}`).font = { bold: true };
          ws.getCell(`C${rowPointer}`).font = { bold: true };
          ws.getCell(`D${rowPointer}`).font = { bold: true };
          ws.getCell(`E${rowPointer}`).font = { bold: true };
          ws.getCell(`F${rowPointer}`).font = { bold: true };
          ws.getCell(`G${rowPointer}`).font = { bold: true };
        }
        rowPointer += 1;
      });
      rowPointer += 1;
    });
  };

  const addCashFlowDownloadSheet = (workbook: any, sheetName = "Cash Flow Statement") => {
    if (!cashFlowData) return;

    const ws = workbook.addWorksheet(sheetName);

    // Column layout matching reference image:
    // A=labels(wide), B=empty, C=empty, D=empty, E=empty, F=Note ref, G=Current Shs, H=Prior Shs,
    // I=empty spacer, J=empty, K=empty, L=Variance
    ws.columns = [
      { width: 44 }, // A – row labels
      { width: 4  }, // B – empty
      { width: 4  }, // C – empty
      { width: 4  }, // D – empty
      { width: 4  }, // E – empty
      { width: 8  }, // F – Note
      { width: 18 }, // G – Current year (Shs)
      { width: 18 }, // H – Prior year (Shs)
      { width: 4  }, // I – spacer
      { width: 4  }, // J – empty
      { width: 4  }, // K – empty
      { width: 18 }, // L – Variance
    ];

    const currentYear = reportYear || String(new Date().getFullYear());
    const priorYear = comparisonYear || String((Number.parseInt(currentYear, 10) || new Date().getFullYear()) - 1);
    const periodText = editableText.cashFlowPeriod || `For the period ended 31st December ${currentYear}`;
    const clientName =
      editableText.cashFlowClientName ||
      cashFlowData.clientName?.toUpperCase() ||
      project.clientName.toUpperCase();

    const getValue = (key: string, fallback: number, legacyKey?: string) =>
      getCashFlowEditableValue(key, fallback, legacyKey);
    const numFmt = '#,##0;(#,##0);"-"';
    const redFont = { color: { argb: "FFFF0000" } };
    const noteFor = (label: string, defaultNote = "") => {
      const lower = label.toLowerCase();
      if (lower.includes("tax")) return "7";
      if (lower.includes("investment")) return "9";
      if (lower.includes("receivable")) return "12";
      if (lower.includes("payable")) return "14";
      if (lower.includes("end of year") || lower.includes("end of period")) return "13";
      return defaultNote;
    };

    // ── Compute values ──────────────────────────────────────────────────────
    const operatingNetProfitCurrent = getValue(
      "cf_current_operating_net_profit",
      toNumber(cashFlowData.operatingActivities.netProfit),
      "cf_net_profit"
    );
    const operatingNetProfitPrior = getValue("cf_prior_operating_net_profit", 0, "cf_net_profit");

    const operatingAdjustmentsCurrent = cashFlowData.operatingActivities.adjustments.map(
      (adjustment: any, index: number) =>
        getValue(`cf_current_operating_adjustment_${index}`, toNumber(adjustment.amount), `cf_operating_adjustment_${index}`)
    );
    const operatingAdjustmentsPrior = cashFlowData.operatingActivities.adjustments.map(
      (_: any, index: number) => getValue(`cf_prior_operating_adjustment_${index}`, 0, `cf_operating_adjustment_${index}`)
    );
    const operatingTotalCurrent = operatingNetProfitCurrent + operatingAdjustmentsCurrent.reduce((s: number, a: number) => s + a, 0);
    const operatingTotalPrior = operatingNetProfitPrior + operatingAdjustmentsPrior.reduce((s: number, a: number) => s + a, 0);

    const investingActivitiesCurrent = cashFlowData.investingActivities.activities.map(
      (activity: any, index: number) =>
        getValue(`cf_current_investing_activity_${index}`, toNumber(activity.amount), `cf_investing_activity_${index}`)
    );
    const investingActivitiesPrior = cashFlowData.investingActivities.activities.map(
      (_: any, index: number) => getValue(`cf_prior_investing_activity_${index}`, 0, `cf_investing_activity_${index}`)
    );
    const investingTotalCurrent = investingActivitiesCurrent.reduce((s: number, a: number) => s + a, 0);
    const investingTotalPrior = investingActivitiesPrior.reduce((s: number, a: number) => s + a, 0);

    const financingActivitiesCurrent = cashFlowData.financingActivities.activities.map(
      (activity: any, index: number) =>
        getValue(`cf_current_financing_activity_${index}`, toNumber(activity.amount), `cf_financing_activity_${index}`)
    );
    const financingActivitiesPrior = cashFlowData.financingActivities.activities.map(
      (_: any, index: number) => getValue(`cf_prior_financing_activity_${index}`, 0, `cf_financing_activity_${index}`)
    );
    const financingTotalCurrent = financingActivitiesCurrent.reduce((s: number, a: number) => s + a, 0);
    const financingTotalPrior = financingActivitiesPrior.reduce((s: number, a: number) => s + a, 0);

    const netCashFlowCurrent = operatingTotalCurrent + investingTotalCurrent + financingTotalCurrent;
    const netCashFlowPrior = operatingTotalPrior + investingTotalPrior + financingTotalPrior;
    const beginningCashCurrent = getValue("cf_current_beginning_cash", toNumber(cashFlowData.beginningCash), "cf_beginning_cash");
    const beginningCashPrior = getValue("cf_prior_beginning_cash", 0, "cf_beginning_cash");
    const endingCashCurrent = beginningCashCurrent + netCashFlowCurrent;
    const endingCashPrior = beginningCashPrior + netCashFlowPrior;

    // ── Helpers ──────────────────────────────────────────────────────────────
    let row = 1;

    const applyThinBorder = (cellAddr: string, edges: ("top"|"bottom"|"left"|"right")[]) => {
      const cell = ws.getCell(cellAddr);
      const existing = cell.border || {};
      const thin = { style: "thin" };
      const update: any = { ...existing };
      edges.forEach(e => { update[e] = thin; });
      cell.border = update;
    };

    const writeSectionTitle = (title: string) => {
      ws.getCell(`A${row}`).value = title;
      ws.getCell(`A${row}`).font = { bold: true, size: 11 };
      row += 1;
    };

    // Write a data line into cols A / F / G / H / L
    const writeLine = (
      label: string,
      current: number,
      prior: number,
      options?: {
        note?: string;
        bold?: boolean;
        totalBorder?: boolean; // single underline on G & H
        doubleBorder?: boolean; // double underline on G & H (closing balance)
        showVariance?: boolean;
      }
    ) => {
      ws.getCell(`A${row}`).value = label;
      if (options?.note) {
        ws.getCell(`F${row}`).value = options.note;
        ws.getCell(`F${row}`).alignment = { horizontal: "center" };
      }
      ws.getCell(`G${row}`).value = current;
      ws.getCell(`H${row}`).value = prior;
      ws.getCell(`G${row}`).numFmt = numFmt;
      ws.getCell(`H${row}`).numFmt = numFmt;
      ws.getCell(`G${row}`).alignment = { horizontal: "right" };
      ws.getCell(`H${row}`).alignment = { horizontal: "right" };

      if (options?.bold) {
        ["A", "G", "H"].forEach(col => {
          ws.getCell(`${col}${row}`).font = { bold: true, size: 11 };
        });
      }

      // Variance in column L (current - prior), shown in red
      if (options?.showVariance) {
        const variance = current - prior;
        ws.getCell(`L${row}`).value = variance;
        ws.getCell(`L${row}`).numFmt = numFmt;
        ws.getCell(`L${row}`).alignment = { horizontal: "right" };
        ws.getCell(`L${row}`).font = { ...redFont, bold: options?.bold ?? false, size: 11 };
      }

      if (options?.totalBorder) {
        applyThinBorder(`G${row}`, ["top", "bottom"]);
        applyThinBorder(`H${row}`, ["top", "bottom"]);
        if (options?.showVariance) applyThinBorder(`L${row}`, ["top", "bottom"]);
      }
      if (options?.doubleBorder) {
        ws.getCell(`G${row}`).border = { top: { style: "thin" }, bottom: { style: "double" } };
        ws.getCell(`H${row}`).border = { top: { style: "thin" }, bottom: { style: "double" } };
        if (options?.showVariance) ws.getCell(`L${row}`).border = { top: { style: "thin" }, bottom: { style: "double" } };
      }

      row += 1;
    };

    // ── Header rows ──────────────────────────────────────────────────────────
    ws.mergeCells(`A${row}:L${row}`);
    ws.getCell(`A${row}`).value = clientName;
    ws.getCell(`A${row}`).font = { bold: true, size: 13 };
    row += 1;

    ws.mergeCells(`A${row}:L${row}`);
    ws.getCell(`A${row}`).value = editableText.cashFlowReportTitle || "Financial statements";
    ws.getCell(`A${row}`).font = { italic: true, size: 11 };
    row += 1;

    ws.mergeCells(`A${row}:L${row}`);
    ws.getCell(`A${row}`).value = periodText;
    ws.getCell(`A${row}`).font = { italic: true, size: 11 };
    row += 2;

    ws.mergeCells(`A${row}:L${row}`);
    ws.getCell(`A${row}`).value = editableText.cashFlowStatementTitle || "Statement of Cash Flows";
    ws.getCell(`A${row}`).font = { bold: true, size: 13 };
    row += 2;

    // Year headers row
    ws.getCell(`G${row}`).value = currentYear;
    ws.getCell(`H${row}`).value = priorYear;
    ws.getCell(`L${row}`).value = "Variance";
    ["G", "H", "L"].forEach(col => {
      ws.getCell(`${col}${row}`).font = { bold: true, size: 11 };
      ws.getCell(`${col}${row}`).alignment = { horizontal: "center" };
    });
    row += 1;

    // Shs / Note sub-header row
    ws.getCell(`F${row}`).value = "Note";
    ws.getCell(`G${row}`).value = "Shs";
    ws.getCell(`H${row}`).value = "Shs";
    ws.getCell(`L${row}`).value = "Shs";
    ["F", "G", "H", "L"].forEach(col => {
      ws.getCell(`${col}${row}`).font = { bold: true, size: 11 };
      ws.getCell(`${col}${row}`).alignment = { horizontal: col === "F" ? "center" : "right" };
    });
    // Bottom border under header row
    ["A","F","G","H","L"].forEach(col => applyThinBorder(`${col}${row}`, ["bottom"]));
    row += 1;

    // ── Operating activities ────────────────────────────────────────────────
    writeSectionTitle(editableText.cashFlowOperatingSection || "Cash flows from operating activities");
    writeLine(
      editableText.cashFlowNetProfitLabel || "Profit before tax",
      operatingNetProfitCurrent,
      operatingNetProfitPrior,
      { bold: true }
    );
    ws.getCell(`A${row}`).value = editableText.cashFlowAdjustmentsLabel || "Adjustments for:";
    ws.getCell(`A${row}`).font = { italic: true, size: 11 };
    row += 1;
    cashFlowData.operatingActivities.adjustments.forEach((adjustment: any, index: number) => {
      const label = editableText[`cashFlowOperatingAdjustmentName_${index}`] || String(adjustment.name || `Adjustment ${index + 1}`);
      writeLine(label, operatingAdjustmentsCurrent[index], operatingAdjustmentsPrior[index], { note: noteFor(label) });
    });
    writeLine(
      editableText.cashFlowNetOperatingLabel || "Net cash generated from operating activities",
      operatingTotalCurrent,
      operatingTotalPrior,
      { bold: true, totalBorder: true, showVariance: true }
    );
    row += 1;

    // ── Investing activities ────────────────────────────────────────────────
    writeSectionTitle(editableText.cashFlowInvestingSection || "Cash flows from investing activities");
    cashFlowData.investingActivities.activities.forEach((activity: any, index: number) => {
      const label = editableText[`cashFlowInvestingActivityName_${index}`] || String(activity.name || `Investing activity ${index + 1}`);
      writeLine(label, investingActivitiesCurrent[index], investingActivitiesPrior[index], { note: noteFor(label) });
    });
    writeLine(
      editableText.cashFlowNetInvestingLabel || "Net cash used in investing activities",
      investingTotalCurrent,
      investingTotalPrior,
      { bold: true, totalBorder: true, showVariance: true }
    );
    row += 1;

    // ── Financing activities ────────────────────────────────────────────────
    writeSectionTitle(editableText.cashFlowFinancingSection || "Cash flows from financing activities");
    cashFlowData.financingActivities.activities.forEach((activity: any, index: number) => {
      const label = editableText[`cashFlowFinancingActivityName_${index}`] || String(activity.name || `Financing activity ${index + 1}`);
      writeLine(label, financingActivitiesCurrent[index], financingActivitiesPrior[index], { note: noteFor(label) });
    });
    writeLine(
      editableText.cashFlowNetFinancingLabel || "Net cash used in financing activities",
      financingTotalCurrent,
      financingTotalPrior,
      { bold: true, totalBorder: true, showVariance: true }
    );
    row += 1;

    // ── Net movement & closing balances ─────────────────────────────────────
    writeLine(
      editableText.cashFlowNetMovementLabel || "Net increase in cash and cash equivalents",
      netCashFlowCurrent,
      netCashFlowPrior,
      { bold: true, showVariance: true }
    );
    writeLine(
      editableText.cashFlowOpeningBalanceLabel || "Cash and cash equivalents at start of period",
      beginningCashCurrent,
      beginningCashPrior,
      { bold: true }
    );
    writeLine(
      editableText.cashFlowClosingBalanceLabel || "Cash and cash equivalents at end of period",
      endingCashCurrent,
      endingCashPrior,
      { bold: true, doubleBorder: true, note: "13", showVariance: true }
    );
  };

  const addProfitLossDownloadSheet = (workbook: any) => {
    if (!profitLossData) return;

    const ws = workbook.addWorksheet("Statement of Comprehensive Income");
    ws.columns = [{ width: 44 }, { width: 10 }, { width: 20 }, { width: 20 }];

    ws.mergeCells("A1:D1");
    ws.mergeCells("A2:D2");
    ws.mergeCells("A3:D3");
    ws.mergeCells("A5:D5");
    ws.getCell("A1").value =
      editableText.clientName ||
      profitLossData.clientName?.toUpperCase() ||
      project.clientName.toUpperCase();
    ws.getCell("A2").value = editableText.reportTitle || "Financial statements";
    ws.getCell("A3").value =
      editableText.reportPeriod || `For the period ended 31st December ${reportYear}`;
    ws.getCell("A5").value = "Statement of Comprehensive Income";
    ws.getCell("A1").font = { bold: true, size: 14 };
    ws.getCell("A2").font = { italic: true, size: 12 };
    ws.getCell("A3").font = { italic: true, size: 12 };
    ws.getCell("A5").font = { bold: true, size: 13 };

    ws.getCell("B7").value = "Note";
    ws.getCell("C6").value = reportYear;
    ws.getCell("D6").value = comparisonYear;
    ws.getCell("C7").value = "Shs";
    ws.getCell("D7").value = "Shs";
    ["B7", "C6", "D6", "C7", "D7"].forEach((cell) => {
      ws.getCell(cell).font = { bold: true };
      ws.getCell(cell).alignment = { horizontal: "center" };
    });

    const amountFmt = '#,##0;(#,##0);"-"';
    const setLine = (
      row: number,
      label: string,
      note: string,
      current: number,
      prior: number,
      bold = false
    ) => {
      ws.getCell(`A${row}`).value = label;
      ws.getCell(`B${row}`).value = note;
      ws.getCell(`C${row}`).value = current;
      ws.getCell(`D${row}`).value = prior;
      ws.getCell(`C${row}`).numFmt = amountFmt;
      ws.getCell(`D${row}`).numFmt = amountFmt;
      ws.getCell(`C${row}`).alignment = { horizontal: "right" };
      ws.getCell(`D${row}`).alignment = { horizontal: "right" };
      if (bold) {
        ws.getCell(`A${row}`).font = { bold: true };
        ws.getCell(`C${row}`).font = { bold: true };
        ws.getCell(`D${row}`).font = { bold: true };
      }
    };

    const accountKey = (a: any) => String(a.id || a._id || "");
    const priorFor = (category: string, accounts: any[]) =>
      accounts.reduce((sum, a) => {
        const id = accountKey(a);
        if (!id) return sum;
        return sum + Number(comparisonYearData[`pl_${category}_${id}`] ?? 0);
      }, 0);

    const revenueAccounts = profitLossData.revenue.accounts || [];
    const otherIncomeAccounts = revenueAccounts.filter((a: any) =>
      String(a.name || "").toLowerCase().includes("other")
    );
    const coreRevenueAccounts =
      otherIncomeAccounts.length > 0
        ? revenueAccounts.filter((a: any) => !String(a.name || "").toLowerCase().includes("other"))
        : revenueAccounts;

    const revenueCurrent = coreRevenueAccounts.reduce((sum: number, a: any) => sum + toNumber(a.amount), 0);
    const otherIncomeCurrent = otherIncomeAccounts.reduce((sum: number, a: any) => sum + toNumber(a.amount), 0);
    const operatingCurrent = profitLossData.operatingExpenses.accounts.reduce(
      (sum: number, a: any) => sum + toNumber(a.amount),
      0
    );
    const administrativeCurrent = profitLossData.administrativeExpenses.accounts.reduce(
      (sum: number, a: any) => sum + toNumber(a.amount),
      0
    );
    const establishmentCurrent = profitLossData.financeExpenses.accounts.reduce(
      (sum: number, a: any) => sum + toNumber(a.amount),
      0
    );
    const taxExpenseCurrent = Number(comparisonYearData["pl_tax_expense_current"] ?? 0);

    const revenuePrior = priorFor("revenue", coreRevenueAccounts);
    const otherIncomePrior = priorFor("revenue", otherIncomeAccounts);
    const operatingPrior = priorFor("operating_expense", profitLossData.operatingExpenses.accounts);
    const administrativePrior = priorFor(
      "administrative_expense",
      profitLossData.administrativeExpenses.accounts
    );
    const establishmentPrior = priorFor("finance_expense", profitLossData.financeExpenses.accounts);
    const taxExpensePrior = Number(comparisonYearData["pl_tax_expense_prior"] ?? 0);

    const profitBeforeTaxCurrent =
      revenueCurrent + otherIncomeCurrent - operatingCurrent - administrativeCurrent - establishmentCurrent;
    const profitBeforeTaxPrior =
      revenuePrior + otherIncomePrior - operatingPrior - administrativePrior - establishmentPrior;
    const netProfitCurrent = profitBeforeTaxCurrent - taxExpenseCurrent;
    const netProfitPrior = profitBeforeTaxPrior - taxExpensePrior;

    setLine(10, "Revenue", "4", revenueCurrent, revenuePrior);
    setLine(12, "Other income", "5", otherIncomeCurrent, otherIncomePrior, true);
    setLine(14, "Operating expenses", "", -operatingCurrent, -operatingPrior);
    setLine(16, "Administrative expenses", "", -administrativeCurrent, -administrativePrior);
    setLine(18, "Establishment expenses", "", -establishmentCurrent, -establishmentPrior);
    setLine(20, "Profit before tax", "6", profitBeforeTaxCurrent, profitBeforeTaxPrior, true);
    setLine(22, "Tax expense", "7", -taxExpenseCurrent, -taxExpensePrior, true);
    setLine(24, "Net profit for the period", "", netProfitCurrent, netProfitPrior, true);
  };

  const addBalanceSheetDownloadSheet = (workbook: any) => {
    const ws = workbook.addWorksheet("Statement of Financial Position");
    ws.columns = [{ width: 44 }, { width: 10 }, { width: 20 }, { width: 20 }];

    ws.mergeCells("A1:D1");
    ws.mergeCells("A2:D2");
    ws.mergeCells("A3:D3");
    ws.mergeCells("A5:D5");
    ws.getCell("A1").value =
      editableText.balanceSheetClientName ||
      balanceSheetData?.clientName?.toUpperCase() ||
      project.clientName.toUpperCase();
    ws.getCell("A2").value = editableText.balanceSheetReportTitle || "Financial statements";
    ws.getCell("A3").value =
      editableText.balanceSheetAsAt || `For the period ended 31st December ${reportYear}`;
    ws.getCell("A5").value = "Statement of Financial Position";
    ws.getCell("A1").font = { bold: true, size: 14 };
    ws.getCell("A2").font = { italic: true, size: 12 };
    ws.getCell("A3").font = { italic: true, size: 12 };
    ws.getCell("A5").font = { bold: true, size: 13 };

    ws.getCell("B7").value = "Note";
    ws.getCell("C6").value = reportYear;
    ws.getCell("D6").value = comparisonYear;
    ws.getCell("C7").value = "Shs";
    ws.getCell("D7").value = "Shs";
    ["B7", "C6", "D6", "C7", "D7"].forEach((cell) => {
      ws.getCell(cell).font = { bold: true };
      ws.getCell(cell).alignment = { horizontal: "center" };
    });

    const amountFmt = '#,##0;(#,##0);"-"';
    const setLine = (
      row: number,
      label: string,
      note: string,
      current: number | string,
      prior: number | string,
      bold = false
    ) => {
      ws.getCell(`A${row}`).value = label;
      ws.getCell(`B${row}`).value = note;
      ws.getCell(`C${row}`).value = current;
      ws.getCell(`D${row}`).value = prior;
      if (typeof current === "number") ws.getCell(`C${row}`).numFmt = amountFmt;
      if (typeof prior === "number") ws.getCell(`D${row}`).numFmt = amountFmt;
      ws.getCell(`C${row}`).alignment = { horizontal: "right" };
      ws.getCell(`D${row}`).alignment = { horizontal: "right" };
      if (bold) {
        ws.getCell(`A${row}`).font = { bold: true };
        ws.getCell(`C${row}`).font = { bold: true };
        ws.getCell(`D${row}`).font = { bold: true };
      }
    };

    const shareCapitalCurrent = statementOfEquityMatrix?.current.endShare ?? 0;
    const shareCapitalPrior = statementOfEquityMatrix?.prior.endShare ?? 0;
    const retainedCurrent = statementOfEquityMatrix?.current.endRetained ?? 0;
    const retainedPrior = statementOfEquityMatrix?.prior.endRetained ?? 0;
    const shareholdersFundsCurrent = shareCapitalCurrent + retainedCurrent;
    const shareholdersFundsPrior = shareCapitalPrior + retainedPrior;

    ws.getCell("A9").value = "CAPITAL EMPLOYED";
    ws.getCell("A9").font = { bold: true, size: 12 };
    setLine(10, "Share capital", "8", shareCapitalCurrent, shareCapitalPrior);
    setLine(11, "Retained earnings", "", retainedCurrent, retainedPrior);
    setLine(12, "Shareholders' funds", "", shareholdersFundsCurrent, shareholdersFundsPrior, true);

    ws.getCell("A14").value = "REPRESENTED BY";
    ws.getCell("A14").font = { bold: true, size: 12 };
    ws.getCell("A16").value = "Current assets";
    ws.getCell("A16").font = { bold: true, size: 12 };

    let row = 17;
    assetStatementEntries.forEach((entry: any, index: number) => {
      setLine(
        row + index,
        String(entry.accountName || entry.accountCode || "Asset"),
        String(entry.accountCode || index + 9),
        Number(entry.adjustedDebit || 0) - Number(entry.adjustedCredit || 0),
        Number(getBalanceSheetPriorValue(entry, "asset"))
      );
    });
    row += assetStatementEntries.length;
    const currentAssetsCurrentYear = assetStatementEntries.reduce(
      (sum, entry) => sum + (Number(entry.adjustedDebit || 0) - Number(entry.adjustedCredit || 0)),
      0
    );
    const currentAssetsPriorYear = assetStatementEntries.reduce(
      (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "asset")),
      0
    );
    setLine(row, "", "", currentAssetsCurrentYear, currentAssetsPriorYear, true);

    row += 2;
    ws.getCell(`A${row}`).value = "Current liabilities";
    ws.getCell(`A${row}`).font = { bold: true, size: 12 };
    row += 1;
    liabilityStatementEntries.forEach((entry: any, index: number) => {
      setLine(
        row + index,
        String(entry.accountName || entry.accountCode || "Liability"),
        String(entry.accountCode || index + 12),
        Number(entry.adjustedCredit || 0) - Number(entry.adjustedDebit || 0),
        Number(getBalanceSheetPriorValue(entry, "liability"))
      );
    });
    row += liabilityStatementEntries.length;
    const currentLiabilitiesCurrentYear = liabilityStatementEntries.reduce(
      (sum, entry) => sum + (Number(entry.adjustedCredit || 0) - Number(entry.adjustedDebit || 0)),
      0
    );
    const currentLiabilitiesPriorYear = liabilityStatementEntries.reduce(
      (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "liability")),
      0
    );
    setLine(row, "Total Liabilities", "", currentLiabilitiesCurrentYear, currentLiabilitiesPriorYear, true);

    // Equity section
    if (equityStatementEntries.length > 0) {
      row += 2;
      ws.getCell(`A${row}`).value = "Equity";
      ws.getCell(`A${row}`).font = { bold: true, size: 12 };
      row += 1;
      equityStatementEntries.forEach((entry: any, index: number) => {
        setLine(
          row + index,
          String(entry.accountName || entry.accountCode || "Equity"),
          String(entry.accountCode || ""),
          Number(entry.adjustedCredit || 0) - Number(entry.adjustedDebit || 0),
          Number(getBalanceSheetPriorValue(entry, "equity"))
        );
      });
      row += equityStatementEntries.length;
      const currentEquityCurrentYear = equityStatementEntries.reduce(
        (sum, entry) => sum + (Number(entry.adjustedCredit || 0) - Number(entry.adjustedDebit || 0)),
        0
      );
      const currentEquityPriorYear = equityStatementEntries.reduce(
        (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "equity")),
        0
      );
      setLine(row, "Total Equity", "", currentEquityCurrentYear, currentEquityPriorYear, true);
      row += 2;
      setLine(
        row,
        "Total Liabilities & Equity",
        "",
        currentLiabilitiesCurrentYear + currentEquityCurrentYear,
        currentLiabilitiesPriorYear + currentEquityPriorYear,
        true
      );
    } else {
      row += 2;
      setLine(
        row,
        "Net current assets",
        "",
        currentAssetsCurrentYear - currentLiabilitiesCurrentYear,
        currentAssetsPriorYear - currentLiabilitiesPriorYear,
        true
      );
      row += 2;
      setLine(row, "", "", shareholdersFundsCurrent, shareholdersFundsPrior, true);
    }
  };

  const handleDownloadConsolidatedWorkbook = async () => {
    if (
      !workingTrialBalanceData ||
      !profitLossData ||
      !balanceSheetData ||
      !cashFlowData ||
      !statementOfEquityData ||
      !auditSummaryData
    ) {
      toast.error("Please wait for all report data to load first");
      return;
    }

    setIsExcelGenerating(true);
    try {
      const Excel = await ensureExcelJs();

      const templateWorkbook = await tryBuildTemplateWorkbook(Excel);
      if (templateWorkbook) {
        await downloadWorkbook(
          templateWorkbook,
          `Audit_Report_${project.clientName.replace(/\s+/g, "_")}_${reportYear}.xlsx`
        );
        toast.success("Template-based consolidated Excel workbook downloaded");
        return;
      }

      // No template file found — proceeding silently with generated workbook

      const workbook = new Excel.Workbook();
      workbook.creator = "Audit Platform";
      workbook.created = new Date();

      addCoverDownloadSheet(workbook, "Cover");
      addContentsDownloadSheet(workbook, "Contents");
      addCompanyInfoDownloadSheet(workbook, "Company Info");
      addNarrativeSectionsDownloadSheet(
        workbook,
        "Directors Report",
        editableText.directorsReportClientName || project.clientName.toUpperCase(),
        editableText.directorsReportTitle || "DIRECTORS REPORT",
        editableText.directorsReportPeriod || `For the year ended 31st December ${reportYear}`,
        directorsReportSections,
        "Signed on behalf of the Board",
        editableText.directorsReportSignatory || "Director",
        editableText.directorsReportDate || new Date().toLocaleDateString()
      );
      addNarrativeSectionsDownloadSheet(
        workbook,
        "Directors Responsibility",
        editableText.directorsResponsibilityClientName || project.clientName.toUpperCase(),
        editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES",
        editableText.directorsResponsibilityPeriod || `For the year ended 31st December ${reportYear}`,
        directorsResponsibilitySections,
        "Approved by the Board of Directors",
        editableText.directorsResponsibilitySignatory || "Director",
        editableText.directorsResponsibilityDate || new Date().toLocaleDateString()
      );
      addNarrativeSectionsDownloadSheet(
        workbook,
        "Auditors Report 1",
        editableText.auditorsReport1ClientName || project.clientName.toUpperCase(),
        editableText.auditorsReport1Title || "AUDITORS REPORT 1",
        editableText.auditorsReport1Period || `For the year ended 31st December ${reportYear}`,
        auditorsReport1Sections,
        "Signed by Independent Auditor",
        editableText.auditorsReport1Signatory || "Independent Auditor",
        editableText.auditorsReport1Date || new Date().toLocaleDateString()
      );
      addNarrativeSectionsDownloadSheet(
        workbook,
        "Auditors Report 2",
        editableText.auditorsReport2ClientName || project.clientName.toUpperCase(),
        editableText.auditorsReport2Title || "AUDITORS REPORT 2",
        editableText.auditorsReport2Period || `For the year ended 31st December ${reportYear}`,
        auditorsReport2Sections,
        "Signed by Independent Auditor",
        editableText.auditorsReport2Signatory || "Independent Auditor",
        editableText.auditorsReport2Date || new Date().toLocaleDateString()
      );

      addProfitLossDownloadSheet(workbook);

      addBalanceSheetDownloadSheet(workbook);

      if (statementOfEquityMatrix) {
        const ws = workbook.addWorksheet("Statement of Equity");
        ws.columns = [{ width: 42 }, { width: 18 }, { width: 22 }, { width: 22 }];
        ws.mergeCells("A1:D1");
        ws.mergeCells("A2:D2");
        ws.mergeCells("A3:D3");
        ws.mergeCells("A5:D5");
        ws.getCell("A1").value =
          editableText.statementOfEquityClientName || statementOfEquityData.clientName.toUpperCase();
        ws.getCell("A2").value = editableText.statementOfEquityReportTitle || "Financial statements";
        ws.getCell("A3").value =
          editableText.statementOfEquityPeriod ||
          `For the period ended 31st December ${statementOfEquityReportYear}`;
        ws.getCell("A5").value = editableText.statementOfEquityTitle || "Statement of Changes in Equity";
        ws.getCell("A1").font = { bold: true, size: 14 };
        ws.getCell("A2").font = { italic: true, size: 12 };
        ws.getCell("A3").font = { italic: true, size: 12 };
        ws.getCell("A5").font = { bold: true, size: 13 };
        ws.getCell("B7").value = "Share capital";
        ws.getCell("C7").value = "Retained earnings";
        ws.getCell("D7").value = "Total";
        ws.getCell("B8").value = "Shs";
        ws.getCell("C8").value = "Shs";
        ws.getCell("D8").value = "Shs";
        ["B7", "C7", "D7", "B8", "C8", "D8"].forEach((cell) => {
          ws.getCell(cell).font = { bold: true };
          ws.getCell(cell).alignment = { horizontal: "center" };
        });
        const numFmt = '#,##0;(#,##0);"-"';
        const setNumeric = (cell: string, value: number | string, bold = false) => {
          ws.getCell(cell).value = value;
          ws.getCell(cell).alignment = { horizontal: "right" };
          if (typeof value === "number") ws.getCell(cell).numFmt = numFmt;
          if (bold) ws.getCell(cell).font = { bold: true };
        };
        ws.mergeCells("A10:D10");
        ws.getCell("A10").value = `Period ended 31st December ${statementOfEquityReportYear}`;
        ws.getCell("A10").font = { bold: true, size: 12 };
        ws.getCell("A12").value = "At the start of the year";
        setNumeric("B12", statementOfEquityMatrix.current.startShare);
        setNumeric("C12", statementOfEquityMatrix.current.startRetained);
        setNumeric("D12", statementOfEquityMatrix.current.startTotal);
        ws.getCell("A14").value = "Profit for the year";
        setNumeric("B14", statementOfEquityMatrix.current.profitShare);
        setNumeric("C14", statementOfEquityMatrix.current.profitRetained);
        setNumeric(
          "D14",
          statementOfEquityMatrix.current.profitShare + statementOfEquityMatrix.current.profitRetained
        );
        ws.getCell("A16").value = "Interim dividends paid";
        setNumeric("B16", statementOfEquityMatrix.current.dividendsShare);
        setNumeric("C16", statementOfEquityMatrix.current.dividendsRetained);
        setNumeric(
          "D16",
          statementOfEquityMatrix.current.dividendsShare +
            statementOfEquityMatrix.current.dividendsRetained
        );
        ws.getCell("A18").value = "At end of period";
        ws.getCell("A18").font = { bold: true };
        setNumeric("B18", statementOfEquityMatrix.current.endShare, true);
        setNumeric("C18", statementOfEquityMatrix.current.endRetained, true);
        setNumeric("D18", statementOfEquityMatrix.current.endTotal, true);
        ws.mergeCells("A20:D20");
        ws.getCell("A20").value = `Period ended 31st December ${statementOfEquityPriorYear}`;
        ws.getCell("A20").font = { bold: true, size: 12 };
        ws.getCell("A22").value = "Issued during the year";
        setNumeric("B22", statementOfEquityMatrix.prior.issuedShare);
        setNumeric("C22", statementOfEquityMatrix.prior.issuedRetained);
        setNumeric(
          "D22",
          statementOfEquityMatrix.prior.issuedShare + statementOfEquityMatrix.prior.issuedRetained
        );
        ws.getCell("A24").value = "Profit for the year";
        setNumeric("B24", statementOfEquityMatrix.prior.profitShare);
        setNumeric("C24", statementOfEquityMatrix.prior.profitRetained);
        setNumeric(
          "D24",
          statementOfEquityMatrix.prior.profitShare + statementOfEquityMatrix.prior.profitRetained
        );
        ws.getCell("A26").value = "Interim dividends paid";
        setNumeric("B26", statementOfEquityMatrix.prior.dividendsShare);
        setNumeric("C26", statementOfEquityMatrix.prior.dividendsRetained);
        setNumeric(
          "D26",
          statementOfEquityMatrix.prior.dividendsShare +
            statementOfEquityMatrix.prior.dividendsRetained
        );
        ws.getCell("A28").value = "At end of period";
        ws.getCell("A28").font = { bold: true };
        setNumeric("B28", statementOfEquityMatrix.prior.endShare, true);
        setNumeric("C28", statementOfEquityMatrix.prior.endRetained, true);
        setNumeric("D28", statementOfEquityMatrix.prior.endTotal, true);
      } else {
        const equityRows: Array<Array<string | number>> = [];
        statementOfEquityData.equityByClass.forEach((equityClass: any) => {
          equityClass.entries.forEach((entry: any) => {
            equityRows.push([
              String(equityClass.class || "Equity"),
              `${entry.subClass || ""}: ${entry.accountName || ""}`,
              String(entry.refNumber1 || ""),
              toNumber(entry.unadjustedTB),
              toNumber(entry.auditedTB ?? entry.unadjustedTB),
            ]);
          });
        });
        addSimpleReportSheet(
          workbook,
          "Statement of Equity",
          ["Class", "Sub-class / Account", "Note", "Opening Balance", "Closing Balance"],
          equityRows,
          [4, 5]
        );
      }

      addCashFlowDownloadSheet(workbook, "Cash Flow Statement");
      addSimpleNarrativeNoteSheet(
        workbook,
        "Note 1",
        editableText.note1ClientName || project.clientName.toUpperCase(),
        editableText.note1ReportTitle || "Financial statements",
        editableText.note1Period || `For the period ended 31st December ${reportYear}`,
        editableText.note1Heading || "NOTE 1: SIGNIFICANT ACCOUNTING POLICIES",
        note1Sections
      );
      addSimpleNarrativeNoteSheet(
        workbook,
        "Note 2",
        editableText.note2ClientName || project.clientName.toUpperCase(),
        editableText.note2ReportTitle || "Financial statements",
        editableText.note2Period || `For the period ended 31st December ${reportYear}`,
        editableText.note2Heading || "NOTE 2: PROPERTY, PLANT AND EQUIPMENT",
        note2Sections
      );
      addAmountNotesDownloadSheet(
        workbook,
        "Note 2 - 5",
        editableText.note25ClientName || project.clientName.toUpperCase(),
        editableText.note25ReportTitle || "Annual report and financial statements",
        editableText.note25Period || `For the period ended 31st December ${reportYear}`,
        editableText.note25Heading || "NOTES (CONTINUED)",
        note25Sections
      );
      addAmountNotesDownloadSheet(
        workbook,
        "Note 6 - 8",
        editableText.note68ClientName || project.clientName.toUpperCase(),
        editableText.note68ReportTitle || "Annual report and financial statements",
        editableText.note68Period || `For the period ended 31st December ${reportYear}`,
        editableText.note68Heading || "NOTES (CONTINUED)",
        note68Sections
      );
      addAmountNotesDownloadSheet(
        workbook,
        "Note 9 - 11",
        editableText.note911ClientName || project.clientName.toUpperCase(),
        editableText.note911ReportTitle || "Annual report and financial statements",
        editableText.note911Period || `For the period ended 31st December ${reportYear}`,
        "",
        note911Sections
      );
      addAmountNotesDownloadSheet(
        workbook,
        "Note 12 - 13",
        editableText.note1213ClientName || project.clientName.toUpperCase(),
        editableText.note1213ReportTitle || "Annual report and financial statements",
        editableText.note1213Period || `For the period ended 31st December ${reportYear}`,
        "",
        note1213Sections
      );
      addOperatingExpensesDownloadSheet(workbook, "Operating Expenses");
      addTaxCompDownloadSheet(workbook, "Tax Comp");
      addTbAxumSheet(workbook, "TB Axum", buildTbAxumRows());
      addJournalsDownloadSheet(workbook, "Journals");
      addOpeningBalTestDownloadSheet(workbook, "Opening Bal Test");
      const revenueExpenseRows = [
        ...revenueCalculatorEntries.map((entry: any) => [
          "Revenue",
          String(entry.accountCode || entry.accountName || ""),
          toNumber(entry.unadjustedDebit),
          toNumber(entry.unadjustedCredit),
          toNumber(entry.adjustedCredit) - toNumber(entry.adjustedDebit),
        ]),
        ...expenseCalculatorEntries.map((entry: any) => [
          "Expenses",
          String(entry.accountCode || entry.accountName || ""),
          toNumber(entry.unadjustedDebit),
          toNumber(entry.unadjustedCredit),
          toNumber(entry.adjustedDebit) - toNumber(entry.adjustedCredit),
        ]),
      ];
      addSimpleReportSheet(
        workbook,
        "Revenue Expense Calc",
        ["Class", "Sub-class / Account", "Unadjusted Dr", "Unadjusted Cr", "Total"],
        revenueExpenseRows,
        [3, 4, 5]
      );

      // ── Audit Summary sheet (fallback path) ────────────────────────────────
      if (auditSummaryData) {
        const summaryWs = workbook.addWorksheet("Audit Summary");
        summaryWs.columns = [
          { width: 40, style: { alignment: { wrapText: true, vertical: "top" } } },
          { width: 22, style: { alignment: { wrapText: true, vertical: "top" } } },
        ];
        summaryWs.mergeCells("A1:B1");
        summaryWs.getCell("A1").value = auditSummaryData.clientName?.toUpperCase() || "";
        summaryWs.getCell("A1").font = { bold: true, size: 14 };
        summaryWs.getCell("A1").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };
        summaryWs.getRow(1).height = 28;

        summaryWs.mergeCells("A2:B2");
        summaryWs.getCell("A2").value = `Audit Period: ${auditSummaryData.auditPeriod || ""}`;
        summaryWs.getCell("A2").font = { italic: true, size: 11 };
        summaryWs.getCell("A2").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };

        summaryWs.mergeCells("A3:B3");
        summaryWs.getCell("A3").value = `Project: ${auditSummaryData.projectName || ""}`;
        summaryWs.getCell("A3").font = { italic: true, size: 11 };
        summaryWs.getCell("A3").alignment = { wrapText: true, vertical: "middle", horizontal: "center" };

        summaryWs.addRow([]);

        const summaryHeaderRow = summaryWs.addRow(["Metric", "Value"]);
        summaryHeaderRow.font = { bold: true };
        summaryHeaderRow.eachCell((cell) => {
          cell.alignment = { wrapText: true, vertical: "top" };
        });

        const summaryMetricRows: Array<[string, string | number]> = [
          ["Total Risks Identified", toNumber(auditSummaryData.summary?.totalRisksIdentified)],
          ["Risks Confirmed", toNumber(auditSummaryData.summary?.totalRisksConfirmed)],
          ["Risks Pending", toNumber(auditSummaryData.summary?.totalRisksPending)],
          ["Total Documents", toNumber(auditSummaryData.summary?.totalDocuments)],
          ["Completed Brainstorming Sessions", toNumber(auditSummaryData.summary?.completedBrainstormingSessions)],
          ["Total Selected Risks", toNumber(auditSummaryData.summary?.totalSelectedRisks)],
          ["Project Status", auditSummaryData.projectStatus || ""],
        ];
        summaryMetricRows.forEach(([label, value]) => {
          const r = summaryWs.addRow([label, value]);
          r.eachCell((cell) => {
            cell.alignment = { wrapText: true, vertical: "top" };
          });
        });

        if (auditSummaryData.identifiedRisks?.length) {
          summaryWs.addRow([]);
          const risksHeaderRow = summaryWs.addRow(["Identified Risks", ""]);
          risksHeaderRow.font = { bold: true };
          risksHeaderRow.eachCell((cell) => {
            cell.alignment = { wrapText: true, vertical: "top" };
          });
          auditSummaryData.identifiedRisks.forEach((risk: any, idx: number) => {
            const r = summaryWs.addRow([`${idx + 1}. ${risk.riskName || risk.name || ""}`, risk.status || ""]);
            r.eachCell((cell) => {
              cell.alignment = { wrapText: true, vertical: "top" };
            });
          });
        }
        // Shade unused cells so only the filled area is visible
        shadeUnusedCells(summaryWs);
      }
      // ── End Audit Summary sheet ─────────────────────────────────────────────

      await downloadWorkbook(
        workbook,
        `Audit_Report_${project.clientName.replace(/\s+/g, "_")}_${reportYear}.xlsx`
      );

      toast.success("Consolidated Excel workbook downloaded");
    } catch (error) {
      console.error(error);
      toast.error("Failed to generate consolidated workbook");
    } finally {
      setIsExcelGenerating(false);
    }
  };

  const handleCompleteAudit = async () => {
    try {
      await updateProjectStatus({
        projectId: project._id,
        status: "completed",
      });
      toast.success("Audit completed successfully!");
      onGoToNextStep?.();
    } catch (error) {
      toast.error("Failed to complete audit");
      console.error(error);
    }
  };

  const handleEditAccount = (account: EditableAccount) => {
    setEditingAccounts(prev => ({
      ...prev,
      [account.id]: {
        ...account,
        isEditing: true,
        tempAmount: account.amount,
        adjustmentNotes: ""
      }
    }));
  };

  const handleSaveAccountEdit = async (accountId: string) => {
    const editingAccount = editingAccounts[accountId];
    if (!editingAccount) return;

    const adjustmentAmount = (editingAccount.tempAmount || 0) - editingAccount.originalAmount;
    
    if (adjustmentAmount === 0) {
      // No change, just exit edit mode
      setEditingAccounts(prev => {
        const newState = { ...prev };
        delete newState[accountId];
        return newState;
      });
      return;
    }

    try {
      await updateProfitLossAdjustment({
        auditProjectId: project._id,
        accountId: accountId as Id<"trialBalanceEntries">,
        adjustmentAmount: Math.abs(adjustmentAmount),
        adjustmentType: adjustmentAmount > 0 ? "debit" : "credit",
        notes: editingAccount.adjustmentNotes,
      });

      toast.success("Account adjustment saved");
      
      // Remove from editing state
      setEditingAccounts(prev => {
        const newState = { ...prev };
        delete newState[accountId];
        return newState;
      });
    } catch (error) {
      toast.error("Failed to save adjustment");
      console.error(error);
    }
  };

  const handleCancelAccountEdit = (accountId: string) => {
    setEditingAccounts(prev => {
      const newState = { ...prev };
      delete newState[accountId];
      return newState;
    });
  };

  const handleReclassifyAccount = async (accountId: string, newType: string) => {
    try {
      await reclassifyAccount({
        auditProjectId: project._id,
        accountId: accountId as Id<"trialBalanceEntries">,
        newAccountType: newType as any,
        notes: `Reclassified for P&L presentation`,
      });

      toast.success("Account reclassified successfully");
    } catch (error) {
      toast.error("Failed to reclassify account");
      console.error(error);
    }
  };

  const handleApplyBalanceSheetAdjustment = async () => {
    if (!balanceAdjustmentAccountId) {
      toast.error("Select an account for the balancing adjustment");
      return;
    }
    const parsedAmount = parseFloat(String(balanceAdjustmentAmount));
    if (!parsedAmount || parsedAmount <= 0 || isNaN(parsedAmount)) {
      toast.error("Enter a valid adjustment amount");
      return;
    }
    if (!trialBalanceEntries) {
      toast.error("Trial balance entries are not loaded yet");
      return;
    }

    const selectedEntry = trialBalanceEntries.find((entry) => entry._id === balanceAdjustmentAccountId);
    if (!selectedEntry) {
      toast.error("Selected account was not found");
      return;
    }

    // Warn if the selected account doesn't classify onto the balance sheet
    const tbEntry = (workingTrialBalanceData?.entries ?? []).find((e: any) => e._id === balanceAdjustmentAccountId);
    if (tbEntry) {
      const bucket = classifyBalanceSheetBucket(tbEntry);
      if (bucket === null) {
        toast.warning(
          `"${selectedEntry.accountName}" is an income/expense account. The adjustment will post to the trial balance but won't be visible on the Balance Sheet.`
        );
      }
    }

    const updatedAdjustmentDebit =
      (selectedEntry.adjustmentDebit || 0) + (balanceAdjustmentSide === "debit" ? parsedAmount : 0);
    const updatedAdjustmentCredit =
      (selectedEntry.adjustmentCredit || 0) + (balanceAdjustmentSide === "credit" ? parsedAmount : 0);
    const systemNote = `Balance sheet adjustment: ${balanceAdjustmentSide.toUpperCase()} ${balanceAdjustmentAmount}`;
    const updatedNotes = [selectedEntry.notes, systemNote, balanceAdjustmentNote.trim() || undefined]
      .filter(Boolean)
      .join(" | ");

    try {
      await updateTrialBalanceEntry({
        entryId: selectedEntry._id,
        accountCode: selectedEntry.accountCode,
        accountName: selectedEntry.accountName,
        debitAmount: selectedEntry.debitAmount,
        creditAmount: selectedEntry.creditAmount,
        adjustmentDebit: updatedAdjustmentDebit,
        adjustmentCredit: updatedAdjustmentCredit,
        lineItem: (selectedEntry as any).lineItem,
        notes: updatedNotes || undefined,
      });

      toast.success("Adjustment posted — the Balance Sheet above has been updated automatically");
      setBalanceAdjustmentAmount("");
      setBalanceAdjustmentNote("");
    } catch (error) {
      toast.error("Failed to post balancing adjustment");
      console.error(error);
    }
  };

  const updateEditingAccount = (accountId: string, field: string, value: any) => {
    setEditingAccounts(prev => ({
      ...prev,
      [accountId]: {
        ...prev[accountId],
        [field]: value
      }
    }));
  };

  const updateEditableText = (key: string, value: string) => {
    setEditableText(prev => ({
      ...prev,
      [key]: value
    }));
  };

  const addCompanyInfoSectionRow = (sectionId: CompanyInfoSectionId) => {
    setCompanyInfoSectionExtraRows((prev) => ({
      ...prev,
      [sectionId]: [...(prev[sectionId] || []), ""],
    }));
  };

  const updateCompanyInfoSectionRow = (
    sectionId: CompanyInfoSectionId,
    rowIndex: number,
    value: string
  ) => {
    setCompanyInfoSectionExtraRows((prev) => {
      const nextRows = [...(prev[sectionId] || [])];
      nextRows[rowIndex] = value;
      return {
        ...prev,
        [sectionId]: nextRows,
      };
    });
  };

  const removeCompanyInfoSectionRow = (sectionId: CompanyInfoSectionId, rowIndex: number) => {
    setCompanyInfoSectionExtraRows((prev) => ({
      ...prev,
      [sectionId]: (prev[sectionId] || []).filter((_, index) => index !== rowIndex),
    }));
  };

  const addDirectorsReportSection = () => {
    setDirectorsReportSections((prev) => [
      ...prev,
      {
        id: `dr_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeDirectorsReportSection = (id: string) => {
    setDirectorsReportSections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateDirectorsReportSectionSubtitle = (id: string, subtitle: string) => {
    setDirectorsReportSections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addDirectorsReportSectionRow = (id: string) => {
    setDirectorsReportSections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateDirectorsReportSectionRow = (id: string, rowIndex: number, value: string) => {
    setDirectorsReportSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeDirectorsReportSectionRow = (id: string, rowIndex: number) => {
    setDirectorsReportSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addDirectorsResponsibilitySection = () => {
    setDirectorsResponsibilitySections((prev) => [
      ...prev,
      {
        id: `drs_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeDirectorsResponsibilitySection = (id: string) => {
    setDirectorsResponsibilitySections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateDirectorsResponsibilitySectionSubtitle = (id: string, subtitle: string) => {
    setDirectorsResponsibilitySections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addDirectorsResponsibilitySectionRow = (id: string) => {
    setDirectorsResponsibilitySections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateDirectorsResponsibilitySectionRow = (id: string, rowIndex: number, value: string) => {
    setDirectorsResponsibilitySections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeDirectorsResponsibilitySectionRow = (id: string, rowIndex: number) => {
    setDirectorsResponsibilitySections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addAuditorsReport1Section = () => {
    setAuditorsReport1Sections((prev) => [
      ...prev,
      {
        id: `ar1_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeAuditorsReport1Section = (id: string) => {
    setAuditorsReport1Sections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateAuditorsReport1SectionSubtitle = (id: string, subtitle: string) => {
    setAuditorsReport1Sections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addAuditorsReport1SectionRow = (id: string) => {
    setAuditorsReport1Sections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateAuditorsReport1SectionRow = (id: string, rowIndex: number, value: string) => {
    setAuditorsReport1Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeAuditorsReport1SectionRow = (id: string, rowIndex: number) => {
    setAuditorsReport1Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addAuditorsReport2Section = () => {
    setAuditorsReport2Sections((prev) => [
      ...prev,
      {
        id: `ar2_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeAuditorsReport2Section = (id: string) => {
    setAuditorsReport2Sections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateAuditorsReport2SectionSubtitle = (id: string, subtitle: string) => {
    setAuditorsReport2Sections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addAuditorsReport2SectionRow = (id: string) => {
    setAuditorsReport2Sections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateAuditorsReport2SectionRow = (id: string, rowIndex: number, value: string) => {
    setAuditorsReport2Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeAuditorsReport2SectionRow = (id: string, rowIndex: number) => {
    setAuditorsReport2Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addNote1Section = () => {
    setNote1Sections((prev) => [
      ...prev,
      {
        id: `note1_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeNote1Section = (id: string) => {
    setNote1Sections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote1SectionSubtitle = (id: string, subtitle: string) => {
    setNote1Sections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addNote1SectionRow = (id: string) => {
    setNote1Sections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateNote1SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote1Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeNote1SectionRow = (id: string, rowIndex: number) => {
    setNote1Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addNote2Section = () => {
    setNote2Sections((prev) => [
      ...prev,
      {
        id: `note2_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Section",
        rows: [""],
      },
    ]);
  };

  const removeNote2Section = (id: string) => {
    setNote2Sections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote2SectionSubtitle = (id: string, subtitle: string) => {
    setNote2Sections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, subtitle } : section))
    );
  };

  const addNote2SectionRow = (id: string) => {
    setNote2Sections((prev) =>
      prev.map((section) =>
        section.id === id ? { ...section, rows: [...section.rows, ""] } : section
      )
    );
  };

  const updateNote2SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote2Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        nextRows[rowIndex] = value;
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeNote2SectionRow = (id: string, rowIndex: number) => {
    setNote2Sections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };


  // ── Manual-edit wrappers: mark flags so TB rebuilds don't overwrite user changes ──
  const setNote25Manual = (updater: any) => { setHasManualNote25Edits(true); setNote25Sections(updater); };
  const setNote68Manual = (updater: any) => { setHasManualNote68Edits(true); setNote68Sections(updater); };
  const setNote911Manual = (updater: any) => { setHasManualNote911Edits(true); setNote911Sections(updater); };
  const setNote1213Manual = (updater: any) => { setHasManualNote1213Edits(true); setNote1213Sections(updater); };
  const setOpExManual = (updater: any) => { setHasManualOperatingExpensesEdits(true); setOperatingExpensesSections(updater); };

  const addNote25Section = () => {
    setNote25Manual((prev) => [
      ...prev,
      {
        id: `note25_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Section",
        showYearColumns: false,
        showShsRow: false,
        rows: [
          {
            id: `note25_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "",
            rowType: "text",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeNote25Section = (id: string) => {
    setNote25Manual((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote25SectionSubtitle = (id: string, subtitle: string) => {
    setNote25Manual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title: subtitle } : section))
    );
  };

  const addNote25SectionRow = (id: string) => {
    setNote25Manual((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `note25_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "text",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateNote25SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote25Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote25SectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setNote25Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote25SectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<Note25Line>
  ) => {
    setNote25Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeNote25SectionRow = (id: string, rowIndex: number) => {
    setNote25Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addNote68Section = () => {
    setNote68Manual((prev) => [
      ...prev,
      {
        id: `note68_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Section",
        showYearColumns: false,
        rows: [
          {
            id: `note68_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "New line",
            rowType: "amount",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeNote68Section = (id: string) => {
    setNote68Manual((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote68SectionSubtitle = (id: string, subtitle: string) => {
    setNote68Manual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title: subtitle } : section))
    );
  };

  const addNote68SectionRow = (id: string) => {
    setNote68Manual((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `note68_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "amount",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateNote68SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote68Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote68SectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setNote68Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote68SectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<Note68Line>
  ) => {
    setNote68Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote68SectionColumnLabel = (
    id: string,
    field: "currentColumnLabel" | "previousColumnLabel",
    value: string
  ) => {
    setNote68Manual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, [field]: value } : section))
    );
  };

  const removeNote68SectionRow = (id: string, rowIndex: number) => {
    setNote68Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addNote911Section = () => {
    setNote911Manual((prev) => [
      ...prev,
      {
        id: `note911_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Section",
        showYearColumns: false,
        rows: [
          {
            id: `note911_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "New line",
            rowType: "amount",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeNote911Section = (id: string) => {
    setNote911Manual((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote911SectionSubtitle = (id: string, subtitle: string) => {
    setNote911Manual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title: subtitle } : section))
    );
  };

  const addNote911SectionRow = (id: string) => {
    setNote911Manual((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `note911_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "amount",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateNote911SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote911Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote911SectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setNote911Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote911SectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<Note911Line>
  ) => {
    setNote911Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeNote911SectionRow = (id: string, rowIndex: number) => {
    setNote911Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addNote1213Section = () => {
    setNote1213Manual((prev) => [
      ...prev,
      {
        id: `note1213_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Section",
        showYearColumns: false,
        rows: [
          {
            id: `note1213_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "New line",
            rowType: "amount",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeNote1213Section = (id: string) => {
    setNote1213Manual((prev) => prev.filter((section) => section.id !== id));
  };

  const updateNote1213SectionSubtitle = (id: string, subtitle: string) => {
    setNote1213Manual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title: subtitle } : section))
    );
  };

  const addNote1213SectionRow = (id: string) => {
    setNote1213Manual((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `note1213_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "amount",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateNote1213SectionRow = (id: string, rowIndex: number, value: string) => {
    setNote1213Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote1213SectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setNote1213Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateNote1213SectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<Note1213Line>
  ) => {
    setNote1213Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeNote1213SectionRow = (id: string, rowIndex: number) => {
    setNote1213Manual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addOperatingExpensesSection = () => {
    setOpExManual((prev) => [
      ...prev,
      {
        id: `operating_expenses_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "NEW SECTION",
        rows: [
          {
            id: `operating_expenses_line_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "New line",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeOperatingExpensesSection = (id: string) => {
    setOpExManual((prev) => prev.filter((section) => section.id !== id));
  };

  const updateOperatingExpensesSectionSubtitle = (id: string, subtitle: string) => {
    setOpExManual((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title: subtitle } : section))
    );
  };

  const addOperatingExpensesSectionRow = (id: string) => {
    setOpExManual((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `operating_expenses_line_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateOperatingExpensesSectionRow = (id: string, rowIndex: number, value: string) => {
    setOpExManual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateOperatingExpensesSectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setOpExManual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeOperatingExpensesSectionRow = (id: string, rowIndex: number) => {
    setOpExManual((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addTaxCompSection = () => {
    setTaxCompSections((prev) => [
      ...prev,
      {
        id: `tax_comp_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "NEW TAX SECTION",
        showYearColumns: true,
        showShsRow: true,
        rows: [
          {
            id: `tax_comp_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "New line",
            rowType: "amount",
            currentAmount: null,
            previousAmount: null,
          },
        ],
      },
    ]);
  };

  const removeTaxCompSection = (id: string) => {
    setTaxCompSections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateTaxCompSectionTitle = (id: string, title: string) => {
    setTaxCompSections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title } : section))
    );
  };

  const addTaxCompSectionRow = (id: string) => {
    setTaxCompSections((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `tax_comp_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "amount",
                  currentAmount: null,
                  previousAmount: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateTaxCompSectionRow = (id: string, rowIndex: number, value: string) => {
    setTaxCompSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateTaxCompSectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "currentAmount" | "previousAmount",
    value: string
  ) => {
    setTaxCompSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateTaxCompSectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<TaxCompLine>
  ) => {
    setTaxCompSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeTaxCompSectionRow = (id: string, rowIndex: number) => {
    setTaxCompSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addJournalSection = () => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) => [
      ...prev,
      {
        id: `journal_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Journal",
        rows: [
          {
            id: `journal_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            label: "",
            rowType: "amount",
            debit: null,
            credit: null,
          },
        ],
      },
    ]);
  };

  const removeJournalSection = (id: string) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateJournalSectionTitle = (id: string, title: string) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title } : section))
    );
  };

  const addJournalSectionRow = (id: string) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `journal_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  label: "",
                  rowType: "amount",
                  debit: null,
                  credit: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateJournalSectionRow = (id: string, rowIndex: number, value: string) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, label: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateJournalSectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "debit" | "credit",
    value: string
  ) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateJournalSectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<JournalLine>
  ) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeJournalSectionRow = (id: string, rowIndex: number) => {
    setHasManualJournalEdits(true);
    setJournalSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addOpeningBalTestSection = () => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) => [
      ...prev,
      {
        id: `opening_bal_test_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        title: "New Opening Balance Section",
        rows: [
          {
            id: `opening_bal_test_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
            code: "",
            label: "",
            rowType: "amount",
            debit: null,
            credit: null,
            initialBalance: null,
            auditedAccounts: null,
            variance: null,
          },
        ],
      },
    ]);
  };

  const removeOpeningBalTestSection = (id: string) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) => prev.filter((section) => section.id !== id));
  };

  const updateOpeningBalTestSectionTitle = (id: string, title: string) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) => (section.id === id ? { ...section, title } : section))
    );
  };

  const addOpeningBalTestSectionRow = (id: string) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) =>
        section.id === id
          ? {
              ...section,
              rows: [
                ...section.rows,
                {
                  id: `opening_bal_test_row_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
                  code: "",
                  label: "",
                  rowType: "amount",
                  debit: null,
                  credit: null,
                  initialBalance: null,
                  auditedAccounts: null,
                  variance: null,
                },
              ],
            }
          : section
      )
    );
  };

  const updateOpeningBalTestSectionRow = (
    id: string,
    rowIndex: number,
    field: "code" | "label",
    value: string
  ) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, [field]: value };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateOpeningBalTestSectionRowAmount = (
    id: string,
    rowIndex: number,
    field: "debit" | "credit" | "initialBalance" | "auditedAccounts" | "variance",
    value: string
  ) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = {
          ...current,
          [field]: value.trim() === "" ? null : Number(value),
        };
        return { ...section, rows: nextRows };
      })
    );
  };

  const updateOpeningBalTestSectionRowMeta = (
    id: string,
    rowIndex: number,
    updates: Partial<OpeningBalTestLine>
  ) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        const nextRows = [...section.rows];
        const current = nextRows[rowIndex];
        if (!current) return section;
        nextRows[rowIndex] = { ...current, ...updates };
        return { ...section, rows: nextRows };
      })
    );
  };

  const removeOpeningBalTestSectionRow = (id: string, rowIndex: number) => {
    setHasManualOpeningBalTestEdits(true);
    setOpeningBalTestSections((prev) =>
      prev.map((section) => {
        if (section.id !== id) return section;
        if (section.rows.length <= 1) return section;
        return { ...section, rows: section.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const addCompanyInfoContext = () => {
    setCompanyInfoContexts((prev) => [
      ...prev,
      {
        id: `ctx_${Date.now()}_${Math.floor(Math.random() * 100000)}`,
        subtitle: "New Sub-title",
        rows: [""],
      },
    ]);
  };

  const removeCompanyInfoContext = (id: string) => {
    setCompanyInfoContexts((prev) => prev.filter((ctx) => ctx.id !== id));
  };

  const updateCompanyInfoContextSubtitle = (id: string, subtitle: string) => {
    setCompanyInfoContexts((prev) =>
      prev.map((ctx) => (ctx.id === id ? { ...ctx, subtitle } : ctx))
    );
  };

  const addCompanyInfoContextRow = (id: string) => {
    setCompanyInfoContexts((prev) =>
      prev.map((ctx) =>
        ctx.id === id ? { ...ctx, rows: [...ctx.rows, ""] } : ctx
      )
    );
  };

  const updateCompanyInfoContextRow = (id: string, rowIndex: number, value: string) => {
    setCompanyInfoContexts((prev) =>
      prev.map((ctx) => {
        if (ctx.id !== id) return ctx;
        const nextRows = [...ctx.rows];
        nextRows[rowIndex] = value;
        return { ...ctx, rows: nextRows };
      })
    );
  };

  const removeCompanyInfoContextRow = (id: string, rowIndex: number) => {
    setCompanyInfoContexts((prev) =>
      prev.map((ctx) => {
        if (ctx.id !== id) return ctx;
        if (ctx.rows.length <= 1) return ctx;
        return { ...ctx, rows: ctx.rows.filter((_, index) => index !== rowIndex) };
      })
    );
  };

  const renderEditableAccountRow = (account: EditableAccount, category: string) => {
    const editingAccount = editingAccounts[account.id];
    const isEditing = editingAccount?.isEditing;
    const displayAmount = isEditing ? (editingAccount.tempAmount || 0) : account.amount;
    const hasAdjustment = account.amount !== account.originalAmount;
    const comparisonKey = `pl_${category}_${account.id}`;

    return (
      <tr key={account.id} className={`border-b ${hasAdjustment ? 'bg-yellow-50' : ''}`}>
        <td className="py-2 px-2">
          <div className="flex items-center gap-2">
            <span className={hasAdjustment ? 'font-medium text-orange-800' : ''}>{account.name}</span>
            {hasAdjustment && (
              <span className="text-xs bg-orange-100 text-orange-800 px-1 rounded">Adjusted</span>
            )}
          </div>
        </td>
        <td className="text-right py-2 px-2">
          {isEditing ? (
            <input
              type="text"

              inputMode="decimal"
              value={editingAccount.tempAmount || ""}
              onChange={(e) => updateEditingAccount(account.id, 'tempAmount', parseFloat(e.target.value) || 0)}
              className="w-24 px-2 py-1 border rounded text-right text-sm"
              step="0.01"
            />
          ) : (
            formatNumber(displayAmount)
          )}
        </td>
        {comparisonYear && (
          <td className="text-right py-2 px-2">
            {isComparisonEditMode ? (
              <input
                type="text"

                inputMode="decimal"
                value={comparisonYearData[comparisonKey] ?? ""}
                onChange={(e) => updateComparisonYearData(comparisonKey, parseFloat(e.target.value) || 0)}
                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                step="0.01"
              />
            ) : comparisonYearData[comparisonKey] !== undefined ? (
              formatNumber(comparisonYearData[comparisonKey])
            ) : (
              "-"
            )}
          </td>
        )}
        {isEditMode && (
          <td className="py-2 px-2">
            {isEditing ? (
              <div className="flex gap-1">
                <input
                  type="text"
                  placeholder="Notes..."
                  value={editingAccount.adjustmentNotes || ''}
                  onChange={(e) => updateEditingAccount(account.id, 'adjustmentNotes', e.target.value)}
                  className="w-20 px-1 py-1 border rounded text-xs"
                />
                <button
                  onClick={() => handleSaveAccountEdit(account.id)}
                  className="text-green-600 hover:text-green-800 text-xs px-1"
                >
                  ✓
                </button>
                <button
                  onClick={() => handleCancelAccountEdit(account.id)}
                  className="text-red-600 hover:text-red-800 text-xs px-1"
                >
                  ✗
                </button>
              </div>
            ) : (
              <div className="flex gap-1">
                <button
                  onClick={() => handleEditAccount(account)}
                  className="text-blue-600 hover:text-blue-800 text-xs px-1"
                >
                  Edit
                </button>
                <select
                  onChange={(e) => {
                    if (e.target.value) {
                      handleReclassifyAccount(account.id, e.target.value);
                      e.target.value = '';
                    }
                  }}
                  className="text-xs border rounded px-1"
                  defaultValue=""
                >
                  <option value="">Move to...</option>
                  <option value="revenue">Revenue</option>
                  <option value="operating_expense">Operating Expenses</option>
                  <option value="administrative_expense">Admin Expenses</option>
                  <option value="asset">Assets</option>
                  <option value="liability">Liabilities</option>
                  <option value="equity">Equity</option>
                </select>
              </div>
            )}
          </td>
        )}
      </tr>
    );
  };

  const updateComparisonYearData = (key: string, value: number) => {
    setComparisonYearData(prev => ({
      ...prev,
      [key]: value
    }));
  };

  const renderComparisonValueCell = (key: string) => {
    if (!comparisonYear) return null;

    return (
      <td className="text-right py-2">
        {isComparisonEditMode ? (
          <input
            type="text"

            inputMode="decimal"
            value={comparisonYearData[key] ?? ""}
            onChange={(e) => updateComparisonYearData(key, parseFloat(e.target.value) || 0)}
            className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
            step="0.01"
          />
        ) : comparisonYearData[key] !== undefined ? (
          formatNumber(comparisonYearData[key])
        ) : (
          "-"
        )}
      </td>
    );
  };

  const getCashFlowEditableValue = (key: string, fallback: number, legacyKey?: string) => {
    if (comparisonYearData[key] !== undefined) return toNumber(comparisonYearData[key]);
    if (legacyKey && comparisonYearData[legacyKey] !== undefined) return toNumber(comparisonYearData[legacyKey]);
    return toNumber(fallback);
  };

  const renderCashFlowAmountCell = (
    key: string,
    fallback: number,
    options?: { className?: string; legacyKey?: string; emptyWhenMissing?: boolean }
  ) => {
    const className = options?.className || "text-right py-2";
    const value = getCashFlowEditableValue(key, fallback, options?.legacyKey);
    const hasInputValue =
      comparisonYearData[key] !== undefined ||
      (options?.legacyKey ? comparisonYearData[options.legacyKey] !== undefined : false);

    if (isCashFlowAmountEditMode) {
      return (
        <td className={className}>
          <input
            type="text"

            inputMode="decimal"
            value={value}
            onChange={(e) => updateComparisonYearData(key, parseFloat(e.target.value) || 0)}
            className="w-28 px-2 py-1 border rounded text-right text-xs bg-green-50"
            step="0.01"
          />
        </td>
      );
    }

    if (options?.emptyWhenMissing && !hasInputValue && fallback === 0) {
      return <td className={className}>-</td>;
    }

    return <td className={className}>{formatCashFlowAmount(value)}</td>;
  };

  const renderProfitLossEditableText = (
    key: string,
    defaultValue: string,
    promptLabel: string,
    className = "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1",
    title = "Click to edit"
  ) => {
    const value = editableText[key] || defaultValue;
    if (!isTextEditMode) return value;

    return (
      <span
        className={className}
        onClick={() => {
          const newText = prompt(promptLabel, value);
          if (newText !== null) updateEditableText(key, newText);
        }}
        title={title}
      >
        {value}
      </span>
    );
  };

  const renderBalanceSheetEditableText = (
    key: string,
    defaultValue: string,
    promptLabel: string,
    className = "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1",
    title = "Click to edit"
  ) => {
    const value = editableText[key] || defaultValue;
    if (!isBalanceSheetTextEditMode) return value;

    return (
      <span
        className={className}
        onClick={() => {
          const newText = prompt(promptLabel, value);
          if (newText !== null) updateEditableText(key, newText);
        }}
        title={title}
      >
        {value}
      </span>
    );
  };

  const renderStatementOfEquityEditableText = (
    key: string,
    defaultValue: string,
    promptLabel: string,
    className = "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1",
    title = "Click to edit"
  ) => {
    const value = editableText[key] || defaultValue;
    if (!isStatementOfEquityTextEditMode) return value;

    return (
      <span
        className={className}
        onClick={() => {
          const newText = prompt(promptLabel, value);
          if (newText !== null) updateEditableText(key, newText);
        }}
        title={title}
      >
        {value}
      </span>
    );
  };

  const calculateAdjustedTotals = (accounts: EditableAccount[]) => {
    return accounts.reduce((total, account) => {
      const editingAccount = editingAccounts[account.id];
      const amount = editingAccount?.isEditing ? (editingAccount.tempAmount || 0) : account.amount;
      return total + amount;
    }, 0);
  };

  const revenueCalculatorEntries = (workingTrialBalanceData?.entries ?? []).filter(
    (entry) =>
      entry.accountType === "revenue" ||
      entry.accountName.toLowerCase().includes("revenue") ||
      entry.accountName.toLowerCase().includes("sales") ||
      entry.accountName.toLowerCase().includes("income")
  );

  const expenseCalculatorEntries = (workingTrialBalanceData?.entries ?? []).filter(
    (entry) =>
      entry.accountType === "operating_expense" ||
      entry.accountType === "administrative_expense" ||
      entry.accountName.toLowerCase().includes("expense") ||
      entry.accountName.toLowerCase().includes("cost") ||
      entry.accountName.toLowerCase().includes("interest") ||
      entry.accountName.toLowerCase().includes("finance")
  );

  const revenueCalculatorTotal = revenueCalculatorEntries.reduce(
    (sum, entry) => sum + (entry.adjustedCredit - entry.adjustedDebit),
    0
  );
  const expenseCalculatorTotal = expenseCalculatorEntries.reduce(
    (sum, entry) => sum + (entry.adjustedDebit - entry.adjustedCredit),
    0
  );
  const revenueExpenseDifference = revenueCalculatorTotal - expenseCalculatorTotal;

  const statementOfEquityTotals = statementOfEquityData
    ? statementOfEquityData.equityByClass.reduce(
        (totals, equityClass: any) => {
          equityClass.entries.forEach((entry: any) => {
            totals.closing += Number(entry.auditedTB ?? entry.unadjustedTB ?? 0);
          });
          return totals;
        },
        { closing: 0 }
      )
    : null;
  const statementOfEquityNetChange = statementOfEquityData
    ? (statementOfEquityTotals?.closing || 0) -
      Number(statementOfEquityData.totalUnadjustedEquity || 0)
    : 0;
  const statementOfEquityReportYear = Number.parseInt(reportYear, 10) || new Date().getFullYear();
  const statementOfEquityPriorYear =
    Number.parseInt(comparisonYear, 10) || statementOfEquityReportYear - 1;
  const statementOfEquityMatrix = statementOfEquityData
    ? (() => {
        const equityClasses = statementOfEquityData.equityByClass || [];
        const sumByClass = (matcher: (normalizedClass: string) => boolean, field: "opening" | "closing") =>
          equityClasses
            .filter((equityClass: any) => matcher(normalizeKey(String(equityClass.class || ""))))
            .reduce((sum: number, equityClass: any) => {
              if (field === "opening") return sum + Number(equityClass.totalUnadjusted || 0);
              return sum + Number(equityClass.totalAudited ?? equityClass.totalUnadjusted ?? 0);
            }, 0);

        const shareOpening = sumByClass(
          (value) =>
            value.includes("sharecapital") || value.includes("stock") || value.includes("paidincapital"),
          "opening"
        );
        const shareClosing = sumByClass(
          (value) =>
            value.includes("sharecapital") || value.includes("stock") || value.includes("paidincapital"),
          "closing"
        );
        const dividendsCurrent = sumByClass((value) => value.includes("dividend"), "closing");
        const totalOpening = Number(statementOfEquityData.totalUnadjustedEquity || 0);
        const retainedOpening = totalOpening - shareOpening;
        const retainedClosingFromData = Number(statementOfEquityTotals?.closing || 0) - shareClosing;
        const profitCurrentDefault = retainedClosingFromData - retainedOpening - dividendsCurrent;

        const currentStartShare = comparisonYearData.soe_current_start_share ?? shareOpening;
        const currentStartRetained =
          comparisonYearData.soe_current_start_retained ?? retainedOpening;
        const currentProfitShare = comparisonYearData.soe_current_profit_share ?? 0;
        const currentProfitRetained =
          comparisonYearData.soe_current_profit_retained ?? profitCurrentDefault;
        const currentDividendsShare = comparisonYearData.soe_current_dividends_share ?? 0;
        const currentDividendsRetained =
          comparisonYearData.soe_current_dividends_retained ?? dividendsCurrent;
        const currentEndShare =
          currentStartShare + currentProfitShare + currentDividendsShare;
        const currentEndRetained =
          currentStartRetained + currentProfitRetained + currentDividendsRetained;
        const currentEndTotal = currentEndShare + currentEndRetained;

        const priorIssuedShare = comparisonYearData.soe_prior_issued_share ?? currentStartShare;
        const priorIssuedRetained = comparisonYearData.soe_prior_issued_retained ?? 0;
        const priorProfitShare = comparisonYearData.soe_prior_profit_share ?? 0;
        const priorProfitRetained =
          comparisonYearData.soe_prior_profit_retained ?? currentStartRetained;
        const priorDividendsShare = comparisonYearData.soe_prior_dividends_share ?? 0;
        const priorDividendsRetained = comparisonYearData.soe_prior_dividends_retained ?? 0;
        const priorEndShare = priorIssuedShare + priorProfitShare + priorDividendsShare;
        const priorEndRetained = priorIssuedRetained + priorProfitRetained + priorDividendsRetained;
        const priorEndTotal = priorEndShare + priorEndRetained;

        return {
          current: {
            startShare: currentStartShare,
            startRetained: currentStartRetained,
            startTotal: currentStartShare + currentStartRetained,
            profitShare: currentProfitShare,
            profitRetained: currentProfitRetained,
            dividendsShare: currentDividendsShare,
            dividendsRetained: currentDividendsRetained,
            endShare: currentEndShare,
            endRetained: currentEndRetained,
            endTotal: currentEndTotal,
          },
          prior: {
            issuedShare: priorIssuedShare,
            issuedRetained: priorIssuedRetained,
            profitShare: priorProfitShare,
            profitRetained: priorProfitRetained,
            dividendsShare: priorDividendsShare,
            dividendsRetained: priorDividendsRetained,
            startShare: 0,
            startRetained: 0,
            startTotal: 0,
            endShare: priorEndShare,
            endRetained: priorEndRetained,
            endTotal: priorEndTotal,
          },
        };
      })()
    : null;
  const statementOfEquityNetMovementDisplay = statementOfEquityMatrix
    ? statementOfEquityMatrix.current.endTotal - statementOfEquityMatrix.current.startTotal
    : statementOfEquityNetChange;

  const balanceSheetStatementEntries = workingTrialBalanceData?.entries ?? [];
  // Returns "asset", "liability", "equity", or null (income/expense — off balance sheet)
  const classifyBalanceSheetBucket = (entry: any): "asset" | "liability" | "equity" | null => {
    const accountType = String(entry.accountType || "").toLowerCase();
    // Income statement accounts — never on balance sheet
    if (
      accountType === "revenue" ||
      accountType === "operating_expense" ||
      accountType === "administrative_expense"
    ) {
      return null;
    }
    if (accountType === "asset" || accountType === "assets") return "asset";
    if (accountType === "liability" || accountType === "liabilities") return "liability";
    if (accountType === "equity") return "equity";

    const accountName = String(entry.accountName || "").toLowerCase();
    const lineItem = String((entry as any).lineItem || "").toLowerCase();
    const accountCode = String(entry.accountCode || "").trim();
    const firstDigit = accountCode.match(/^\d/)?.[0];

    // Code ranges 4–7 are P&L accounts
    if (firstDigit === "4" || firstDigit === "5" || firstDigit === "6" || firstDigit === "7") {
      return null;
    }
    // Code range 3 is typically equity
    if (firstDigit === "3") return "equity";

    // Primary fallback: code ranges used by many TB templates.
    if (firstDigit === "1") return "asset";
    if (firstDigit === "2") return "liability";

    // Secondary fallback: text signals from imported line item or account name.
    if (
      accountName.includes("asset") ||
      accountName.includes("cash") ||
      accountName.includes("receivable") ||
      accountName.includes("inventory") ||
      accountName.includes("prepaid") ||
      accountName.includes("equipment") ||
      accountName.includes("bank") ||
      lineItem.includes("asset")
    ) {
      return "asset";
    }
    if (
      accountName.includes("equity") ||
      accountName.includes("capital") ||
      accountName.includes("retained") ||
      accountName.includes("dividend") ||
      lineItem.includes("equity") ||
      lineItem.includes("capital")
    ) {
      return "equity";
    }
    if (
      accountName.includes("revenue") ||
      accountName.includes("sales") ||
      accountName.includes("income") ||
      accountName.includes("expense") ||
      accountName.includes("cost") ||
      lineItem.includes("revenue") ||
      lineItem.includes("expense")
    ) {
      return null;
    }
    if (
      accountName.includes("liabil") ||
      accountName.includes("payable") ||
      accountName.includes("accrued") ||
      accountName.includes("loan") ||
      accountName.includes("debt") ||
      accountName.includes("tax payable") ||
      lineItem.includes("liabil")
    ) {
      return "liability";
    }

    // Final fallback: balance orientation.
    const adjustedDebit = Number(entry.adjustedDebit || 0);
    const adjustedCredit = Number(entry.adjustedCredit || 0);
    if (adjustedDebit > adjustedCredit) return "asset";
    if (adjustedCredit > adjustedDebit) return "liability";
    return null;
  };

  const assetStatementEntries = balanceSheetStatementEntries.filter(
    (entry) => classifyBalanceSheetBucket(entry) === "asset"
  );
  const liabilityStatementEntries = balanceSheetStatementEntries.filter(
    (entry) => classifyBalanceSheetBucket(entry) === "liability"
  );
  const equityStatementEntries = balanceSheetStatementEntries.filter(
    (entry) => classifyBalanceSheetBucket(entry) === "equity"
  );
  const uncategorizedBalanceSheetEntries = balanceSheetStatementEntries.filter((entry) => {
    return classifyBalanceSheetBucket(entry) === null;
  });

  const adjustedAssetTotal = assetStatementEntries.reduce(
    (sum, entry) => sum + (entry.adjustedDebit - entry.adjustedCredit),
    0
  );
  const adjustedLiabilityTotal = liabilityStatementEntries.reduce(
    (sum, entry) => sum + (entry.adjustedCredit - entry.adjustedDebit),
    0
  );
  const adjustedEquityTotal = equityStatementEntries.reduce(
    (sum, entry) => sum + (entry.adjustedCredit - entry.adjustedDebit),
    0
  );
  const adjustedRightSideTotal = adjustedLiabilityTotal + adjustedEquityTotal;
  const getBalanceSheetPriorValue = (entry: any, side: "asset" | "liability" | "equity") => {
    const key = `bs_prior_${side}_${entry._id}`;
    return comparisonYearData[key] ?? "";
  };
  const priorYearAssetTotal = assetStatementEntries.reduce(
    (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "asset")),
    0
  );
  const priorYearLiabilityTotal = liabilityStatementEntries.reduce(
    (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "liability")),
    0
  );
  const priorYearEquityTotal = equityStatementEntries.reduce(
    (sum, entry) => sum + Number(getBalanceSheetPriorValue(entry, "equity")),
    0
  );
  const priorYearRightSideTotal = priorYearLiabilityTotal + priorYearEquityTotal;
  const priorYearDifference = priorYearAssetTotal - priorYearRightSideTotal;
  const balanceSheetDifference = adjustedAssetTotal - adjustedRightSideTotal;
  const isBalanceSheetBalanced = Math.abs(balanceSheetDifference) < 0.01;
  const balanceSheetDiagnostics: string[] = [];
  if (uncategorizedBalanceSheetEntries.length > 0) {
    balanceSheetDiagnostics.push(
      `${uncategorizedBalanceSheetEntries.length} account(s) are unclassified and excluded from totals.`
    );
  }
  if (!isBalanceSheetBalanced) {
    balanceSheetDiagnostics.push("Assets do not equal Liabilities + Equity based on current classifications.");
  }
  const tabs = [
    { id: "cover", label: "Cover" },
    { id: "contents", label: "Contents" },
    { id: "company_info", label: "Company Info" },
    { id: "directors_report", label: "Directors Report" },
    { id: "directors_responsibility", label: "Directors Responsibility" },
    { id: "auditors_report_1", label: "Auditors Report 1" },
    { id: "auditors_report_2", label: "Auditors Report 2" },
    { id: "profit_loss", label: "Profit & Loss Statement" },
    { id: "balance_sheet", label: "Balance Sheet" },
    { id: "statement_of_equity", label: "Statement of Equity" },
    { id: "cash_flow", label: "Cash Flow Statement" },
    { id: "note_1", label: "Note 1" },
    { id: "note_2", label: "Note 2" },
    { id: "note_2_5", label: "Note 2 - 5" },
    { id: "note_6_8", label: "Note 6 - 8" },
    { id: "note_9_11", label: "Note 9 - 11" },
    { id: "note_12_13", label: "Note 12 - 13" },
    { id: "operating_expenses", label: "Operating Expenses" },
    { id: "tax_comp", label: "Tax Comp" },
    { id: "working_trial_balance", label: "TB Axum" },
    { id: "journals", label: "Journals" },
    { id: "opening_bal_test", label: "Opening Bal Test" },
    { id: "revenue_expense_calculator", label: "Revenue/Expense Calculator" },
    { id: "audit_summary", label: "Audit Summary" },
    { id: "saved_reports", label: "Saved Reports", count: savedReports?.length || 0 },
    { id: "documents", label: "Documents" },
  ];
  const profitLossColumnSpan = 2 + (comparisonYear ? 1 : 0) + (isEditMode ? 1 : 0);

  return (
    <div className="p-6">
      <div className="mb-6">
        <h2 className="text-xl font-semibold text-gray-900 mb-2">
          Step 5: Reporting
        </h2>
        <p className="text-gray-600">
          Generate financial statements, audit reports, and finalize the audit documentation.
        </p>
        <p className="text-xs text-blue-600 mt-1">Reporting step updated successfully.</p>
      </div>

      {/* Tab Navigation */}
      <div className="mb-6">
        <nav className="flex flex-wrap gap-2">
          {tabs.map((tab) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`inline-flex items-center rounded-md border px-3 py-2 font-medium text-sm transition-colors ${
                activeTab === tab.id
                  ? "border-blue-500 bg-blue-50 text-blue-700"
                  : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
              }`}
            >
              {tab.label}
              {tab.count !== undefined && (
                <span
                  className={`ml-2 rounded-full py-0.5 px-2 text-xs ${
                    activeTab === tab.id ? "bg-blue-100 text-blue-700" : "bg-gray-100 text-gray-600"
                  }`}
                >
                  {tab.count}
                </span>
              )}
            </button>
          ))}
        </nav>
      </div>

      {/* Cover Tab */}
      {activeTab === "cover" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Cover Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsCoverTextEditMode(!isCoverTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isCoverTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isCoverTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Cover
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="min-h-[520px] flex flex-col items-center justify-center text-center border rounded-lg p-8 bg-white">
              <h1 className="text-3xl font-bold text-gray-900 tracking-wide mb-8">
                {isCoverTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-2 py-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit cover client name:",
                        editableText.coverClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) {
                        updateEditableText("coverClientName", newText);
                      }
                    }}
                    title="Click to edit cover client name"
                  >
                    {editableText.coverClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.coverClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-xl font-semibold text-gray-800 uppercase mb-6">
                {isCoverTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-2 py-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit cover title:",
                        editableText.coverTitle || "ANNUAL REPORT AND FINANCIAL STATEMENTS"
                      );
                      if (newText !== null) {
                        updateEditableText("coverTitle", newText);
                      }
                    }}
                    title="Click to edit cover title"
                  >
                    {editableText.coverTitle || "ANNUAL REPORT AND FINANCIAL STATEMENTS"}
                  </span>
                ) : (
                  editableText.coverTitle || "ANNUAL REPORT AND FINANCIAL STATEMENTS"
                )}
              </h2>
              <h3 className="text-lg text-gray-700 uppercase">
                {isCoverTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-2 py-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit cover period:",
                        editableText.coverPeriod || `FOR THE PERIOD ENDED 31ST DECEMBER ${reportYear}`
                      );
                      if (newText !== null) {
                        updateEditableText("coverPeriod", newText);
                      }
                    }}
                    title="Click to edit cover period"
                  >
                    {editableText.coverPeriod || `FOR THE PERIOD ENDED 31ST DECEMBER ${reportYear}`}
                  </span>
                ) : (
                  editableText.coverPeriod || `FOR THE PERIOD ENDED 31ST DECEMBER ${reportYear}`
                )}
              </h3>
            </div>
            {isCoverTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click on cover text to edit it directly
              </div>
            )}
          </div>
        </div>
      )}

      {/* Company Info Tab */}
      {activeTab === "company_info" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Company Info Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsCompanyInfoTextEditMode(!isCompanyInfoTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isCompanyInfoTextEditMode ? "bg-purple-600 text-white hover:bg-purple-700" : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isCompanyInfoTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isCompanyInfoTextEditMode && (
                  <button
                    onClick={addCompanyInfoContext}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Sub-title
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Company Info
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isCompanyInfoTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt("Edit company name:", editableText.companyInfoClientName || project.clientName.toUpperCase());
                      if (newText !== null) updateEditableText("companyInfoClientName", newText);
                    }}
                  >
                    {editableText.companyInfoClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.companyInfoClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isCompanyInfoTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt("Edit report title:", editableText.companyInfoReportTitle || "Annual report and financial statements");
                      if (newText !== null) updateEditableText("companyInfoReportTitle", newText);
                    }}
                  >
                    {editableText.companyInfoReportTitle || "Annual report and financial statements"}
                  </span>
                ) : (
                  editableText.companyInfoReportTitle || "Annual report and financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isCompanyInfoTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt("Edit report period:", editableText.companyInfoPeriod || `For the period ended 31st December ${reportYear}`);
                      if (newText !== null) updateEditableText("companyInfoPeriod", newText);
                    }}
                  >
                    {editableText.companyInfoPeriod || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.companyInfoPeriod || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
              <h4 className="text-md font-semibold text-gray-800 mt-3">
                {isCompanyInfoTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt("Edit heading:", editableText.companyInfoHeading || "COMPANY INFORMATION");
                      if (newText !== null) updateEditableText("companyInfoHeading", newText);
                    }}
                  >
                    {editableText.companyInfoHeading || "COMPANY INFORMATION"}
                  </span>
                ) : (
                  editableText.companyInfoHeading || "COMPANY INFORMATION"
                )}
              </h4>
            </div>

            {[
              ["board_of_directors", "Board of directors", ["companyInfoDirector1", "companyInfoDirector2", "companyInfoDirector3", "companyInfoDirector4"], ["JONE DOE", "JANE DOE", "JILLIAN DOE", "JOY DOE"]],
              ["registered_office", "Registered office", ["companyInfoRegOffice1", "companyInfoRegOffice2", "companyInfoRegOffice3", "companyInfoRegOffice4", "companyInfoRegOffice5"], ["Two Rivers International Finance and Innovation Centre,", "North Tower, Second Floor", "Special Economic Zone, Two Rivers, Limuru Road", "P.O.Box 0000- 00101", "Nairobi - Kenya"]],
              ["auditor", "Auditor", ["companyInfoAuditor1", "companyInfoAuditor2", "companyInfoAuditor3", "companyInfoAuditor4", "companyInfoAuditor5"], ["MGN Associates LLP", "Certified Public Accountants", "Gallant Mall, 5th Floor, Suite 4,", "P.O. Box 857- 00606", "Nairobi - Kenya"]],
              ["principal_bankers", "Principal bankers", ["companyInfoBank1", "companyInfoBank2", "companyInfoBank3", "companyInfoBank4", "companyInfoBank5", "companyInfoBank6"], ["KCB Bank", "Nairobi", "Kenya", "NCBA Bank", "Nairobi", "Kenya"]],
            ].map(([sectionId, section, keys, defaults]) => (
              <div key={String(section)} className="grid grid-cols-1 md:grid-cols-5 gap-4 py-3 border-b border-gray-100">
                <div className="md:col-span-2 font-medium text-gray-900">{String(section)}</div>
                <div className="md:col-span-3 text-sm text-gray-700 space-y-1">
                  {(keys as string[]).map((key, idx) => (
                    <div key={key}>
                      {isCompanyInfoTextEditMode ? (
                        <span
                          className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                          onClick={() => {
                            const newText = prompt("Edit company info line:", editableText[key] || (defaults as string[])[idx]);
                            if (newText !== null) updateEditableText(key, newText);
                          }}
                        >
                          {editableText[key] || (defaults as string[])[idx]}
                        </span>
                      ) : (
                        editableText[key] || (defaults as string[])[idx]
                      )}
                    </div>
                  ))}
                  {((companyInfoSectionExtraRows[String(sectionId)] || []) as string[]).map((rowValue, rowIndex) => (
                    <div key={`${String(sectionId)}_extra_${rowIndex}`} className="flex items-center gap-2">
                      {isCompanyInfoTextEditMode ? (
                        <>
                          <input
                            type="text"
                            value={rowValue}
                            onChange={(e) =>
                              updateCompanyInfoSectionRow(
                                String(sectionId) as CompanyInfoSectionId,
                                rowIndex,
                                e.target.value
                              )
                            }
                            className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                            placeholder={`Row ${(keys as string[]).length + rowIndex + 1}`}
                          />
                          <button
                            type="button"
                            onClick={() =>
                              removeCompanyInfoSectionRow(
                                String(sectionId) as CompanyInfoSectionId,
                                rowIndex
                              )
                            }
                            className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                          >
                            Remove
                          </button>
                        </>
                      ) : (
                        <span>{rowValue}</span>
                      )}
                    </div>
                  ))}
                  {isCompanyInfoTextEditMode && (
                    <div>
                      <button
                        type="button"
                        onClick={() => addCompanyInfoSectionRow(String(sectionId) as CompanyInfoSectionId)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                    </div>
                  )}
                </div>
              </div>
            ))}

            {companyInfoContexts.map((ctx) => (
              <div key={ctx.id} className="grid grid-cols-1 md:grid-cols-5 gap-4 py-3 border-b border-gray-100">
                <div className="md:col-span-2 font-medium text-gray-900">
                  {isCompanyInfoTextEditMode ? (
                    <input
                      type="text"
                      value={ctx.subtitle}
                      onChange={(e) => updateCompanyInfoContextSubtitle(ctx.id, e.target.value)}
                      className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                      placeholder="New Sub-title"
                    />
                  ) : (
                    ctx.subtitle || "New Sub-title"
                  )}
                </div>
                <div className="md:col-span-3 text-sm text-gray-700 space-y-2">
                  {ctx.rows.map((rowValue, rowIndex) => (
                    <div key={`${ctx.id}_row_${rowIndex}`} className="flex items-center gap-2">
                      {isCompanyInfoTextEditMode ? (
                        <>
                          <input
                            type="text"
                            value={rowValue}
                            onChange={(e) => updateCompanyInfoContextRow(ctx.id, rowIndex, e.target.value)}
                            className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                            placeholder={`Row ${rowIndex + 1}`}
                          />
                          <button
                            type="button"
                            onClick={() => removeCompanyInfoContextRow(ctx.id, rowIndex)}
                            className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                          >
                            Remove
                          </button>
                        </>
                      ) : (
                        <span>{rowValue}</span>
                      )}
                    </div>
                  ))}
                  {isCompanyInfoTextEditMode && (
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addCompanyInfoContextRow(ctx.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeCompanyInfoContext(ctx.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Sub-title
                      </button>
                    </div>
                  )}
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Directors Report Tab */}
      {activeTab === "directors_report" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Directors Report Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsDirectorsReportTextEditMode(!isDirectorsReportTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isDirectorsReportTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isDirectorsReportTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isDirectorsReportTextEditMode && (
                  <button
                    onClick={addDirectorsReportSection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Directors Report
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isDirectorsReportTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.directorsReportClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("directorsReportClientName", newText);
                    }}
                  >
                    {editableText.directorsReportClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.directorsReportClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md font-semibold text-gray-800">
                {isDirectorsReportTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.directorsReportTitle || "DIRECTORS REPORT"
                      );
                      if (newText !== null) updateEditableText("directorsReportTitle", newText);
                    }}
                  >
                    {editableText.directorsReportTitle || "DIRECTORS REPORT"}
                  </span>
                ) : (
                  editableText.directorsReportTitle || "DIRECTORS REPORT"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isDirectorsReportTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report period:",
                        editableText.directorsReportPeriod || `For the year ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("directorsReportPeriod", newText);
                    }}
                  >
                    {editableText.directorsReportPeriod || `For the year ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.directorsReportPeriod || `For the year ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-4">
              {directorsReportSections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isDirectorsReportTextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) => updateDirectorsReportSectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isDirectorsReportTextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) =>
                                updateDirectorsReportSectionRow(section.id, rowIndex, e.target.value)
                              }
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeDirectorsReportSectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isDirectorsReportTextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addDirectorsReportSectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeDirectorsReportSection(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-8 border-t pt-6">
              <p className="text-sm text-gray-800">
                Signed on behalf of the Board by:
              </p>
              <p className="mt-4 text-sm text-gray-700">
                {isDirectorsReportTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit signatory:",
                        editableText.directorsReportSignatory || "Director"
                      );
                      if (newText !== null) updateEditableText("directorsReportSignatory", newText);
                    }}
                  >
                    {editableText.directorsReportSignatory || "Director"}
                  </span>
                ) : (
                  editableText.directorsReportSignatory || "Director"
                )}
              </p>
              <p className="text-sm text-gray-700 mt-2">
                Date:{" "}
                {isDirectorsReportTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report date:",
                        editableText.directorsReportDate || new Date().toLocaleDateString()
                      );
                      if (newText !== null) updateEditableText("directorsReportDate", newText);
                    }}
                  >
                    {editableText.directorsReportDate || new Date().toLocaleDateString()}
                  </span>
                ) : (
                  editableText.directorsReportDate || new Date().toLocaleDateString()
                )}
              </p>
            </div>

            {isDirectorsReportTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click text or use inputs to edit directors report content.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Directors Responsibility Tab */}
      {activeTab === "directors_responsibility" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Directors Responsibility Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() =>
                    setIsDirectorsResponsibilityTextEditMode(!isDirectorsResponsibilityTextEditMode)
                  }
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isDirectorsResponsibilityTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isDirectorsResponsibilityTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isDirectorsResponsibilityTextEditMode && (
                  <button
                    onClick={addDirectorsResponsibilitySection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Directors Responsibility
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isDirectorsResponsibilityTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.directorsResponsibilityClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) {
                        updateEditableText("directorsResponsibilityClientName", newText);
                      }
                    }}
                  >
                    {editableText.directorsResponsibilityClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.directorsResponsibilityClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md font-semibold text-gray-800">
                {isDirectorsResponsibilityTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES"
                      );
                      if (newText !== null) updateEditableText("directorsResponsibilityTitle", newText);
                    }}
                  >
                    {editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES"}
                  </span>
                ) : (
                  editableText.directorsResponsibilityTitle || "STATEMENT OF DIRECTORS RESPONSIBILITIES"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isDirectorsResponsibilityTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report period:",
                        editableText.directorsResponsibilityPeriod || `For the year ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("directorsResponsibilityPeriod", newText);
                    }}
                  >
                    {editableText.directorsResponsibilityPeriod || `For the year ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.directorsResponsibilityPeriod || `For the year ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-4">
              {directorsResponsibilitySections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isDirectorsResponsibilityTextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) =>
                          updateDirectorsResponsibilitySectionSubtitle(section.id, e.target.value)
                        }
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isDirectorsResponsibilityTextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) =>
                                updateDirectorsResponsibilitySectionRow(section.id, rowIndex, e.target.value)
                              }
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeDirectorsResponsibilitySectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isDirectorsResponsibilityTextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addDirectorsResponsibilitySectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeDirectorsResponsibilitySection(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-8 border-t pt-6">
              <p className="text-sm text-gray-800">Approved by the Board of Directors:</p>
              <p className="mt-4 text-sm text-gray-700">
                {isDirectorsResponsibilityTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit signatory:",
                        editableText.directorsResponsibilitySignatory || "Director"
                      );
                      if (newText !== null) updateEditableText("directorsResponsibilitySignatory", newText);
                    }}
                  >
                    {editableText.directorsResponsibilitySignatory || "Director"}
                  </span>
                ) : (
                  editableText.directorsResponsibilitySignatory || "Director"
                )}
              </p>
              <p className="text-sm text-gray-700 mt-2">
                Date:{" "}
                {isDirectorsResponsibilityTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report date:",
                        editableText.directorsResponsibilityDate || new Date().toLocaleDateString()
                      );
                      if (newText !== null) updateEditableText("directorsResponsibilityDate", newText);
                    }}
                  >
                    {editableText.directorsResponsibilityDate || new Date().toLocaleDateString()}
                  </span>
                ) : (
                  editableText.directorsResponsibilityDate || new Date().toLocaleDateString()
                )}
              </p>
            </div>

            {isDirectorsResponsibilityTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click text or use inputs to edit directors responsibility content.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Auditors Report 1 Tab */}
      {activeTab === "auditors_report_1" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Auditors Report 1 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsAuditorsReport1TextEditMode(!isAuditorsReport1TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isAuditorsReport1TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isAuditorsReport1TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isAuditorsReport1TextEditMode && (
                  <button
                    onClick={addAuditorsReport1Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Auditors Report 1
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isAuditorsReport1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.auditorsReport1ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("auditorsReport1ClientName", newText);
                    }}
                  >
                    {editableText.auditorsReport1ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.auditorsReport1ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md font-semibold text-gray-800">
                {isAuditorsReport1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.auditorsReport1Title || "AUDITORS REPORT 1"
                      );
                      if (newText !== null) updateEditableText("auditorsReport1Title", newText);
                    }}
                  >
                    {editableText.auditorsReport1Title || "AUDITORS REPORT 1"}
                  </span>
                ) : (
                  editableText.auditorsReport1Title || "AUDITORS REPORT 1"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isAuditorsReport1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report period:",
                        editableText.auditorsReport1Period || `For the year ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("auditorsReport1Period", newText);
                    }}
                  >
                    {editableText.auditorsReport1Period || `For the year ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.auditorsReport1Period || `For the year ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-4">
              {auditorsReport1Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isAuditorsReport1TextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) => updateAuditorsReport1SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isAuditorsReport1TextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) =>
                                updateAuditorsReport1SectionRow(section.id, rowIndex, e.target.value)
                              }
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeAuditorsReport1SectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isAuditorsReport1TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addAuditorsReport1SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeAuditorsReport1Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-8 border-t pt-6">
              <p className="text-sm text-gray-800">Signed by Independent Auditor:</p>
              <p className="mt-4 text-sm text-gray-700">
                {isAuditorsReport1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit signatory:",
                        editableText.auditorsReport1Signatory || "Independent Auditor"
                      );
                      if (newText !== null) updateEditableText("auditorsReport1Signatory", newText);
                    }}
                  >
                    {editableText.auditorsReport1Signatory || "Independent Auditor"}
                  </span>
                ) : (
                  editableText.auditorsReport1Signatory || "Independent Auditor"
                )}
              </p>
              <p className="text-sm text-gray-700 mt-2">
                Date:{" "}
                {isAuditorsReport1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report date:",
                        editableText.auditorsReport1Date || new Date().toLocaleDateString()
                      );
                      if (newText !== null) updateEditableText("auditorsReport1Date", newText);
                    }}
                  >
                    {editableText.auditorsReport1Date || new Date().toLocaleDateString()}
                  </span>
                ) : (
                  editableText.auditorsReport1Date || new Date().toLocaleDateString()
                )}
              </p>
            </div>

            {isAuditorsReport1TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click text or use inputs to edit Auditors Report 1 content.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Auditors Report 2 Tab */}
      {activeTab === "auditors_report_2" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Auditors Report 2 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsAuditorsReport2TextEditMode(!isAuditorsReport2TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isAuditorsReport2TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isAuditorsReport2TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isAuditorsReport2TextEditMode && (
                  <button
                    onClick={addAuditorsReport2Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Auditors Report 2
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isAuditorsReport2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.auditorsReport2ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("auditorsReport2ClientName", newText);
                    }}
                  >
                    {editableText.auditorsReport2ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.auditorsReport2ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md font-semibold text-gray-800">
                {isAuditorsReport2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.auditorsReport2Title || "AUDITORS REPORT 2"
                      );
                      if (newText !== null) updateEditableText("auditorsReport2Title", newText);
                    }}
                  >
                    {editableText.auditorsReport2Title || "AUDITORS REPORT 2"}
                  </span>
                ) : (
                  editableText.auditorsReport2Title || "AUDITORS REPORT 2"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isAuditorsReport2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report period:",
                        editableText.auditorsReport2Period || `For the year ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("auditorsReport2Period", newText);
                    }}
                  >
                    {editableText.auditorsReport2Period || `For the year ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.auditorsReport2Period || `For the year ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-4">
              {auditorsReport2Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isAuditorsReport2TextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) => updateAuditorsReport2SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isAuditorsReport2TextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) =>
                                updateAuditorsReport2SectionRow(section.id, rowIndex, e.target.value)
                              }
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeAuditorsReport2SectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isAuditorsReport2TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addAuditorsReport2SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeAuditorsReport2Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="mt-8 border-t pt-6">
              <p className="text-sm text-gray-800">Signed by Independent Auditor:</p>
              <p className="mt-4 text-sm text-gray-700">
                {isAuditorsReport2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit signatory:",
                        editableText.auditorsReport2Signatory || "Independent Auditor"
                      );
                      if (newText !== null) updateEditableText("auditorsReport2Signatory", newText);
                    }}
                  >
                    {editableText.auditorsReport2Signatory || "Independent Auditor"}
                  </span>
                ) : (
                  editableText.auditorsReport2Signatory || "Independent Auditor"
                )}
              </p>
              <p className="text-sm text-gray-700 mt-2">
                Date:{" "}
                {isAuditorsReport2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report date:",
                        editableText.auditorsReport2Date || new Date().toLocaleDateString()
                      );
                      if (newText !== null) updateEditableText("auditorsReport2Date", newText);
                    }}
                  >
                    {editableText.auditorsReport2Date || new Date().toLocaleDateString()}
                  </span>
                ) : (
                  editableText.auditorsReport2Date || new Date().toLocaleDateString()
                )}
              </p>
            </div>

            {isAuditorsReport2TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click text or use inputs to edit Auditors Report 2 content.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Contents Tab */}
      {activeTab === "contents" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Contents Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsContentsTextEditMode(!isContentsTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isContentsTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isContentsTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Contents
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="max-w-3xl mx-auto">
              <div className="text-center mb-8">
                <h1 className="text-xl font-bold text-gray-900">
                  {isContentsTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit client name:", editableText.contentsClientName || project.clientName.toUpperCase());
                        if (newText !== null) updateEditableText("contentsClientName", newText);
                      }}
                    >
                      {editableText.contentsClientName || project.clientName.toUpperCase()}
                    </span>
                  ) : (
                    editableText.contentsClientName || project.clientName.toUpperCase()
                  )}
                </h1>
                <h2 className="text-md text-gray-700">
                  {isContentsTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit report title:", editableText.contentsReportTitle || "Annual report and financial statements");
                        if (newText !== null) updateEditableText("contentsReportTitle", newText);
                      }}
                    >
                      {editableText.contentsReportTitle || "Annual report and financial statements"}
                    </span>
                  ) : (
                    editableText.contentsReportTitle || "Annual report and financial statements"
                  )}
                </h2>
                <h3 className="text-sm text-gray-600">
                  {isContentsTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit report period:", editableText.contentsPeriod || `For the period ended 31st December ${reportYear}`);
                        if (newText !== null) updateEditableText("contentsPeriod", newText);
                      }}
                    >
                      {editableText.contentsPeriod || `For the period ended 31st December ${reportYear}`}
                    </span>
                  ) : (
                    editableText.contentsPeriod || `For the period ended 31st December ${reportYear}`
                  )}
                </h3>
              </div>

              <div className="border rounded-lg p-4">
                <div className="font-semibold text-gray-900 mb-3">
                  {isContentsTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit heading:", editableText.contentsHeading || "Contents");
                        if (newText !== null) updateEditableText("contentsHeading", newText);
                      }}
                    >
                      {editableText.contentsHeading || "Contents"}
                    </span>
                  ) : (
                    editableText.contentsHeading || "Contents"
                  )}
                </div>

                {[
                  ["contentsItem1", "Company Information", "contentsPage1", "1"],
                  ["contentsItem2", "Directors Report", "contentsPage2", "2"],
                  ["contentsItem3", "Statement of Directors Responsibilities", "contentsPage3", "3"],
                  ["contentsItem4", "Independent Auditors Report", "contentsPage4", "4"],
                  ["contentsItem5", "Profit and Loss", "contentsPage5", "5"],
                  ["contentsItem6", "Balance Sheet", "contentsPage6", "6"],
                  ["contentsItem7", "Statement of Changes in Equity", "contentsPage7", "7"],
                  ["contentsItem8", "Cashflow Statement", "contentsPage8", "8"],
                  ["contentsItem9", "Notes to the Financial Statements", "contentsPage9", "9"],
                ].map(([itemKey, itemDefault, pageKey, pageDefault]) => (
                  <div key={itemKey} className="flex justify-between gap-3 py-1 text-sm border-b border-gray-100 last:border-0">
                    <span>
                      {isContentsTextEditMode ? (
                        <span
                          className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                          onClick={() => {
                            const newText = prompt("Edit contents line:", editableText[itemKey] || itemDefault);
                            if (newText !== null) updateEditableText(itemKey, newText);
                          }}
                        >
                          {editableText[itemKey] || itemDefault}
                        </span>
                      ) : (
                        editableText[itemKey] || itemDefault
                      )}
                    </span>
                    <span className="text-gray-700">
                      {isContentsTextEditMode ? (
                        <span
                          className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                          onClick={() => {
                            const newText = prompt("Edit page number:", editableText[pageKey] || pageDefault);
                            if (newText !== null) updateEditableText(pageKey, newText);
                          }}
                        >
                          {editableText[pageKey] || pageDefault}
                        </span>
                      ) : (
                        editableText[pageKey] || pageDefault
                      )}
                    </span>
                  </div>
                ))}
              </div>
            </div>
            {isContentsTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click any contents text to edit it.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Working Trial Balance Tab */}
      {activeTab === "working_trial_balance" && (
        <div className="space-y-6">
          {/* Report Controls */}
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">TB Axum Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Fiscal Year End
                </label>
                <input
                  type="text"
                  value={fiscalYearEnd}
                  onChange={(e) => setFiscalYearEnd(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="June 30, 2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Fund Number
                </label>
                <input
                  type="text"
                  value={fundNumber}
                  onChange={(e) => setFundNumber(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="XXXX"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Fund Type
                </label>
                <input
                  type="text"
                  value={fundType}
                  onChange={(e) => setFundType(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="GENERAL"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Fund Name
                </label>
                <input
                  type="text"
                  value={fundName}
                  onChange={(e) => setFundName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="FUND NAME"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Prepared By
                </label>
                <input
                  type="text"
                  value={preparedBy}
                  onChange={(e) => setPreparedBy(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="AUDITOR NAME"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsWTBTextEditMode(!isWTBTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isWTBTextEditMode 
                      ? 'bg-purple-600 text-white hover:bg-purple-700' 
                      : 'bg-gray-600 text-white hover:bg-gray-700'
                  }`}
                >
                  {isWTBTextEditMode ? 'Exit Text Edit' : 'Text Edit'}
                </button>
                <button
                  onClick={() => setIsWTBPriorYearEditMode(!isWTBPriorYearEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isWTBPriorYearEditMode
                      ? 'bg-green-600 text-white hover:bg-green-700'
                      : 'bg-gray-600 text-white hover:bg-gray-700'
                  }`}
                >
                  {isWTBPriorYearEditMode ? 'Exit Prior Year Edit' : 'Edit Prior Year'}
                </button>
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print TB Axum
                </button>
              </div>
            </div>
            
            {/* Save Report Controls */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Name
                </label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="TB Axum 2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Notes (Optional)
                </label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => handleSaveReport("working_trial_balance", workingTrialBalanceData)}
                  disabled={!customReportName.trim() || !workingTrialBalanceData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
          </div>

          {/* Working Trial Balance Report */}
          {workingTrialBalanceData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-lg font-bold text-gray-900 mb-2">
                  {isWTBTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit organization name:", editableText.organizationName || "AXUM EARTH GLOBAL SEZ LIMITED");
                        if (newText !== null) {
                          updateEditableText("organizationName", newText);
                        }
                      }}
                      title="Click to edit organization name"
                    >
                      {editableText.organizationName || "AXUM EARTH GLOBAL SEZ LIMITED"}
                    </span>
                  ) : (
                    editableText.organizationName || "AXUM EARTH GLOBAL SEZ LIMITED"
                  )}
                </h1>
                <h2 className="text-md font-semibold text-gray-800 mb-1">
                  {isWTBTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit report title:", editableText.wtbReportTitle || "TB AXUM");
                        if (newText !== null) {
                          updateEditableText("wtbReportTitle", newText);
                        }
                      }}
                      title="Click to edit report title"
                    >
                      {editableText.wtbReportTitle || "TB AXUM"}
                    </span>
                  ) : (
                    editableText.wtbReportTitle || "TB AXUM"
                  )}
                </h2>
                <h3 className="text-sm text-gray-700 mb-1">
                  {isWTBTextEditMode ? (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt("Edit fiscal year text:", editableText.wtbFiscalYear || `PERIOD ENDED 31ST DECEMBER ${reportYear}`);
                        if (newText !== null) {
                          updateEditableText("wtbFiscalYear", newText);
                        }
                      }}
                      title="Click to edit fiscal year text"
                    >
                      {editableText.wtbFiscalYear || `PERIOD ENDED 31ST DECEMBER ${reportYear}`}
                    </span>
                  ) : (
                    editableText.wtbFiscalYear || `PERIOD ENDED 31ST DECEMBER ${reportYear}`
                  )}
                </h3>
                <div className="text-sm text-gray-600 mb-4">
                  <div>
                    {isWTBTextEditMode ? (
                      <span
                        className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                        onClick={() => {
                          const newText = prompt("Edit fund info:", editableText.wtbFundInfo || `FUND ${workingTrialBalanceData.fundNumber} (${workingTrialBalanceData.fundType} FUND) ${workingTrialBalanceData.fundName}`);
                          if (newText !== null) {
                            updateEditableText("wtbFundInfo", newText);
                          }
                        }}
                        title="Click to edit fund information"
                      >
                        {editableText.wtbFundInfo || `FUND ${workingTrialBalanceData.fundNumber} (${workingTrialBalanceData.fundType} FUND) ${workingTrialBalanceData.fundName}`}
                      </span>
                    ) : (
                      editableText.wtbFundInfo || `FUND ${workingTrialBalanceData.fundNumber} (${workingTrialBalanceData.fundType} FUND) ${workingTrialBalanceData.fundName}`
                    )}
                  </div>
                  <div>
                    {isWTBTextEditMode ? (
                      <span
                        className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                        onClick={() => {
                          const newText = prompt("Edit prepared by:", editableText.wtbPreparedBy || `PREPARED BY - ${workingTrialBalanceData.preparedBy}`);
                          if (newText !== null) {
                            updateEditableText("wtbPreparedBy", newText);
                          }
                        }}
                        title="Click to edit prepared by"
                      >
                        {editableText.wtbPreparedBy || `PREPARED BY - ${workingTrialBalanceData.preparedBy}`}
                      </span>
                    ) : (
                      editableText.wtbPreparedBy || `PREPARED BY - ${workingTrialBalanceData.preparedBy}`
                    )}
                  </div>
                </div>
                {isWTBTextEditMode && (
                  <div className="mt-2 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                    Text Edit Mode: Click on any text above to edit it directly
                  </div>
                )}
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-xs border-collapse border border-gray-400">
                  <thead>
                    <tr className="bg-gray-100">
                      <th className="border border-gray-400 px-2 py-2 text-center font-semibold" colSpan={10}>
                        TB Axum
                      </th>
                    </tr>
                    <tr className="bg-gray-50">
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">Code</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">Account</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">OBJ</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">DEBIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">CREDIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">Client TB DR/CR</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">JV</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">DEBIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">CREDIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">DR/CR</th>
                    </tr>
                  </thead>
                  <tbody>
                    {workingTrialBalanceData.entries.map((entry, index) => (
                      <tr key={entry._id} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                        <td className="border border-gray-400 px-2 py-1 text-left">{entry.accountCode || ""}</td>
                        <td className="border border-gray-400 px-2 py-1 text-left">
                          {isWTBTextEditMode ? (
                            <input
                              type="text"
                              value={editableText[`wtb_account_${entry._id}`] ?? String(entry.accountName || "")}
                              onChange={(e) => updateEditableText(`wtb_account_${entry._id}`, e.target.value)}
                              className="w-56 px-2 py-1 border rounded text-xs"
                            />
                          ) : (
                            editableText[`wtb_account_${entry._id}`] ?? String(entry.accountName || "")
                          )}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {isWTBPriorYearEditMode ? (
                            <input
                              type="text"

                              inputMode="decimal"
                              value={comparisonYearData[`wtb_obj_${entry._id}`] ?? ""}
                              onChange={(e) =>
                                updateComparisonYearData(
                                  `wtb_obj_${entry._id}`,
                                  parseFloat(e.target.value) || 0
                                )
                              }
                              className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                              step="0.01"
                            />
                          ) : (
                            formatStatementAmount(
                              Number(
                                comparisonYearData[`wtb_obj_${entry._id}`] ?? ""
                              )
                            )
                          )}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {entry.unadjustedDebit !== 0 ? formatStatementAmount(Number(entry.unadjustedDebit || 0)) : ''}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {entry.unadjustedCredit !== 0 ? formatStatementAmount(Number(entry.unadjustedCredit || 0)) : ''}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {formatStatementAmount(toNet(entry.unadjustedDebit, entry.unadjustedCredit))}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-center">
                          {isWTBTextEditMode ? (
                            <input
                              type="text"
                              value={
                                editableText[`wtb_jv_${entry._id}`] ??
                                String(entry.adjustingJournalNumber || entry.accrualJournalNumber || "")
                              }
                              onChange={(e) => updateEditableText(`wtb_jv_${entry._id}`, e.target.value)}
                              className="w-20 px-2 py-1 border rounded text-xs text-center"
                            />
                          ) : (
                            editableText[`wtb_jv_${entry._id}`] ??
                            String(entry.adjustingJournalNumber || entry.accrualJournalNumber || "")
                          )}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {entry.adjustmentDebit !== 0 ? formatStatementAmount(Number(entry.adjustmentDebit || 0)) : ''}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {entry.adjustmentCredit !== 0 ? formatStatementAmount(Number(entry.adjustmentCredit || 0)) : ''}
                        </td>
                        <td className="border border-gray-400 px-2 py-1 text-right">
                          {formatStatementAmount(toNet(entry.adjustedDebit, entry.adjustedCredit))}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="bg-gray-100 font-bold">
                      <td className="border border-gray-400 px-2 py-2 text-left">TOTAL</td>
                      <td className="border border-gray-400 px-2 py-2 text-left"></td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.obj)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.debit)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.credit)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.clientTb)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-center"></td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.jvDr)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.jvCr)}</td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(workingTrialBalanceAxumTotals.finalTb)}</td>
                    </tr>
                  </tfoot>
                </table>
              </div>

              <div className="mt-8 text-sm text-gray-600">
                <p>Generated on: {new Date().toLocaleDateString()}</p>
                <p>Project: {workingTrialBalanceData.projectName}</p>
                {isWTBTextEditMode && (
                  <p className="text-purple-600 font-medium">
                    Note: Text edits are for presentation only and will be saved with the report
                  </p>
                )}
                {isWTBPriorYearEditMode && (
                  <p className="text-green-600 font-medium">
                    Note: OBJ values are editable per row while in prior year edit mode
                  </p>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Journals Tab */}
      {activeTab === "journals" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Journals Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsJournalsTextEditMode(!isJournalsTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isJournalsTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isJournalsTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isJournalsTextEditMode && (
                  <button
                    onClick={addJournalSection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Journal
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Journals
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isJournalsTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit journals title:",
                        editableText.journalsTitle || `PROPOSED JOURNALS-${reportYear}`
                      );
                      if (newText !== null) updateEditableText("journalsTitle", newText);
                    }}
                  >
                    {editableText.journalsTitle || `PROPOSED JOURNALS-${reportYear}`}
                  </span>
                ) : (
                  editableText.journalsTitle || `PROPOSED JOURNALS-${reportYear}`
                )}
              </h1>
            </div>

            <div className="space-y-6">
              {journalSections.map((section) => {
                const debitTotal = section.rows.reduce((sum, row) => sum + Number(row.debit || 0), 0);
                const creditTotal = section.rows.reduce((sum, row) => sum + Number(row.credit || 0), 0);
                return (
                  <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                    <div className="mb-3 font-semibold text-gray-900 text-lg">
                      {isJournalsTextEditMode ? (
                        <input
                          type="text"
                          value={section.title}
                          onChange={(e) => updateJournalSectionTitle(section.id, e.target.value)}
                          className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                          placeholder="Journal number/title"
                        />
                      ) : (
                        section.title
                      )}
                    </div>
                    <table className="min-w-[760px] w-full text-sm text-gray-800">
                      <thead>
                        <tr className="bg-gray-50">
                          <th className="text-left py-2 px-2">Account</th>
                          <th className="text-right py-2 px-2">Debit</th>
                          <th className="text-right py-2 px-2">Credit</th>
                          {isJournalsTextEditMode && <th className="py-2 px-2"></th>}
                        </tr>
                      </thead>
                      <tbody>
                        {section.rows.map((row, rowIndex) => (
                          <tr key={`${section.id}_${row.id}`} className="border-b border-gray-100">
                            <td className="py-2 px-2">
                              {isJournalsTextEditMode ? (
                                <input
                                  type="text"
                                  value={row.label}
                                  onChange={(e) => updateJournalSectionRow(section.id, rowIndex, e.target.value)}
                                  className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                  placeholder={`Line ${rowIndex + 1}`}
                                />
                              ) : (
                                <span>{row.label}</span>
                              )}
                            </td>
                            <td className="text-right py-2 px-2">
                              {row.rowType === "text" ? (
                                ""
                              ) : isJournalsTextEditMode ? (
                                <input
                                  type="text"

                                  inputMode="decimal"
                                  value={row.debit ?? ""}
                                  onChange={(e) =>
                                    updateJournalSectionRowAmount(section.id, rowIndex, "debit", e.target.value)
                                  }
                                  className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                  placeholder="-"
                                />
                              ) : (
                                formatOptionalAmount(row.debit)
                              )}
                            </td>
                            <td className="text-right py-2 px-2">
                              {row.rowType === "text" ? (
                                ""
                              ) : isJournalsTextEditMode ? (
                                <input
                                  type="text"

                                  inputMode="decimal"
                                  value={row.credit ?? ""}
                                  onChange={(e) =>
                                    updateJournalSectionRowAmount(section.id, rowIndex, "credit", e.target.value)
                                  }
                                  className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                  placeholder="-"
                                />
                              ) : (
                                formatOptionalAmount(row.credit)
                              )}
                            </td>
                            {isJournalsTextEditMode && (
                              <td className="py-2 px-2">
                                <div className="flex items-center justify-end gap-2">
                                  <select
                                    value={row.rowType || "amount"}
                                    onChange={(e) =>
                                      updateJournalSectionRowMeta(section.id, rowIndex, {
                                        rowType: e.target.value as "amount" | "text",
                                      })
                                    }
                                    className="text-xs border rounded px-1 py-1"
                                  >
                                    <option value="amount">Amount</option>
                                    <option value="text">Text</option>
                                  </select>
                                  <button
                                    type="button"
                                    onClick={() => removeJournalSectionRow(section.id, rowIndex)}
                                    className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                  >
                                    Remove
                                  </button>
                                </div>
                              </td>
                            )}
                          </tr>
                        ))}
                        <tr className="bg-gray-50 font-semibold">
                          <td className="py-2 px-2">Total</td>
                          <td className="text-right py-2 px-2">{formatOptionalAmount(debitTotal)}</td>
                          <td className="text-right py-2 px-2">{formatOptionalAmount(creditTotal)}</td>
                          {isJournalsTextEditMode && <td className="py-2 px-2"></td>}
                        </tr>
                      </tbody>
                    </table>
                    {isJournalsTextEditMode && (
                      <div className="mt-3 flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => addJournalSectionRow(section.id)}
                          className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                        >
                          Add Row
                        </button>
                        <button
                          type="button"
                          onClick={() => removeJournalSection(section.id)}
                          className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                        >
                          Remove Journal
                        </button>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {/* Opening Bal Test Tab */}
      {activeTab === "opening_bal_test" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Opening Bal Test Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsOpeningBalTestTextEditMode(!isOpeningBalTestTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isOpeningBalTestTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isOpeningBalTestTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isOpeningBalTestTextEditMode && (
                  <button
                    onClick={addOpeningBalTestSection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Opening Bal Test
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isOpeningBalTestTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit opening bal test title:",
                        editableText.openingBalTestTitle || "Initial Balance"
                      );
                      if (newText !== null) updateEditableText("openingBalTestTitle", newText);
                    }}
                  >
                    {editableText.openingBalTestTitle || "Initial Balance"}
                  </span>
                ) : (
                  editableText.openingBalTestTitle || "Initial Balance"
                )}
              </h1>
            </div>

            <div className="space-y-6">
              {openingBalTestSections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-3 font-semibold text-gray-900 text-lg">
                    {isOpeningBalTestTextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateOpeningBalTestSectionTitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>
                  <table className="min-w-[1100px] w-full text-sm text-gray-800">
                    <thead>
                      <tr className="bg-gray-50">
                        <th className="text-left py-2 px-2">Code</th>
                        <th className="text-left py-2 px-2">Account Name</th>
                        <th className="text-right py-2 px-2">Debit</th>
                        <th className="text-right py-2 px-2">Credit</th>
                        <th className="text-right py-2 px-2">Initial Balance</th>
                        <th className="text-right py-2 px-2">Audited Accounts</th>
                        <th className="text-right py-2 px-2">Variance</th>
                        {isOpeningBalTestTextEditMode && <th className="py-2 px-2"></th>}
                      </tr>
                    </thead>
                    <tbody>
                      {section.rows.map((row, rowIndex) => (
                        <tr key={`${section.id}_${row.id}`} className="border-b border-gray-100">
                          <td className="py-2 px-2">
                            {isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"
                                value={row.code}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRow(section.id, rowIndex, "code", e.target.value)
                                }
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder="Code"
                              />
                            ) : (
                              row.code
                            )}
                          </td>
                          <td className="py-2 px-2">
                            {isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"
                                value={row.label}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRow(section.id, rowIndex, "label", e.target.value)
                                }
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder={`Line ${rowIndex + 1}`}
                              />
                            ) : (
                              <span>{row.label}</span>
                            )}
                          </td>
                          <td className="text-right py-2 px-2">
                            {row.rowType === "text" ? (
                              ""
                            ) : isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.debit ?? ""}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRowAmount(section.id, rowIndex, "debit", e.target.value)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.debit)
                            )}
                          </td>
                          <td className="text-right py-2 px-2">
                            {row.rowType === "text" ? (
                              ""
                            ) : isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.credit ?? ""}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRowAmount(section.id, rowIndex, "credit", e.target.value)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.credit)
                            )}
                          </td>
                          <td className="text-right py-2 px-2">
                            {row.rowType === "text" ? (
                              ""
                            ) : isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.initialBalance ?? ""}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRowAmount(section.id, rowIndex, "initialBalance", e.target.value)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.initialBalance)
                            )}
                          </td>
                          <td className="text-right py-2 px-2">
                            {row.rowType === "text" ? (
                              ""
                            ) : isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.auditedAccounts ?? ""}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRowAmount(section.id, rowIndex, "auditedAccounts", e.target.value)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.auditedAccounts)
                            )}
                          </td>
                          <td className="text-right py-2 px-2">
                            {row.rowType === "text" ? (
                              ""
                            ) : isOpeningBalTestTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.variance ?? ""}
                                onChange={(e) =>
                                  updateOpeningBalTestSectionRowAmount(section.id, rowIndex, "variance", e.target.value)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.variance)
                            )}
                          </td>
                          {isOpeningBalTestTextEditMode && (
                            <td className="py-2 px-2">
                              <div className="flex items-center justify-end gap-2">
                                <select
                                  value={row.rowType || "amount"}
                                  onChange={(e) =>
                                    updateOpeningBalTestSectionRowMeta(section.id, rowIndex, {
                                      rowType: e.target.value as "amount" | "text",
                                    })
                                  }
                                  className="text-xs border rounded px-1 py-1"
                                >
                                  <option value="amount">Amount</option>
                                  <option value="text">Text</option>
                                </select>
                                <button
                                  type="button"
                                  onClick={() => removeOpeningBalTestSectionRow(section.id, rowIndex)}
                                  className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                >
                                  Remove
                                </button>
                              </div>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {isOpeningBalTestTextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addOpeningBalTestSectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeOpeningBalTestSection(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Profit & Loss Statement Tab */}
      {activeTab === "profit_loss" && (
        <div className="space-y-6">
          {/* Report Controls */}
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Report Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Year
                </label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Comparison Year (Optional)
                </label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2022"
                />
              </div>
              <div className="flex items-end flex-wrap gap-2">
                <button
                  onClick={() => setIsEditMode(!isEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isEditMode 
                      ? 'bg-orange-600 text-white hover:bg-orange-700' 
                      : 'bg-gray-600 text-white hover:bg-gray-700'
                  }`}
                >
                  {isEditMode ? 'Exit Edit Mode' : 'Edit Mode'}
                </button>
                <button
                  onClick={() => setIsTextEditMode(!isTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isTextEditMode 
                      ? 'bg-purple-600 text-white hover:bg-purple-700' 
                      : 'bg-gray-600 text-white hover:bg-gray-700'
                  }`}
                >
                  {isTextEditMode ? 'Exit Text Edit' : 'Text Edit'}
                </button>
                {comparisonYear && (
                  <button
                    onClick={() => setIsComparisonEditMode(!isComparisonEditMode)}
                    className={`px-4 py-2 rounded-md transition-colors ${
                      isComparisonEditMode ? 'bg-green-600 text-white hover:bg-green-700' : 'bg-gray-600 text-white hover:bg-gray-700'
                    }`}
                  >
                    {isComparisonEditMode ? 'Exit Comparison Edit' : 'Edit Comparison'}
                  </button>
                )}
              </div>
              <div className="flex items-end">
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Report
                </button>
              </div>
            </div>
            
            {/* Save Report Controls */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Name
                </label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="P&L Statement 2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Notes (Optional)
                </label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => handleSaveReport("profit_loss", profitLossData)}
                  disabled={!customReportName.trim() || !profitLossData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
          </div>

          {/* Profit & Loss Report */}
          {profitLossData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-2xl font-bold text-gray-900">
                  {renderProfitLossEditableText("clientName", profitLossData.clientName, "Edit client name:", "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1", "Click to edit client name")}
                </h1>
                <h2 className="text-lg font-semibold text-gray-700">
                  {renderProfitLossEditableText("reportTitle", "Annual Report and Financial Statement", "Edit report title:", "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1", "Click to edit report title")}
                </h2>
                <h3 className="text-md text-gray-600">
                  {renderProfitLossEditableText("reportPeriod", `For the year ended 31st December ${reportYear}`, "Edit report period:", "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1", "Click to edit report period")}
                </h3>
                <h4 className="text-lg font-semibold text-gray-800 mt-4">
                  {renderProfitLossEditableText("plTitle", `PROFIT AND LOSS ACCOUNT FOR THE YEAR ENDED 31ST DECEMBER ${reportYear}`, "Edit P&L title:", "cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1", "Click to edit P&L title")}
                </h4>
                {isEditMode && (
                  <div className="mt-2 text-sm text-orange-600 bg-orange-50 p-2 rounded">
                    Edit Mode: Click "Edit" to adjust amounts or use dropdown to reclassify accounts
                  </div>
                )}
                {isTextEditMode && (
                  <div className="mt-2 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                    Text Edit Mode: Click on any text to edit it directly
                  </div>
                )}
                {isComparisonEditMode && (
                  <div className="mt-2 text-sm text-green-600 bg-green-50 p-2 rounded">
                    Comparison Edit Mode: Click on comparison year figures to edit them
                  </div>
                )}
              </div>

              <div className="space-y-4">
                <table className="w-full">
                  <thead>
                    <tr className="border-b-2 border-gray-300">
                      <th className="text-left py-2 font-semibold">Description</th>
                      <th className="text-right py-2 font-semibold">Year {reportYear}</th>
                      {comparisonYear && (
                        <th className="text-right py-2 font-semibold">
                          Year {comparisonYear}
                          {isComparisonEditMode && <span className="text-green-600 ml-1">✏️</span>}
                        </th>
                      )}
                      {isEditMode && <th className="text-left py-2 font-semibold">Actions</th>}
                    </tr>
                  </thead>
                  <tbody className="space-y-2">
                    {/* Revenue Section */}
                    <tr className="border-b bg-blue-50">
                      <td className="py-2 font-medium" colSpan={profitLossColumnSpan}>
                        {renderProfitLossEditableText(
                          "revenueTitle",
                          "REVENUE",
                          "Edit section title:",
                          "cursor-pointer hover:bg-blue-100 rounded px-1",
                          "Click to edit section title"
                        )}
                      </td>
                    </tr>
                    {profitLossData.revenue.accounts.map((account) => 
                      renderEditableAccountRow(account, 'revenue')
                    )}
                    <tr className="border-b font-medium">
                      <td className="py-2">
                        {renderProfitLossEditableText("plTotalRevenueLabel", "Total Revenue", "Edit row label:")}
                      </td>
                      <td className="text-right py-2">
                        {formatNumber(calculateAdjustedTotals(profitLossData.revenue.accounts))}
                      </td>
                      {renderComparisonValueCell("pl_revenue_total")}
                      {isEditMode && <td></td>}
                    </tr>
                    
                    {/* Operating Expenses Section */}
                    <tr className="border-b bg-orange-50">
                      <td className="py-2 font-medium" colSpan={profitLossColumnSpan}>
                        {renderProfitLossEditableText(
                          "cosTitle",
                          "COST OF SALES",
                          "Edit section title:",
                          "cursor-pointer hover:bg-orange-100 rounded px-1"
                        )}
                      </td>
                    </tr>
                    {profitLossData.operatingExpenses.accounts.map((account) => 
                      renderEditableAccountRow(account, 'operating_expense')
                    )}
                    <tr className="border-b">
                      <td className="py-2">
                        {renderProfitLossEditableText("plTotalCostOfSalesLabel", "Total Cost of Sales", "Edit row label:")}
                      </td>
                      <td className="text-right py-2">
                        ({formatNumber(calculateAdjustedTotals(profitLossData.operatingExpenses.accounts))})
                      </td>
                      {renderComparisonValueCell("pl_cost_of_sales_total")}
                      {isEditMode && <td></td>}
                    </tr>
                    
                    <tr className="border-b font-medium bg-green-50">
                      <td className="py-2">
                        {renderProfitLossEditableText("plGrossProfitLabel", "Gross Profit", "Edit row label:")}
                      </td>
                      <td className="text-right py-2">
                        {formatNumber(
                          calculateAdjustedTotals(profitLossData.revenue.accounts) - 
                          calculateAdjustedTotals(profitLossData.operatingExpenses.accounts)
                        )}
                      </td>
                      {renderComparisonValueCell("pl_gross_profit")}
                      {isEditMode && <td></td>}
                    </tr>
                    
                    {/* Administrative Expenses Section */}
                    <tr className="border-b bg-yellow-50">
                      <td className="py-2 font-medium" colSpan={profitLossColumnSpan}>
                        {renderProfitLossEditableText(
                          "adminExpensesTitle",
                          "ADMINISTRATIVE EXPENSES",
                          "Edit section title:",
                          "cursor-pointer hover:bg-yellow-100 rounded px-1"
                        )}
                      </td>
                    </tr>
                    {profitLossData.administrativeExpenses.accounts.map((account) => 
                      renderEditableAccountRow(account, 'administrative_expense')
                    )}
                    <tr className="border-b">
                      <td className="py-2">
                        {renderProfitLossEditableText(
                          "plTotalAdminExpensesLabel",
                          "Total Administrative Expenses",
                          "Edit row label:"
                        )}
                      </td>
                      <td className="text-right py-2">
                        ({formatNumber(calculateAdjustedTotals(profitLossData.administrativeExpenses.accounts))})
                      </td>
                      {renderComparisonValueCell("pl_administrative_expenses_total")}
                      {isEditMode && <td></td>}
                    </tr>
                    
                    <tr className="border-b font-medium bg-green-50">
                      <td className="py-2">
                        {renderProfitLossEditableText("plOperatingProfitLabel", "Operating Profit", "Edit row label:")}
                      </td>
                      <td className="text-right py-2">
                        {formatNumber(
                          calculateAdjustedTotals(profitLossData.revenue.accounts) - 
                          calculateAdjustedTotals(profitLossData.operatingExpenses.accounts) -
                          calculateAdjustedTotals(profitLossData.administrativeExpenses.accounts)
                        )}
                      </td>
                      {renderComparisonValueCell("pl_operating_profit")}
                      {isEditMode && <td></td>}
                    </tr>
                    
                    {/* Finance Expenses Section */}
                    {profitLossData.financeExpenses.accounts.length > 0 && (
                      <>
                        <tr className="border-b bg-red-50">
                          <td className="py-2 font-medium" colSpan={profitLossColumnSpan}>
                            {renderProfitLossEditableText(
                              "financeCostsTitle",
                              "FINANCE COSTS",
                              "Edit section title:",
                              "cursor-pointer hover:bg-red-100 rounded px-1"
                            )}
                          </td>
                        </tr>
                        {profitLossData.financeExpenses.accounts.map((account) => 
                          renderEditableAccountRow(account, 'finance_expense')
                        )}
                        <tr className="border-b">
                          <td className="py-2">
                            {renderProfitLossEditableText("plTotalFinanceCostsLabel", "Total Finance Costs", "Edit row label:")}
                          </td>
                          <td className="text-right py-2">
                            ({formatNumber(calculateAdjustedTotals(profitLossData.financeExpenses.accounts))})
                          </td>
                          {renderComparisonValueCell("pl_finance_costs_total")}
                          {isEditMode && <td></td>}
                        </tr>
                      </>
                    )}
                    
                    <tr className="border-b-2 border-gray-400 font-bold text-lg bg-gray-100">
                      <td className="py-3">
                        {renderProfitLossEditableText("plNetProfitLabel", "Net Profit for the Year", "Edit row label:")}
                      </td>
                      <td className="text-right py-3">
                        {formatNumber(
                          calculateAdjustedTotals(profitLossData.revenue.accounts) - 
                          calculateAdjustedTotals(profitLossData.operatingExpenses.accounts) -
                          calculateAdjustedTotals(profitLossData.administrativeExpenses.accounts) -
                          calculateAdjustedTotals(profitLossData.financeExpenses.accounts)
                        )}
                      </td>
                      {renderComparisonValueCell("pl_net_profit")}
                      {isEditMode && <td></td>}
                    </tr>
                  </tbody>
                </table>
              </div>

              <div className="mt-8 text-sm text-gray-600">
                <p>Generated on: {new Date().toLocaleDateString()}</p>
                <p>Project: {profitLossData.projectName}</p>
                {isEditMode && (
                  <p className="text-orange-600 font-medium">
                    Note: Adjustments made in edit mode are saved to the trial balance
                  </p>
                )}
                {isTextEditMode && (
                  <p className="text-purple-600 font-medium">
                    Note: Text edits are for presentation only and will be saved with the report
                  </p>
                )}
                {isComparisonEditMode && (
                  <p className="text-green-600 font-medium">
                    Note: Comparison year figures can be edited when in comparison edit mode
                  </p>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Revenue/Expense Calculator Tab */}
      {activeTab === "revenue_expense_calculator" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <div className="flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
              <div>
                <h3 className="font-medium text-gray-900 mb-2">Revenue and Expense Statement Lines</h3>
                <p className="text-sm text-gray-600">
                  This view is sourced from the Working Trial Balance data for revenue and expense accounts.
                </p>
              </div>
              <button
                onClick={handlePrint}
                className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
              >
                Print Report
              </button>
            </div>
          </div>

          {workingTrialBalanceData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-lg font-bold text-gray-900 mb-2">{workingTrialBalanceData.clientName.toUpperCase()}</h1>
                <h2 className="text-md font-semibold text-gray-800 mb-1">REVENUE AND EXPENSE STATEMENT LINES</h2>
                <h3 className="text-sm text-gray-700 mb-1">
                  FISCAL YEAR ENDED {workingTrialBalanceData.fiscalYearEnd.toUpperCase()}
                </h3>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-xs border-collapse border border-gray-400">
                  <thead>
                    <tr className="bg-gray-100">
                      <th className="border border-gray-400 px-2 py-2 text-left font-semibold">ACCOUNT</th>
                      <th className="border border-gray-400 px-2 py-2 text-center font-semibold" colSpan={2}>
                        UNADJUSTED<br/>BALANCE
                      </th>
                      <th className="border border-gray-400 px-2 py-2 text-center font-semibold">
                        TOTAL
                      </th>
                    </tr>
                    <tr className="bg-gray-50">
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">DESCRIPTION</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">DEBIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">CREDIT</th>
                      <th className="border border-gray-400 px-2 py-1 text-center font-medium">TOTAL</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr className="bg-blue-50">
                      <td className="border border-gray-400 px-2 py-2 font-bold text-left" colSpan={4}>REVENUE</td>
                    </tr>
                    {revenueCalculatorEntries.map((entry, index) => (
                        <tr key={`rev-line-${entry._id}`} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                          <td className="border border-gray-400 px-2 py-1 text-left">{entry.accountCode || entry.accountName}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">{entry.unadjustedDebit > 0 ? formatNumber(entry.unadjustedDebit) : ''}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">{entry.unadjustedCredit > 0 ? formatNumber(entry.unadjustedCredit) : ''}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">
                            {formatStatementAmount(entry.adjustedCredit - entry.adjustedDebit)}
                          </td>
                        </tr>
                      ))}
                    <tr className="bg-gray-100 font-bold">
                      <td className="border border-gray-400 px-2 py-2 text-left">TOTAL REVENUE</td>
                      <td className="border border-gray-400 px-2 py-2 text-right" colSpan={2}></td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatNumber(revenueCalculatorTotal)}</td>
                    </tr>

                    <tr className="bg-orange-50">
                      <td className="border border-gray-400 px-2 py-2 font-bold text-left" colSpan={4}>EXPENSES</td>
                    </tr>
                    {expenseCalculatorEntries.map((entry, index) => (
                        <tr key={`exp-line-${entry._id}`} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                          <td className="border border-gray-400 px-2 py-1 text-left">{entry.accountCode || entry.accountName}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">{entry.unadjustedDebit > 0 ? formatNumber(entry.unadjustedDebit) : ''}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">{entry.unadjustedCredit > 0 ? formatNumber(entry.unadjustedCredit) : ''}</td>
                          <td className="border border-gray-400 px-2 py-1 text-right">
                            {formatStatementAmount(entry.adjustedDebit - entry.adjustedCredit)}
                          </td>
                        </tr>
                      ))}
                    <tr className="bg-gray-100 font-bold">
                      <td className="border border-gray-400 px-2 py-2 text-left">TOTAL EXPENSES</td>
                      <td className="border border-gray-400 px-2 py-2 text-right" colSpan={2}></td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatNumber(expenseCalculatorTotal)}</td>
                    </tr>
                    <tr className="bg-yellow-50 font-bold">
                      <td className="border border-gray-400 px-2 py-2 text-left">NET DIFFERENCE (REVENUE - EXPENSES)</td>
                      <td className="border border-gray-400 px-2 py-2 text-right" colSpan={2}></td>
                      <td className="border border-gray-400 px-2 py-2 text-right">{formatStatementAmount(revenueExpenseDifference)}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {!workingTrialBalanceData && (
            <div className="bg-white border rounded-lg p-6 text-sm text-gray-600">
              Revenue and expense lines will appear when trial balance data is available.
            </div>
          )}
        </div>
      )}

      {/* Balance Sheet Tab */}
      {activeTab === "balance_sheet" && (
        <div className="space-y-6">
          {/* Report Controls */}
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Report Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Date
                </label>
                <input
                  type="date"
                  value={reportDate}
                  onChange={(e) => setReportDate(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>
              <div className="flex items-end">
                <div className="flex items-end gap-2">
                  <button
                    onClick={() => setIsBalanceSheetTextEditMode(!isBalanceSheetTextEditMode)}
                    className={`px-4 py-2 rounded-md transition-colors ${
                      isBalanceSheetTextEditMode
                        ? "bg-purple-600 text-white hover:bg-purple-700"
                        : "bg-gray-600 text-white hover:bg-gray-700"
                    }`}
                  >
                    {isBalanceSheetTextEditMode ? "Exit Text Edit" : "Text Edit"}
                  </button>
                  <button
                    onClick={() => setIsComparisonEditMode(!isComparisonEditMode)}
                    className={`px-4 py-2 rounded-md transition-colors ${
                      isComparisonEditMode
                        ? "bg-green-600 text-white hover:bg-green-700"
                        : "bg-gray-600 text-white hover:bg-gray-700"
                    }`}
                  >
                    {isComparisonEditMode ? "Exit Prior Year Edit" : "Edit Prior Year"}
                  </button>
                  <button
                    onClick={handlePrint}
                    className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                  >
                    Print Report
                  </button>
                </div>
              </div>
            </div>
            
            {/* Save Report Controls */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Name
                </label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Balance Sheet 2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Notes (Optional)
                </label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => handleSaveReport("balance_sheet", balanceSheetData)}
                  disabled={!customReportName.trim() || !balanceSheetData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
          </div>

          {/* Balance Sheet Report */}
          {balanceSheetData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-lg font-bold text-gray-900 mb-2">
                  {renderBalanceSheetEditableText(
                    "balanceSheetClientName",
                    balanceSheetData.clientName.toUpperCase(),
                    "Edit client name:"
                  )}
                </h1>
                <h2 className="text-md italic text-gray-800 mb-1">
                  {renderBalanceSheetEditableText(
                    "balanceSheetReportTitle",
                    "Financial statements",
                    "Edit report subtitle:"
                  )}
                </h2>
                <h3 className="text-sm italic text-gray-700 mb-1">
                  {renderBalanceSheetEditableText(
                    "balanceSheetAsAt",
                    `For the period ended 31st December ${reportYear}`,
                    "Edit report date line:"
                  )}
                </h3>
                <h4 className="text-md font-semibold text-gray-800 mb-4">
                  {renderBalanceSheetEditableText(
                    "balanceSheetTitle",
                    "BALANCE SHEET",
                    "Edit report title:"
                  )}
                </h4>
                {isBalanceSheetTextEditMode && (
                  <div className="mt-2 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                    Text Edit Mode: Click headings and labels to edit Balance Sheet text.
                  </div>
                )}
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-sm border-collapse border border-gray-300">
                  <thead>
                    <tr className="bg-gray-100">
                      <th className="border border-gray-300 px-3 py-2 text-left font-semibold">
                        {renderBalanceSheetEditableText(
                          "balanceSheetAssetsHeading",
                          "Assets",
                          "Edit assets heading:"
                        )}
                      </th>
                      <th className="border border-gray-300 px-3 py-2 text-right font-semibold">
                        {renderBalanceSheetEditableText(
                          "balanceSheetTotalLeft",
                          "Total for the Year",
                          "Edit left total heading:"
                        )}
                      </th>
                      <th className="border border-gray-300 px-3 py-2 text-left font-semibold">
                        {renderBalanceSheetEditableText(
                          "balanceSheetLiabilitiesHeading",
                          "Liabilities",
                          "Edit liabilities heading:"
                        )}
                      </th>
                      <th className="border border-gray-300 px-3 py-2 text-right font-semibold">
                        {renderBalanceSheetEditableText(
                          "balanceSheetTotalRight",
                          "Total for the Year",
                          "Edit right total heading:"
                        )}
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {/* Asset rows vs Liability rows */}
                    {Array.from({
                      length: Math.max(assetStatementEntries.length, liabilityStatementEntries.length),
                    }).map((_, i) => {
                      const assetEntry: any = assetStatementEntries[i];
                      const liabilityEntry: any = liabilityStatementEntries[i];
                      return (
                        <tr key={`bs_t_row_${i}`} className={i % 2 === 0 ? "bg-white" : "bg-gray-50"}>
                          <td className="border border-gray-300 px-3 py-2">
                            {assetEntry ? assetEntry.accountCode || assetEntry.accountName : ""}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {assetEntry
                              ? formatStatementAmount(
                                  toNumber(assetEntry.adjustedDebit) - toNumber(assetEntry.adjustedCredit)
                                )
                              : ""}
                          </td>
                          <td className="border border-gray-300 px-3 py-2">
                            {liabilityEntry ? liabilityEntry.accountCode || liabilityEntry.accountName : ""}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {liabilityEntry
                              ? formatStatementAmount(
                                  toNumber(liabilityEntry.adjustedCredit) - toNumber(liabilityEntry.adjustedDebit)
                                )
                              : ""}
                          </td>
                        </tr>
                      );
                    })}
                    {/* Assets subtotal */}
                    <tr className="bg-gray-100 font-bold">
                      <td className="border border-gray-300 px-3 py-2">
                        {renderBalanceSheetEditableText(
                          "balanceSheetTotalAssetsLabel",
                          "TOTAL ASSETS",
                          "Edit total assets label:"
                        )}
                      </td>
                      <td className="border border-gray-300 px-3 py-2 text-right">
                        {formatStatementAmount(adjustedAssetTotal)}
                      </td>
                      <td className="border border-gray-300 px-3 py-2">
                        {renderBalanceSheetEditableText(
                          "balanceSheetTotalLiabilitiesLabel",
                          "TOTAL LIABILITIES",
                          "Edit total liabilities label:"
                        )}
                      </td>
                      <td className="border border-gray-300 px-3 py-2 text-right">
                        {formatStatementAmount(adjustedLiabilityTotal)}
                      </td>
                    </tr>
                    {/* Equity section heading */}
                    {equityStatementEntries.length > 0 && (
                      <tr className="bg-blue-50">
                        <td className="border border-gray-300 px-3 py-2 text-gray-400 italic text-xs"></td>
                        <td className="border border-gray-300 px-3 py-2"></td>
                        <td className="border border-gray-300 px-3 py-2 font-semibold text-gray-800">
                          {renderBalanceSheetEditableText(
                            "balanceSheetEquityHeading",
                            "Equity",
                            "Edit equity heading:"
                          )}
                        </td>
                        <td className="border border-gray-300 px-3 py-2"></td>
                      </tr>
                    )}
                    {/* Equity rows — right side only */}
                    {equityStatementEntries.map((equityEntry: any, i: number) => (
                      <tr key={`bs_eq_row_${i}`} className={i % 2 === 0 ? "bg-white" : "bg-gray-50"}>
                        <td className="border border-gray-300 px-3 py-2"></td>
                        <td className="border border-gray-300 px-3 py-2"></td>
                        <td className="border border-gray-300 px-3 py-2">
                          {equityEntry.accountCode || equityEntry.accountName}
                        </td>
                        <td className="border border-gray-300 px-3 py-2 text-right">
                          {formatStatementAmount(
                            toNumber(equityEntry.adjustedCredit) - toNumber(equityEntry.adjustedDebit)
                          )}
                        </td>
                      </tr>
                    ))}
                    {/* Equity subtotal */}
                    {equityStatementEntries.length > 0 && (
                      <tr className="bg-blue-50 font-semibold">
                        <td className="border border-gray-300 px-3 py-2"></td>
                        <td className="border border-gray-300 px-3 py-2"></td>
                        <td className="border border-gray-300 px-3 py-2">
                          {renderBalanceSheetEditableText(
                            "balanceSheetTotalEquityLabel",
                            "TOTAL EQUITY",
                            "Edit total equity label:"
                          )}
                        </td>
                        <td className="border border-gray-300 px-3 py-2 text-right">
                          {formatStatementAmount(adjustedEquityTotal)}
                        </td>
                      </tr>
                    )}
                    {/* Grand total row */}
                    <tr className="bg-gray-200 font-bold border-t-2 border-gray-400">
                      <td className="border border-gray-300 px-3 py-2"></td>
                      <td className="border border-gray-300 px-3 py-2 text-right">
                        {formatStatementAmount(adjustedAssetTotal)}
                      </td>
                      <td className="border border-gray-300 px-3 py-2">
                        {renderBalanceSheetEditableText(
                          "balanceSheetTotalRightLabel",
                          "TOTAL LIABILITIES & EQUITY",
                          "Edit total liabilities & equity label:"
                        )}
                      </td>
                      <td className="border border-gray-300 px-3 py-2 text-right">
                        {formatStatementAmount(adjustedRightSideTotal)}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>

              <div className="mt-4 text-sm text-gray-500 text-right">
                <p>Generated on: {new Date().toLocaleDateString()}</p>
                <p>Project: {balanceSheetData.projectName}</p>
              </div>
            </div>
          )}

          {/* Prior Year Comparison & Balance Check — outside printRef so they don't appear in PDF/Excel */}
          {balanceSheetData && (
            <div className="space-y-4">
              <div className="p-4 rounded-lg bg-blue-50 border border-blue-100">
                <div className="flex items-center justify-between mb-3">
                  <h4 className="font-medium text-gray-900">
                    Prior Year Information ({comparisonYear || "Comparison Year"})
                  </h4>
                  <span className="text-xs text-gray-600">
                    {isComparisonEditMode
                      ? "Edit mode: enter prior year figures"
                      : "Read mode: click Edit Prior Year to update figures"}
                  </span>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="bg-white rounded border border-gray-200">
                    <div className="px-3 py-2 border-b border-gray-200 font-semibold text-sm text-gray-800">
                      Assets
                    </div>
                    <div className="max-h-64 overflow-y-auto">
                      {assetStatementEntries.map((entry: any) => {
                        const key = `bs_prior_asset_${entry._id}`;
                        const value = comparisonYearData[key] ?? "";
                        return (
                          <div
                            key={`prior_asset_${entry._id}`}
                            className="px-3 py-2 border-b border-gray-100 last:border-b-0 flex items-center justify-between gap-3"
                          >
                            <span className="text-sm text-gray-700 truncate">
                              {entry.accountCode || entry.accountName}
                            </span>
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                step="0.01"
                                value={value}
                                onChange={(e) =>
                                  updateComparisonYearData(key, parseFloat(e.target.value) || 0)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded text-right text-sm bg-green-50"
                              />
                            ) : (
                              <span className="text-sm font-medium text-gray-800">
                                {formatStatementAmount(Number(value))}
                              </span>
                            )}
                          </div>
                        );
                      })}
                    </div>
                    <div className="px-3 py-2 bg-gray-50 border-t border-gray-200 flex justify-between text-sm font-semibold">
                      <span>Total Assets ({comparisonYear || "PY"})</span>
                      <span>{formatStatementAmount(priorYearAssetTotal)}</span>
                    </div>
                  </div>

                  <div className="bg-white rounded border border-gray-200">
                    <div className="px-3 py-2 border-b border-gray-200 font-semibold text-sm text-gray-800">
                      Liabilities
                    </div>
                    <div className="max-h-48 overflow-y-auto">
                      {liabilityStatementEntries.map((entry: any) => {
                        const key = `bs_prior_liability_${entry._id}`;
                        const value = comparisonYearData[key] ?? "";
                        return (
                          <div
                            key={`prior_liability_${entry._id}`}
                            className="px-3 py-2 border-b border-gray-100 last:border-b-0 flex items-center justify-between gap-3"
                          >
                            <span className="text-sm text-gray-700 truncate">
                              {entry.accountCode || entry.accountName}
                            </span>
                            {isComparisonEditMode ? (
                              <input
                                type="text"
                                inputMode="decimal"
                                step="0.01"
                                value={value}
                                onChange={(e) =>
                                  updateComparisonYearData(key, parseFloat(e.target.value) || 0)
                                }
                                className="w-28 px-2 py-1 border border-gray-300 rounded text-right text-sm bg-green-50"
                              />
                            ) : (
                              <span className="text-sm font-medium text-gray-800">
                                {formatStatementAmount(Number(value))}
                              </span>
                            )}
                          </div>
                        );
                      })}
                    </div>
                    <div className="px-3 py-2 bg-gray-50 border-t border-gray-200 flex justify-between text-sm font-semibold">
                      <span>Total Liabilities ({comparisonYear || "PY"})</span>
                      <span>{formatStatementAmount(priorYearLiabilityTotal)}</span>
                    </div>
                    {equityStatementEntries.length > 0 && (
                      <>
                        <div className="px-3 py-2 border-t border-gray-200 font-semibold text-sm text-blue-800 bg-blue-50">
                          Equity
                        </div>
                        <div className="max-h-48 overflow-y-auto">
                          {equityStatementEntries.map((entry: any) => {
                            const key = `bs_prior_equity_${entry._id}`;
                            const value = comparisonYearData[key] ?? "";
                            return (
                              <div
                                key={`prior_equity_${entry._id}`}
                                className="px-3 py-2 border-b border-gray-100 last:border-b-0 flex items-center justify-between gap-3"
                              >
                                <span className="text-sm text-gray-700 truncate">
                                  {entry.accountCode || entry.accountName}
                                </span>
                                {isComparisonEditMode ? (
                                  <input
                                    type="text"
                                    inputMode="decimal"
                                    step="0.01"
                                    value={value}
                                    onChange={(e) =>
                                      updateComparisonYearData(key, parseFloat(e.target.value) || 0)
                                    }
                                    className="w-28 px-2 py-1 border border-gray-300 rounded text-right text-sm bg-green-50"
                                  />
                                ) : (
                                  <span className="text-sm font-medium text-gray-800">
                                    {formatStatementAmount(Number(value))}
                                  </span>
                                )}
                              </div>
                            );
                          })}
                        </div>
                        <div className="px-3 py-2 bg-blue-50 border-t border-gray-200 flex justify-between text-sm font-semibold">
                          <span>Total Equity ({comparisonYear || "PY"})</span>
                          <span>{formatStatementAmount(priorYearEquityTotal)}</span>
                        </div>
                        <div className="px-3 py-2 bg-gray-100 border-t border-gray-300 flex justify-between text-sm font-bold">
                          <span>Total Liabilities & Equity ({comparisonYear || "PY"})</span>
                          <span>{formatStatementAmount(priorYearRightSideTotal)}</span>
                        </div>
                      </>
                    )}
                  </div>
                </div>

                <div className="mt-3 text-sm font-medium text-gray-800 flex justify-between">
                  <span>Prior Year Difference (Assets − Liabilities & Equity)</span>
                  <span
                    className={
                      Math.abs(priorYearDifference) < 0.01 ? "text-green-700" : "text-amber-700"
                    }
                  >
                    {formatStatementAmount(priorYearDifference)}
                  </span>
                </div>
              </div>

              <div className="mt-4 p-4 rounded-lg bg-gray-50">
                <div className="flex flex-col gap-3">
                  <div className="flex justify-between items-center">
                    <span className="font-medium">
                      {renderBalanceSheetEditableText(
                        "balanceSheetCheckLabel",
                        "Assets vs Liabilities & Equity Check:",
                        "Edit check label:"
                      )}
                    </span>
                    <span className={`font-bold ${isBalanceSheetBalanced ? "text-green-600" : "text-red-600"}`}>
                      {isBalanceSheetBalanced
                        ? "Balanced"
                        : `Difference ${formatStatementAmount(balanceSheetDifference)}`}
                    </span>
                  </div>
                  {!isBalanceSheetBalanced && (
                    <div className="text-sm text-red-700 bg-red-50 border border-red-200 rounded p-3">
                      <div className="font-medium mb-2">Safe Checker</div>
                      <div className="mb-2">Why it may not balance:</div>
                      <ul className="list-disc pl-5 space-y-1">
                        {balanceSheetDiagnostics.map((item, index) => (
                          <li key={`diag-${index}`}>{item}</li>
                        ))}
                      </ul>
                      <div className="mt-3 text-xs">
                        Suggested balancing amount: {formatNumber(Math.abs(balanceSheetDifference))}.
                        {balanceSheetDifference > 0
                          ? " You likely need a CREDIT adjustment."
                          : " You likely need a DEBIT adjustment."}
                      </div>
                    </div>
                  )}
                  <div className="grid grid-cols-1 md:grid-cols-5 gap-3 items-end">
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">
                        Account
                      </label>
                      <select
                        value={balanceAdjustmentAccountId}
                        onChange={(e) =>
                          setBalanceAdjustmentAccountId((e.target.value || "") as Id<"trialBalanceEntries"> | "")
                        }
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      >
                        <option value="">Select trial balance account</option>
                        {(() => {
                          const bsEntries = trialBalanceEntries?.filter((entry) => {
                            // Match against workingTrialBalanceData entries to get accountType / accountCode
                            const tbEntry = (workingTrialBalanceData?.entries ?? []).find((e: any) => e._id === entry._id);
                            if (!tbEntry) return false;
                            const bucket = classifyBalanceSheetBucket(tbEntry);
                            return bucket === "asset" || bucket === "liability" || bucket === "equity";
                          });
                          const otherEntries = trialBalanceEntries?.filter((entry) => {
                            const tbEntry = (workingTrialBalanceData?.entries ?? []).find((e: any) => e._id === entry._id);
                            if (!tbEntry) return true; // show unmatched entries in a separate group
                            const bucket = classifyBalanceSheetBucket(tbEntry);
                            return bucket === null;
                          });
                          return (
                            <>
                              {bsEntries && bsEntries.length > 0 && (
                                <optgroup label="Balance Sheet Accounts (Asset / Liability)">
                                  {bsEntries.map((entry) => (
                                    <option key={entry._id} value={entry._id}>
                                      {entry.accountCode ? `${entry.accountCode} - ` : ""}{entry.accountName}
                                    </option>
                                  ))}
                                </optgroup>
                              )}
                              {otherEntries && otherEntries.length > 0 && (
                                <optgroup label="Other Accounts (won't appear on Balance Sheet)">
                                  {otherEntries.map((entry) => (
                                    <option key={entry._id} value={entry._id}>
                                      {entry.accountCode ? `${entry.accountCode} - ` : ""}{entry.accountName}
                                    </option>
                                  ))}
                                </optgroup>
                              )}
                            </>
                          );
                        })()}
                      </select>
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">Side</label>
                      <select
                        value={balanceAdjustmentSide}
                        onChange={(e) => setBalanceAdjustmentSide(e.target.value as "debit" | "credit")}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      >
                        <option value="debit">Debit</option>
                        <option value="credit">Credit</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">Amount</label>
                      <input
                        type="text"

                        inputMode="decimal"
                        step="0.01"
                        value={balanceAdjustmentAmount || ""}
                        onChange={(e) => setBalanceAdjustmentAmount(e.target.value)}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                      />
                    </div>
                    <div>
                      <label className="block text-sm font-medium text-gray-700 mb-1">Note</label>
                      <input
                        type="text"
                        value={balanceAdjustmentNote}
                        onChange={(e) => setBalanceAdjustmentNote(e.target.value)}
                        className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                        placeholder="Reason for adjustment"
                      />
                    </div>
                    <button
                      type="button"
                      onClick={handleApplyBalanceSheetAdjustment}
                      className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                    >
                      Post to Trial Balance
                    </button>
                  </div>
                  {!isBalanceSheetBalanced && (
                    <div>
                      <button
                        type="button"
                        onClick={() => {
                          setBalanceAdjustmentAmount(String(Math.abs(balanceSheetDifference)));
                          setBalanceAdjustmentSide(balanceSheetDifference > 0 ? "credit" : "debit");
                        }}
                        className="text-sm bg-gray-100 text-gray-700 px-3 py-2 rounded-md hover:bg-gray-200 transition-colors"
                      >
                        Use Suggested Difference
                      </button>
                    </div>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Statement of Equity Tab */}
      {activeTab === "statement_of_equity" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Report Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md"
                  placeholder="2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Date</label>
                <input
                  type="date"
                  value={reportDate}
                  onChange={(e) => setReportDate(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md"
                />
              </div>
              <div className="flex items-end">
                <div className="flex items-end gap-2">
                  <button
                    onClick={() =>
                      setIsStatementOfEquityTextEditMode(!isStatementOfEquityTextEditMode)
                    }
                    className={`px-4 py-2 rounded-md transition-colors ${
                      isStatementOfEquityTextEditMode
                        ? "bg-purple-600 text-white hover:bg-purple-700"
                        : "bg-gray-600 text-white hover:bg-gray-700"
                    }`}
                  >
                    {isStatementOfEquityTextEditMode ? "Exit Text Edit" : "Text Edit"}
                  </button>
                  <button
                    onClick={handlePrint}
                    className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                  >
                    Print
                  </button>
                  <button
                    onClick={() => setIsComparisonEditMode(!isComparisonEditMode)}
                    className={`px-4 py-2 rounded-md transition-colors ${
                      isComparisonEditMode
                        ? "bg-green-600 text-white hover:bg-green-700"
                        : "bg-gray-600 text-white hover:bg-gray-700"
                    }`}
                  >
                    {isComparisonEditMode ? "Exit Figure Edit" : "Edit Prior Year Figures"}
                  </button>
                </div>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Name
                </label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Statement of Equity 2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Notes (Optional)
                </label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => handleSaveReport("statement_of_equity", statementOfEquityData)}
                  disabled={!customReportName.trim() || !statementOfEquityData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
          </div>

          {/* Statement of Equity Report */}
          {statementOfEquityData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-lg font-bold text-gray-900 mb-2">
                  {renderStatementOfEquityEditableText(
                    "statementOfEquityClientName",
                    statementOfEquityData.clientName.toUpperCase(),
                    "Edit client name:"
                  )}
                </h1>
                <h2 className="text-md italic text-gray-800 mb-1">
                  {renderStatementOfEquityEditableText(
                    "statementOfEquityReportTitle",
                    "Financial statements",
                    "Edit report title:"
                  )}
                </h2>
                <h3 className="text-sm italic text-gray-700 mb-1">
                  {renderStatementOfEquityEditableText(
                    "statementOfEquityPeriod",
                    `For the period ended 31st December ${statementOfEquityReportYear}`,
                    "Edit period line:"
                  )}
                </h3>
                <h4 className="text-md font-semibold text-gray-800 mb-1">
                  {renderStatementOfEquityEditableText(
                    "statementOfEquityTitle",
                    "Statement of Changes in Equity",
                    "Edit statement heading:"
                  )}
                </h4>
                {isStatementOfEquityTextEditMode && (
                  <div className="mt-2 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                    Text Edit Mode: Click headings and labels to edit Statement of Equity text.
                  </div>
                )}
              </div>
              <div className="mt-4 overflow-x-auto">
                <table className="w-full text-sm border-collapse border border-gray-300">
                  <thead>
                    <tr className="bg-gray-100">
                      <th className="border border-gray-300 px-3 py-2 text-left"></th>
                      <th className="border border-gray-300 px-3 py-2 text-center font-semibold">
                        Share capital
                        <br />
                        <span className="text-xs">Shs</span>
                      </th>
                      <th className="border border-gray-300 px-3 py-2 text-center font-semibold">
                        Retained earnings
                        <br />
                        <span className="text-xs">Shs</span>
                      </th>
                      <th className="border border-gray-300 px-3 py-2 text-center font-semibold">
                        Total
                        <br />
                        <span className="text-xs">Shs</span>
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {statementOfEquityMatrix && (
                      <>
                        <tr className="bg-gray-50 font-semibold">
                          <td className="border border-gray-300 px-3 py-2 text-left" colSpan={4}>
                            Period ended 31st December {statementOfEquityReportYear}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">At the start of the year</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={comparisonYearData.soe_current_start_share ?? statementOfEquityMatrix.current.startShare}
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_start_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.current.startShare)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_current_start_retained ??
                                  statementOfEquityMatrix.current.startRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_start_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.current.startRetained)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.current.startTotal)}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">Profit for the year</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_current_profit_share ??
                                  statementOfEquityMatrix.current.profitShare
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_profit_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : comparisonYearData.soe_current_profit_share !== undefined ||
                              statementOfEquityMatrix.current.profitShare !== 0 ? (
                              formatStatementAmount(statementOfEquityMatrix.current.profitShare)
                            ) : (
                              "-"
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_current_profit_retained ??
                                  statementOfEquityMatrix.current.profitRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_profit_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.current.profitRetained)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(
                              statementOfEquityMatrix.current.profitShare +
                                statementOfEquityMatrix.current.profitRetained
                            )}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">Interim dividends paid</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_current_dividends_share ??
                                  statementOfEquityMatrix.current.dividendsShare
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_dividends_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : comparisonYearData.soe_current_dividends_share !== undefined ||
                              statementOfEquityMatrix.current.dividendsShare !== 0 ? (
                              formatStatementAmount(statementOfEquityMatrix.current.dividendsShare)
                            ) : (
                              "-"
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_current_dividends_retained ??
                                  statementOfEquityMatrix.current.dividendsRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_current_dividends_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.current.dividendsRetained)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(
                              statementOfEquityMatrix.current.dividendsShare +
                                statementOfEquityMatrix.current.dividendsRetained
                            )}
                          </td>
                        </tr>
                        <tr className="font-bold">
                          <td className="border border-gray-300 px-3 py-2">At end of period</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.current.endShare)}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.current.endRetained)}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.current.endTotal)}
                          </td>
                        </tr>

                        <tr className="bg-gray-50 font-semibold">
                          <td className="border border-gray-300 px-3 py-2 text-left" colSpan={4}>
                            Period ended 31st December {statementOfEquityPriorYear}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">Issued during the year</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_issued_share ??
                                  statementOfEquityMatrix.prior.issuedShare
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_issued_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.prior.issuedShare)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_issued_retained ??
                                  statementOfEquityMatrix.prior.issuedRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_issued_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : comparisonYearData.soe_prior_issued_retained !== undefined ||
                              statementOfEquityMatrix.prior.issuedRetained !== 0 ? (
                              formatStatementAmount(statementOfEquityMatrix.prior.issuedRetained)
                            ) : (
                              "-"
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(
                              statementOfEquityMatrix.prior.issuedShare +
                                statementOfEquityMatrix.prior.issuedRetained
                            )}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">Profit for the year</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_profit_share ??
                                  statementOfEquityMatrix.prior.profitShare
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_profit_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : comparisonYearData.soe_prior_profit_share !== undefined ||
                              statementOfEquityMatrix.prior.profitShare !== 0 ? (
                              formatStatementAmount(statementOfEquityMatrix.prior.profitShare)
                            ) : (
                              "-"
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_profit_retained ??
                                  statementOfEquityMatrix.prior.profitRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_profit_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.prior.profitRetained)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(
                              statementOfEquityMatrix.prior.profitShare +
                                statementOfEquityMatrix.prior.profitRetained
                            )}
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-gray-300 px-3 py-2">Interim dividends paid</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_dividends_share ??
                                  statementOfEquityMatrix.prior.dividendsShare
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_dividends_share",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : comparisonYearData.soe_prior_dividends_share !== undefined ||
                              statementOfEquityMatrix.prior.dividendsShare !== 0 ? (
                              formatStatementAmount(statementOfEquityMatrix.prior.dividendsShare)
                            ) : (
                              "-"
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {isComparisonEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={
                                  comparisonYearData.soe_prior_dividends_retained ??
                                  statementOfEquityMatrix.prior.dividendsRetained
                                }
                                onChange={(e) =>
                                  updateComparisonYearData(
                                    "soe_prior_dividends_retained",
                                    parseFloat(e.target.value) || 0
                                  )
                                }
                                className="w-24 px-2 py-1 border rounded text-right text-xs bg-green-50"
                                step="0.01"
                              />
                            ) : (
                              formatStatementAmount(statementOfEquityMatrix.prior.dividendsRetained)
                            )}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(
                              statementOfEquityMatrix.prior.dividendsShare +
                                statementOfEquityMatrix.prior.dividendsRetained
                            )}
                          </td>
                        </tr>
                        <tr className="font-bold">
                          <td className="border border-gray-300 px-3 py-2">At end of period</td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.prior.endShare)}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.prior.endRetained)}
                          </td>
                          <td className="border border-gray-300 px-3 py-2 text-right">
                            {formatStatementAmount(statementOfEquityMatrix.prior.endTotal)}
                          </td>
                        </tr>
                      </>
                    )}
                  </tbody>
                </table>
              </div>

              <div className="mt-4 rounded-md bg-gray-50 px-3 py-2 text-xs text-gray-600">
                {renderStatementOfEquityEditableText(
                  "statementOfEquityFootnote",
                  "Amounts are presented in Shs. Negative balances are shown in parentheses.",
                  "Edit footnote:"
                )}
              </div>

              <div className="mt-8 text-sm text-gray-600">
                <p>Generated on: {new Date().toLocaleDateString()}</p>
                <p>Project: {statementOfEquityData.projectName}</p>
                <p className="mt-2 font-medium">
                  {renderStatementOfEquityEditableText(
                    "statementOfEquityNetMovementLabel",
                    "Net Movement in Equity:",
                    "Edit net movement label:"
                  )}{" "}
                  {formatStatementAmount(statementOfEquityNetMovementDisplay)}
                </p>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Cash Flow Statement Tab */}
      {activeTab === "cash_flow" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Cash Flow Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2022"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsCashFlowTextEditMode(!isCashFlowTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isCashFlowTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isCashFlowTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                <button
                  onClick={() => setIsCashFlowAmountEditMode(!isCashFlowAmountEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isCashFlowAmountEditMode
                      ? "bg-green-600 text-white hover:bg-green-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isCashFlowAmountEditMode ? "Exit Amount Edit" : "Edit Amounts"}
                </button>
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Cash Flow
                </button>
              </div>
            </div>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Name</label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Cash Flow Statement 2023"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Notes</label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end">
                <button
                  onClick={() => handleSaveReport("cash_flow", cashFlowData)}
                  disabled={!customReportName.trim() || !cashFlowData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
          </div>

          {cashFlowData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              {(() => {
                const renderCashFlowEditableText = (key: string, defaultValue: string, promptLabel: string) => {
                  const value = editableText[key] || defaultValue;
                  if (!isCashFlowTextEditMode) return value;
                  return (
                    <span
                      className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                      onClick={() => {
                        const newText = prompt(promptLabel, value);
                        if (newText !== null) updateEditableText(key, newText);
                      }}
                    >
                      {value}
                    </span>
                  );
                };

                const operatingNetProfitCurrent = getCashFlowEditableValue(
                  "cf_current_operating_net_profit",
                  toNumber(cashFlowData.operatingActivities.netProfit),
                  "cf_net_profit"
                );
                const operatingNetProfitPrior = getCashFlowEditableValue(
                  "cf_prior_operating_net_profit",
                  0,
                  "cf_net_profit"
                );

                const operatingAdjustmentsCurrent = cashFlowData.operatingActivities.adjustments.map(
                  (adjustment: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_current_operating_adjustment_${index}`,
                      toNumber(adjustment.amount),
                      `cf_operating_adjustment_${index}`
                    )
                );
                const operatingAdjustmentsPrior = cashFlowData.operatingActivities.adjustments.map(
                  (_adjustment: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_prior_operating_adjustment_${index}`,
                      0,
                      `cf_operating_adjustment_${index}`
                    )
                );

                const operatingTotalCurrent =
                  operatingNetProfitCurrent + operatingAdjustmentsCurrent.reduce((sum, amount) => sum + amount, 0);
                const operatingTotalPrior =
                  operatingNetProfitPrior + operatingAdjustmentsPrior.reduce((sum, amount) => sum + amount, 0);

                const investingActivitiesCurrent = cashFlowData.investingActivities.activities.map(
                  (activity: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_current_investing_activity_${index}`,
                      toNumber(activity.amount),
                      `cf_investing_activity_${index}`
                    )
                );
                const investingActivitiesPrior = cashFlowData.investingActivities.activities.map(
                  (_activity: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_prior_investing_activity_${index}`,
                      0,
                      `cf_investing_activity_${index}`
                    )
                );
                const investingTotalCurrent = investingActivitiesCurrent.reduce((sum, amount) => sum + amount, 0);
                const investingTotalPrior = investingActivitiesPrior.reduce((sum, amount) => sum + amount, 0);

                const financingActivitiesCurrent = cashFlowData.financingActivities.activities.map(
                  (activity: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_current_financing_activity_${index}`,
                      toNumber(activity.amount),
                      `cf_financing_activity_${index}`
                    )
                );
                const financingActivitiesPrior = cashFlowData.financingActivities.activities.map(
                  (_activity: any, index: number) =>
                    getCashFlowEditableValue(
                      `cf_prior_financing_activity_${index}`,
                      0,
                      `cf_financing_activity_${index}`
                    )
                );
                const financingTotalCurrent = financingActivitiesCurrent.reduce((sum, amount) => sum + amount, 0);
                const financingTotalPrior = financingActivitiesPrior.reduce((sum, amount) => sum + amount, 0);

                const netCashFlowCurrent = operatingTotalCurrent + investingTotalCurrent + financingTotalCurrent;
                const netCashFlowPrior = operatingTotalPrior + investingTotalPrior + financingTotalPrior;

                const beginningCashCurrent = getCashFlowEditableValue(
                  "cf_current_beginning_cash",
                  toNumber(cashFlowData.beginningCash),
                  "cf_beginning_cash"
                );
                const beginningCashPrior = getCashFlowEditableValue("cf_prior_beginning_cash", 0, "cf_beginning_cash");
                const endingCashCurrent = beginningCashCurrent + netCashFlowCurrent;
                const endingCashPrior = beginningCashPrior + netCashFlowPrior;

                return (
                  <>
                    <div className="text-center mb-6">
                      <h1 className="text-xl font-bold text-gray-900">
                        {renderCashFlowEditableText(
                          "cashFlowClientName",
                          cashFlowData.clientName?.toUpperCase() || project.clientName.toUpperCase(),
                          "Edit cash flow client name:"
                        )}
                      </h1>
                      <h2 className="text-md text-gray-700">
                        {renderCashFlowEditableText("cashFlowReportTitle", "Financial statements", "Edit report title:")}
                      </h2>
                      <h3 className="text-sm text-gray-600">
                        {renderCashFlowEditableText(
                          "cashFlowPeriod",
                          `For the period ended 31st December ${reportYear}`,
                          "Edit report period:"
                        )}
                      </h3>
                      <h4 className="text-md font-semibold text-gray-800 mt-3">
                        {renderCashFlowEditableText("cashFlowStatementTitle", "Statement of Cash Flows", "Edit statement title:")}
                      </h4>
                    </div>

                    <div className="overflow-x-auto">
                      <table className="w-full border-collapse border border-gray-300">
                        <thead>
                          <tr className="bg-gray-100">
                            <th className="border border-gray-300 px-3 py-2 text-left">Particulars</th>
                            <th className="border border-gray-300 px-3 py-2 text-center">Note</th>
                            <th className="border border-gray-300 px-3 py-2 text-right">{reportYear}</th>
                            {comparisonYear && (
                              <th className="border border-gray-300 px-3 py-2 text-right">{comparisonYear}</th>
                            )}
                          </tr>
                        </thead>
                        <tbody>
                          <tr className="bg-blue-50">
                            <td className="border border-gray-300 px-3 py-2 font-semibold" colSpan={comparisonYear ? 4 : 3}>
                              {renderCashFlowEditableText(
                                "cashFlowOperatingSection",
                                "Cash flows from operating activities",
                                "Edit operating section title:"
                              )}
                            </td>
                          </tr>
                          <tr>
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText("cashFlowNetProfitLabel", "Net profit for the year", "Edit net profit label:")}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center">1</td>
                            {renderCashFlowAmountCell("cf_current_operating_net_profit", operatingNetProfitCurrent, {
                              className: "border border-gray-300 px-3 py-2 text-right",
                              legacyKey: "cf_net_profit",
                            })}
                            {comparisonYear &&
                              renderCashFlowAmountCell("cf_prior_operating_net_profit", operatingNetProfitPrior, {
                                className: "border border-gray-300 px-3 py-2 text-right",
                                legacyKey: "cf_net_profit",
                                emptyWhenMissing: true,
                              })}
                          </tr>
                          {cashFlowData.operatingActivities.adjustments.map((adjustment: any, index: number) => (
                            <tr key={`cf_op_adj_${index}`}>
                              <td className="border border-gray-300 px-3 py-2 pl-8 text-sm">
                                {renderCashFlowEditableText(
                                  `cashFlowOperatingAdjustmentName_${index}`,
                                  String(adjustment.name || `Adjustment ${index + 1}`),
                                  "Edit operating adjustment label:"
                                )}
                              </td>
                              <td className="border border-gray-300 px-3 py-2 text-center text-sm"></td>
                              {renderCashFlowAmountCell(`cf_current_operating_adjustment_${index}`, operatingAdjustmentsCurrent[index], {
                                className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                legacyKey: `cf_operating_adjustment_${index}`,
                              })}
                              {comparisonYear &&
                                renderCashFlowAmountCell(`cf_prior_operating_adjustment_${index}`, operatingAdjustmentsPrior[index], {
                                  className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                  legacyKey: `cf_operating_adjustment_${index}`,
                                  emptyWhenMissing: true,
                                })}
                            </tr>
                          ))}

                          <tr>
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowNetOperatingLabel",
                                "Net cash from operating activities",
                                "Edit net operating label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(operatingTotalCurrent)}</td>
                            {comparisonYear && <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(operatingTotalPrior)}</td>}
                          </tr>

                          <tr className="bg-orange-50">
                            <td className="border border-gray-300 px-3 py-2 font-semibold" colSpan={comparisonYear ? 4 : 3}>
                              {renderCashFlowEditableText(
                                "cashFlowInvestingSection",
                                "Cash flows from investing activities",
                                "Edit investing section title:"
                              )}
                            </td>
                          </tr>
                          {cashFlowData.investingActivities.activities.map((activity: any, index: number) => (
                            <tr key={`cf_inv_${index}`}>
                              <td className="border border-gray-300 px-3 py-2 pl-6 text-sm">
                                {renderCashFlowEditableText(
                                  `cashFlowInvestingActivityName_${index}`,
                                  String(activity.name || `Investing activity ${index + 1}`),
                                  "Edit investing activity label:"
                                )}
                              </td>
                              <td className="border border-gray-300 px-3 py-2 text-center text-sm"></td>
                              {renderCashFlowAmountCell(`cf_current_investing_activity_${index}`, investingActivitiesCurrent[index], {
                                className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                legacyKey: `cf_investing_activity_${index}`,
                              })}
                              {comparisonYear &&
                                renderCashFlowAmountCell(`cf_prior_investing_activity_${index}`, investingActivitiesPrior[index], {
                                  className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                  legacyKey: `cf_investing_activity_${index}`,
                                  emptyWhenMissing: true,
                                })}
                            </tr>
                          ))}
                          <tr className="font-semibold">
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowNetInvestingLabel",
                                "Net cash from investing activities",
                                "Edit net investing label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(investingTotalCurrent)}</td>
                            {comparisonYear && <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(investingTotalPrior)}</td>}
                          </tr>

                          <tr className="bg-green-50">
                            <td className="border border-gray-300 px-3 py-2 font-semibold" colSpan={comparisonYear ? 4 : 3}>
                              {renderCashFlowEditableText(
                                "cashFlowFinancingSection",
                                "Cash flows from financing activities",
                                "Edit financing section title:"
                              )}
                            </td>
                          </tr>
                          {cashFlowData.financingActivities.activities.map((activity: any, index: number) => (
                            <tr key={`cf_fin_${index}`}>
                              <td className="border border-gray-300 px-3 py-2 pl-6 text-sm">
                                {renderCashFlowEditableText(
                                  `cashFlowFinancingActivityName_${index}`,
                                  String(activity.name || `Financing activity ${index + 1}`),
                                  "Edit financing activity label:"
                                )}
                              </td>
                              <td className="border border-gray-300 px-3 py-2 text-center text-sm"></td>
                              {renderCashFlowAmountCell(`cf_current_financing_activity_${index}`, financingActivitiesCurrent[index], {
                                className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                legacyKey: `cf_financing_activity_${index}`,
                              })}
                              {comparisonYear &&
                                renderCashFlowAmountCell(`cf_prior_financing_activity_${index}`, financingActivitiesPrior[index], {
                                  className: "border border-gray-300 px-3 py-2 text-right text-sm",
                                  legacyKey: `cf_financing_activity_${index}`,
                                  emptyWhenMissing: true,
                                })}
                            </tr>
                          ))}
                          <tr className="font-semibold">
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowNetFinancingLabel",
                                "Net cash from financing activities",
                                "Edit net financing label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(financingTotalCurrent)}</td>
                            {comparisonYear && <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(financingTotalPrior)}</td>}
                          </tr>

                          <tr className="font-bold bg-gray-100">
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowNetMovementLabel",
                                "Net increase/(decrease) in cash and cash equivalents",
                                "Edit net movement label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(netCashFlowCurrent)}</td>
                            {comparisonYear && <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(netCashFlowPrior)}</td>}
                          </tr>
                          <tr>
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowOpeningBalanceLabel",
                                "Cash and cash equivalents at beginning of year",
                                "Edit opening balance label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            {renderCashFlowAmountCell("cf_current_beginning_cash", beginningCashCurrent, {
                              className: "border border-gray-300 px-3 py-2 text-right",
                              legacyKey: "cf_beginning_cash",
                            })}
                            {comparisonYear &&
                              renderCashFlowAmountCell("cf_prior_beginning_cash", beginningCashPrior, {
                                className: "border border-gray-300 px-3 py-2 text-right",
                                legacyKey: "cf_beginning_cash",
                                emptyWhenMissing: true,
                              })}
                          </tr>
                          <tr className="font-bold bg-yellow-100">
                            <td className="border border-gray-300 px-3 py-2">
                              {renderCashFlowEditableText(
                                "cashFlowClosingBalanceLabel",
                                "Cash and cash equivalents at end of year",
                                "Edit closing balance label:"
                              )}
                            </td>
                            <td className="border border-gray-300 px-3 py-2 text-center"></td>
                            <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(endingCashCurrent)}</td>
                            {comparisonYear && <td className="border border-gray-300 px-3 py-2 text-right">{formatCashFlowAmount(endingCashPrior)}</td>}
                          </tr>
                        </tbody>
                      </table>
                    </div>

                    {isCashFlowTextEditMode && (
                      <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                        Text Edit Mode: Click headings and row labels to edit them.
                      </div>
                    )}
                    {isCashFlowAmountEditMode && (
                      <div className="mt-2 text-sm text-green-700 bg-green-50 p-2 rounded">
                        Amount Edit Mode: Update cash flow values directly in the table.
                      </div>
                    )}

                    <div className="mt-8 text-sm text-gray-600">
                      <p>Generated on: {new Date().toLocaleDateString()}</p>
                      <p>Project: {cashFlowData.projectName}</p>
                    </div>
                  </>
                );
              })()}
            </div>
          )}
        </div>
      )}
      {/* Note 1 Tab */}
      {activeTab === "note_1" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 1 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote1TextEditMode(!isNote1TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote1TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote1TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote1TextEditMode && (
                  <button
                    onClick={addNote1Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 1
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note1ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note1ClientName", newText);
                    }}
                  >
                    {editableText.note1ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note1ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note1ReportTitle || "Financial statements"
                      );
                      if (newText !== null) updateEditableText("note1ReportTitle", newText);
                    }}
                  >
                    {editableText.note1ReportTitle || "Financial statements"}
                  </span>
                ) : (
                  editableText.note1ReportTitle || "Financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note1Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note1Period", newText);
                    }}
                  >
                    {editableText.note1Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note1Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
              <h4 className="text-md font-semibold text-gray-800 mt-3">
                {isNote1TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit Note heading:",
                        editableText.note1Heading || "NOTE 1: SIGNIFICANT ACCOUNTING POLICIES"
                      );
                      if (newText !== null) updateEditableText("note1Heading", newText);
                    }}
                  >
                    {editableText.note1Heading || "NOTE 1: SIGNIFICANT ACCOUNTING POLICIES"}
                  </span>
                ) : (
                  editableText.note1Heading || "NOTE 1: SIGNIFICANT ACCOUNTING POLICIES"
                )}
              </h4>
            </div>

            <div className="space-y-4">
              {note1Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isNote1TextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) => updateNote1SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isNote1TextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) => updateNote1SectionRow(section.id, rowIndex, e.target.value)}
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeNote1SectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isNote1TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote1SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote1Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote1TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click headings and use inputs to edit Note 1 content.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Note 2 Tab */}
      {activeTab === "note_2" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 2 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote2TextEditMode(!isNote2TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote2TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote2TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote2TextEditMode && (
                  <button
                    onClick={addNote2Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 2
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note2ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note2ClientName", newText);
                    }}
                  >
                    {editableText.note2ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note2ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note2ReportTitle || "Financial statements"
                      );
                      if (newText !== null) updateEditableText("note2ReportTitle", newText);
                    }}
                  >
                    {editableText.note2ReportTitle || "Financial statements"}
                  </span>
                ) : (
                  editableText.note2ReportTitle || "Financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note2Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note2Period", newText);
                    }}
                  >
                    {editableText.note2Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note2Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
              <h4 className="text-md font-semibold text-gray-800 mt-3">
                {isNote2TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit Note heading:",
                        editableText.note2Heading || "NOTE 2: PROPERTY, PLANT AND EQUIPMENT"
                      );
                      if (newText !== null) updateEditableText("note2Heading", newText);
                    }}
                  >
                    {editableText.note2Heading || "NOTE 2: PROPERTY, PLANT AND EQUIPMENT"}
                  </span>
                ) : (
                  editableText.note2Heading || "NOTE 2: PROPERTY, PLANT AND EQUIPMENT"
                )}
              </h4>
            </div>

            <div className="space-y-4">
              {note2Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isNote2TextEditMode ? (
                      <input
                        type="text"
                        value={section.subtitle}
                        onChange={(e) => updateNote2SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.subtitle
                    )}
                  </div>
                  <div className="space-y-2 text-sm text-gray-700">
                    {section.rows.map((row, rowIndex) => (
                      <div key={`${section.id}_row_${rowIndex}`} className="flex items-start gap-2">
                        {isNote2TextEditMode ? (
                          <>
                            <input
                              type="text"
                              value={row}
                              onChange={(e) => updateNote2SectionRow(section.id, rowIndex, e.target.value)}
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                            <button
                              type="button"
                              onClick={() => removeNote2SectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </>
                        ) : (
                          <p>{row}</p>
                        )}
                      </div>
                    ))}
                  </div>
                  {isNote2TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote2SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote2Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote2TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click headings and use inputs to edit Note 2 content.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Note 2 - 5 Tab */}
      {activeTab === "note_2_5" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 2 - 5 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote25TextEditMode(!isNote25TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote25TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote25TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote25TextEditMode && (
                  <button
                    onClick={addNote25Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 2 - 5
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote25TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note25ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note25ClientName", newText);
                    }}
                  >
                    {editableText.note25ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note25ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote25TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note25ReportTitle || "Annual report and financial statements"
                      );
                      if (newText !== null) updateEditableText("note25ReportTitle", newText);
                    }}
                  >
                    {editableText.note25ReportTitle || "Annual report and financial statements"}
                  </span>
                ) : (
                  editableText.note25ReportTitle || "Annual report and financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote25TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note25Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note25Period", newText);
                    }}
                  >
                    {editableText.note25Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note25Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
              <h4 className="text-md font-semibold text-gray-800 mt-3">
                {isNote25TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit Note heading:",
                        editableText.note25Heading || "NOTES (CONTINUED)"
                      );
                      if (newText !== null) updateEditableText("note25Heading", newText);
                    }}
                  >
                    {editableText.note25Heading || "NOTES (CONTINUED)"}
                  </span>
                ) : (
                  editableText.note25Heading || "NOTES (CONTINUED)"
                )}
              </h4>
            </div>

            <div className="space-y-4">
              {note25Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-2 font-semibold text-gray-900">
                    {isNote25TextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateNote25SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>

                  <table className="min-w-[760px] w-full text-sm text-gray-700">
                    <colgroup>
                      <col style={{ width: "60%" }} />
                      <col style={{ width: "20%" }} />
                      <col style={{ width: "20%" }} />
                      {isNote25TextEditMode && <col style={{ width: "140px" }} />}
                    </colgroup>
                    {section.showYearColumns && (
                      <thead>
                        <tr>
                          <th className="text-left py-1 px-2"></th>
                          <th className="text-right py-1 px-2 font-bold">{reportYear || "Current Year"}</th>
                          <th className="text-right py-1 px-2 font-bold">{comparisonYear || "Previous Year"}</th>
                          {isNote25TextEditMode && <th className="w-36"></th>}
                        </tr>
                        <tr>
                          <th className="text-left py-1 px-2"></th>
                          <th className="text-right py-1 px-2 font-bold">Shs</th>
                          <th className="text-right py-1 px-2 font-bold">Shs</th>
                          {isNote25TextEditMode && <th></th>}
                        </tr>
                      </thead>
                    )}
                    <tbody>
                      {section.rows.map((row, rowIndex) => {
                        const isAmountRow = row.rowType !== "text";
                        return (
                          <tr key={row.id} className="border-b border-gray-100">
                            <td className={`py-2 px-2 ${row.isBold ? "font-semibold" : ""} ${row.isItalic ? "italic" : ""}`}
                              colSpan={(!section.showYearColumns || !isAmountRow) && !isNote25TextEditMode ? 3 : 1}
                            >
                              {isNote25TextEditMode ? (
                                <input
                                  type="text"
                                  value={row.label}
                                  onChange={(e) => updateNote25SectionRow(section.id, rowIndex, e.target.value)}
                                  className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                  placeholder={`Line ${rowIndex + 1}`}
                                />
                              ) : (
                                <span style={{ paddingLeft: `${(row.indentLevel || 0) * 16}px` }}>{row.label}</span>
                              )}
                            </td>

                            {(section.showYearColumns && (isAmountRow || isNote25TextEditMode)) && (
                              <>
                                <td className="text-right py-2 px-2">
                                  {isNote25TextEditMode && isAmountRow ? (
                                    <input
                                      type="text"
                                      inputMode="decimal"
                                      value={row.currentAmount ?? ""}
                                      onChange={(e) =>
                                        updateNote25SectionRowAmount(section.id, rowIndex, "currentAmount", e.target.value)
                                      }
                                      className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                    />
                                  ) : (
                                    <span className={row.isBold ? "font-semibold" : ""}>
                                      {isAmountRow ? formatOptionalAmount(row.currentAmount) : ""}
                                    </span>
                                  )}
                                </td>
                                <td className="text-right py-2 px-2">
                                  {isNote25TextEditMode && isAmountRow ? (
                                    <input
                                      type="text"
                                      inputMode="decimal"
                                      value={row.previousAmount ?? ""}
                                      onChange={(e) =>
                                        updateNote25SectionRowAmount(section.id, rowIndex, "previousAmount", e.target.value)
                                      }
                                      className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                    />
                                  ) : (
                                    <span className={row.isBold ? "font-semibold" : ""}>
                                      {isAmountRow ? formatOptionalAmount(row.previousAmount) : ""}
                                    </span>
                                  )}
                                </td>
                              </>
                            )}

                            {isNote25TextEditMode && (
                              <td className="py-2 px-2">
                                <div className="flex flex-wrap items-center gap-2">
                                  <select
                                    value={row.rowType || "amount"}
                                    onChange={(e) =>
                                      updateNote25SectionRowMeta(section.id, rowIndex, {
                                        rowType: e.target.value as "amount" | "text",
                                      })
                                    }
                                    className="text-xs border rounded px-1 py-1"
                                  >
                                    <option value="text">Text</option>
                                    <option value="amount">Amount</option>
                                  </select>
                                  <label className="text-xs flex items-center gap-1">
                                    <input
                                      type="checkbox"
                                      checked={!!row.isBold}
                                      onChange={(e) =>
                                        updateNote25SectionRowMeta(section.id, rowIndex, { isBold: e.target.checked })
                                      }
                                    />
                                    Bold
                                  </label>
                                  <label className="text-xs flex items-center gap-1">
                                    <input
                                      type="checkbox"
                                      checked={!!row.isItalic}
                                      onChange={(e) =>
                                        updateNote25SectionRowMeta(section.id, rowIndex, { isItalic: e.target.checked })
                                      }
                                    />
                                    Italic
                                  </label>
                                  <button
                                    type="button"
                                    onClick={() => removeNote25SectionRow(section.id, rowIndex)}
                                    className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                  >
                                    Remove
                                  </button>
                                </div>
                              </td>
                            )}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>

                  {isNote25TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote25SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote25Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote25TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Click headings and use inputs to edit Note 2 - 5 content.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Note 6 - 8 Tab */}
      {activeTab === "note_6_8" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 6 - 8 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Corporate Tax Rate (%)
                </label>
                <input
                  type="text"
                  inputMode="decimal"
                  value={taxRateRaw}
                  onChange={(e) => {
                    const raw = e.target.value;
                    setTaxRateRaw(raw);
                    const pct = parseFloat(raw);
                    if (!isNaN(pct) && pct >= 0 && pct <= 100) {
                      setCorporateTaxRate(pct / 100);
                      setHasManualNote68Edits(false); // trigger rebuild
                    }
                  }}
                  onBlur={() => {
                    // On blur, clean up the display value
                    const pct = parseFloat(taxRateRaw);
                    if (isNaN(pct) || pct < 0 || pct > 100) {
                      setTaxRateRaw(String(Math.round(corporateTaxRate * 100)));
                    } else {
                      setTaxRateRaw(String(pct));
                    }
                  }}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="e.g. 30"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote68TextEditMode(!isNote68TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote68TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote68TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote68TextEditMode && (
                  <button
                    onClick={addNote68Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 6 - 8
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote68TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note68ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note68ClientName", newText);
                    }}
                  >
                    {editableText.note68ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note68ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote68TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note68ReportTitle || "Annual report and financial statements"
                      );
                      if (newText !== null) updateEditableText("note68ReportTitle", newText);
                    }}
                  >
                    {editableText.note68ReportTitle || "Annual report and financial statements"}
                  </span>
                ) : (
                  editableText.note68ReportTitle || "Annual report and financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote68TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note68Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note68Period", newText);
                    }}
                  >
                    {editableText.note68Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note68Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
              <h4 className="text-md font-semibold text-gray-800 mt-3">
                {isNote68TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit Note heading:",
                        editableText.note68Heading || "NOTES (CONTINUED)"
                      );
                      if (newText !== null) updateEditableText("note68Heading", newText);
                    }}
                  >
                    {editableText.note68Heading || "NOTES (CONTINUED)"}
                  </span>
                ) : (
                  editableText.note68Heading || "NOTES (CONTINUED)"
                )}
              </h4>
            </div>

            <div className="space-y-6">
              {note68Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-2 font-semibold text-gray-900 text-2xl">
                    {isNote68TextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateNote68SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>
                  <table className="min-w-[760px] w-full text-sm text-gray-800">
                    <colgroup>
                      <col style={{ width: "60%" }} />
                      <col style={{ width: "20%" }} />
                      <col style={{ width: "20%" }} />
                      {isNote68TextEditMode && <col style={{ width: "120px" }} />}
                    </colgroup>
                    {(section.showYearColumns || section.currentColumnLabel || section.previousColumnLabel) && (
                      <thead>
                        <tr>
                          <th className="text-left py-1 px-2"></th>
                          <th className="text-right py-1 px-2 font-bold">
                            {section.showYearColumns ? (reportYear || "Current Year") : (
                              isNote68TextEditMode ? (
                                <input
                                  type="text"
                                  value={section.currentColumnLabel || ""}
                                  onChange={(e) =>
                                    updateNote68SectionColumnLabel(section.id, "currentColumnLabel", e.target.value)
                                  }
                                  className="w-40 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                  placeholder="Current column label"
                                />
                              ) : (
                                section.currentColumnLabel || ""
                              )
                            )}
                          </th>
                          <th className="text-right py-1 px-2 font-bold">
                            {section.showYearColumns ? (comparisonYear || "Previous Year") : (
                              isNote68TextEditMode ? (
                                <input
                                  type="text"
                                  value={section.previousColumnLabel || ""}
                                  onChange={(e) =>
                                    updateNote68SectionColumnLabel(section.id, "previousColumnLabel", e.target.value)
                                  }
                                  className="w-40 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                  placeholder="Previous column label"
                                />
                              ) : (
                                section.previousColumnLabel || ""
                              )
                            )}
                          </th>
                          {isNote68TextEditMode && <th className="w-24"></th>}
                        </tr>
                        {section.showShsRow && (
                          <tr>
                            <th className="text-left py-1 px-2"></th>
                            <th className="text-right py-1 px-2 font-bold">
                              {section.currentColumnLabel && section.currentColumnLabel.toLowerCase().includes("shares")
                                ? ""
                                : "Shs"}
                            </th>
                            <th className="text-right py-1 px-2 font-bold">Shs</th>
                            {isNote68TextEditMode && <th></th>}
                          </tr>
                        )}
                      </thead>
                    )}
                    <tbody>
                      {section.rows.map((row, rowIndex) => (
                        <tr key={`${section.id}_${row.id}`} className="border-b border-gray-100">
                          <td className={`py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {isNote68TextEditMode ? (
                              <input
                                type="text"
                                value={row.label}
                                onChange={(e) => updateNote68SectionRow(section.id, rowIndex, e.target.value)}
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder={`Line ${rowIndex + 1}`}
                              />
                            ) : (
                              <span>{`${" ".repeat((row.indentLevel || 0) * 2)}${row.label}`}</span>
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote68TextEditMode ? (
                                <span className="text-xs text-gray-500">Text row</span>
                              ) : (
                                "-"
                              )
                            ) : isNote68TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.currentAmount ?? ""}
                                onChange={(e) =>
                                  updateNote68SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "currentAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.currentAmount)
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote68TextEditMode ? (
                                <span className="text-xs text-gray-500">Text row</span>
                              ) : (
                                "-"
                              )
                            ) : isNote68TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.previousAmount ?? ""}
                                onChange={(e) =>
                                  updateNote68SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "previousAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.previousAmount)
                            )}
                          </td>
                          {isNote68TextEditMode && (
                            <td className="py-2 px-2 text-right">
                              <div className="flex items-center justify-end gap-2">
                                <select
                                  value={row.rowType || "amount"}
                                  onChange={(e) =>
                                    updateNote68SectionRowMeta(section.id, rowIndex, {
                                      rowType: e.target.value as "amount" | "text",
                                    })
                                  }
                                  className="text-xs border rounded px-1 py-1"
                                >
                                  <option value="amount">Amount</option>
                                  <option value="text">Text</option>
                                </select>
                                <label className="text-xs flex items-center gap-1">
                                  <input
                                    type="checkbox"
                                    checked={!!row.isBold}
                                    onChange={(e) =>
                                      updateNote68SectionRowMeta(section.id, rowIndex, {
                                        isBold: e.target.checked,
                                      })
                                    }
                                  />
                                  Bold
                                </label>
                                <button
                                  type="button"
                                  onClick={() => removeNote68SectionRow(section.id, rowIndex)}
                                  className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                >
                                  Remove
                                </button>
                              </div>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {isNote68TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote68SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote68Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote68TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Update row labels and current/previous year values directly in the table.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Note 9 - 11 Tab */}
      {activeTab === "note_9_11" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 9 - 11 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote911TextEditMode(!isNote911TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote911TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote911TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote911TextEditMode && (
                  <button
                    onClick={addNote911Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 9 - 11
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote911TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note911ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note911ClientName", newText);
                    }}
                  >
                    {editableText.note911ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note911ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote911TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note911ReportTitle || "Annual report and financial statements"
                      );
                      if (newText !== null) updateEditableText("note911ReportTitle", newText);
                    }}
                  >
                    {editableText.note911ReportTitle || "Annual report and financial statements"}
                  </span>
                ) : (
                  editableText.note911ReportTitle || "Annual report and financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote911TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note911Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note911Period", newText);
                    }}
                  >
                    {editableText.note911Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note911Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-6">
              {note911Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-2 font-semibold text-gray-900 text-2xl">
                    {isNote911TextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateNote911SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>

                  <table className="min-w-[760px] w-full text-sm text-gray-800">
                    <colgroup>
                      <col style={{ width: "60%" }} />
                      <col style={{ width: "20%" }} />
                      <col style={{ width: "20%" }} />
                      {isNote911TextEditMode && <col style={{ width: "120px" }} />}
                    </colgroup>
                    {section.showYearColumns && (
                      <thead>
                        <tr>
                          <th className="text-left py-1 px-2"></th>
                          <th className="text-right py-1 px-2 font-bold">{reportYear || "Current Year"}</th>
                          <th className="text-right py-1 px-2 font-bold">{comparisonYear || "Previous Year"}</th>
                          {isNote911TextEditMode && <th className="w-24"></th>}
                        </tr>
                        {section.showShsRow && (
                          <tr>
                            <th className="text-left py-1 px-2"></th>
                            <th className="text-right py-1 px-2 font-bold">Shs</th>
                            <th className="text-right py-1 px-2 font-bold">Shs</th>
                            {isNote911TextEditMode && <th></th>}
                          </tr>
                        )}
                      </thead>
                    )}
                    <tbody>
                      {section.rows.map((row, rowIndex) => (
                        <tr key={`${section.id}_${row.id}`} className="border-b border-gray-100">
                          <td className={`py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {isNote911TextEditMode ? (
                              <input
                                type="text"
                                value={row.label}
                                onChange={(e) => updateNote911SectionRow(section.id, rowIndex, e.target.value)}
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder={`Line ${rowIndex + 1}`}
                              />
                            ) : (
                              <span>{`${" ".repeat((row.indentLevel || 0) * 2)}${row.label}`}</span>
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote911TextEditMode ? <span className="text-xs text-gray-500">Text row</span> : "-"
                            ) : isNote911TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.currentAmount ?? ""}
                                onChange={(e) =>
                                  updateNote911SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "currentAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.currentAmount)
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote911TextEditMode ? <span className="text-xs text-gray-500">Text row</span> : "-"
                            ) : isNote911TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.previousAmount ?? ""}
                                onChange={(e) =>
                                  updateNote911SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "previousAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.previousAmount)
                            )}
                          </td>
                          {isNote911TextEditMode && (
                            <td className="py-2 px-2 text-right">
                              <div className="flex items-center justify-end gap-2">
                                <select
                                  value={row.rowType || "amount"}
                                  onChange={(e) =>
                                    updateNote911SectionRowMeta(section.id, rowIndex, {
                                      rowType: e.target.value as "amount" | "text",
                                    })
                                  }
                                  className="text-xs border rounded px-1 py-1"
                                >
                                  <option value="amount">Amount</option>
                                  <option value="text">Text</option>
                                </select>
                                <label className="text-xs flex items-center gap-1">
                                  <input
                                    type="checkbox"
                                    checked={!!row.isBold}
                                    onChange={(e) =>
                                      updateNote911SectionRowMeta(section.id, rowIndex, {
                                        isBold: e.target.checked,
                                      })
                                    }
                                  />
                                  Bold
                                </label>
                                <button
                                  type="button"
                                  onClick={() => removeNote911SectionRow(section.id, rowIndex)}
                                  className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                >
                                  Remove
                                </button>
                              </div>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>

                  {isNote911TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote911SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote911Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote911TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Update row labels and current/previous year values directly in the table.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Note 12 - 13 Tab */}
      {activeTab === "note_12_13" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Note 12 - 13 Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsNote1213TextEditMode(!isNote1213TextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isNote1213TextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isNote1213TextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isNote1213TextEditMode && (
                  <button
                    onClick={addNote1213Section}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Note 12 - 13
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isNote1213TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.note1213ClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("note1213ClientName", newText);
                    }}
                  >
                    {editableText.note1213ClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.note1213ClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isNote1213TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.note1213ReportTitle || "Annual report and financial statements"
                      );
                      if (newText !== null) updateEditableText("note1213ReportTitle", newText);
                    }}
                  >
                    {editableText.note1213ReportTitle || "Annual report and financial statements"}
                  </span>
                ) : (
                  editableText.note1213ReportTitle || "Annual report and financial statements"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isNote1213TextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.note1213Period || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("note1213Period", newText);
                    }}
                  >
                    {editableText.note1213Period || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.note1213Period || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-6">
              {note1213Sections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-2 font-semibold text-gray-900 text-2xl">
                    {isNote1213TextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateNote1213SectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>

                  <table className="min-w-[760px] w-full text-sm text-gray-800">
                    <colgroup>
                      <col style={{ width: "60%" }} />
                      <col style={{ width: "20%" }} />
                      <col style={{ width: "20%" }} />
                      {isNote1213TextEditMode && <col style={{ width: "120px" }} />}
                    </colgroup>
                    {section.showYearColumns && (
                      <thead>
                        <tr>
                          <th className="text-left py-1 px-2"></th>
                          <th className="text-right py-1 px-2 font-bold">{reportYear || "Current Year"}</th>
                          <th className="text-right py-1 px-2 font-bold">{comparisonYear || "Previous Year"}</th>
                          {isNote1213TextEditMode && <th className="w-24"></th>}
                        </tr>
                        {section.showShsRow && (
                          <tr>
                            <th className="text-left py-1 px-2"></th>
                            <th className="text-right py-1 px-2 font-bold">Shs</th>
                            <th className="text-right py-1 px-2 font-bold">Shs</th>
                            {isNote1213TextEditMode && <th></th>}
                          </tr>
                        )}
                      </thead>
                    )}
                    <tbody>
                      {section.rows.map((row, rowIndex) => (
                        <tr key={`${section.id}_${row.id}`} className="border-b border-gray-100">
                          <td className={`py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {isNote1213TextEditMode ? (
                              <input
                                type="text"
                                value={row.label}
                                onChange={(e) => updateNote1213SectionRow(section.id, rowIndex, e.target.value)}
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder={`Line ${rowIndex + 1}`}
                              />
                            ) : (
                              <span>{`${" ".repeat((row.indentLevel || 0) * 2)}${row.label}`}</span>
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote1213TextEditMode ? <span className="text-xs text-gray-500">Text row</span> : "-"
                            ) : isNote1213TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.currentAmount ?? ""}
                                onChange={(e) =>
                                  updateNote1213SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "currentAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.currentAmount)
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold text-xl" : ""}`}>
                            {row.rowType === "text" ? (
                              isNote1213TextEditMode ? <span className="text-xs text-gray-500">Text row</span> : "-"
                            ) : isNote1213TextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.previousAmount ?? ""}
                                onChange={(e) =>
                                  updateNote1213SectionRowAmount(
                                    section.id,
                                    rowIndex,
                                    "previousAmount",
                                    e.target.value
                                  )
                                }
                                className="w-32 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.previousAmount)
                            )}
                          </td>
                          {isNote1213TextEditMode && (
                            <td className="py-2 px-2 text-right">
                              <div className="flex items-center justify-end gap-2">
                                <select
                                  value={row.rowType || "amount"}
                                  onChange={(e) =>
                                    updateNote1213SectionRowMeta(section.id, rowIndex, {
                                      rowType: e.target.value as "amount" | "text",
                                    })
                                  }
                                  className="text-xs border rounded px-1 py-1"
                                >
                                  <option value="amount">Amount</option>
                                  <option value="text">Text</option>
                                </select>
                                <label className="text-xs flex items-center gap-1">
                                  <input
                                    type="checkbox"
                                    checked={!!row.isBold}
                                    onChange={(e) =>
                                      updateNote1213SectionRowMeta(section.id, rowIndex, {
                                        isBold: e.target.checked,
                                      })
                                    }
                                  />
                                  Bold
                                </label>
                                <button
                                  type="button"
                                  onClick={() => removeNote1213SectionRow(section.id, rowIndex)}
                                  className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                >
                                  Remove
                                </button>
                              </div>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>

                  {isNote1213TextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addNote1213SectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeNote1213Section(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isNote1213TextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Update row labels and current/previous year values directly in the table.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Operating Expenses Tab */}
      {activeTab === "operating_expenses" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Operating Expenses Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsOperatingExpensesTextEditMode(!isOperatingExpensesTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isOperatingExpensesTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isOperatingExpensesTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isOperatingExpensesTextEditMode && (
                  <button
                    onClick={addOperatingExpensesSection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Operating Expenses
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isOperatingExpensesTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.operatingExpensesClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("operatingExpensesClientName", newText);
                    }}
                  >
                    {editableText.operatingExpensesClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.operatingExpensesClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md text-gray-700">
                {isOperatingExpensesTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.operatingExpensesReportTitle || "Schedule of operating expenditure"
                      );
                      if (newText !== null) updateEditableText("operatingExpensesReportTitle", newText);
                    }}
                  >
                    {editableText.operatingExpensesReportTitle || "Schedule of operating expenditure"}
                  </span>
                ) : (
                  editableText.operatingExpensesReportTitle || "Schedule of operating expenditure"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isOperatingExpensesTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.operatingExpensesPeriod || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("operatingExpensesPeriod", newText);
                    }}
                  >
                    {editableText.operatingExpensesPeriod || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.operatingExpensesPeriod || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-6">
              {operatingExpensesSections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-3 font-semibold text-gray-900 text-3xl">
                    {isOperatingExpensesTextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateOperatingExpensesSectionSubtitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>
                  <table className="min-w-[760px] w-full text-sm text-gray-800">
                    <colgroup>
                      <col className="w-[60%]" />
                      <col className="w-[20%]" />
                      <col className="w-[20%]" />
                      {isOperatingExpensesTextEditMode && <col className="w-[80px]" />}
                    </colgroup>
                    <thead>
                      <tr>
                        <th className="text-left py-1 px-2 text-xs font-semibold text-gray-500"></th>
                        <th className="text-right py-1 px-2 text-xs font-semibold text-gray-700">{reportYear || "Current Year"}</th>
                        <th className="text-right py-1 px-2 text-xs font-semibold text-gray-700">{comparisonYear || "Previous Year"}</th>
                        {isOperatingExpensesTextEditMode && <th></th>}
                      </tr>
                      <tr>
                        <th className="text-left pb-1 px-2"></th>
                        <th className="text-right pb-1 px-2 text-xs font-semibold text-gray-500">Shs</th>
                        <th className="text-right pb-1 px-2 text-xs font-semibold text-gray-500">Shs</th>
                        {isOperatingExpensesTextEditMode && <th></th>}
                      </tr>
                    </thead>
                    <tbody>
                    {section.rows.map((row, rowIndex) => (
                      <tr key={`${section.id}_row_${row.id}`} className="border-b border-gray-100">
                        <td className={`py-2 px-2 ${row.isBold ? "font-bold border-t border-gray-300" : ""}`}>
                        {isOperatingExpensesTextEditMode ? (
                          <div className="flex items-start gap-2">
                            <input
                              type="text"
                              value={row.label}
                              onChange={(e) =>
                                updateOperatingExpensesSectionRow(section.id, rowIndex, e.target.value)
                              }
                              className="flex-1 px-2 py-1 border border-gray-300 rounded-md text-sm"
                              placeholder={`Line ${rowIndex + 1}`}
                            />
                          </div>
                        ) : (
                          <span>{row.label}</span>
                        )}
                        </td>
                        <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold border-t border-gray-300" : ""}`}>
                          {isOperatingExpensesTextEditMode ? (
                            <input
                              type="text"
                              inputMode="decimal"
                              value={row.currentAmount ?? ""}
                              onChange={(e) =>
                                updateOperatingExpensesSectionRowAmount(
                                  section.id,
                                  rowIndex,
                                  "currentAmount",
                                  e.target.value
                                )
                              }
                              className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                              placeholder="-"
                            />
                          ) : (
                            formatOptionalAmount(row.currentAmount)
                          )}
                        </td>
                        <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold border-t border-gray-300" : ""}`}>
                          {isOperatingExpensesTextEditMode ? (
                            <input
                              type="text"
                              inputMode="decimal"
                              value={row.previousAmount ?? ""}
                              onChange={(e) =>
                                updateOperatingExpensesSectionRowAmount(
                                  section.id,
                                  rowIndex,
                                  "previousAmount",
                                  e.target.value
                                )
                              }
                              className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                              placeholder="-"
                            />
                          ) : (
                            formatOptionalAmount(row.previousAmount)
                          )}
                        </td>
                        {isOperatingExpensesTextEditMode && (
                          <td className="py-2 px-2 text-right">
                            <button
                              type="button"
                              onClick={() => removeOperatingExpensesSectionRow(section.id, rowIndex)}
                              className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                            >
                              Remove
                            </button>
                          </td>
                        )}
                      </tr>
                    ))}
                    </tbody>
                  </table>
                  {isOperatingExpensesTextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addOperatingExpensesSectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeOperatingExpensesSection(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isOperatingExpensesTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Update row labels and amounts for both years directly in the table.
              </div>
            )}

            <div className="mt-8 text-sm text-gray-600">
              <p>Generated on: {new Date().toLocaleDateString()}</p>
              <p>Project: {project.name}</p>
            </div>
          </div>
        </div>
      )}

      {/* Tax Comp Tab */}
      {activeTab === "tax_comp" && (
        <div className="space-y-6">
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Tax Comp Parameters</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Report Year</label>
                <input
                  type="text"
                  value={reportYear}
                  onChange={(e) => setReportYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2025"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Comparison Year</label>
                <input
                  type="text"
                  value={comparisonYear}
                  onChange={(e) => setComparisonYear(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="2024"
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={() => setIsTaxCompTextEditMode(!isTaxCompTextEditMode)}
                  className={`px-4 py-2 rounded-md transition-colors ${
                    isTaxCompTextEditMode
                      ? "bg-purple-600 text-white hover:bg-purple-700"
                      : "bg-gray-600 text-white hover:bg-gray-700"
                  }`}
                >
                  {isTaxCompTextEditMode ? "Exit Text Edit" : "Text Edit"}
                </button>
                {isTaxCompTextEditMode && (
                  <button
                    onClick={addTaxCompSection}
                    className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors"
                  >
                    Add Section
                  </button>
                )}
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print Tax Comp
                </button>
              </div>
            </div>
          </div>

          <div ref={printRef} className="bg-white border rounded-lg p-6">
            <div className="text-center mb-6">
              <h1 className="text-xl font-bold text-gray-900">
                {isTaxCompTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit company name:",
                        editableText.taxCompClientName || project.clientName.toUpperCase()
                      );
                      if (newText !== null) updateEditableText("taxCompClientName", newText);
                    }}
                  >
                    {editableText.taxCompClientName || project.clientName.toUpperCase()}
                  </span>
                ) : (
                  editableText.taxCompClientName || project.clientName.toUpperCase()
                )}
              </h1>
              <h2 className="text-md font-semibold text-gray-800">
                {isTaxCompTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit report title:",
                        editableText.taxCompReportTitle || "TAX COMPUTATION"
                      );
                      if (newText !== null) updateEditableText("taxCompReportTitle", newText);
                    }}
                  >
                    {editableText.taxCompReportTitle || "TAX COMPUTATION"}
                  </span>
                ) : (
                  editableText.taxCompReportTitle || "TAX COMPUTATION"
                )}
              </h2>
              <h3 className="text-sm text-gray-600">
                {isTaxCompTextEditMode ? (
                  <span
                    className="cursor-pointer hover:bg-blue-50 hover:border hover:border-blue-200 rounded px-1"
                    onClick={() => {
                      const newText = prompt(
                        "Edit period:",
                        editableText.taxCompPeriod || `For the period ended 31st December ${reportYear}`
                      );
                      if (newText !== null) updateEditableText("taxCompPeriod", newText);
                    }}
                  >
                    {editableText.taxCompPeriod || `For the period ended 31st December ${reportYear}`}
                  </span>
                ) : (
                  editableText.taxCompPeriod || `For the period ended 31st December ${reportYear}`
                )}
              </h3>
            </div>

            <div className="space-y-6">
              {taxCompSections.map((section) => (
                <div key={section.id} className="border border-gray-200 rounded-md p-4 overflow-x-auto">
                  <div className="mb-3 font-semibold text-gray-900 text-xl">
                    {isTaxCompTextEditMode ? (
                      <input
                        type="text"
                        value={section.title}
                        onChange={(e) => updateTaxCompSectionTitle(section.id, e.target.value)}
                        className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                        placeholder="Section title"
                      />
                    ) : (
                      section.title
                    )}
                  </div>
                  <table className="min-w-[760px] w-full text-sm text-gray-800">
                    <thead>
                      {section.showYearColumns && (
                        <>
                          <tr>
                            <th className="text-left py-2 px-2 w-[60%]"></th>
                            <th className="text-right py-2 px-2 font-bold">{reportYear || "Current Year"}</th>
                            <th className="text-right py-2 px-2 font-bold">{comparisonYear || "Previous Year"}</th>
                            {isTaxCompTextEditMode && <th className="py-2 px-2"></th>}
                          </tr>
                          {section.showShsRow && (
                            <tr>
                              <th className="text-left py-1 px-2"></th>
                              <th className="text-right py-1 px-2 font-bold">Shs</th>
                              <th className="text-right py-1 px-2 font-bold">Shs</th>
                              {isTaxCompTextEditMode && <th className="py-1 px-2"></th>}
                            </tr>
                          )}
                        </>
                      )}
                    </thead>
                    <tbody>
                      {section.rows.map((row, rowIndex) => (
                        <tr key={`${section.id}_row_${row.id}`} className="border-b border-gray-100">
                          <td className="py-2 px-2 align-top">
                            {isTaxCompTextEditMode ? (
                              <input
                                type="text"
                                value={row.label}
                                onChange={(e) => updateTaxCompSectionRow(section.id, rowIndex, e.target.value)}
                                className="w-full px-2 py-1 border border-gray-300 rounded-md text-sm"
                                placeholder={`Line ${rowIndex + 1}`}
                              />
                            ) : (
                              <span className={`${row.isBold ? "font-bold" : ""}`}>
                                {" ".repeat((row.indentLevel || 0) * 2)}
                                {row.label}
                              </span>
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold" : ""}`}>
                            {row.rowType === "text" ? (
                              ""
                            ) : isTaxCompTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.currentAmount ?? ""}
                                onChange={(e) =>
                                  updateTaxCompSectionRowAmount(section.id, rowIndex, "currentAmount", e.target.value)
                                }
                                className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.currentAmount)
                            )}
                          </td>
                          <td className={`text-right py-2 px-2 ${row.isBold ? "font-bold" : ""}`}>
                            {row.rowType === "text" ? (
                              ""
                            ) : isTaxCompTextEditMode ? (
                              <input
                                type="text"

                                inputMode="decimal"
                                value={row.previousAmount ?? ""}
                                onChange={(e) =>
                                  updateTaxCompSectionRowAmount(section.id, rowIndex, "previousAmount", e.target.value)
                                }
                                className="w-36 px-2 py-1 border border-gray-300 rounded-md text-sm text-right"
                                placeholder="-"
                              />
                            ) : (
                              formatOptionalAmount(row.previousAmount)
                            )}
                          </td>
                          {isTaxCompTextEditMode && (
                            <td className="py-2 px-2">
                              <div className="flex items-center justify-end gap-2">
                                <select
                                  value={row.rowType || "amount"}
                                  onChange={(e) =>
                                    updateTaxCompSectionRowMeta(section.id, rowIndex, {
                                      rowType: e.target.value as "amount" | "text",
                                    })
                                  }
                                  className="text-xs border rounded px-1 py-1"
                                >
                                  <option value="amount">Amount</option>
                                  <option value="text">Text</option>
                                </select>
                                <label className="text-xs flex items-center gap-1">
                                  <input
                                    type="checkbox"
                                    checked={!!row.isBold}
                                    onChange={(e) =>
                                      updateTaxCompSectionRowMeta(section.id, rowIndex, { isBold: e.target.checked })
                                    }
                                  />
                                  Bold
                                </label>
                                <button
                                  type="button"
                                  onClick={() => removeTaxCompSectionRow(section.id, rowIndex)}
                                  className="text-xs px-2 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                                >
                                  Remove
                                </button>
                              </div>
                            </td>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {isTaxCompTextEditMode && (
                    <div className="mt-3 flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addTaxCompSectionRow(section.id)}
                        className="text-xs px-3 py-1 bg-green-100 text-green-700 rounded hover:bg-green-200"
                      >
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => removeTaxCompSection(section.id)}
                        className="text-xs px-3 py-1 bg-red-100 text-red-700 rounded hover:bg-red-200"
                      >
                        Remove Section
                      </button>
                    </div>
                  )}
                </div>
              ))}
            </div>

            {isTaxCompTextEditMode && (
              <div className="mt-4 text-sm text-purple-600 bg-purple-50 p-2 rounded">
                Text Edit Mode: Update Tax Comp text rows and current/previous year amounts directly.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Audit Summary Tab */}
      {activeTab === "audit_summary" && (
        <div className="space-y-6">
          {/* Save Report Controls */}
          <div className="bg-gray-50 rounded-lg p-4">
            <h3 className="font-medium text-gray-900 mb-4">Save Audit Summary</h3>
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Report Name
                </label>
                <input
                  type="text"
                  value={customReportName}
                  onChange={(e) => setCustomReportName(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Audit Summary Report"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">
                  Notes (Optional)
                </label>
                <input
                  type="text"
                  value={reportNotes}
                  onChange={(e) => setReportNotes(e.target.value)}
                  className="w-full px-3 py-2 border border-gray-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500"
                  placeholder="Additional notes..."
                />
              </div>
              <div className="flex items-end gap-2">
                <button
                  onClick={handleDownloadConsolidatedWorkbook}
                  disabled={isExcelGenerating}
                  className="bg-emerald-600 text-white px-4 py-2 rounded-md hover:bg-emerald-700 transition-colors disabled:opacity-50"
                >
                  {isExcelGenerating ? "Generating..." : "Download Full Excel"}
                </button>
                <button
                  onClick={handlePrint}
                  className="bg-blue-600 text-white px-4 py-2 rounded-md hover:bg-blue-700 transition-colors"
                >
                  Print
                </button>
                <button
                  onClick={() => handleSaveReport("audit_summary", auditSummaryData)}
                  disabled={!customReportName.trim() || !auditSummaryData}
                  className="bg-green-600 text-white px-4 py-2 rounded-md hover:bg-green-700 transition-colors disabled:opacity-50"
                >
                  Save Report
                </button>
              </div>
            </div>
            <div className="mt-3 text-sm text-gray-600">
              In Excel, columns <span className="font-medium">Ref No. / Dr / Cr / Ref No.</span> are grouped
              so you can hide/unhide them directly from the sheet outline controls.
            </div>
          </div>

          {/* Audit Summary Report */}
          {auditSummaryData && (
            <div ref={printRef} className="bg-white border rounded-lg p-6">
              <div className="text-center mb-6">
                <h1 className="text-2xl font-bold text-gray-900">Audit Summary Report</h1>
                <h2 className="text-lg font-semibold text-gray-700">{auditSummaryData.clientName}</h2>
                <h3 className="text-md text-gray-600">Audit Period: {auditSummaryData.auditPeriod}</h3>
                <h4 className="text-sm text-gray-500">Project: {auditSummaryData.projectName}</h4>
              </div>

              {/* Executive Summary */}
              <div className="mb-8">
                <h3 className="text-lg font-semibold text-gray-800 mb-4 border-b border-gray-300 pb-2">
                  Executive Summary
                </h3>
                <div className="grid grid-cols-2 md:grid-cols-3 gap-4">
                  <div className="bg-blue-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-blue-600">{auditSummaryData.summary.totalRisksIdentified}</div>
                    <div className="text-sm text-gray-600">Risks Identified</div>
                  </div>
                  <div className="bg-green-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-green-600">{auditSummaryData.summary.totalRisksConfirmed}</div>
                    <div className="text-sm text-gray-600">Risks Confirmed</div>
                  </div>
                  <div className="bg-yellow-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-yellow-600">{auditSummaryData.summary.totalRisksPending}</div>
                    <div className="text-sm text-gray-600">Risks Pending</div>
                  </div>
                  <div className="bg-purple-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-purple-600">{auditSummaryData.summary.totalDocuments}</div>
                    <div className="text-sm text-gray-600">Documents</div>
                  </div>
                  <div className="bg-indigo-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-indigo-600">{auditSummaryData.summary.completedBrainstormingSessions}</div>
                    <div className="text-sm text-gray-600">Sessions Completed</div>
                  </div>
                  <div className="bg-pink-50 p-4 rounded-lg">
                    <div className="text-2xl font-bold text-pink-600">{auditSummaryData.summary.totalSelectedRisks}</div>
                    <div className="text-sm text-gray-600">Selected Risks</div>
                  </div>
                </div>
              </div>

              {/* Risk Analysis */}
              <div className="mb-8">
                <h3 className="text-lg font-semibold text-gray-800 mb-4 border-b border-gray-300 pb-2">
                  Risk Analysis
                </h3>
                <div className="space-y-3">
                  {auditSummaryData.identifiedRisks.slice(0, 10).map((risk, index) => (
                    <div key={index} className="flex justify-between items-center p-3 bg-gray-50 rounded">
                      <div className="flex-1">
                        <div className="font-medium text-sm">{risk.description}</div>
                        <div className="text-xs text-gray-600">{risk.category}</div>
                      </div>
                      <div className="flex gap-2">
                        <span className={`px-2 py-1 text-xs rounded ${
                          risk.severity === "critical" ? "bg-red-100 text-red-800" :
                          risk.severity === "high" ? "bg-orange-100 text-orange-800" :
                          risk.severity === "medium" ? "bg-yellow-100 text-yellow-800" :
                          "bg-green-100 text-green-800"
                        }`}>
                          {risk.severity}
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              {/* Documents Summary */}
              <div className="mb-8">
                <h3 className="text-lg font-semibold text-gray-800 mb-4 border-b border-gray-300 pb-2">
                  Documents Summary
                </h3>
                <div className="grid grid-cols-2 md:grid-cols-3 gap-4">
                  {Object.entries(auditSummaryData.documentsSummary.byStep).map(([step, count]) => (
                    <div key={step} className="bg-gray-50 p-3 rounded">
                      <div className="font-medium text-sm capitalize">{step.replace('_', ' ')}</div>
                      <div className="text-lg font-bold text-gray-700">{count} documents</div>
                    </div>
                  ))}
                </div>
                <div className="mt-4 text-sm text-gray-600">
                  Total Storage Used: {(auditSummaryData.documentsSummary.totalSize / (1024 * 1024)).toFixed(2)} MB
                </div>
              </div>

              <div className="mt-8 text-sm text-gray-600">
                <p>Generated on: {new Date().toLocaleDateString()}</p>
                <p>Status: {auditSummaryData.projectStatus}</p>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Saved Reports Tab */}
      {activeTab === "saved_reports" && (
        <div className="space-y-6">
          <div>
            <h3 className="font-medium text-gray-900 mb-4">Saved Reports</h3>
            <div className="space-y-3">
              {savedReports && savedReports.length > 0 ? (
                savedReports.map((report) => (
                  <div key={report._id} className="bg-white border rounded-lg p-4">
                    <div className="flex justify-between items-start mb-2">
                      <div>
                        <h4 className="font-medium text-gray-900">{report.reportName}</h4>
                        <p className="text-sm text-gray-600 capitalize">{report.reportType.replace('_', ' ')} Report</p>
                      </div>
                      <span className="text-sm text-gray-500">
                        {new Date(report.createdAt).toLocaleDateString()}
                      </span>
                    </div>
                    {report.notes && (
                      <p className="text-sm text-gray-600 mb-2">{report.notes}</p>
                    )}
                    <div className="flex gap-2">
                      <button
                        onClick={() => {
                          // View report functionality would go here
                          toast.info("View report functionality coming soon");
                        }}
                        className="text-blue-600 hover:text-blue-800 text-sm font-medium"
                      >
                        View
                      </button>
                      <button
                        onClick={() => {
                          // Download report functionality would go here
                          toast.info("Download report functionality coming soon");
                        }}
                        className="text-green-600 hover:text-green-800 text-sm font-medium"
                      >
                        Download
                      </button>
                    </div>
                  </div>
                ))
              ) : (
                <div className="text-center py-8 text-gray-500">
                  No reports saved yet. Generate and save reports from the other tabs.
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Documents Tab */}
      {activeTab === "documents" && (
        <DocumentUpload projectId={project._id} step="reporting" />
      )}

      {/* Navigation Buttons */}
      <div className="mt-8 flex justify-between">
        {onGoToPreviousStep && (
          <button
            onClick={onGoToPreviousStep}
            className="bg-gray-600 text-white px-6 py-3 rounded-lg hover:bg-gray-700 transition-colors"
          >
            ← Back to Risk Confirmation
          </button>
        )}
        <button
          onClick={handleCompleteAudit}
          className="bg-green-600 text-white px-6 py-3 rounded-lg hover:bg-green-700 transition-colors ml-auto"
        >
          Complete Audit ✓
        </button>
      </div>
    </div>
  );
}