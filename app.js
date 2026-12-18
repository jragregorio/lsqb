import { createClient } from "https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/+esm";

const STORAGE_KEY = "luxeshade-quote-builder-v2";

const BRAND_THEMES = {
  luxe: {
    pdf: {
      watermarkWidth: 220,
      watermarkOpacity: 0.16,
      borderColor: "#c9b49c",
      accentColor: "#c47a28",
      textColor: "#15110e",
      lightFill: "#efe3d3",
      accentFill: "#e6d0b8",
    },
    logoAssetKey: "luxe",
  },
  nds: {
    pdf: {
      watermarkWidth: 260,
      watermarkOpacity: 0.14,
      borderColor: "#e4c7c6",
      accentColor: "#8b322c",
      textColor: "#2b2422",
      lightFill: "#f7eaea",
      accentFill: "#f2dada",
    },
    logoAssetKey: "nds",
  },
  kk: {
    pdf: {
      watermarkWidth: 250,
      watermarkOpacity: 0.1,
      borderColor: "#e0e0e0",
      accentColor: "#111111",
      textColor: "#1a1a1a",
      lightFill: "#f3f3f3",
      accentFill: "#eaeaea",
    },
    logoAssetKey: "kk",
  },
};
const SAMPLE_PRICELIST_PATH = "./data/pricelist.csv";
const MINIMUM_SQUARE_FEET = 15;
const SUPABASE_URL = "https://pdadkkpizdsdiavziimh.supabase.co";
const SUPABASE_ANON_KEY =
  "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InBkYWRra3BpemRzZGlhdnppaW1oIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzYyNTgwMDksImV4cCI6MjA5MTgzNDAwOX0.ycNCa_FPKV8z_XWlSxttWyK46cviIwRok6oyJCFePFo";

const supabase = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

const currencyFormatter = new Intl.NumberFormat("en-PH", {
  style: "currency",
  currency: "PHP",
});

const dateTimeFormatter = new Intl.DateTimeFormat("en-PH", {
  dateStyle: "medium",
  timeStyle: "short",
});

const contractDateFormatter = new Intl.DateTimeFormat("en-PH", {
  dateStyle: "long",
});

const PDFMAKE_TENOR_SANS_URL =
  "https://cdn.jsdelivr.net/fontsource/fonts/tenor-sans@latest/latin-400-normal.ttf";
const PDFMAKE_FONTS = {
  TenorSans: {
    normal: PDFMAKE_TENOR_SANS_URL,
    bold: PDFMAKE_TENOR_SANS_URL,
    italics: PDFMAKE_TENOR_SANS_URL,
    bolditalics: PDFMAKE_TENOR_SANS_URL,
  },
};

const MEASUREMENT_TYPE_OPTIONS = [
  "BLACKOUT CURTAIN",
  "COMBI BLINDS",
  "PREMIUM BLACKOUT ROLLER BLINDS",
  "ROLLER BLINDS",
  "ROMAN BLINDS",
  "SEMI-BLACKOUT CURTAIN",
  "POP 3D",
  "SHEER CURTAIN",
  "SILHOUETTE BLINDS",
  "SOFT B/O CURTAIN",
  "SUNSCREEN",
  "VERTICAL BLINDS",
  "WOOD BLINDS",
];

/** Must match the configured material category in Material Setup (e.g. pricelist row). */
const MOTORIZED_MATERIAL_CATEGORY = "Curtains Motorized"; // keep for TYPE lock
const MOTORIZED_QUANTITY_CATEGORIES = [
  "Curtains Motorized",
  "MOTORIZED",
  "Woodblinds Motor",
];
const MOTORIZED_TYPE_VALUE = "PIONEER BRAND";
const MEASUREMENT_CONTROL_SPLIT = "SPLIT";
const MEASUREMENT_CONTROL_FULL = "FULL";
const MEASUREMENT_CONTROL_OPTIONS = [
  MEASUREMENT_CONTROL_SPLIT,
  MEASUREMENT_CONTROL_FULL,
];

function normalizeMeasurementControl(value) {
  const next = String(value ?? "").trim();
  return MEASUREMENT_CONTROL_OPTIONS.includes(next) ? next : "";
}

function isSheerOrBlackoutType(type) {
  const normalized = String(type ?? "").trim();
  return normalized === "SHEER CURTAIN" || normalized === "BLACKOUT CURTAIN";
}

function findCopyAboveSourceRow(rowIndex) {
  for (let i = rowIndex - 1; i >= 0; i -= 1) {
    const candidate = state.measurementRows[i];
    if (candidate.isNote) {
      continue;
    }
    if (isMotorizedMaterialRow(candidate)) {
      continue;
    }
    return isSheerOrBlackoutType(candidate.type) ? candidate : null;
  }
  return null;
}

function syncMeasurementCopyAboveButton(button, row, rowIndex) {
  if (!isSheerOrBlackoutType(row.type)) {
    button.hidden = true;
    return;
  }
  const source = findCopyAboveSourceRow(rowIndex);
  if (!source) {
    button.hidden = true;
    return;
  }
  button.hidden = false;
  button.disabled = runtime.quoteBusy;
}

function applyCopyAboveDimensions(row, rowIndex) {
  if (!isSheerOrBlackoutType(row.type) || runtime.quoteBusy) {
    return;
  }
  const source = findCopyAboveSourceRow(rowIndex);
  if (!source || !isSheerOrBlackoutType(source.type)) {
    return;
  }
  row.width = source.width;
  row.height = source.height;
  row.control = normalizeMeasurementControl(source.control);
  persistDraftChange();
  renderMeasurements();
  renderSummary();
}

const PROJECT_PROFESSIONAL_ROLE_COLUMN = "project_professional_role";

const QUOTE_SELECT_COLUMN_LIST = [
  "id",
  "client_name",
  "project_name",
  "quote_date",
  "project_architect",
  PROJECT_PROFESSIONAL_ROLE_COLUMN,
  "contact_number",
  "email_address",
  "quote_reference",
  "notes",
  "delivery_amount",
  "delivery_is_free",
  "install_steam_amount",
  "install_steam_is_free",
  "installation_amount",
  "installation_is_free",
  "steam_amount",
  "steam_is_free",
  "discount",
  "discount_type",
  "discount_value",
  "subtotal_amount",
  "applied_discount_amount",
  "final_total_amount",
  "created_at",
  "updated_at",
];

let supportsProjectProfessionalRoleColumn = false;
let supportsMeasurementNoteRowColumns = false;
let supportsQuoteDisclaimerColumns = false;
let supportsDownPaymentColumn = false;
let supportsWarrantyColumns = false;
let supportsScheduleColumns = false;
let quoteSchemaSupportChecked = false;

const QUOTE_DISCLAIMER_COLUMNS = ["disclaimer_enabled", "disclaimer_text"];
const DOWN_PAYMENT_COLUMN = "down_payment_percent";
const DOWN_PAYMENT_PERCENT_OPTIONS = [50, 60, 70];
// Per-quote warranty printed in the contract Terms. Years are whole numbers 1-10.
// The motor can be a range ("3-5"): warranty_motor_years is the low end and
// warranty_motor_years_to the high end (null for a single number).
const WARRANTY_COLUMNS = [
  "warranty_motor_years",
  "warranty_motor_years_to",
  "warranty_mechanism_years",
  "warranty_mechanism_lifetime",
];
const WARRANTY_DEFAULTS = {
  motorYears: 3,
  motorYearsTo: null,
  mechanismYears: 1,
  mechanismLifetime: true,
};
// Per-quote schedule printed in the contract Terms (tiles and Section 2), in working days.
// Each is one number or a range ("12-15"): *_days is the low end and *_days_to the
// high end (null for a single number).
const SCHEDULE_COLUMNS = ["lead_time_days", "lead_time_days_to", "onsite_days", "onsite_days_to"];
const SCHEDULE_DEFAULTS = { leadTimeDays: 12, leadTimeDaysTo: 15, onSiteDays: 1, onSiteDaysTo: 7 };
const SCHEDULE_MIN_DAYS = 1;
const SCHEDULE_MAX_DAYS = 180;
const WARRANTY_MIN_YEARS = 1;
const WARRANTY_MAX_YEARS = 10;

const refs = {
  topAppMenuShell: document.querySelector(".top-app-menu-shell"),
  topAppMenuBtn: document.querySelector("#top-app-menu-btn"),
  topAppMenu: document.querySelector("#top-app-menu"),
  quoteStepFloat: document.querySelector(".quote-step-float"),
  quoteStepFloatCard: document.querySelector(".quote-step-float-card"),
  quoteStepFloatTitleBtn: document.querySelector("#quote-step-float-title-btn"),
  quoteStepFloatHideBtn: document.querySelector("#quote-step-float-hide-btn"),
  quoteStepFloatRestoreBtn: document.querySelector("#quote-step-float-restore-btn"),
  savedQuotesMenuItemBtn: document.querySelector("#saved-quotes-menu-item-btn"),
  adminToolsMenuItemBtn: document.querySelector("#admin-tools-menu-item-btn"),
  quoteStepPills: Array.from(document.querySelectorAll(".quote-step-pill")),
  savedQuotesDrawer: document.querySelector("#saved-quotes-drawer"),
  savedQuotesDrawerBackdrop: document.querySelector("#saved-quotes-drawer-backdrop"),
  savedQuotesDrawerCloseBtn: document.querySelector("#saved-quotes-drawer-close-btn"),
  adminDrawer: document.querySelector("#admin-tools-drawer"),
  adminDrawerBackdrop: document.querySelector("#admin-drawer-backdrop"),
  adminDrawerCloseBtn: document.querySelector("#admin-drawer-close-btn"),
  activeQuoteBar: document.querySelector("#active-quote-bar"),
  activeQuoteBarActions: document.querySelector(".active-quote-bar-actions"),
  activeQuoteBarLabel: document.querySelector("#active-quote-bar-label"),
  activeQuoteTitle: document.querySelector("#active-quote-title"),
  activeQuoteDpValue: document.querySelector("#active-quote-dp-value"),
  activeQuoteDpLabel: document.querySelector("#active-quote-dp-label"),
  downpaymentLabel: document.querySelector("#downpayment-label"),
  remainingLabel: document.querySelector("#remaining-label"),
  downPaymentPolicySelect: document.querySelector("#down-payment-policy-select"),
  downPaymentPolicyHint: document.querySelector("#down-payment-policy-hint"),
  warrantyMotorYears: document.querySelector("#warranty-motor-years"),
  warrantyMechanismYears: document.querySelector("#warranty-mechanism-years"),
  warrantyMechanismLifetime: document.querySelector("#warranty-mechanism-lifetime"),
  warrantyHint: document.querySelector("#warranty-hint"),
  leadTimeDays: document.querySelector("#lead-time-days"),
  onSiteDays: document.querySelector("#onsite-days"),
  scheduleHint: document.querySelector("#schedule-hint"),
  activeQuoteDiscountLabel: document.querySelector("#active-quote-discount-label"),
  activeQuoteDiscountValue: document.querySelector("#active-quote-discount-value"),
  activeQuoteFinalTotal: document.querySelector("#active-quote-final-total"),
  activeQuoteSaveBtn: document.querySelector("#active-save-quote-btn"),
  activeExportPdfBtn: document.querySelector("#active-export-pdf-btn"),
  activeAcknowledgementReceiptBtn: document.querySelector("#active-acknowledgement-receipt-btn"),
  activeBlankReceiptBtn: document.querySelector("#active-blank-receipt-btn"),
  unloadQuoteBtn: document.querySelector("#unload-quote-btn"),
  activeQuoteMoreBtn: document.querySelector("#active-quote-more-btn"),
  materialTotalsToggle: document.querySelector("#material-totals-toggle"),
  authForm: document.querySelector("#auth-form"),
  authSession: document.querySelector("#auth-session"),
  authStatus: document.querySelector("#auth-status"),
  authUserEmail: document.querySelector("#auth-user-email"),
  signInBtn: document.querySelector("#sign-in-btn"),
  googleSignInBtn: document.querySelector("#google-sign-in-btn"),
  signOutBtn: document.querySelector("#sign-out-btn"),
  syncSupabaseBtn: document.querySelector("#sync-supabase-btn"),
  csvInput: document.querySelector("#csv-input"),
  csvStatus: document.querySelector("#csv-status"),
  loadSampleBtn: document.querySelector("#load-sample-btn"),
  pdfOrgSelect: document.querySelector("#pdf-org-select"),
  pdfHideOrgCheckbox: document.querySelector("#pdf-hide-org-checkbox"),
  pdfPaymentOptionsSelect: document.querySelector("#pdf-payment-options-select"),
  pdfDisclaimerCheckbox: document.querySelector("#pdf-disclaimer-checkbox"),
  pdfDisclaimerText: document.querySelector("#pdf-disclaimer-text"),
  pdfDisclaimerEditor: document.querySelector("#pdf-disclaimer-editor"),
  pdfDisclaimerPreview: document.querySelector("#pdf-disclaimer-preview"),
  pdfHidePaymentCheckbox: document.querySelector("#pdf-hide-payment-checkbox"),
  pdfBrandThemeHint: document.querySelector("#pdf-brand-theme-hint"),
  printCleanBtn: document.querySelector("#print-clean-btn"),
  printBlankBtn: document.querySelector("#print-blank-btn"),
  dtiCertificateBtn: document.querySelector("#dti-certificate-btn"),
  dtiOfficialReceiptBtn: document.querySelector("#dti-official-receipt-btn"),
  deliveryAmount: document.querySelector("#delivery-amount"),
  deliveryFree: document.querySelector("#delivery-free"),
  installationAmount: document.querySelector("#installation-amount"),
  installationFree: document.querySelector("#installation-free"),
  steamAmount: document.querySelector("#steam-amount"),
  steamFree: document.querySelector("#steam-free"),
  quoteClientName: document.querySelector("#quote-client-name"),
  quoteProjectName: document.querySelector("#quote-project-name"),
  quoteDate: document.querySelector("#quote-date"),
  quoteProjectProfessionalRole: document.querySelector("#quote-project-professional-role"),
  quoteProjectArchitect: document.querySelector("#quote-project-architect"),
  quoteContactNumber: document.querySelector("#quote-contact-number"),
  clientDetailsSummary: document.querySelector("#client-details-summary"),
  clientDetailsSummaryName: document.querySelector("#client-details-summary-name"),
  clientDetailsSummaryDetail: document.querySelector("#client-details-summary-detail"),
  clientDetailsSummaryAction: document.querySelector("#client-details-summary-action"),
  quoteClientFields: document.querySelector("#quote-client-fields"),
  quoteEmailAddress: document.querySelector("#quote-email-address"),
  quoteNotes: document.querySelector("#quote-notes"),
  quoteWorkspaceHeading: document.querySelector("#quote-workspace-heading"),
  newQuoteBtn: document.querySelector("#new-quote-btn"),
  saveQuoteBtn: document.querySelector("#save-quote-btn"),
  saveAsNewQuoteBtn: document.querySelector("#save-as-new-quote-btn"),
  quoteToolbarGroups: document.querySelector(".quote-toolbar-groups"),
  exportPdfBtn: document.querySelector("#export-pdf-btn"),
  acknowledgementReceiptBtn: document.querySelector("#acknowledgement-receipt-btn"),
  blankReceiptBtn: document.querySelector("#blank-receipt-btn"),
  refreshQuotesBtn: document.querySelector("#refresh-quotes-btn"),
  currentQuoteLabel: document.querySelector("#current-quote-label"),
  currentQuoteStatus: document.querySelector("#current-quote-status"),
  quoteBadge: document.querySelector("#current-quote-badge"),
  currentQuoteTooltip: document.querySelector("#current-quote-tooltip"),
  quoteSaveIndicator: document.querySelector("#quote-save-indicator"),
  quoteStatus: document.querySelector("#quote-status"),
  saveReminderToast: document.querySelector("#save-reminder-toast"),
  saveStatusToast: document.querySelector("#save-status-toast"),
  savedQuotesCount: document.querySelector("#saved-quotes-count"),
  savedQuotesList: document.querySelector("#saved-quotes-list"),
  materialPanel: document.querySelector("#material-setup-panel"),
  measurementsPanel: document.querySelector("#measurements-panel"),
  chargesPanel: document.querySelector("#charges-panel"),
  materialBody: document.querySelector("#material-setup-body"),
  measurementBody: document.querySelector("#measurement-body"),
  addMaterialBtn: document.querySelector("#add-material-btn"),
  addMeasurementBtn: document.querySelector("#add-measurement-btn"),
  discountType: document.querySelector("#discount-type"),
  discountValue: document.querySelector("#discount-value"),
  summaryPanel: document.querySelector(".summary-panel"),
  summaryMaterialSection: document.querySelector("#summary-material-section"),
  summaryMaterialBody: document.querySelector("#summary-material-body"),
  summaryMaterialRetailTotal: document.querySelector("#summary-material-retail-total"),
  summaryMaterialAskingTotal: document.querySelector("#summary-material-asking-total"),
  summaryMaterialPocketTotal: document.querySelector("#summary-material-pocket-total"),
  motorQuantityDialog: document.querySelector("#motor-quantity-dialog"),
  motorQuantityForm: document.querySelector("#motor-quantity-form"),
  motorQuantityTitle: document.querySelector("#motor-quantity-title"),
  motorQuantityInput: document.querySelector("#motor-quantity-input"),
  motorQuantityCancel: document.querySelector("#motor-quantity-cancel"),
  deleteQuoteDialog: document.querySelector("#delete-quote-dialog"),
  deleteQuoteForm: document.querySelector("#delete-quote-form"),
  deleteQuoteCopy: document.querySelector("#delete-quote-copy"),
  deleteQuoteCancel: document.querySelector("#delete-quote-cancel"),
  deleteQuoteConfirm: document.querySelector("#delete-quote-confirm"),
  appShell: document.querySelector("main.app-shell"),
  materialSqftFooter: document.querySelector("#material-sqft-footer"),
  materialSqftFooterList: document.querySelector("#material-sqft-footer-list"),
};

const state = loadState();
const ACTIVE_QUOTE_BAR_REVEAL_SCROLL_Y = 300;
/** Wait this long after Add Row before running autosave (debounce reset on each Add Row). */
/** Idle time after the last edit before a silent background save (typing resets the timer). */
const AUTOSAVE_DELAY_MS = 20000;
/** Silent debounced save of an already-saved quote; never touches focus or the UI (see handleSaveQuote). */
const AUTOSAVE_ENABLED = true;
const AUTOSAVE_RETRY_MAX_MS = 120000;
/** Show save reminder after this long without a manual save. */
const SAVE_REMINDER_DELAY_MS = 180000;
/** Repeat save reminder toast while quote remains unsaved. */
const SAVE_REMINDER_REPEAT_MS = 60000;
/** Pointer movement before a measurement row drag activates (mouse + touch/tablet). */
const MEASUREMENT_DRAG_ACTIVATE_PX = 8;
/** Auto-hide Current Quote name tooltip after tap. */
const QUOTE_BADGE_TOOLTIP_AUTO_HIDE_MS = 2000;

const GOVERNMENT_DOC_URLS = {
  dtiCertificate: "./docs/LUXESHADE-BNRS-Certificate.pdf",
  dtiOfficialReceipt: "./docs/LUXESHADE-BNRS-Official Receipt.pdf",
};

const runtime = {
  session: null,
  authBusy: false,
  // The OAuth provider whose sign-in is in progress ("google" or "github").
  authProvider: "",
  sourceBusy: false,
  quoteBusy: false,
  quoteListBusy: false,
  quoteList: [],
  expandedQuoteId: "",
  quoteStepPanelCollapsed: false,
  topAppMenuOpen: false,
  savedQuotesDrawerOpen: false,
  adminDrawerOpen: false,
  loadedQuoteFingerprint: "",
  quoteWorkspaceActive: false,
  autosaveTimer: 0,
  autosaveInFlight: false,
  autosavePromise: null,
  autosaveFailCount: 0,
  exportPdfBusy: false,
  acknowledgementReceiptBusy: false,
  lastDraftEditAtMs: 0,
  saveReminderTimer: 0,
  saveReminderRepeatTimer: 0,
  saveReminderActive: false,
  quoteBadgeTooltipOpen: false,
  quoteBadgeTooltipTimer: 0,
  recentMeasurementMaterialIds: [],
  expandedMeasurementRowId: null,
  clientDetailsExpanded: false,
  clientDetailsQuoteId: null,
};

let contractPdfAssetsPromise = null;
let pdfFontsRegistered = false;
/** Active pointer-drag session for measurement row reorder (HTML5 DnD is unreliable on touch). */
let measurementPointerDragSession = null;
let deleteQuoteDialogSession = null;
let materialTotalsDockResizeObserver = null;

bootstrap();

async function bootstrap() {
  applyBrandTheme(state.pdfOrganization);

  refs.topAppMenuBtn?.addEventListener("click", () => {
    setTopAppMenuOpen(!runtime.topAppMenuOpen);
  });
  refs.savedQuotesMenuItemBtn?.addEventListener("click", () => {
    setSavedQuotesDrawerOpen(true);
  });
  refs.adminToolsMenuItemBtn?.addEventListener("click", () => {
    setAdminDrawerOpen(true);
  });
  refs.savedQuotesDrawerCloseBtn?.addEventListener("click", () => {
    setSavedQuotesDrawerOpen(false);
  });
  refs.savedQuotesDrawerBackdrop?.addEventListener("click", () => {
    setSavedQuotesDrawerOpen(false);
  });
  refs.adminDrawerCloseBtn?.addEventListener("click", () => {
    setAdminDrawerOpen(false);
  });
  refs.adminDrawerBackdrop?.addEventListener("click", () => {
    setAdminDrawerOpen(false);
  });
  refs.quoteStepFloatHideBtn?.addEventListener("click", () => {
    setQuoteStepPanelCollapsed(true);
  });
  refs.quoteStepFloatTitleBtn?.addEventListener("click", () => {
    setQuoteStepPanelCollapsed(true);
  });
  refs.quoteStepFloatRestoreBtn?.addEventListener("click", () => {
    setQuoteStepPanelCollapsed(false);
  });
  refs.quoteStepPills.forEach((pill) => {
    pill.addEventListener("click", handleQuoteStepPillClick);
  });
  document.addEventListener("input", handleForceUppercaseInput, true);
  document.addEventListener("keydown", handleGlobalKeydown);
  document.addEventListener("click", handleDocumentClick);
  refs.quoteBadge?.addEventListener("click", handleQuoteBadgeClick);
  refs.quoteBadge?.addEventListener("keydown", handleQuoteBadgeKeydown);
  window.addEventListener("scroll", handleWindowScroll, { passive: true });
  refs.activeQuoteMoreBtn?.addEventListener("click", (event) => {
    event.stopPropagation();
    setActiveQuoteActionsOpen(!refs.activeQuoteBar?.classList.contains("is-actions-open"));
  });
  refs.activeQuoteBar?.addEventListener("click", (event) => {
    const button = event.target instanceof Element ? event.target.closest("button") : null;
    if (button && button !== refs.activeQuoteMoreBtn) {
      setActiveQuoteActionsOpen(false);
    }
  });
  document.addEventListener("click", (event) => {
    if (
      refs.activeQuoteBar?.classList.contains("is-actions-open") &&
      !(event.target instanceof Node && refs.activeQuoteBar.contains(event.target))
    ) {
      setActiveQuoteActionsOpen(false);
    }
  });
  refs.materialTotalsToggle?.addEventListener("click", () => {
    const dock = refs.materialSqftFooter;
    if (!dock) {
      return;
    }
    const expanded = !dock.classList.contains("is-expanded");
    dock.classList.toggle("is-expanded", expanded);
    refs.materialTotalsToggle.setAttribute("aria-expanded", expanded ? "true" : "false");
  });
  document.addEventListener("focusin", handleMobileTypingFocus);
  document.addEventListener("focusout", handleMobileTypingFocus);
  window.addEventListener(
    "resize",
    () => {
      syncQuoteStickyStack();
      syncMaterialTotalsDockShellPadding();
    },
    { passive: true },
  );
  refs.csvInput.addEventListener("change", handleCsvUpload);
  refs.loadSampleBtn.addEventListener("click", handleLoadBundledSample);
  refs.addMaterialBtn.addEventListener("click", handleAddMaterial);
  refs.addMeasurementBtn.addEventListener("click", handleAddMeasurement);
  if (refs.pdfOrgSelect) {
    refs.pdfOrgSelect.value = state.pdfOrganization || "luxe";
    refs.pdfOrgSelect.addEventListener("change", (event) => {
      const next = String(event.target.value || "").toLowerCase();
      state.pdfOrganization = next === "nds" || next === "kk" ? next : "luxe";
      applyBrandTheme(state.pdfOrganization);
      persistDraftChange();
      renderQuoteWorkspace();
    });
  }
  if (refs.pdfHideOrgCheckbox) {
    refs.pdfHideOrgCheckbox.checked = Boolean(state.pdfHideOrganization);
    refs.pdfHideOrgCheckbox.addEventListener("change", (event) => {
      state.pdfHideOrganization = Boolean(event.target.checked);
      persistDraftChange();
      renderQuoteWorkspace();
    });
  }
  if (refs.pdfHidePaymentCheckbox) {
    refs.pdfHidePaymentCheckbox.checked = Boolean(state.pdfHidePaymentOptions);
    refs.pdfHidePaymentCheckbox.addEventListener("change", (event) => {
      state.pdfHidePaymentOptions = Boolean(event.target.checked);
    });
  }
  if (refs.pdfPaymentOptionsSelect) {
    refs.pdfPaymentOptionsSelect.value = state.pdfPaymentOptions || "luxe";
    refs.pdfPaymentOptionsSelect.addEventListener("change", (event) => {
      state.pdfPaymentOptions = normalizePdfPaymentOptions(event.target.value);
      persistDraftChange();
      renderQuoteWorkspace();
    });
  }
  refs.downPaymentPolicySelect?.addEventListener("change", (event) => {
    state.quoteMeta.downPaymentPercent = normalizeDownPaymentPercent(event.target.value);
    persistDraftChange();
    renderSummary();
  });
  // Warranty years: invalid entries snap back to the last valid value.
  // Lead time and on-site work: one number or a range ("12-15"); an invalid entry keeps
  // the previous value.
  refs.leadTimeDays?.addEventListener("change", (event) => {
    const range = parseScheduleDayRange(event.target.value);
    if (range) {
      state.quoteMeta.leadTimeDays = range.from;
      state.quoteMeta.leadTimeDaysTo = range.to;
    }
    persistDraftChange();
    syncScheduleControls();
  });
  refs.onSiteDays?.addEventListener("change", (event) => {
    const range = parseScheduleDayRange(event.target.value);
    if (range) {
      state.quoteMeta.onSiteDays = range.from;
      state.quoteMeta.onSiteDaysTo = range.to;
    }
    persistDraftChange();
    syncScheduleControls();
  });
  // Motor accepts one number or a range ("3-5"); an invalid entry keeps the previous value.
  refs.warrantyMotorYears?.addEventListener("change", (event) => {
    const range = parseWarrantyYearRange(event.target.value);
    if (range) {
      state.quoteMeta.warrantyMotorYears = range.from;
      state.quoteMeta.warrantyMotorYearsTo = range.to;
    }
    persistDraftChange();
    syncWarrantyControls();
  });
  refs.warrantyMechanismYears?.addEventListener("change", (event) => {
    state.quoteMeta.warrantyMechanismYears = normalizeWarrantyYears(
      event.target.value,
      getQuoteWarranty().mechanismYears,
    );
    persistDraftChange();
    syncWarrantyControls();
  });
  refs.warrantyMechanismLifetime?.addEventListener("change", (event) => {
    state.quoteMeta.warrantyMechanismLifetime = Boolean(event.target.checked);
    persistDraftChange();
    syncWarrantyControls();
  });
  refs.pdfDisclaimerCheckbox?.addEventListener("change", (event) => {
    state.quoteMeta.disclaimerEnabled = Boolean(event.target.checked);
    persistDraftChange();
    syncDisclaimerControls();
    if (state.quoteMeta.disclaimerEnabled) {
      refs.pdfDisclaimerText?.focus();
    }
  });
  refs.pdfDisclaimerText?.addEventListener("input", (event) => {
    state.quoteMeta.disclaimerText = event.target.value;
    persistDraftChange();
    renderDisclaimerPreview();
  });
  refs.pdfDisclaimerEditor?.querySelectorAll("[data-format]").forEach((button) => {
    // Keep the text selection: don't let the button take focus on press.
    button.addEventListener("mousedown", (event) => event.preventDefault());
    button.addEventListener("click", () => {
      applyDisclaimerFormat(button.dataset.format);
    });
  });
  refs.printCleanBtn?.addEventListener("click", () => {
    void handlePrintClean();
  });
  refs.printBlankBtn?.addEventListener("click", () => {
    void handlePrintBlank();
  });
  refs.dtiCertificateBtn?.addEventListener("click", () => {
    openGovernmentDoc(GOVERNMENT_DOC_URLS.dtiCertificate);
  });
  refs.dtiOfficialReceiptBtn?.addEventListener("click", () => {
    openGovernmentDoc(GOVERNMENT_DOC_URLS.dtiOfficialReceipt);
  });
  refs.discountType.addEventListener("change", (event) => {
    state.discountType = event.target.value === "percent" ? "percent" : "amount";
    persistDraftChange();
    renderSummary();
  });
  refs.discountValue.addEventListener("input", (event) => {
    // Peso amounts get thousands separators as you type; percents stay plain.
    state.discountValue =
      state.discountType === "amount"
        ? applyThousandsInputFormat(event.target)
        : applyPlainDecimalInput(event.target);
    persistDraftChange();
    renderSummary();
  });

  refs.deliveryAmount?.addEventListener("input", (event) => {
    state.quoteMeta.deliveryAmount = applyThousandsInputFormat(event.target);
    persistDraftChange();
    renderSummary();
  });
  refs.deliveryFree?.addEventListener("change", (event) => {
    state.quoteMeta.deliveryIsFree = Boolean(event.target.checked);
    persistDraftChange();
    renderSummary();
  });
  refs.installationAmount?.addEventListener("input", (event) => {
    state.quoteMeta.installationAmount = applyThousandsInputFormat(event.target);
    persistDraftChange();
    renderSummary();
  });
  refs.installationFree?.addEventListener("change", (event) => {
    state.quoteMeta.installationIsFree = Boolean(event.target.checked);
    persistDraftChange();
    renderSummary();
  });
  refs.steamAmount?.addEventListener("input", (event) => {
    state.quoteMeta.steamAmount = applyThousandsInputFormat(event.target);
    persistDraftChange();
    renderSummary();
  });
  refs.steamFree?.addEventListener("change", (event) => {
    state.quoteMeta.steamIsFree = Boolean(event.target.checked);
    persistDraftChange();
    renderSummary();
  });
  refs.signInBtn.addEventListener("click", () => handleSignIn("github"));
  refs.googleSignInBtn.addEventListener("click", () => handleSignIn("google"));
  refs.signOutBtn.addEventListener("click", handleSignOut);
  refs.syncSupabaseBtn.addEventListener("click", () =>
    loadMaterialsFromSupabase({ showAlertOnFailure: true }),
  );
  refs.newQuoteBtn.addEventListener("click", handleNewQuote);
  refs.saveAsNewQuoteBtn?.addEventListener("click", () => {
    void handleSaveAsNewQuote();
  });
  refs.activeQuoteSaveBtn?.addEventListener("click", () => {
    void handleSaveQuote();
  });
  document.querySelector("#app-message-close")?.addEventListener("click", hideAppMessage);
  refs.clientDetailsSummary?.addEventListener("click", () => {
    runtime.clientDetailsExpanded = !runtime.clientDetailsExpanded;
    syncClientDetailsFold();
    if (!runtime.clientDetailsExpanded && refs.clientDetailsSummary) {
      const top = refs.clientDetailsSummary.getBoundingClientRect().top;
      if (top < 120) {
        window.scrollTo({ top: window.scrollY + top - 140, behavior: "auto" });
      }
    }
  });
  refs.quoteClientFields?.addEventListener("focusin", () => {
    runtime.clientDetailsExpanded = true;
  });
  refs.activeExportPdfBtn?.addEventListener("click", () => {
    void handleExportPdf();
  });
  refs.activeAcknowledgementReceiptBtn?.addEventListener("click", () => {
    void handleAcknowledgementReceipt();
  });
  refs.activeBlankReceiptBtn?.addEventListener("click", () => {
    void handleAcknowledgementReceipt({ blank: true });
  });
  refs.unloadQuoteBtn?.addEventListener("click", handleUnloadQuote);
  refs.saveQuoteBtn.addEventListener("click", () => {
    void handleSaveQuote();
  });
  refs.exportPdfBtn?.addEventListener("click", () => {
    void handleExportPdf();
  });
  refs.acknowledgementReceiptBtn?.addEventListener("click", () => {
    void handleAcknowledgementReceipt();
  });
  refs.blankReceiptBtn?.addEventListener("click", () => {
    void handleAcknowledgementReceipt({ blank: true });
  });
  refs.refreshQuotesBtn.addEventListener("click", () =>
    refreshSavedQuotes({ showAlertOnFailure: true }),
  );

  refs.quoteClientName.addEventListener("input", (event) => {
    state.quoteMeta.clientName = event.target.value;
    persistDraftChange();
    renderQuoteStatus();
  });
  refs.quoteProjectName.addEventListener("input", (event) => {
    state.quoteMeta.projectName = event.target.value;
    persistDraftChange();
    renderQuoteStatus();
  });
  refs.quoteDate?.addEventListener("input", (event) => {
    state.quoteMeta.quoteDate = event.target.value;
    persistDraftChange();
    renderQuoteDateHighlight();
  });
  refs.quoteDate?.addEventListener("click", handleQuoteDateClick);
  refs.quoteProjectProfessionalRole?.addEventListener("change", (event) => {
    state.quoteMeta.projectProfessionalRole = normalizeProjectProfessionalRole(
      event.target.value,
    );
    persistDraftChange();
  });
  refs.quoteProjectArchitect?.addEventListener("input", (event) => {
    state.quoteMeta.projectArchitect = event.target.value;
    persistDraftChange();
  });
  refs.quoteContactNumber?.addEventListener("input", (event) => {
    state.quoteMeta.contactNumber = event.target.value;
    persistDraftChange();
  });
  refs.quoteEmailAddress?.addEventListener("input", (event) => {
    state.quoteMeta.emailAddress = event.target.value;
    persistDraftChange();
  });
  refs.quoteNotes.addEventListener("input", (event) => {
    state.quoteMeta.notes = event.target.value;
    persistDraftChange();
  });

  document.addEventListener("visibilitychange", handleVisibilityChangeAutosave);

  ensureStarterRows();
  render();
  await initializeAuth();
}

function openGovernmentDoc(relativePath) {
  const url = new URL(relativePath, window.location.href).href;
  window.open(url, "_blank", "noopener,noreferrer");
}

function handleGlobalKeydown(event) {
  if (event.key !== "Escape") {
    return;
  }

  if (runtime.topAppMenuOpen) {
    setTopAppMenuOpen(false);
  }

  if (runtime.savedQuotesDrawerOpen) {
    setSavedQuotesDrawerOpen(false);
  }

  if (runtime.adminDrawerOpen) {
    setAdminDrawerOpen(false);
  }

  if (runtime.quoteBadgeTooltipOpen) {
    closeQuoteBadgeTooltip();
  }
}

const MOBILE_LAYOUT_QUERY = window.matchMedia("(max-width: 720px)");
let lastWindowScrollY = window.scrollY;

function setActiveQuoteActionsOpen(isOpen) {
  if (!refs.activeQuoteBar) {
    return;
  }
  refs.activeQuoteBar.classList.toggle("is-actions-open", Boolean(isOpen));
  refs.activeQuoteMoreBtn?.setAttribute("aria-expanded", isOpen ? "true" : "false");
}

/** Mobile only: slide the Quote Flow pills away while scrolling down, bring them back on scroll up. */
function syncQuoteStepScrollHide() {
  const nav = refs.quoteStepFloat;
  const y = window.scrollY;
  const delta = y - lastWindowScrollY;
  if (!nav) {
    lastWindowScrollY = y;
    return;
  }
  if (!MOBILE_LAYOUT_QUERY.matches || y < 120) {
    nav.classList.remove("is-scroll-hidden");
    lastWindowScrollY = y;
    return;
  }
  if (Math.abs(delta) < 8) {
    return;
  }
  nav.classList.toggle("is-scroll-hidden", delta > 0);
  if (delta > 0) {
    setActiveQuoteActionsOpen(false);
  }
  lastWindowScrollY = y;
}

/** Mobile only: hide the bottom material dock while the on-screen keyboard is likely open. */
function handleMobileTypingFocus(event) {
  const isTextEntry = (el) =>
    el instanceof HTMLTextAreaElement ||
    (el instanceof HTMLInputElement &&
      !["checkbox", "radio", "button", "submit", "reset", "file", "range", "color"].includes(el.type));
  // Defer so focus moving between two fields doesn't flash the dock back in.
  setTimeout(() => {
    const typing = MOBILE_LAYOUT_QUERY.matches && isTextEntry(document.activeElement);
    document.body.classList.toggle("is-mobile-typing", typing);
  }, 0);
}

function handleWindowScroll() {
  syncQuoteStepScrollHide();
  syncQuoteStickyStack();
  renderQuoteStepPills();
  renderActiveQuoteBar();
  renderMaterialSqftFooter();
}

function handleForceUppercaseInput(event) {
  const target = event.target;
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) {
    return;
  }

  // Fields marked data-keep-case (e.g. the PDF disclaimer) keep the text as typed.
  if (target.hasAttribute("data-keep-case")) {
    return;
  }

  if (target instanceof HTMLInputElement) {
    const supportedTypes = new Set(["text", "email", "search", "tel"]);
    if (!supportedTypes.has(target.type)) {
      return;
    }
  }

  const current = target.value;
  const upper = current.toUpperCase();
  if (current === upper) {
    return;
  }

  const start = target.selectionStart;
  const end = target.selectionEnd;
  target.value = upper;
  if (typeof start === "number" && typeof end === "number") {
    target.setSelectionRange(start, end);
  }
}

function handleQuoteStepPillClick(event) {
  const pill = event.currentTarget;
  if (!(pill instanceof HTMLElement)) {
    return;
  }

  const scrollPanelIntoView = (panel, behavior = "smooth") => {
    const topOffset = getQuoteStepActivationOffsetPx();
    const desiredTop = window.scrollY + panel.getBoundingClientRect().top - topOffset;
    const maxScrollY = Math.max(
      0,
      Math.max(document.documentElement.scrollHeight, document.body.scrollHeight) -
        window.innerHeight,
    );
    const top = Math.max(0, Math.min(desiredTop, maxScrollY));
    window.scrollTo({ top, behavior });
  };

  const settleScrollToPanel = (panel) => {
    // First smooth scroll, then corrective passes after sticky bars/spacing settle.
    scrollPanelIntoView(panel, "smooth");
    window.setTimeout(() => {
      scrollPanelIntoView(panel, "auto");
    }, 220);
    window.setTimeout(() => {
      scrollPanelIntoView(panel, "auto");
    }, 520);
  };

  const isFinalizationPill = refs.quoteStepPills.length > 0 &&
    pill === refs.quoteStepPills[refs.quoteStepPills.length - 1];
  if (isFinalizationPill) {
    if (document.activeElement instanceof HTMLElement) {
      document.activeElement.blur();
    }
    const summaryPanel = refs.summaryPanel;
    if (!(summaryPanel instanceof HTMLElement)) {
      return;
    }
    settleScrollToPanel(summaryPanel);
    return;
  }

  const targetSelector = String(pill.dataset.stepTarget || "").trim();
  if (!targetSelector) {
    return;
  }
  const target = document.querySelector(targetSelector);
  if (!(target instanceof HTMLElement)) {
    return;
  }

  // Prevent focused form controls from pulling the viewport back to themselves.
  if (document.activeElement instanceof HTMLElement) {
    document.activeElement.blur();
  }
  settleScrollToPanel(target);
}

function getQuoteStepTargets() {
  return refs.quoteStepPills
    .map((pill) => {
      const selector = String(pill.dataset.stepTarget || "").trim();
      if (!selector) {
        return null;
      }
      const panel = document.querySelector(selector);
      if (!(panel instanceof HTMLElement)) {
        return null;
      }
      if (panel.classList.contains("hidden")) {
        return null;
      }
      return { pill, panel };
    })
    .filter(Boolean);
}

function renderQuoteStepPills() {
  if (!refs.quoteStepPills.length) {
    return;
  }

  // In empty state, only Client Info is relevant: keep step 1 active.
  if (!isQuoteWorkspaceActive()) {
    refs.quoteStepPills.forEach((pill, index) => {
      const isActive = index === 0;
      pill.classList.toggle("is-active", isActive);
      pill.setAttribute("aria-current", isActive ? "step" : "false");
    });
    return;
  }

  const stepTargets = getQuoteStepTargets();
  if (!stepTargets.length) {
    refs.quoteStepPills.forEach((pill, index) => {
      const isActive = index === 0;
      pill.classList.toggle("is-active", isActive);
      pill.setAttribute("aria-current", isActive ? "step" : "false");
    });
    return;
  }

  const maxScrollY = Math.max(
    0,
    Math.max(document.documentElement.scrollHeight, document.body.scrollHeight) -
      window.innerHeight,
  );
  const isNearPageBottom = maxScrollY > 120 && window.scrollY >= maxScrollY - 8;
  if (isNearPageBottom) {
    refs.quoteStepPills.forEach((pill, index) => {
      const isActive = index === refs.quoteStepPills.length - 1;
      pill.classList.toggle("is-active", isActive);
      pill.setAttribute("aria-current", isActive ? "step" : "false");
    });
    return;
  }

  const activePill = pickActiveQuoteStepPill(stepTargets);

  for (const entry of stepTargets) {
    const isActive = entry.pill === activePill;
    entry.pill.classList.toggle("is-active", isActive);
    entry.pill.setAttribute("aria-current", isActive ? "step" : "false");
  }
}

function pickActiveQuoteStepPill(stepTargets) {
  const activationTop = getQuoteStepActivationOffsetPx();
  const contentAreaHeight = Math.max(0, window.innerHeight - activationTop);
  const probeY = activationTop + contentAreaHeight * 0.25;

  const panelsToCheck = stepTargets.map((entry) => ({
    pill: entry.pill,
    panel: entry.panel,
  }));

  const lastEntry = stepTargets[stepTargets.length - 1];
  if (
    lastEntry &&
    refs.summaryPanel &&
    !refs.summaryPanel.classList.contains("hidden")
  ) {
    panelsToCheck.push({
      pill: lastEntry.pill,
      panel: refs.summaryPanel,
    });
  }

  for (let index = panelsToCheck.length - 1; index >= 0; index -= 1) {
    const { pill, panel } = panelsToCheck[index];
    const rect = panel.getBoundingClientRect();
    if (rect.top <= probeY && rect.bottom > probeY) {
      return pill;
    }
  }

  if (probeY < stepTargets[0].panel.getBoundingClientRect().top) {
    return stepTargets[0].pill;
  }

  let activePill = stepTargets[0].pill;
  for (const entry of stepTargets) {
    if (entry.panel.getBoundingClientRect().top <= probeY) {
      activePill = entry.pill;
    }
  }

  return activePill;
}

function handleDocumentClick(event) {
  const target = event.target;

  if (runtime.quoteBadgeTooltipOpen && refs.quoteBadge) {
    if (!(target instanceof Node) || !refs.quoteBadge.contains(target)) {
      closeQuoteBadgeTooltip();
    }
  }

  if (!runtime.topAppMenuOpen || !refs.topAppMenuShell) {
    return;
  }

  if (target instanceof Node && refs.topAppMenuShell.contains(target)) {
    return;
  }

  setTopAppMenuOpen(false);
}

function handleQuoteDateClick(event) {
  const input = event.currentTarget;
  if (!input || input.disabled || input.readOnly || typeof input.showPicker !== "function") {
    return;
  }

  try {
    input.showPicker();
  } catch (error) {
    // Some browsers restrict picker calls in edge cases; keep native focus behavior.
  }
}

function isQuoteBadgeTooltipAvailable() {
  return Boolean(state.quoteMeta.clientName.trim());
}

function clearQuoteBadgeTooltipTimer() {
  if (runtime.quoteBadgeTooltipTimer) {
    window.clearTimeout(runtime.quoteBadgeTooltipTimer);
    runtime.quoteBadgeTooltipTimer = 0;
  }
}

function openQuoteBadgeTooltip() {
  if (!refs.quoteBadge || !refs.currentQuoteTooltip || !isQuoteBadgeTooltipAvailable()) {
    return;
  }

  clearQuoteBadgeTooltipTimer();
  refs.currentQuoteTooltip.textContent = state.quoteMeta.clientName.trim();
  refs.currentQuoteTooltip.classList.add("is-visible");
  refs.quoteBadge.classList.add("is-tooltip-open");
  refs.quoteBadge.setAttribute("aria-expanded", "true");
  runtime.quoteBadgeTooltipOpen = true;
  runtime.quoteBadgeTooltipTimer = window.setTimeout(() => {
    runtime.quoteBadgeTooltipTimer = 0;
    closeQuoteBadgeTooltip();
  }, QUOTE_BADGE_TOOLTIP_AUTO_HIDE_MS);
}

function closeQuoteBadgeTooltip() {
  clearQuoteBadgeTooltipTimer();
  if (!refs.quoteBadge || !refs.currentQuoteTooltip) {
    runtime.quoteBadgeTooltipOpen = false;
    return;
  }

  refs.currentQuoteTooltip.classList.remove("is-visible");
  refs.currentQuoteTooltip.textContent = "";
  refs.quoteBadge.classList.remove("is-tooltip-open");
  refs.quoteBadge.setAttribute("aria-expanded", "false");
  runtime.quoteBadgeTooltipOpen = false;
}

function handleQuoteBadgeClick(event) {
  if (!isQuoteBadgeTooltipAvailable()) {
    return;
  }

  event.stopPropagation();
  if (runtime.quoteBadgeTooltipOpen) {
    closeQuoteBadgeTooltip();
    return;
  }

  openQuoteBadgeTooltip();
}

function handleQuoteBadgeKeydown(event) {
  if (!isQuoteBadgeTooltipAvailable()) {
    return;
  }

  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    if (runtime.quoteBadgeTooltipOpen) {
      closeQuoteBadgeTooltip();
    } else {
      openQuoteBadgeTooltip();
    }
  }
}

function renderCurrentQuoteBadge() {
  const badge = getCurrentQuoteBadgeParts();
  const hasClientName = Boolean(state.quoteMeta.clientName.trim());

  closeQuoteBadgeTooltip();

  if (refs.currentQuoteLabel) {
    refs.currentQuoteLabel.textContent = badge.name;
    refs.currentQuoteLabel.title = badge.title;
  }
  if (refs.currentQuoteStatus) {
    refs.currentQuoteStatus.textContent = badge.status;
    refs.currentQuoteStatus.classList.toggle("hidden", !badge.showStatus);
  }
  if (refs.quoteBadge) {
    // Highlight the "No quote selected" state so it stands out.
    refs.quoteBadge.classList.toggle(
      "is-no-quote",
      !state.quoteMeta.id && !hasMeaningfulDraftChanges(),
    );
    refs.quoteBadge.classList.toggle("is-tooltip-enabled", hasClientName);
    refs.quoteBadge.tabIndex = hasClientName ? 0 : -1;
    refs.quoteBadge.setAttribute(
      "aria-label",
      hasClientName
        ? "Show full current quote name"
        : "Current quote",
    );
  }
}

function setTopAppMenuOpen(isOpen) {
  runtime.topAppMenuOpen = Boolean(isOpen);
  renderTopAppMenu();
}

function renderTopAppMenu() {
  if (!refs.topAppMenuBtn || !refs.topAppMenu) {
    return;
  }

  refs.topAppMenuBtn.setAttribute("aria-expanded", runtime.topAppMenuOpen ? "true" : "false");
  refs.topAppMenu.classList.toggle("hidden", !runtime.topAppMenuOpen);
}

function setQuoteStepPanelCollapsed(isCollapsed) {
  runtime.quoteStepPanelCollapsed = Boolean(isCollapsed);
  renderQuoteStepPanel();
}

function syncQuoteStickyStack() {
  const root = document.documentElement;

  if (!refs.quoteStepFloat) {
    root.style.removeProperty("--active-quote-bar-offset");
    return;
  }

  const activeBarVisible =
    refs.activeQuoteBar && !refs.activeQuoteBar.classList.contains("hidden");
  const activeBarHeight = activeBarVisible
    ? refs.activeQuoteBar.getBoundingClientRect().height
    : 0;

  if (activeBarVisible && activeBarHeight > 0) {
    root.style.setProperty("--active-quote-bar-offset", `${Math.ceil(activeBarHeight)}px`);
  } else {
    root.style.removeProperty("--active-quote-bar-offset");
  }
}

function getQuoteStepActivationOffsetPx() {
  let offset = 14;

  if (refs.quoteStepFloat) {
    const navRect = refs.quoteStepFloat.getBoundingClientRect();
    if (navRect.height > 0) {
      offset = Math.max(offset, navRect.bottom);
    }
  }

  if (refs.activeQuoteBar && !refs.activeQuoteBar.classList.contains("hidden")) {
    const barRect = refs.activeQuoteBar.getBoundingClientRect();
    if (barRect.height > 0) {
      offset = Math.max(offset, barRect.bottom);
    }
  } else if (state.quoteMeta.id) {
    offset += 74;
  }

  return offset;
}

function renderQuoteStepPanel() {
  if (!refs.quoteStepFloat || !refs.quoteStepFloatCard || !refs.quoteStepFloatRestoreBtn) {
    return;
  }

  const quoteWorkspaceActive = isQuoteWorkspaceActive();
  refs.quoteStepFloat.classList.toggle("hidden", !quoteWorkspaceActive);
  refs.quoteStepFloat.setAttribute("aria-hidden", quoteWorkspaceActive ? "false" : "true");

  if (!quoteWorkspaceActive) {
    syncQuoteStickyStack();
    return;
  }

  runtime.quoteStepPanelCollapsed = false;

  refs.quoteStepFloat.classList.toggle("is-collapsed", false);
  refs.quoteStepFloatCard.classList.toggle("hidden", runtime.quoteStepPanelCollapsed);
  refs.quoteStepFloatRestoreBtn.classList.toggle("hidden", !runtime.quoteStepPanelCollapsed);
  syncQuoteStickyStack();
}

function setSavedQuotesDrawerOpen(isOpen) {
  runtime.savedQuotesDrawerOpen = Boolean(isOpen);
  if (runtime.savedQuotesDrawerOpen) {
    runtime.topAppMenuOpen = false;
  }
  if (runtime.savedQuotesDrawerOpen) {
    runtime.adminDrawerOpen = false;
  }
  renderTopAppMenu();
  renderSavedQuotesDrawer();
  renderAdminDrawer();
}

function renderSavedQuotesDrawer() {
  if (!refs.savedQuotesDrawer || !refs.savedQuotesDrawerBackdrop) {
    return;
  }
  refs.savedQuotesDrawer.setAttribute(
    "aria-hidden",
    runtime.savedQuotesDrawerOpen ? "false" : "true",
  );
  refs.savedQuotesDrawer.classList.toggle("is-open", runtime.savedQuotesDrawerOpen);
  refs.savedQuotesDrawerBackdrop.classList.toggle(
    "hidden",
    !runtime.savedQuotesDrawerOpen,
  );
  document.body.classList.toggle(
    "admin-drawer-open",
    runtime.adminDrawerOpen || runtime.savedQuotesDrawerOpen,
  );
}

function setAdminDrawerOpen(isOpen) {
  runtime.adminDrawerOpen = Boolean(isOpen);
  if (runtime.adminDrawerOpen) {
    runtime.topAppMenuOpen = false;
  }
  if (runtime.adminDrawerOpen) {
    runtime.savedQuotesDrawerOpen = false;
  }
  renderTopAppMenu();
  renderSavedQuotesDrawer();
  renderAdminDrawer();
}

function renderAdminDrawer() {
  if (!refs.adminDrawer || !refs.adminDrawerBackdrop) {
    return;
  }
  refs.adminDrawer.setAttribute(
    "aria-hidden",
    runtime.adminDrawerOpen ? "false" : "true",
  );
  refs.adminDrawer.classList.toggle("is-open", runtime.adminDrawerOpen);
  refs.adminDrawerBackdrop.classList.toggle("hidden", !runtime.adminDrawerOpen);
  document.body.classList.toggle(
    "admin-drawer-open",
    runtime.adminDrawerOpen || runtime.savedQuotesDrawerOpen,
  );
}

async function handleUnloadQuote() {
  if (!state.quoteMeta.id) {
    return;
  }

  if (
    hasLoadedQuoteUnsavedChanges() &&
    !(await confirmInApp({
      title: "Unload quote?",
      message: "Unload this quote and discard the unsaved changes?",
      confirmLabel: "Discard and unload",
      danger: true,
    }))
  ) {
    return;
  }

  clearQueuedAutosave();
  clearSaveReminder();
  resetQuoteDraft();
  runtime.quoteWorkspaceActive = false;
  saveState();
  // Bring header menus back into view immediately.
  setSavedQuotesDrawerOpen(false);
  setAdminDrawerOpen(false);
  render();
  setQuoteStatus("Quote unloaded. Select a saved quote or start a new one.");
  window.scrollTo({ top: 0, behavior: "smooth" });
}

async function initializeAuth() {
  setAuthStatus("Checking existing session...");

  const {
    data: { session },
    error,
  } = await supabase.auth.getSession();

  if (error) {
    console.error(error);
    setAuthStatus("Could not check Supabase session.", true);
    render();
    return;
  }

  applySession(session);

  supabase.auth.onAuthStateChange((event, sessionState) => {
    applySession(sessionState);

    if (!sessionState) {
      return;
    }

    window.setTimeout(() => {
      void handleAuthSessionChange(event, sessionState);
    }, 0);
  });

  if (session) {
    await ensureQuoteSchemaSupport();
    // Always refetch: localStorage may hold a stale catalog count after DB rows change.
    await loadMaterialsFromSupabase({ showAlertOnFailure: false });
    await refreshSavedQuotes({ showAlertOnFailure: false, silent: true });
  }
}

async function handleAuthSessionChange(event, sessionState) {
  if (!sessionState) {
    return;
  }

  if (event === "SIGNED_OUT") {
    return;
  }

  await ensureQuoteSchemaSupport();

  if (!isSupabaseSourceLoaded()) {
    await loadMaterialsFromSupabase({ showAlertOnFailure: false });
  }

  await refreshSavedQuotes({ showAlertOnFailure: false, silent: true });
}

function applySession(session) {
  runtime.session = session;

  if (!session) {
    supportsProjectProfessionalRoleColumn = false;
    supportsMeasurementNoteRowColumns = false;
    supportsQuoteDisclaimerColumns = false;
    supportsDownPaymentColumn = false;
    supportsWarrantyColumns = false;
    supportsScheduleColumns = false;
    quoteSchemaSupportChecked = false;
    clearQueuedAutosave();
    runtime.authBusy = false;
    runtime.sourceBusy = false;
    runtime.quoteBusy = false;
    runtime.quoteListBusy = false;
    runtime.quoteList = [];
    runtime.expandedQuoteId = "";
    setAuthStatus("Not signed in yet.");
    setQuoteStatus("Sign in to save and reopen quotes from Supabase.");
  } else if (isSupabaseSourceLoaded() && state.sourceMaterials.length > 0) {
    setAuthStatus(
      `Signed in and synced ${state.sourceMaterials.length} materials from Supabase.`,
    );
  } else {
    setAuthStatus("Signed in. Admin tools are ready.");
  }

  render();
}

function ensureStarterRows() {
  if (state.selectedMaterials.length === 0) {
    state.selectedMaterials.push(createMaterialSetupRow());
  }

  if (state.measurementRows.length === 0) {
    state.measurementRows.push(createMeasurementRow());
  }
}

function createId(prefix) {
  if (window.crypto?.randomUUID) {
    return `${prefix}-${window.crypto.randomUUID()}`;
  }

  return `${prefix}-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function createMaterialSetupRow() {
  return {
    id: createId("material"),
    sourceKey: "",
    category: "",
    division: "",
    retailPrice: "",
    askingPrice: "",
  };
}

function createMeasurementRow() {
  return {
    id: createId("measurement"),
    isNote: false,
    room: "",
    type: "",
    materialCode: "",
    control: "",
    label: "",
    width: "",
    height: "",
    materialId: "",
    unitQuantity: "",
    isFree: false,
    excludeFromDiscount: false,
  };
}

function createNoteRow() {
  return {
    id: createId("note"),
    isNote: true,
    note: "",
  };
}

function mapQuoteChargesMetaFromRow(row) {
  const deliveryAmount = getDiscountInputDisplayValue(row.delivery_amount) || "";
  const deliveryIsFree = Boolean(row.delivery_is_free);
  const hasInstallationColumns =
    row.installation_amount !== null && row.installation_amount !== undefined;

  if (hasInstallationColumns) {
    return {
      deliveryAmount,
      deliveryIsFree,
      installationAmount: getDiscountInputDisplayValue(row.installation_amount) || "",
      installationIsFree: Boolean(row.installation_is_free),
      steamAmount: getDiscountInputDisplayValue(row.steam_amount) || "",
      steamIsFree: Boolean(row.steam_is_free),
    };
  }

  return {
    deliveryAmount,
    deliveryIsFree,
    installationAmount: getDiscountInputDisplayValue(row.install_steam_amount) || "",
    installationIsFree: Boolean(row.install_steam_is_free),
    steamAmount: "",
    steamIsFree: false,
  };
}

function getDefaultQuoteMeta() {
  return {
    id: "",
    clientName: "",
    projectName: "",
    quoteDate: "",
    projectArchitect: "",
    projectProfessionalRole: "architect",
    contactNumber: "",
    emailAddress: "",
    quoteReference: "",
    notes: "",
    disclaimerEnabled: false,
    disclaimerText: "",
    downPaymentPercent: 50,
    warrantyMotorYears: WARRANTY_DEFAULTS.motorYears,
    warrantyMotorYearsTo: WARRANTY_DEFAULTS.motorYearsTo,
    leadTimeDays: SCHEDULE_DEFAULTS.leadTimeDays,
    leadTimeDaysTo: SCHEDULE_DEFAULTS.leadTimeDaysTo,
    onSiteDays: SCHEDULE_DEFAULTS.onSiteDays,
    onSiteDaysTo: SCHEDULE_DEFAULTS.onSiteDaysTo,
    warrantyMechanismYears: WARRANTY_DEFAULTS.mechanismYears,
    warrantyMechanismLifetime: WARRANTY_DEFAULTS.mechanismLifetime,
    deliveryAmount: "",
    deliveryIsFree: false,
    installationAmount: "",
    installationIsFree: false,
    steamAmount: "",
    steamIsFree: false,
    createdAt: "",
    updatedAt: "",
  };
}

function loadState() {
  try {
    const saved = window.localStorage.getItem(STORAGE_KEY);
    if (!saved) {
      return getDefaultState();
    }

    const parsed = JSON.parse(saved);
    return {
      sourceLabel: parsed.sourceLabel || "",
      sourceMaterials: Array.isArray(parsed.sourceMaterials)
        ? parsed.sourceMaterials
        : [],
      // Always default PDF branding to Luxe on refresh (do not persist org selection).
      pdfOrganization: "luxe",
      pdfHideOrganization: false,
      pdfPaymentOptions: "luxe",
      pdfHidePaymentOptions: false,
      quoteMeta: getDefaultQuoteMeta(),
      selectedMaterials: [],
      measurementRows: [],
      discountType: "amount",
      discountValue: "",
    };
  } catch (error) {
    console.error("Failed to restore app state", error);
    return getDefaultState();
  }
}

function getDefaultState() {
  return {
    sourceLabel: "",
    sourceMaterials: [],
    pdfOrganization: "luxe",
    pdfHideOrganization: false,
    pdfPaymentOptions: "luxe",
    pdfHidePaymentOptions: false,
    quoteMeta: getDefaultQuoteMeta(),
    selectedMaterials: [],
    measurementRows: [],
    discountType: "amount",
    discountValue: "",
  };
}

function saveState() {
  // Do not persist PDF branding or payment option; both reset after refresh.
  const {
    pdfOrganization: _pdfOrganization,
    pdfHideOrganization: _pdfHideOrganization,
    pdfPaymentOptions: _pdfPaymentOptions,
    pdfHidePaymentOptions: _pdfHidePaymentOptions,
    ...persistedState
  } = state;
  window.localStorage.setItem(STORAGE_KEY, JSON.stringify(persistedState));
}

function persistDraftChange() {
  saveState();
  runtime.lastDraftEditAtMs = Date.now();
  queueAutosave();
  scheduleSaveReminder();
  renderQuoteSaveIndicator();
  renderSaveReminderButtons();
}

const AUTH_PROVIDER_LABELS = {
  google: "Google",
  github: "GitHub",
};

async function handleSignIn(provider = "github") {
  const providerLabel = AUTH_PROVIDER_LABELS[provider] || provider;
  runtime.authBusy = true;
  runtime.authProvider = provider;
  renderAuth();
  setAuthStatus(`Redirecting to ${providerLabel} sign-in...`);

  const redirectTo = window.location.href.split("#")[0];
  const { error } = await supabase.auth.signInWithOAuth({
    provider,
    options: {
      redirectTo,
      // Google: let the user pick which Google account to use.
      ...(provider === "google" ? { queryParams: { prompt: "select_account" } } : {}),
    },
  });

  runtime.authBusy = false;
  runtime.authProvider = "";
  renderAuth();

  if (error) {
    console.error(error);
    setAuthStatus(error.message || `${providerLabel} sign in failed.`, true);
  }
}

async function handleSignOut() {
  runtime.authBusy = true;
  renderAuth();

  const { error } = await supabase.auth.signOut();

  runtime.authBusy = false;
  renderAuth();

  if (error) {
    console.error(error);
    setAuthStatus(error.message || "Sign out failed.", true);
    return;
  }

  setAuthStatus("Signed out. Supabase sync is disabled until you sign in.");
}

async function loadMaterialsFromSupabase({ showAlertOnFailure }) {
  if (!runtime.session) {
    setAuthStatus("Sign in first before loading from Supabase.", true);
    return;
  }

  runtime.sourceBusy = true;
  renderSourceStatus();
  setAuthStatus("Loading material catalog from Supabase...");

  const { data, error } = await supabase
    .from("material_catalog")
    .select("id, division, category, retail_price")
    .order("division", { ascending: true })
    .order("category", { ascending: true });

  runtime.sourceBusy = false;

  if (error) {
    console.error(error);
    setAuthStatus(error.message || "Could not load material catalog.", true);
    renderSourceStatus();
    if (showAlertOnFailure) {
      showAppMessage("Supabase materials could not be loaded. Check the auth user.");
    }
    return;
  }

  state.sourceMaterials = data.map((row) => ({
    catalogId: row.id,
    key: `${row.division || ""}::${row.category}`,
    category: row.category,
    division: row.division || "",
    retailPrice: Number(row.retail_price),
  }));
  state.sourceLabel = "Supabase material_catalog";
  sanitizeSelectionsAfterSourceLoad();
  saveState();
  render();
  setAuthStatus(`Signed in and synced ${data.length} materials from Supabase.`);
}

async function refreshSavedQuotes({
  showAlertOnFailure = false,
  silent = false,
} = {}) {
  if (!runtime.session) {
    runtime.quoteListBusy = false;
    runtime.quoteList = [];
    renderQuoteWorkspace();
    return;
  }

  runtime.quoteListBusy = true;
  renderQuoteWorkspace();
  if (!silent) {
    setQuoteStatus("Loading saved quotes...");
  }

  const { data, error } = await supabase
    .from("quotes")
    .select("id, client_name, project_name, notes, quote_reference, final_total_amount, created_at, updated_at")
    .order("updated_at", { ascending: false });

  runtime.quoteListBusy = false;

  if (error) {
    console.error(error);
    setQuoteStatus(
      error.message || "Could not load saved quotes. Run the quote security migration first.",
      true,
    );
    renderQuoteWorkspace();
    if (showAlertOnFailure) {
      showAppMessage("Saved quotes could not be loaded from Supabase.");
    }
    return;
  }

  runtime.quoteList = data || [];
  if (
    runtime.expandedQuoteId &&
    !runtime.quoteList.some((quote) => quote.id === runtime.expandedQuoteId)
  ) {
    runtime.expandedQuoteId = state.quoteMeta.id || "";
  }
  renderQuoteWorkspace();

  if (!silent) {
    setQuoteStatus(`Loaded ${runtime.quoteList.length} saved quote(s).`);
  }
}

async function handleCsvUpload(event) {
  const [file] = event.target.files || [];
  if (!file) {
    return;
  }

  try {
    const csvText = await file.text();
    hydrateSourceMaterials(csvText, file.name);
    refs.csvInput.value = "";
  } catch (error) {
    console.error(error);
    showAppMessage("The CSV file could not be read.");
  }
}

async function handleLoadBundledSample() {
  try {
    const response = await fetch(SAMPLE_PRICELIST_PATH);
    if (!response.ok) {
      throw new Error(`Unexpected response ${response.status}`);
    }

    const csvText = await response.text();
    hydrateSourceMaterials(csvText, "Bundled sample pricelist");
  } catch (error) {
    console.error(error);
    showAppMessage(
      "The bundled sample could not be loaded. Upload the CSV manually instead.",
    );
  }
}

function hydrateSourceMaterials(csvText, sourceLabel) {
  const rows = parseCsv(csvText);
  if (rows.length <= 1) {
    throw new Error("CSV does not contain any data rows.");
  }

  const [headerRow, ...dataRows] = rows;
  const headerIndexes = headerRow.reduce((accumulator, heading, index) => {
    accumulator[heading.trim()] = index;
    return accumulator;
  }, {});

  const categoryIndex = headerIndexes.CATEGORY;
  const divisionIndex = headerIndexes.DIVISION;
  const retailIndex = headerIndexes["FABRIC WITH ACETATE SQFT"];

  if (
    categoryIndex === undefined ||
    divisionIndex === undefined ||
    retailIndex === undefined
  ) {
    throw new Error("CSV is missing one or more required columns.");
  }

  let activeDivision = "";

  state.sourceMaterials = dataRows
    .map((row) => {
      const category = (row[categoryIndex] || "").trim();
      const divisionCell = (row[divisionIndex] || "").trim();
      const retailPrice = parseCurrencyLikeNumber(row[retailIndex]);

      if (divisionCell) {
        activeDivision = divisionCell;
      }

      if (!category || retailPrice === null) {
        return null;
      }

      return {
        catalogId: null,
        key: `${activeDivision}::${category}`,
        category,
        division: activeDivision,
        retailPrice,
      };
    })
    .filter(Boolean);

  state.sourceLabel = sourceLabel;
  sanitizeSelectionsAfterSourceLoad();
  saveState();
  render();
}

function sanitizeSelectionsAfterSourceLoad() {
  const validKeys = new Set(state.sourceMaterials.map((material) => material.key));

  state.selectedMaterials = state.selectedMaterials.map((row) => {
    if (!row.sourceKey || validKeys.has(row.sourceKey)) {
      return row;
    }

    return {
      ...row,
      sourceKey: "",
    };
  });

  sanitizeMeasurementMaterialSelections();
}

function sanitizeMeasurementMaterialSelections() {
  const validMaterialIds = new Set(
    state.selectedMaterials
      .filter((material) => material.category)
      .map((material) => material.id),
  );

  state.measurementRows = state.measurementRows.map((row) => ({
    ...row,
    materialId: validMaterialIds.has(row.materialId) ? row.materialId : "",
  }));
}

function handleAddMaterial() {
  if (state.sourceMaterials.length === 0) {
    showAppMessage("Load materials from Supabase or CSV first before adding rows.");
    return;
  }

  state.selectedMaterials.push(createMaterialSetupRow());
  persistDraftChange();
  renderMaterials();
  renderMeasurements();
}

function handleAddMeasurement() {
  if (getConfiguredMaterials().length === 0) {
    showAppMessage("Add at least one configured material before adding measurements.");
    return;
  }

  state.measurementRows.push(createMeasurementRow());
  persistDraftChange();
  queueAutosave();
  renderMeasurements();
  renderSummary();
}

async function handleNewQuote() {
  if (
    hasMeaningfulDraftChanges() &&
    !(await confirmInApp({
      title: "Start a new quote?",
      message: "Start a new quote and clear the current draft?",
      confirmLabel: "Clear and start new",
      danger: true,
    }))
  ) {
    return;
  }

  clearQueuedAutosave();
  setSavedQuotesDrawerOpen(false);
  runtime.quoteWorkspaceActive = true;
  resetQuoteDraft();
  saveState();
  render();
  setQuoteStatus("New quote draft started.");
}

async function handleSaveQuote(options = {}) {
  const { autosave = false } = options;

  clearQueuedAutosave();
  if (autosave) {
    if (runtime.autosaveInFlight || runtime.quoteBusy) {
      return false;
    }
  } else {
    // A manual save waits for any background save so the two never interleave.
    if (runtime.autosavePromise) {
      await runtime.autosavePromise.catch(() => {});
    }
    clearSaveReminder();
  }
  syncQuoteMetaFromInputs();

  await ensureQuoteSchemaSupport();

  // Autosave is silent: any precondition failure just skips this round.
  if (!runtime.session) {
    if (!autosave) {
      setQuoteStatus("Sign in first before saving quotes.", true);
    }
    return false;
  }

  const validation = validateQuoteForSave();
  if (!validation.ok) {
    if (!autosave) {
      reportQuoteValidationFailure(validation);
    }
    return false;
  }

  const shouldRefreshQuoteDateOnSave =
    !autosave && Boolean(state.quoteMeta.id) && hasLoadedQuoteUnsavedChanges();
  if (shouldRefreshQuoteDateOnSave) {
    state.quoteMeta.quoteDate = getCurrentDateInputValue();
  }

  let resolveAutosave = () => {};
  if (autosave) {
    // No quoteBusy / render(): disabling inputs and re-rendering is what stole focus while typing.
    runtime.autosaveInFlight = true;
    runtime.autosavePromise = new Promise((resolve) => {
      resolveAutosave = resolve;
    });
    renderQuoteSaveIndicator();
  } else {
    runtime.quoteBusy = true;
    render();
    setQuoteStatus(state.quoteMeta.id ? "Updating quote..." : "Saving quote...");
  }
  showSaveStatusToast("Saving…");

  // Snapshot everything up front so edits made while the save is in flight stay "unsaved".
  const snapshotFingerprint = buildCurrentQuoteFingerprint();
  const materialDrafts = getMaterialDraftsForSave();
  const measurementDrafts = getMeasurementDraftsForSave();
  const finishFailure = (error, fallbackMessage) => {
    console.error(error);
    if (autosave) {
      runtime.autosaveInFlight = false;
      runtime.autosavePromise = null;
      runtime.autosaveFailCount += 1;
      resolveAutosave();
      renderQuoteSaveIndicator();
      showSaveStatusToast("Couldn't save, will retry", { isError: true, autoHideMs: 3000 });
      queueAutosave();
      return false;
    }
    runtime.quoteBusy = false;
    render();
    setQuoteStatus(error?.message || fallbackMessage, true);
    showSaveStatusToast("Save failed", { isError: true, autoHideMs: 3000 });
    return false;
  };
  const summaryTotals = getSummaryTotals();
  const installationAmountRaw =
    parseCurrencyLikeNumber(state.quoteMeta.installationAmount) || 0;
  const steamAmountRaw = parseCurrencyLikeNumber(state.quoteMeta.steamAmount) || 0;

  const quotePayload = {
    owner_user_id: runtime.session.user.id,
    client_name: state.quoteMeta.clientName.trim(),
    project_name: sanitizeOptionalText(state.quoteMeta.projectName),
    quote_date: sanitizeOptionalDate(state.quoteMeta.quoteDate),
    project_architect: sanitizeOptionalText(state.quoteMeta.projectArchitect),
    contact_number: sanitizeOptionalText(state.quoteMeta.contactNumber),
    email_address: sanitizeOptionalText(state.quoteMeta.emailAddress),
    quote_reference: sanitizeOptionalText(state.quoteMeta.quoteReference),
    notes: sanitizeOptionalText(state.quoteMeta.notes),
    delivery_amount: parseCurrencyLikeNumber(state.quoteMeta.deliveryAmount) || 0,
    delivery_is_free: Boolean(state.quoteMeta.deliveryIsFree),
    installation_amount: installationAmountRaw,
    installation_is_free: Boolean(state.quoteMeta.installationIsFree),
    steam_amount: steamAmountRaw,
    steam_is_free: Boolean(state.quoteMeta.steamIsFree),
    install_steam_amount: installationAmountRaw + steamAmountRaw,
    install_steam_is_free:
      Boolean(state.quoteMeta.installationIsFree) && Boolean(state.quoteMeta.steamIsFree),
    discount: summaryTotals.discountAmount,
    discount_type: state.discountType,
    discount_value: parseCurrencyLikeNumber(state.discountValue) || 0,
    subtotal_amount: summaryTotals.subtotal,
    applied_discount_amount: summaryTotals.discountAmount,
    final_total_amount: summaryTotals.finalTotal,
  };
  applyOptionalQuotePayloadFields(quotePayload);

  const quoteQuery = state.quoteMeta.id
    ? supabase
        .from("quotes")
        .update(quotePayload)
        .eq("id", state.quoteMeta.id)
        .select(getQuoteSelectColumns())
        .single()
    : supabase
        .from("quotes")
        .insert(quotePayload)
        .select(getQuoteSelectColumns())
        .single();

  const { data: savedQuote, error: quoteError } = await quoteQuery;

  if (quoteError) {
    return finishFailure(
      quoteError,
      "Could not save the quote header. Run the quote security migration first.",
    );
  }

  const { error: measurementDeleteError } = await supabase
    .from("quote_measurements")
    .delete()
    .eq("quote_id", savedQuote.id);

  if (measurementDeleteError) {
    return finishFailure(measurementDeleteError, "Could not replace saved measurements.");
  }

  const { error: materialDeleteError } = await supabase
    .from("quote_materials")
    .delete()
    .eq("quote_id", savedQuote.id);

  if (materialDeleteError) {
    return finishFailure(materialDeleteError, "Could not replace saved materials.");
  }

  const materialIdMap = new Map();

  if (materialDrafts.length > 0) {
    const { data: savedMaterials, error: materialInsertError } = await supabase
      .from("quote_materials")
      .insert(
        materialDrafts.map((item, index) => ({
          quote_id: savedQuote.id,
          material_catalog_id: item.catalogId,
          division: item.division || null,
          category: item.category,
          retail_price: item.retailPrice,
          asking_price: item.askingPrice,
          sort_order: index,
        })),
      )
      .select("id, category");

    if (materialInsertError) {
      return finishFailure(materialInsertError, "Could not save quote materials.");
    }

    materialDrafts.forEach((draft) => {
      const savedMaterial = savedMaterials.find((item) => item.category === draft.category);
      if (savedMaterial) {
        materialIdMap.set(draft.localMaterialId, savedMaterial.id);
      }
    });
  }

  if (measurementDrafts.length > 0) {
    const { error: measurementInsertError } = await supabase
      .from("quote_measurements")
      .insert(
        measurementDrafts.map((item, index) => {
          if (item.isNote) {
            const notePayload = {
              quote_id: savedQuote.id,
              quote_material_id: null,
              room_section: null,
              measurement_type: null,
              material_code: null,
              control: null,
              label: "Note",
              width_mm: 0,
              height_mm: 0,
              material_label: "Note",
              asking_price: 0,
              sort_order: index,
              unit_quantity: null,
              line_cost: 0,
              line_is_free: false,
              line_excludes_discount: false,
            };
            if (supportsMeasurementNoteRowColumns) {
              notePayload.is_note = true;
              notePayload.line_note = item.note || "";
            }
            return notePayload;
          }

          const measurementPayload = {
            quote_id: savedQuote.id,
            quote_material_id: materialIdMap.get(item.localMaterialId) || null,
            room_section: sanitizeOptionalText(item.room),
            measurement_type: sanitizeOptionalText(item.type),
            material_code: sanitizeOptionalText(item.materialCode),
            control: normalizeMeasurementControl(item.control) || null,
            label: item.label,
            width_mm: item.width,
            height_mm: item.height,
            material_label: item.materialLabel,
            asking_price: item.askingPrice,
            sort_order: index,
            unit_quantity: item.unitQuantity,
            line_cost: item.lineCost,
            line_is_free: Boolean(item.isFree),
            line_excludes_discount: Boolean(item.excludeFromDiscount),
          };
          return measurementPayload;
        }),
      );

    if (measurementInsertError) {
      return finishFailure(measurementInsertError, "Could not save quote measurements.");
    }
  }

  if (autosave) {
    // Don't overwrite state from the response: the user may have kept typing during the save.
    if (state.quoteMeta.id === savedQuote.id) {
      state.quoteMeta.updatedAt = savedQuote.updated_at || state.quoteMeta.updatedAt;
      runtime.loadedQuoteFingerprint = snapshotFingerprint;
      clearSaveReminder();
      saveState();
    }
    runtime.autosaveInFlight = false;
    runtime.autosavePromise = null;
    runtime.autosaveFailCount = 0;
    resolveAutosave();
    renderQuoteSaveIndicator();
    if (hasLoadedQuoteUnsavedChanges()) {
      queueAutosave();
    }
    showSaveStatusToast("Saved", { autoHideMs: 1500 });
    return true;
  }

  state.quoteMeta = {
    id: savedQuote.id,
    clientName: savedQuote.client_name || "",
    projectName: savedQuote.project_name || "",
    quoteDate: savedQuote.quote_date || "",
    projectArchitect: savedQuote.project_architect || "",
    projectProfessionalRole: normalizeProjectProfessionalRole(
      savedQuote.project_professional_role,
    ),
    contactNumber: savedQuote.contact_number || "",
    emailAddress: savedQuote.email_address || "",
    quoteReference: savedQuote.quote_reference || "",
    notes: savedQuote.notes || "",
    ...mapQuoteDisclaimerFromRow(
      supportsQuoteDisclaimerColumns
        ? savedQuote
        : {
            disclaimer_enabled: state.quoteMeta.disclaimerEnabled,
            disclaimer_text: state.quoteMeta.disclaimerText,
          },
    ),
    ...mapQuoteDownPaymentFromRow(
      supportsDownPaymentColumn
        ? savedQuote
        : { [DOWN_PAYMENT_COLUMN]: state.quoteMeta.downPaymentPercent },
    ),
    ...mapQuoteWarrantyFromRow(
      supportsWarrantyColumns ? savedQuote : buildQuoteWarrantyPayload(),
    ),
    ...mapQuoteScheduleFromRow(
      supportsScheduleColumns ? savedQuote : buildQuoteSchedulePayload(),
    ),
    ...mapQuoteChargesMetaFromRow(savedQuote),
    createdAt: savedQuote.created_at || "",
    updatedAt: savedQuote.updated_at || "",
  };
  state.discountType = savedQuote.discount_type === "percent" ? "percent" : "amount";
  state.discountValue =
    getDiscountInputDisplayValue(savedQuote.discount_value) ||
    getDiscountInputDisplayValue(savedQuote.discount);
  runtime.loadedQuoteFingerprint = buildCurrentQuoteFingerprint();
  clearSaveReminder();
  saveState();

  runtime.quoteBusy = false;
  await refreshSavedQuotes({ showAlertOnFailure: false, silent: true });
  render();
  setQuoteStatus("Quote saved to Supabase.");
  showSaveStatusToast("Saved", { autoHideMs: 1500 });
  renderQuoteSaveIndicator();
  return true;
}

async function handleSaveAsNewQuote() {
  syncQuoteMetaFromInputs();

  if (!runtime.session) {
    setQuoteStatus("Sign in first before saving quotes.", true);
    showAppMessage("Sign in first before saving quotes.");
    return;
  }

  if (!isQuoteWorkspaceActive() || !hasMeaningfulDraftChanges()) {
    showAppMessage("Nothing to save yet.");
    return;
  }

  const validation = validateQuoteForSave();
  if (!validation.ok) {
    reportQuoteValidationFailure(validation);
    return;
  }

  if (state.quoteMeta.id) {
    const ok = await confirmInApp({
      title: "Save as new?",
      message: "Save this quote as a new copy? The original quote will remain unchanged.",
      confirmLabel: "Save copy",
    });
    if (!ok) {
      return;
    }
  }

  state.quoteMeta = {
    ...state.quoteMeta,
    id: "",
    createdAt: "",
    updatedAt: "",
  };
  runtime.loadedQuoteFingerprint = "";
  saveState();
  render();
  void handleSaveQuote();
}

async function loadQuoteById(quoteId) {
  if (!runtime.session) {
    setQuoteStatus("Sign in first before loading saved quotes.", true);
    return;
  }

  clearQueuedAutosave();
  runtime.recentMeasurementMaterialIds = [];
  runtime.quoteBusy = true;
  render();
  setQuoteStatus("Loading quote...");

  await ensureQuoteSchemaSupport();

  const [quoteResult, materialsResult, measurementsResult] = await Promise.all([
    supabase
      .from("quotes")
      .select(getQuoteSelectColumns())
      .eq("id", quoteId)
      .single(),
    supabase
      .from("quote_materials")
      .select("id, material_catalog_id, division, category, retail_price, asking_price, sort_order")
      .eq("quote_id", quoteId)
      .order("sort_order", { ascending: true }),
    supabase
      .from("quote_measurements")
      .select(getMeasurementSelectColumns())
      .eq("quote_id", quoteId)
      .order("sort_order", { ascending: true }),
  ]);

  runtime.quoteBusy = false;

  if (quoteResult.error || materialsResult.error || measurementsResult.error) {
    console.error(quoteResult.error || materialsResult.error || measurementsResult.error);
    setQuoteStatus("Could not load the selected quote.", true);
    render();
    return;
  }

  const localIdMap = new Map();

  state.quoteMeta = {
    id: quoteResult.data.id,
    clientName: quoteResult.data.client_name || "",
    projectName: quoteResult.data.project_name || "",
    quoteDate: quoteResult.data.quote_date || "",
    projectArchitect: quoteResult.data.project_architect || "",
    projectProfessionalRole: normalizeProjectProfessionalRole(
      quoteResult.data.project_professional_role,
    ),
    contactNumber: quoteResult.data.contact_number || "",
    emailAddress: quoteResult.data.email_address || "",
    quoteReference: quoteResult.data.quote_reference || "",
    notes: quoteResult.data.notes || "",
    ...mapQuoteDisclaimerFromRow(quoteResult.data),
    ...mapQuoteDownPaymentFromRow(quoteResult.data),
    ...mapQuoteWarrantyFromRow(quoteResult.data),
    ...mapQuoteScheduleFromRow(quoteResult.data),
    ...mapQuoteChargesMetaFromRow(quoteResult.data),
    createdAt: quoteResult.data.created_at || "",
    updatedAt: quoteResult.data.updated_at || "",
  };

  state.selectedMaterials =
    materialsResult.data.map((row) => {
      const localId = createId("material");
      localIdMap.set(row.id, localId);
      return {
        id: localId,
        sourceKey: findSourceKey(row.material_catalog_id, row.division, row.category),
        category: row.category,
        division: row.division || "",
        retailPrice: row.retail_price === null ? "" : String(row.retail_price),
        askingPrice: row.asking_price === null ? "" : String(row.asking_price),
      };
    }) || [];

  state.measurementRows =
    measurementsResult.data.map((row) => {
      if (supportsMeasurementNoteRowColumns && row.is_note) {
        return {
          id: createId("note"),
          isNote: true,
          note: row.line_note || "",
        };
      }

      const unitQty =
        row.unit_quantity !== null && row.unit_quantity !== undefined
          ? String(row.unit_quantity)
          : "";
      const isQtyLine =
        row.unit_quantity !== null &&
        row.unit_quantity !== undefined &&
        Number(row.unit_quantity) > 0;

      return {
        id: createId("measurement"),
        isNote: false,
        room: row.room_section || "",
        type: row.measurement_type || "",
        materialCode: row.material_code || "",
        control: normalizeMeasurementControl(row.control),
        label: row.label || "",
        width: isQtyLine ? "" : row.width_mm === null ? "" : String(row.width_mm),
        height: isQtyLine ? "" : row.height_mm === null ? "" : String(row.height_mm),
        materialId: localIdMap.get(row.quote_material_id) || "",
        unitQuantity: unitQty,
        isFree: Boolean(row.line_is_free),
        excludeFromDiscount: Boolean(row.line_excludes_discount),
      };
    }) || [];

  state.discountType =
    quoteResult.data.discount_type === "percent" ? "percent" : "amount";
  state.discountValue =
    getDiscountInputDisplayValue(quoteResult.data.discount_value) ||
    getDiscountInputDisplayValue(quoteResult.data.discount);
  ensureStarterRows();
  runtime.expandedQuoteId = quoteId;
  runtime.loadedQuoteFingerprint = buildCurrentQuoteFingerprint();
  runtime.quoteWorkspaceActive = true;
  clearSaveReminder();
  setSavedQuotesDrawerOpen(false);
  saveState();
  render();
  setQuoteStatus(`Loaded quote for ${state.quoteMeta.clientName || "client"}.`);
}

async function deleteQuoteById(quoteId) {
  if (!runtime.session) {
    setQuoteStatus("Sign in first before deleting saved quotes.", true);
    return;
  }

  const quote = runtime.quoteList.find((item) => item.id === quoteId);
  const quoteName = quote?.client_name || "this quote";

  const ok = await confirmQuoteDeleteWithCountdown(quoteName);
  if (!ok) {
    return;
  }

  clearQueuedAutosave();
  runtime.quoteBusy = true;
  render();
  setQuoteStatus("Deleting quote...");

  const { error } = await supabase.from("quotes").delete().eq("id", quoteId);

  runtime.quoteBusy = false;

  if (error) {
    console.error(error);
    setQuoteStatus(error.message || "Could not delete the quote.", true);
    render();
    return;
  }

  if (state.quoteMeta.id === quoteId) {
    resetQuoteDraft();
    runtime.quoteWorkspaceActive = false;
  }

  if (runtime.expandedQuoteId === quoteId) {
    runtime.expandedQuoteId = state.quoteMeta.id || "";
  }

  await refreshSavedQuotes({ showAlertOnFailure: false, silent: true });
  saveState();
  render();
  setQuoteStatus("Quote deleted.");
}

function confirmQuoteDeleteWithCountdown(quoteName, seconds = 5) {
  if (!refs.deleteQuoteDialog || !refs.deleteQuoteForm || !refs.deleteQuoteConfirm) {
    return confirmInApp({
      title: "Delete quote?",
      message: `Delete ${quoteName}? This cannot be undone.`,
      confirmLabel: "Delete",
      danger: true,
    });
  }

  if (deleteQuoteDialogSession?.cleanup) {
    deleteQuoteDialogSession.cleanup();
  }

  const dialog = refs.deleteQuoteDialog;
  const confirmBtn = refs.deleteQuoteConfirm;
  const cancelBtn = refs.deleteQuoteCancel;
  const copyEl = refs.deleteQuoteCopy;

  if (copyEl) {
    copyEl.textContent = `Delete ${quoteName}? This cannot be undone.`;
  }

  let remaining = Math.max(1, Number(seconds) || 5);
  confirmBtn.disabled = true;
  confirmBtn.textContent = `DELETE (${remaining})`;

  let intervalId = window.setInterval(() => {
    remaining -= 1;
    if (remaining <= 0) {
      window.clearInterval(intervalId);
      intervalId = 0;
      confirmBtn.disabled = false;
      confirmBtn.textContent = "DELETE";
      return;
    }
    confirmBtn.textContent = `DELETE (${remaining})`;
  }, 1000);

  return new Promise((resolve) => {
    let settled = false;
    const settle = (value) => {
      if (settled) return;
      settled = true;
      resolve(value);
    };

    const cleanup = () => {
      if (intervalId) {
        window.clearInterval(intervalId);
        intervalId = 0;
      }
      dialog.removeEventListener("close", onClose);
      cancelBtn?.removeEventListener("click", onCancel);
      refs.deleteQuoteForm.removeEventListener("submit", onSubmit);
      deleteQuoteDialogSession = null;
    };

    const onCancel = () => {
      cleanup();
      dialog.close("cancel");
      settle(false);
    };

    const onSubmit = (event) => {
      event.preventDefault();
      if (confirmBtn.disabled) {
        return;
      }
      cleanup();
      dialog.close("delete");
      settle(true);
    };

    const onClose = () => {
      cleanup();
      settle(false);
    };

    deleteQuoteDialogSession = { cleanup };
    cancelBtn?.addEventListener("click", onCancel);
    refs.deleteQuoteForm.addEventListener("submit", onSubmit);
    dialog.addEventListener("close", onClose, { once: true });
    dialog.showModal();
  });
}

function render() {
  renderTopAppMenu();
  renderQuoteStepPanel();
  renderQuoteStepPills();
  renderSavedQuotesDrawer();
  renderAdminDrawer();
  renderAuth();
  renderSourceStatus();
  renderQuoteWorkspace();
  renderQuoteDetailPanels();
  renderMaterials();
  renderMeasurements();
  renderSummary();
}

function renderActiveQuoteBar() {
  if (!refs.activeQuoteBar || !refs.activeQuoteTitle || !refs.unloadQuoteBtn) {
    return;
  }

  const hasLoadedQuote = Boolean(state.quoteMeta.id);
  const shouldShow =
    hasLoadedQuote && window.scrollY > ACTIVE_QUOTE_BAR_REVEAL_SCROLL_Y;
  const { discountAmount, finalTotal, downPayment, downPaymentPercent } = getSummaryTotals();
  const discountInputValue = parseCurrencyLikeNumber(state.discountValue);
  const discountLabel = state.discountType === "percent"
    ? `${discountInputValue ?? 0}% Discount`
    : `${formatCurrency(discountAmount)} Discount`;
  refs.activeQuoteBar.classList.toggle("hidden", !shouldShow);
  if (refs.activeQuoteBarLabel) {
    refs.activeQuoteBarLabel.textContent = `Viewing Quote - ${getPdfOrganizationLabel()}`;
  }
  refs.activeQuoteTitle.textContent = hasLoadedQuote
    ? buildActiveQuoteTitle()
    : "-";
  refs.activeQuoteTitle.title = hasLoadedQuote ? buildActiveQuoteTitle() : "";
  if (refs.activeQuoteDpValue) {
    refs.activeQuoteDpValue.textContent = formatCurrency(downPayment);
  }
  if (refs.activeQuoteDpLabel) {
    refs.activeQuoteDpLabel.textContent = `${downPaymentPercent}% DP`;
  }
  if (refs.activeQuoteDiscountValue) {
    refs.activeQuoteDiscountValue.textContent = formatCurrency(discountAmount);
  }
  if (refs.activeQuoteDiscountLabel) {
    refs.activeQuoteDiscountLabel.textContent = discountLabel;
  }
  if (refs.activeQuoteFinalTotal) {
    refs.activeQuoteFinalTotal.textContent = formatCurrency(finalTotal);
  }
  if (refs.activeQuoteSaveBtn) {
    refs.activeQuoteSaveBtn.disabled = !runtime.session || runtime.quoteBusy;
    refs.activeQuoteSaveBtn.textContent = runtime.quoteBusy ? "Saving..." : "Save Quote";
  }
  renderSaveReminderButtons();
  if (refs.activeExportPdfBtn) {
    refs.activeExportPdfBtn.disabled =
      runtime.quoteBusy || runtime.exportPdfBusy || !isQuoteWorkspaceActive();
    refs.activeExportPdfBtn.textContent =
      runtime.exportPdfBusy ? "Preparing PDF..." : "Export PDF";
  }
  if (refs.activeAcknowledgementReceiptBtn) {
    refs.activeAcknowledgementReceiptBtn.disabled =
      runtime.quoteBusy ||
      Boolean(runtime.acknowledgementReceiptBusy) ||
      !isQuoteWorkspaceActive();
    refs.activeAcknowledgementReceiptBtn.textContent =
      runtime.acknowledgementReceiptBusy === "filled"
        ? "Preparing Receipt..."
        : "Ack Receipt";
  }
  // The blank receipt needs no quote, so it stays available with none open.
  if (refs.activeBlankReceiptBtn) {
    refs.activeBlankReceiptBtn.disabled = Boolean(runtime.acknowledgementReceiptBusy);
    refs.activeBlankReceiptBtn.textContent =
      runtime.acknowledgementReceiptBusy === "blank"
        ? "Preparing Receipt..."
        : "Blank Receipt";
  }
  refs.unloadQuoteBtn.disabled = runtime.quoteBusy;
  syncQuoteStickyStack();
}

function renderQuoteDetailPanels() {
  const shouldShow = isQuoteWorkspaceActive();

  refs.materialPanel?.classList.toggle("hidden", !shouldShow);
  refs.measurementsPanel?.classList.toggle("hidden", !shouldShow);
  refs.chargesPanel?.classList.toggle("hidden", !shouldShow);
  refs.summaryPanel?.classList.toggle("hidden", !shouldShow);
}

function renderAuth() {
  const signedIn = Boolean(runtime.session);

  refs.authForm.classList.toggle("hidden", signedIn);
  refs.authSession.classList.toggle("hidden", !signedIn);
  refs.authUserEmail.textContent = runtime.session?.user?.email || "-";

  refs.signInBtn.disabled = runtime.authBusy;
  refs.googleSignInBtn.disabled = runtime.authBusy;
  refs.signOutBtn.disabled = runtime.authBusy;
  refs.signInBtn.textContent =
    runtime.authBusy && runtime.authProvider === "github"
      ? "Redirecting..."
      : "Continue with GitHub";
  refs.googleSignInBtn.textContent =
    runtime.authBusy && runtime.authProvider === "google"
      ? "Redirecting..."
      : "Continue with Google";
}

function renderSourceStatus() {
  const count = state.sourceMaterials.length;
  refs.csvStatus.textContent =
    count > 0
      ? `${state.sourceLabel} loaded with ${count} material options.`
      : "No material source loaded yet.";

  refs.syncSupabaseBtn.disabled = !runtime.session || runtime.sourceBusy;
  refs.addMaterialBtn.disabled = count === 0 || runtime.quoteBusy;
  refs.addMeasurementBtn.disabled =
    getConfiguredMaterials().length === 0 || runtime.quoteBusy;
}

function renderQuoteWorkspace() {
  if (refs.quoteWorkspaceHeading) {
    refs.quoteWorkspaceHeading.textContent = `Quote Workspace - ${getPdfOrganizationLabel()}`;
  }
  refs.quoteClientName.value = state.quoteMeta.clientName;
  refs.quoteProjectName.value = state.quoteMeta.projectName;
  refs.quoteDate.value = state.quoteMeta.quoteDate;
  renderQuoteDateHighlight();
  if (refs.quoteProjectProfessionalRole) {
    refs.quoteProjectProfessionalRole.value = normalizeProjectProfessionalRole(
      state.quoteMeta.projectProfessionalRole,
    );
    refs.quoteProjectProfessionalRole.disabled = runtime.quoteBusy;
  }
  refs.quoteProjectArchitect.value = state.quoteMeta.projectArchitect;
  refs.quoteContactNumber.value = state.quoteMeta.contactNumber;
  refs.quoteEmailAddress.value = state.quoteMeta.emailAddress;
  refs.quoteNotes.value = state.quoteMeta.notes;
  syncClientDetailsFold();
  syncDisclaimerControls();
  syncDownPaymentControls();
  syncWarrantyControls();
  syncScheduleControls();

  if (refs.deliveryAmount) {
    refs.deliveryAmount.value = formatThousandsInputValue(state.quoteMeta.deliveryAmount);
    refs.deliveryAmount.disabled = runtime.quoteBusy;
  }
  if (refs.deliveryFree) {
    refs.deliveryFree.checked = Boolean(state.quoteMeta.deliveryIsFree);
    refs.deliveryFree.disabled = runtime.quoteBusy;
  }
  if (refs.installationAmount) {
    refs.installationAmount.value = formatThousandsInputValue(state.quoteMeta.installationAmount);
    refs.installationAmount.disabled = runtime.quoteBusy;
  }
  if (refs.installationFree) {
    refs.installationFree.checked = Boolean(state.quoteMeta.installationIsFree);
    refs.installationFree.disabled = runtime.quoteBusy;
  }
  if (refs.steamAmount) {
    refs.steamAmount.value = formatThousandsInputValue(state.quoteMeta.steamAmount);
    refs.steamAmount.disabled = runtime.quoteBusy;
  }
  if (refs.steamFree) {
    refs.steamFree.checked = Boolean(state.quoteMeta.steamIsFree);
    refs.steamFree.disabled = runtime.quoteBusy;
  }

  const signedIn = Boolean(runtime.session);
  const workspaceIdle = !isQuoteWorkspaceActive();
  refs.quoteToolbarGroups?.classList.toggle("is-workspace-idle", workspaceIdle);
  refs.activeQuoteBarActions?.classList.toggle("is-workspace-idle", workspaceIdle);
  refs.quoteClientName.disabled = runtime.quoteBusy;
  refs.quoteProjectName.disabled = runtime.quoteBusy;
  refs.quoteDate.disabled = runtime.quoteBusy;
  refs.quoteProjectArchitect.disabled = runtime.quoteBusy;
  refs.quoteContactNumber.disabled = runtime.quoteBusy;
  refs.quoteEmailAddress.disabled = runtime.quoteBusy;
  refs.quoteNotes.disabled = runtime.quoteBusy;
  refs.newQuoteBtn.disabled = runtime.quoteBusy;
  refs.saveQuoteBtn.disabled = !signedIn || runtime.quoteBusy;
  renderSaveReminderButtons();
  if (refs.saveAsNewQuoteBtn) {
    refs.saveAsNewQuoteBtn.disabled =
      !signedIn || runtime.quoteBusy || !isQuoteWorkspaceActive();
  }
  if (refs.exportPdfBtn) {
    refs.exportPdfBtn.disabled = runtime.quoteBusy || runtime.exportPdfBusy || !isQuoteWorkspaceActive();
    refs.exportPdfBtn.textContent = runtime.exportPdfBusy ? "Preparing PDF..." : "Export PDF";
  }
  if (refs.acknowledgementReceiptBtn) {
    refs.acknowledgementReceiptBtn.disabled =
      runtime.quoteBusy ||
      Boolean(runtime.acknowledgementReceiptBusy) ||
      !isQuoteWorkspaceActive();
    refs.acknowledgementReceiptBtn.textContent =
      runtime.acknowledgementReceiptBusy === "filled"
        ? "Preparing Receipt..."
        : "Ack Receipt";
  }
  // The blank receipt needs no quote, so it stays available with none open.
  if (refs.blankReceiptBtn) {
    refs.blankReceiptBtn.disabled = Boolean(runtime.acknowledgementReceiptBusy);
    refs.blankReceiptBtn.textContent =
      runtime.acknowledgementReceiptBusy === "blank"
        ? "Preparing Receipt..."
        : "Blank Receipt";
  }
  if (refs.printCleanBtn) {
    refs.printCleanBtn.disabled =
      runtime.quoteBusy || runtime.exportPdfBusy || !isQuoteWorkspaceActive();
    refs.printCleanBtn.textContent =
      runtime.exportPdfBusy ? "Preparing PDF..." : "Print Clean";
  }
  if (refs.printBlankBtn) {
    refs.printBlankBtn.disabled =
      runtime.quoteBusy || runtime.exportPdfBusy || !isQuoteWorkspaceActive();
    refs.printBlankBtn.textContent =
      runtime.exportPdfBusy ? "Preparing PDF..." : "Print Blank";
  }
  refs.refreshQuotesBtn.disabled =
    !signedIn || runtime.quoteBusy || runtime.quoteListBusy;

  renderQuoteStatus();
  renderQuoteSaveIndicator();
  renderSavedQuotesList();
  renderActiveQuoteBar();
}

function renderQuoteStatus() {
  renderCurrentQuoteBadge();

  if (!refs.quoteStatus.classList.contains("is-error")) {
    if (state.quoteMeta.id) {
      refs.quoteStatus.textContent = state.quoteMeta.updatedAt
        ? `Editing a saved quote. Last updated ${formatDateTime(state.quoteMeta.updatedAt)}.`
        : "Editing a saved quote.";
    } else if (hasMeaningfulDraftChanges()) {
      refs.quoteStatus.textContent =
        "Working on a new draft. Save it when the client quote is ready.";
    } else {
      refs.quoteStatus.textContent =
        "No quote loaded yet. Select a saved quote or start a new one.";
    }
  }
}

function renderSavedQuotesList() {
  refs.savedQuotesCount.textContent = ` - ${runtime.quoteList.length} quote${runtime.quoteList.length === 1 ? "" : "s"}`;
  refs.savedQuotesList.innerHTML = "";

  if (!runtime.session) {
    refs.savedQuotesList.append(
      buildEmptyBlock("Sign in to load and manage saved quotes."),
    );
    return;
  }

  if (runtime.quoteList.length === 0) {
    refs.savedQuotesList.append(buildEmptyBlock("No saved quotes yet."));
    return;
  }

  if (!runtime.expandedQuoteId && state.quoteMeta.id) {
    runtime.expandedQuoteId = state.quoteMeta.id;
  }

  runtime.quoteList.forEach((quote) => {
    const isExpanded = quote.id === runtime.expandedQuoteId;
    const card = document.createElement("article");
    card.className = "saved-quote-card";
    card.dataset.quoteId = quote.id;
    if (quote.id === state.quoteMeta.id) {
      card.classList.add("is-active");
    }
    if (isExpanded) {
      card.classList.add("is-expanded");
    }

    const header = document.createElement("button");
    header.type = "button";
    header.className = "saved-quote-header";
    header.disabled = runtime.quoteBusy || runtime.quoteListBusy;
    header.setAttribute(
      "aria-expanded",
      isExpanded ? "true" : "false",
    );
    header.addEventListener("click", () => {
      const willExpand = runtime.expandedQuoteId !== quote.id;
      runtime.expandedQuoteId = willExpand ? quote.id : "";
      renderSavedQuotesList();
      if (willExpand) {
        queueSavedQuoteScrollIntoView(quote.id);
      }
    });

    const headerText = document.createElement("div");
    headerText.className = "saved-quote-heading";

    const title = document.createElement("strong");
    title.className = "saved-quote-title";
    title.textContent =
      sanitizeOptionalText(quote.project_name) ||
      sanitizeOptionalText(quote.client_name) ||
      "Untitled quote";

    const clientLabel = document.createElement("span");
    clientLabel.className = "saved-quote-client";
    const clientName = sanitizeOptionalText(quote.client_name) || "Unnamed client";
    const notes = sanitizeOptionalText(quote.notes);
    clientLabel.textContent = notes ? `${clientName} - ${notes}` : clientName;

    const chevron = document.createElement("span");
    chevron.className = "saved-quote-chevron";
    chevron.textContent = isExpanded ? "Hide" : "Show";

    const actions = document.createElement("div");
    actions.className = "saved-quote-actions";

    const loadButton = document.createElement("button");
    loadButton.type = "button";
    loadButton.className = "secondary-button";
    loadButton.textContent = quote.id === state.quoteMeta.id ? "Loaded" : "Open";
    loadButton.disabled =
      runtime.quoteBusy || runtime.quoteListBusy || quote.id === state.quoteMeta.id;
    loadButton.addEventListener("click", () => {
      loadQuoteById(quote.id);
    });

    const deleteButton = document.createElement("button");
    deleteButton.type = "button";
    deleteButton.className = "ghost-danger-button";
    deleteButton.textContent = "Delete";
    deleteButton.disabled = runtime.quoteBusy || runtime.quoteListBusy;
    deleteButton.addEventListener("click", () => {
      deleteQuoteById(quote.id);
    });

    actions.append(loadButton, deleteButton);
    headerText.append(title, clientLabel);
    header.append(headerText, chevron);

    const details = document.createElement("div");
    details.className = "saved-quote-details";
    details.hidden = !isExpanded;

    const meta = document.createElement("div");
    meta.className = "saved-quote-meta";

    const client = document.createElement("p");
    client.className = "saved-quote-detail-line";
    client.textContent = `Client: ${sanitizeOptionalText(quote.client_name) || "Unnamed client"}`;

    const project = document.createElement("p");
    project.className = "saved-quote-detail-line";
    project.textContent = `Project Address: ${sanitizeOptionalText(quote.project_name) || "No project yet."}`;

    const total = document.createElement("p");
    total.className = "saved-quote-detail-line saved-quote-detail-total";
    total.textContent = `Final Total: ${formatCurrency(quote.final_total_amount || 0)}`;

    const updated = document.createElement("p");
    updated.className = "saved-quote-detail-line";
    updated.textContent = `Updated ${formatDateTime(quote.updated_at || quote.created_at)}`;

    meta.append(client, project, total, updated);
    details.append(meta, actions);
    card.append(header, details);
    refs.savedQuotesList.append(card);
  });
}

function queueSavedQuoteScrollIntoView(quoteId) {
  if (!quoteId || !refs.savedQuotesList) {
    return;
  }

  requestAnimationFrame(() => {
    requestAnimationFrame(() => {
      scrollSavedQuoteIntoView(quoteId);
      window.setTimeout(() => {
        scrollSavedQuoteIntoView(quoteId);
      }, 180);
    });
  });
}

function scrollSavedQuoteIntoView(quoteId) {
  if (!quoteId || !refs.savedQuotesList) {
    return;
  }

  const container = refs.savedQuotesList;
  const card = container.querySelector(`[data-quote-id="${quoteId}"]`);

  if (!card) {
    return;
  }

  const scrollPadding = 12;
  const containerRect = container.getBoundingClientRect();
  const cardRect = card.getBoundingClientRect();
  const cardTop = cardRect.top - containerRect.top + container.scrollTop;
  const cardBottom = cardRect.bottom - containerRect.top + container.scrollTop;
  const cardHeight = cardBottom - cardTop;
  const viewTop = container.scrollTop;
  const viewBottom = viewTop + container.clientHeight;
  const availableHeight = Math.max(container.clientHeight - scrollPadding * 2, 0);

  let nextScrollTop = viewTop;

  if (cardHeight > availableHeight) {
    if (cardTop - scrollPadding < viewTop || cardBottom + scrollPadding > viewBottom) {
      nextScrollTop = Math.max(cardTop - scrollPadding, 0);
    }
  } else if (cardTop - scrollPadding < viewTop) {
    nextScrollTop = Math.max(cardTop - scrollPadding, 0);
  } else if (cardBottom + scrollPadding > viewBottom) {
    nextScrollTop = Math.max(
      cardBottom - container.clientHeight + scrollPadding,
      0,
    );
  }

  if (Math.abs(nextScrollTop - viewTop) > 1) {
    container.scrollTo({
      top: nextScrollTop,
      behavior: "smooth",
    });
  }
}

function getSourceMaterialOptionLabel(material) {
  if (!material) {
    return "";
  }
  return material.division
    ? `${material.category} (${material.division})`
    : String(material.category || "");
}

function getMaterialSetupDisplayLabel(materialRow) {
  if (!materialRow) {
    return "";
  }
  return getSourceMaterialOptionLabel({
    category: materialRow.category || "",
    division: materialRow.division || "",
  });
}

function sourceMaterialMatchesSearch(material, query) {
  const q = query.trim().toLowerCase();
  if (!q) {
    return true;
  }
  const cat = String(material.category || "").toLowerCase();
  const div = String(material.division || "").toLowerCase();
  const full = getSourceMaterialOptionLabel(material).toLowerCase();
  return cat.includes(q) || div.includes(q) || full.includes(q);
}

function pushRecentMeasurementMaterial(materialId) {
  const id = String(materialId || "");
  if (!id) {
    return;
  }
  runtime.recentMeasurementMaterialIds = [
    id,
    ...(runtime.recentMeasurementMaterialIds || []).filter((existing) => existing !== id),
  ].slice(0, 10);
}

function renderMaterials() {
  refs.materialBody.innerHTML = "";

  if (state.selectedMaterials.length === 0) {
    refs.materialBody.append(createEmptyStateRow(5, "Add a material to begin."));
    return;
  }

  const selectedKeys = state.selectedMaterials
    .map((r) => r.sourceKey)
    .filter(Boolean);

  state.selectedMaterials.forEach((row) => {
    const tr = document.createElement("tr");

    const materialCell = document.createElement("td");
    materialCell.className = "material-combobox-cell";

    const wrap = document.createElement("div");
    wrap.className = "material-combobox";

    const input = document.createElement("input");
    input.type = "text";
    input.className = "material-combobox-input";
    input.autocomplete = "off";
    input.spellcheck = false;
    input.placeholder = "Search material…";
    input.setAttribute("role", "combobox");
    input.setAttribute("aria-autocomplete", "list");
    input.setAttribute("aria-expanded", "false");

    const currentMaterial = row.sourceKey
      ? state.sourceMaterials.find((m) => m.key === row.sourceKey)
      : null;
    input.value = currentMaterial ? getSourceMaterialOptionLabel(currentMaterial) : "";

    const list = document.createElement("ul");
    list.className = "material-combobox-list";
    list.setAttribute("role", "listbox");
    list.hidden = true;

    let tableShellScrollEl = null;
    let outsidePointerActive = false;

    const catalogEmpty = state.sourceMaterials.length === 0;
    input.disabled = runtime.quoteBusy || catalogEmpty;
    if (catalogEmpty) {
      input.placeholder = "Load catalog first";
    }

    const isKeyTakenElsewhere = (key) =>
      selectedKeys.includes(key) && key !== row.sourceKey;

    const positionDropdown = () => {
      if (list.hidden) {
        return;
      }
      const rect = input.getBoundingClientRect();
      const margin = 6;
      const spaceBelow = window.innerHeight - rect.bottom - margin - 8;
      const maxH = Math.min(280, Math.max(120, spaceBelow));
      list.style.position = "fixed";
      list.style.left = `${rect.left}px`;
      list.style.top = `${rect.bottom + margin}px`;
      list.style.width = `${Math.max(rect.width, 200)}px`;
      list.style.maxHeight = `${maxH}px`;
      list.style.zIndex = "3000";
    };

    const syncInputLabelFromRow = () => {
      const m = row.sourceKey
        ? state.sourceMaterials.find((item) => item.key === row.sourceKey)
        : null;
      if (m) {
        input.value = getSourceMaterialOptionLabel(m);
      }
    };

    const isPointerInsideCombobox = (event) => {
      const x = event.clientX;
      const y = event.clientY;
      if (Number.isFinite(x) && Number.isFinite(y)) {
        const over = document.elementFromPoint(x, y);
        if (
          over &&
          (over === input ||
            over === list ||
            over === wrap ||
            wrap.contains(over))
        ) {
          return true;
        }
        // Overlay scrollbars: elementFromPoint often misses the <ul>; use geometry.
        const listRect = list.getBoundingClientRect();
        if (
          x >= listRect.left &&
          x <= listRect.right &&
          y >= listRect.top &&
          y <= listRect.bottom
        ) {
          return true;
        }
        const inputRect = input.getBoundingClientRect();
        if (
          x >= inputRect.left &&
          x <= inputRect.right &&
          y >= inputRect.top &&
          y <= inputRect.bottom
        ) {
          return true;
        }
      }
      if (event.target instanceof Node && wrap.contains(event.target)) {
        return true;
      }
      if (typeof event.composedPath === "function") {
        for (const node of event.composedPath()) {
          if (node === wrap || node === list || node === input) {
            return true;
          }
          if (node instanceof HTMLElement && wrap.contains(node)) {
            return true;
          }
        }
      }
      return false;
    };

    const onWindowScrollCapture = (event) => {
      if (list.hidden) {
        return;
      }
      const t = event.target;
      if (t === list) {
        return;
      }
      if (t instanceof Node && list.contains(t)) {
        return;
      }
      closeList();
    };

    const onOutsidePointerDown = (event) => {
      if (list.hidden) {
        return;
      }
      if (isPointerInsideCombobox(event)) {
        return;
      }
      syncInputLabelFromRow();
      closeList();
    };

    const registerOutsideCloser = () => {
      if (outsidePointerActive) {
        return;
      }
      document.addEventListener("pointerdown", onOutsidePointerDown, true);
      outsidePointerActive = true;
    };

    const unregisterOutsideCloser = () => {
      if (!outsidePointerActive) {
        return;
      }
      document.removeEventListener("pointerdown", onOutsidePointerDown, true);
      outsidePointerActive = false;
    };

    const onTableShellScroll = () => {
      if (!list.hidden) {
        // Reposition instead of closing: wheel/trackpad often scroll-chains from
        // the dropdown list into this ancestor; closing there felt like "scroll
        // closes the menu".
        positionDropdown();
      }
    };

    const closeList = () => {
      list.hidden = true;
      input.setAttribute("aria-expanded", "false");
      unregisterOutsideCloser();
      window.removeEventListener("scroll", onWindowScrollCapture, true);
      window.removeEventListener("resize", positionDropdown);
      tableShellScrollEl?.removeEventListener("scroll", onTableShellScroll);
      tableShellScrollEl = null;
    };

    const openList = () => {
      if (catalogEmpty || runtime.quoteBusy) {
        return;
      }
      list.hidden = false;
      input.setAttribute("aria-expanded", "true");
      renderMaterialListOptions();
      positionDropdown();
      registerOutsideCloser();
      window.addEventListener("scroll", onWindowScrollCapture, true);
      window.addEventListener("resize", positionDropdown);
      tableShellScrollEl = document.querySelector(
        "#material-setup-panel .table-shell",
      );
      tableShellScrollEl?.addEventListener("scroll", onTableShellScroll, {
        passive: true,
      });
    };

    function renderMaterialListOptions() {
      list.innerHTML = "";
      const filtered = state.sourceMaterials.filter((m) =>
        sourceMaterialMatchesSearch(m, input.value),
      );

      if (filtered.length === 0) {
        const empty = document.createElement("li");
        empty.className = "material-combobox-empty";
        empty.textContent = "No materials match your search.";
        list.append(empty);
        return;
      }

      filtered.forEach((material) => {
        const li = document.createElement("li");
        li.className = "material-combobox-option";
        li.setAttribute("role", "option");
        const taken = isKeyTakenElsewhere(material.key);
        if (taken) {
          li.classList.add("is-disabled");
        }

        const main = document.createElement("div");
        main.className = "material-combobox-option-main";
        main.textContent = material.category || "";

        const sub = document.createElement("div");
        sub.className = "material-combobox-option-sub";
        if (material.division) {
          sub.textContent = material.division;
        } else {
          sub.hidden = true;
        }

        li.append(main, sub);

        if (!taken) {
          li.addEventListener("mousedown", (event) => {
            event.preventDefault();
            row.sourceKey = material.key;
            row.category = material.category || "";
            row.division = material.division || "";
            row.retailPrice = material ? material.retailPrice : "";
            input.value = getSourceMaterialOptionLabel(material);
            closeList();
            sanitizeMeasurementMaterialSelections();
            persistDraftChange();
            render();
          });
        }

        list.append(li);
      });
    }

    input.addEventListener("focus", () => {
      if (catalogEmpty || runtime.quoteBusy) {
        return;
      }
      if (row.sourceKey) {
        input.select();
      }
      openList();
    });

    input.addEventListener("input", () => {
      if (catalogEmpty || runtime.quoteBusy) {
        return;
      }
      renderMaterialListOptions();
      if (list.hidden) {
        openList();
      } else {
        positionDropdown();
      }
    });

    input.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        syncInputLabelFromRow();
        closeList();
        input.blur();
      }
    });

    input.addEventListener("focusout", (event) => {
      if (list.hidden) {
        return;
      }
      const next = event.relatedTarget;
      if (next === null) {
        return;
      }
      if (wrap.contains(next)) {
        return;
      }
      syncInputLabelFromRow();
      closeList();
    });

    wrap.append(input, list);
    materialCell.append(wrap);

    const retailCell = document.createElement("td");
    retailCell.className = "money-cell";
    retailCell.textContent =
      row.retailPrice === "" ? "PHP 0.00" : formatCurrency(row.retailPrice);

    const askingCell = document.createElement("td");
    const askingInput = document.createElement("input");
    askingInput.type = "number";
    askingInput.min = "0";
    askingInput.step = "0.01";
    askingInput.placeholder = "0.00";
    askingInput.disabled = !row.category || runtime.quoteBusy;

    const pocketCell = document.createElement("td");
    pocketCell.className = "money-cell";
    pocketCell.textContent = formatCurrency(getPocketValue(row) ?? 0);

    askingInput.value = row.askingPrice;
    askingInput.addEventListener("input", (event) => {
      row.askingPrice = normalizeInputNumber(event.target.value);
      pocketCell.textContent = formatCurrency(getPocketValue(row) ?? 0);
      persistDraftChange();
      renderSummary();
    });
    askingInput.addEventListener("change", () => {
      renderMeasurements();
    });
    askingCell.append(askingInput);

    const actionCell = document.createElement("td");
    const removeButton = document.createElement("button");
    removeButton.type = "button";
    removeButton.className = "ghost-danger-button";
    removeButton.textContent = "Remove";
    removeButton.disabled = runtime.quoteBusy;
    removeButton.addEventListener("click", async () => {
      const isUsed = state.measurementRows.some(
        (measurement) => measurement.materialId === row.id,
      );

      if (
        isUsed &&
        !(await confirmInApp({
          title: "Remove material?",
          message:
            "This material is used in the measurement table. Remove it and clear those selections?",
          confirmLabel: "Remove",
          danger: true,
        }))
      ) {
        return;
      }

      state.selectedMaterials = state.selectedMaterials.filter(
        (material) => material.id !== row.id,
      );

      if (state.selectedMaterials.length === 0) {
        state.selectedMaterials.push(createMaterialSetupRow());
      }

      sanitizeMeasurementMaterialSelections();
      persistDraftChange();
      render();
    });
    actionCell.append(removeButton);

    tr.append(materialCell, retailCell, askingCell, pocketCell, actionCell);
    refs.materialBody.append(tr);
  });
}

/** Custom drag preview: card-shaped ghost (native DnD only snapshots setDragImage). */
function buildMeasurementDragPreviewCard(row) {
  const wrap = document.createElement("div");
  wrap.className = "measurement-drag-card measurement-drag-card--ghost";
  wrap.setAttribute("aria-hidden", "true");

  const title = document.createElement("div");
  title.className = "measurement-drag-card-title";
  const room = (row.room || "").trim() || "Room / section";
  const label = (row.label || "").trim() || "Label";
  title.textContent = `${room} · ${label}`;

  const meta = document.createElement("div");
  meta.className = "measurement-drag-card-meta";
  const type = (row.type || "").trim() || "—";
  const code = (row.materialCode || "").trim() || "—";
  meta.textContent = `${type} · ${code}`;

  const dims = document.createElement("div");
  dims.className = "measurement-drag-card-dims";
  if (isMotorizedMaterialRow(row)) {
    const q = parseMotorQuantity(row.unitQuantity);
    dims.textContent =
      q !== null ? `Motorized · qty ${q}` : "Motorized — quantity not set";
  } else {
    const w = (row.width || "").trim();
    const h = (row.height || "").trim();
    dims.textContent = w && h ? `${w} × ${h} mm` : "Width × height (mm)";
  }

  const costEl = document.createElement("div");
  costEl.className = "measurement-drag-card-cost";
  const cost = getMeasurementCost(row);
  if (cost === null) {
    costEl.textContent = "Cost —";
  } else {
    costEl.textContent = row.isFree
      ? `${formatCurrency(cost)} (FREE)`
      : formatCurrency(cost);
  }

  wrap.append(title, meta, dims, costEl);
  return wrap;
}

function updateMeasurementRowDropHighlight(clientX, clientY, draggedRowId) {
  const target = document.elementFromPoint(clientX, clientY);
  const tr = target?.closest?.("tr.measurement-row");
  refs.measurementBody.querySelectorAll(".measurement-row--drag-over").forEach((el) => {
    if (el !== tr) {
      el.classList.remove("measurement-row--drag-over");
    }
  });
  if (tr?.dataset.measurementRowId && tr.dataset.measurementRowId !== draggedRowId) {
    tr.classList.add("measurement-row--drag-over");
  }
}

function cleanupMeasurementPointerDragSession(session) {
  if (!session) {
    return;
  }
  if (session.ghostEl?.parentNode) {
    session.ghostEl.remove();
  }
  session.sourceTr?.classList.remove("measurement-row--dragging");
  refs.measurementBody?.querySelectorAll(".measurement-row--drag-over").forEach((el) => {
    el.classList.remove("measurement-row--drag-over");
  });
  if (measurementPointerDragSession === session) {
    measurementPointerDragSession = null;
  }
}

function applyMeasurementRowDropAtPoint(draggedRowId, clientX, clientY) {
  const target = document.elementFromPoint(clientX, clientY);
  const tr = target?.closest?.("tr.measurement-row");
  if (!tr?.dataset?.measurementRowId) {
    return false;
  }
  const targetId = tr.dataset.measurementRowId;
  if (targetId === draggedRowId) {
    return false;
  }
  const rect = tr.getBoundingClientRect();
  const insertAfter = clientY > rect.top + rect.height / 2;
  if (!reorderMeasurementRowsByIds(draggedRowId, targetId, insertAfter)) {
    return false;
  }
  persistDraftChange();
  renderMeasurements();
  renderSummary();
  return true;
}

/**
 * Pointer-based row drag (mouse, touch, pen). Native HTML5 DnD does not work on most tablets.
 */
function bindMeasurementRowDragControls(dragHandle, tr, row) {
  const onPointerDown = (event) => {
    if (runtime.quoteBusy || event.button !== 0) {
      return;
    }
    if (measurementPointerDragSession) {
      return;
    }
    measurementPointerDragSession = {
      rowId: row.id,
      row,
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      active: false,
      ghostEl: null,
      offsetX: 0,
      offsetY: 0,
      handle: dragHandle,
      sourceTr: tr,
    };
    try {
      dragHandle.setPointerCapture(event.pointerId);
    } catch (_) {
      /* ignore */
    }
    event.preventDefault();
  };

  const onPointerMove = (event) => {
    const session = measurementPointerDragSession;
    if (!session || event.pointerId !== session.pointerId) {
      return;
    }
    if (runtime.quoteBusy) {
      return;
    }
    const dx = event.clientX - session.startX;
    const dy = event.clientY - session.startY;
    if (!session.active) {
      if (Math.hypot(dx, dy) < MEASUREMENT_DRAG_ACTIVATE_PX) {
        return;
      }
      session.active = true;
      const ghost = buildMeasurementDragPreviewCard(session.row);
      ghost.style.cssText =
        "position:fixed;left:-9999px;top:0;pointer-events:none;z-index:2147483647;";
      document.body.append(ghost);
      const width = ghost.offsetWidth;
      const height = ghost.offsetHeight;
      session.offsetX = Math.min(72, Math.max(28, Math.floor(width * 0.14)));
      session.offsetY = Math.floor(height / 2);
      ghost.style.left = `${event.clientX - session.offsetX}px`;
      ghost.style.top = `${event.clientY - session.offsetY}px`;
      session.ghostEl = ghost;
      session.sourceTr.classList.add("measurement-row--dragging");
    } else {
      session.ghostEl.style.left = `${event.clientX - session.offsetX}px`;
      session.ghostEl.style.top = `${event.clientY - session.offsetY}px`;
      updateMeasurementRowDropHighlight(event.clientX, event.clientY, session.rowId);
    }
    if (session.active && event.pointerType === "touch") {
      event.preventDefault();
    }
  };

  const onPointerUpOrCancel = (event) => {
    const session = measurementPointerDragSession;
    if (!session || event.pointerId !== session.pointerId) {
      return;
    }
    try {
      dragHandle.releasePointerCapture(session.pointerId);
    } catch (_) {
      /* ignore */
    }
    if (session.active) {
      applyMeasurementRowDropAtPoint(session.rowId, event.clientX, event.clientY);
    }
    cleanupMeasurementPointerDragSession(session);
  };

  dragHandle.addEventListener("pointerdown", onPointerDown);
  dragHandle.addEventListener("pointermove", onPointerMove, { passive: false });
  dragHandle.addEventListener("pointerup", onPointerUpOrCancel);
  dragHandle.addEventListener("pointercancel", onPointerUpOrCancel);
}

/** Move a measurement row relative to another; persists sort order via save pipeline. */
function reorderMeasurementRowsByIds(dragId, targetId, insertAfter) {
  if (dragId === targetId) {
    return false;
  }
  const dragged = state.measurementRows.find((r) => r.id === dragId);
  if (!dragged) {
    return false;
  }
  const without = state.measurementRows.filter((r) => r.id !== dragId);
  const insertBeforeIndex = without.findIndex((r) => r.id === targetId);
  if (insertBeforeIndex === -1) {
    return false;
  }
  const insertIdx = insertAfter ? insertBeforeIndex + 1 : insertBeforeIndex;
  without.splice(insertIdx, 0, dragged);
  state.measurementRows = without;
  return true;
}

function buildMeasurementOptionCombobox({
  value,
  options,
  placeholder,
  emptyMessage,
  disabled = false,
  allowBlank = false,
  onSelect,
}) {
  const wrap = document.createElement("div");
  wrap.className = "material-combobox";

  const input = document.createElement("input");
  input.type = "text";
  input.className = "material-combobox-input measurement-fit-field";
  input.autocomplete = "off";
  input.spellcheck = false;
  input.placeholder = placeholder;
  input.setAttribute("role", "combobox");
  input.setAttribute("aria-autocomplete", "list");
  input.setAttribute("aria-expanded", "false");
  input.disabled = disabled;
  input.value = value || "";
  attachMeasurementFieldFit(input);

  const list = document.createElement("ul");
  list.className = "material-combobox-list";
  list.setAttribute("role", "listbox");
  list.hidden = true;

  let outsidePointerActive = false;
  let committedValue = value || "";
  let highlightedIndex = -1;

  const revertInput = () => {
    input.value = committedValue;
  };

  const getSelectableOptions = () =>
    Array.from(list.querySelectorAll(".material-combobox-option:not(.is-disabled)"));

  const clearHighlight = () => {
    highlightedIndex = -1;
    list.querySelectorAll(".material-combobox-option").forEach((el) => {
      el.classList.remove("is-highlighted");
      el.setAttribute("aria-selected", "false");
    });
  };

  const setHighlight = (index) => {
    const items = getSelectableOptions();
    if (items.length === 0) {
      clearHighlight();
      return;
    }
    const clamped = Math.max(0, Math.min(index, items.length - 1));
    highlightedIndex = clamped;
    items.forEach((el, i) => {
      const on = i === clamped;
      el.classList.toggle("is-highlighted", on);
      el.setAttribute("aria-selected", on ? "true" : "false");
    });
    const el = items[clamped];
    const listRect = list.getBoundingClientRect();
    const elRect = el.getBoundingClientRect();
    if (elRect.bottom > listRect.bottom) {
      list.scrollTop += elRect.bottom - listRect.bottom;
    } else if (elRect.top < listRect.top) {
      list.scrollTop -= listRect.top - elRect.top;
    }
  };

  const selectOption = (label) => {
    committedValue = label;
    input.value = label;
    closeList();
    onSelect(label);
  };

  const commitOnClose = () => {
    if (allowBlank && !input.value.trim()) {
      if (committedValue !== "") {
        committedValue = "";
        onSelect("");
      }
    } else {
      revertInput();
    }
  };

  const closeList = () => {
    clearHighlight();
    list.hidden = true;
    input.setAttribute("aria-expanded", "false");
    if (outsidePointerActive) {
      document.removeEventListener("pointerdown", onOutsidePointerDown, true);
      outsidePointerActive = false;
    }
    window.removeEventListener("scroll", onWindowScrollCapture, true);
    window.removeEventListener("resize", positionDropdown);
  };

  const positionDropdown = () => {
    if (list.hidden) {
      return;
    }
    const rect = input.getBoundingClientRect();
    const margin = 6;
    const spaceBelow = window.innerHeight - rect.bottom - margin - 8;
    const maxH = Math.min(280, Math.max(120, spaceBelow));
    list.style.position = "fixed";
    list.style.left = `${rect.left}px`;
    list.style.top = `${rect.bottom + margin}px`;
    list.style.width = `${Math.max(rect.width, 200)}px`;
    list.style.maxHeight = `${maxH}px`;
    list.style.zIndex = "3000";
  };

  const onWindowScrollCapture = (event) => {
    if (list.hidden) {
      return;
    }
    const t = event.target;
    if (t === list) {
      return;
    }
    if (t instanceof Node && list.contains(t)) {
      return;
    }
    closeList();
  };

  const onOutsidePointerDown = (event) => {
    if (list.hidden) {
      return;
    }
    if (event.target instanceof Node && wrap.contains(event.target)) {
      return;
    }
    commitOnClose();
    closeList();
  };

  function renderListOptions() {
    clearHighlight();
    list.innerHTML = "";
    const q = input.value.trim().toLowerCase();
    const filtered = options.filter((label) =>
      !q ? true : String(label).toLowerCase().includes(q),
    );

    if (filtered.length === 0) {
      const empty = document.createElement("li");
      empty.className = "material-combobox-empty";
      empty.textContent = emptyMessage;
      list.append(empty);
      return;
    }

    filtered.forEach((label) => {
      const li = document.createElement("li");
      li.className = "material-combobox-option";
      li.setAttribute("role", "option");
      const main = document.createElement("div");
      main.className = "material-combobox-option-main";
      main.textContent = label;
      const sub = document.createElement("div");
      sub.className = "material-combobox-option-sub";
      sub.hidden = true;
      li.append(main, sub);
      li.addEventListener("mousedown", (event) => {
        event.preventDefault();
        selectOption(label);
      });
      li.addEventListener("mouseenter", () => {
        const items = getSelectableOptions();
        const index = items.indexOf(li);
        if (index !== -1) {
          setHighlight(index);
        }
      });
      list.append(li);
    });
  }

  const openList = () => {
    if (disabled) {
      return;
    }
    list.hidden = false;
    input.setAttribute("aria-expanded", "true");
    renderListOptions();
    positionDropdown();
    window.addEventListener("scroll", onWindowScrollCapture, true);
    window.addEventListener("resize", positionDropdown);
    if (!outsidePointerActive) {
      document.addEventListener("pointerdown", onOutsidePointerDown, true);
      outsidePointerActive = true;
    }
  };

  input.addEventListener("focus", () => {
    if (disabled) {
      return;
    }
    if (value) {
      input.select();
    }
    openList();
  });
  input.addEventListener("input", () => {
    if (disabled) {
      return;
    }
    renderListOptions();
    if (list.hidden) {
      openList();
    } else {
      positionDropdown();
    }
  });
  input.addEventListener("keydown", (event) => {
    if (disabled) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      revertInput();
      closeList();
      input.blur();
      return;
    }
    if (event.key === "ArrowDown") {
      event.preventDefault();
      if (list.hidden) {
        openList();
        setHighlight(0);
      } else {
        const items = getSelectableOptions();
        if (items.length === 0) {
          return;
        }
        if (highlightedIndex === -1) {
          setHighlight(0);
        } else {
          setHighlight(Math.min(highlightedIndex + 1, items.length - 1));
        }
      }
      return;
    }
    if (event.key === "ArrowUp") {
      if (list.hidden) {
        return;
      }
      event.preventDefault();
      const items = getSelectableOptions();
      if (items.length === 0) {
        return;
      }
      if (highlightedIndex === -1) {
        setHighlight(items.length - 1);
      } else {
        setHighlight(Math.max(highlightedIndex - 1, 0));
      }
      return;
    }
    if (event.key === "Enter" || event.key === "NumpadEnter" || event.key === "Tab") {
      const items = getSelectableOptions();
      if (highlightedIndex >= 0 && highlightedIndex < items.length) {
        if (event.key !== "Tab") {
          event.preventDefault();
        }
        const main = items[highlightedIndex].querySelector(".material-combobox-option-main");
        if (main) {
          selectOption(main.textContent);
        }
      }
    }
  });
  input.addEventListener("blur", () => {
    window.setTimeout(() => {
      if (!list.hidden) {
        commitOnClose();
        closeList();
      }
    }, 0);
  });

  wrap.append(input, list);
  return wrap;
}

function buildMeasurementDragCell(row, tr, preferChevronReorder) {
  const dragCell = document.createElement("td");
  dragCell.className = "measurement-drag-cell";

  if (preferChevronReorder) {
    dragCell.classList.add("measurement-reorder-cell");
    const wrap = document.createElement("div");
    wrap.className = "measurement-reorder-controls";

    const buildChevronButton = (direction) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "measurement-reorder-button";
      btn.disabled = runtime.quoteBusy;
      btn.setAttribute(
        "aria-label",
        direction === "up" ? "Move row up" : "Move row down",
      );
      btn.innerHTML =
        direction === "up"
          ? '<svg viewBox="0 0 24 24" width="16" height="16" focusable="false" aria-hidden="true"><path fill="currentColor" d="M7.41 14.59 12 10l4.59 4.59L18 13.17 12 7.17l-6 6z"/></svg>'
          : '<svg viewBox="0 0 24 24" width="16" height="16" focusable="false" aria-hidden="true"><path fill="currentColor" d="m7.41 8.41 4.59 4.59 4.59-4.59L18 9.83l-6 6-6-6z"/></svg>';

      btn.addEventListener("click", () => {
        const idx = state.measurementRows.findIndex((r) => r.id === row.id);
        if (idx < 0) {
          return;
        }
        const nextIdx = direction === "up" ? idx - 1 : idx + 1;
        if (nextIdx < 0 || nextIdx >= state.measurementRows.length) {
          return;
        }
        const next = state.measurementRows.slice();
        const tmp = next[idx];
        next[idx] = next[nextIdx];
        next[nextIdx] = tmp;
        state.measurementRows = next;
        persistDraftChange();
        renderMeasurements();
        renderSummary();
      });

      return btn;
    };

    wrap.append(buildChevronButton("up"), buildChevronButton("down"));
    dragCell.append(wrap);
  } else {
    const dragHandle = document.createElement("div");
    dragHandle.className = "measurement-drag-handle";
    dragHandle.setAttribute("role", "button");
    dragHandle.tabIndex = runtime.quoteBusy ? -1 : 0;
    dragHandle.setAttribute("aria-label", "Drag to reorder row");
    dragHandle.setAttribute("data-measurement-drag-handle", "");
    if (runtime.quoteBusy) {
      dragHandle.setAttribute("aria-disabled", "true");
    }
    const dragGlyph = document.createElement("span");
    dragGlyph.className = "measurement-drag-glyph";
    dragGlyph.setAttribute("aria-hidden", "true");
    dragGlyph.textContent = "\u22EE\u22EE";
    dragHandle.append(dragGlyph);
    dragCell.append(dragHandle);
    bindMeasurementRowDragControls(dragHandle, tr, row);
  }

  return dragCell;
}

function buildMeasurementActionCell(row) {
  const actionCell = document.createElement("td");
  const actionStack = document.createElement("div");
  actionStack.className = "measurement-row-actions";

  const removeButton = document.createElement("button");
  removeButton.type = "button";
  removeButton.className = "ghost-danger-button measurement-remove-button";
  removeButton.setAttribute("aria-label", "Remove row");
  removeButton.innerHTML = [
    '<span class="measurement-remove-label">Remove</span>',
    '<span class="measurement-remove-icon" aria-hidden="true">',
    '<svg viewBox="0 0 24 24" width="18" height="18" focusable="false" aria-hidden="true">',
    '<path fill="currentColor" d="M9 3h6l1 2h4v2H4V5h4l1-2zm1 6h2v10h-2V9zm4 0h2v10h-2V9zM6 9h2v10H6V9zm2 12h8a2 2 0 0 0 2-2V9H4v10a2 2 0 0 0 2 2z"/>',
    "</svg>",
    "</span>",
  ].join("");
  removeButton.disabled = runtime.quoteBusy;
  removeButton.addEventListener("click", () => {
    removeMeasurementRow(row.id);
  });

  const addNoteButton = document.createElement("button");
  addNoteButton.type = "button";
  addNoteButton.className = "secondary-button measurement-add-note-button";
  addNoteButton.setAttribute("aria-label", "Add note below");
  addNoteButton.disabled = runtime.quoteBusy;
  addNoteButton.innerHTML = [
    '<span class="measurement-add-note-label">Add note</span>',
    '<span class="measurement-add-note-icon" aria-hidden="true">N</span>',
  ].join("");
  addNoteButton.addEventListener("click", () => {
    const rowIndex = state.measurementRows.findIndex((item) => item.id === row.id);
    if (rowIndex < 0) {
      return;
    }
    state.measurementRows.splice(rowIndex + 1, 0, createNoteRow());
    persistDraftChange();
    queueAutosave();
    renderMeasurements();
  });

  const addBelowButton = document.createElement("button");
  addBelowButton.type = "button";
  addBelowButton.className = "secondary-button measurement-add-below-button";
  addBelowButton.setAttribute("aria-label", "Add row below");
  addBelowButton.disabled = runtime.quoteBusy;
  addBelowButton.innerHTML = [
    '<span class="measurement-add-below-label">Add below</span>',
    '<span class="measurement-add-below-icon" aria-hidden="true">+</span>',
  ].join("");
  addBelowButton.addEventListener("click", () => {
    const rowIndex = state.measurementRows.findIndex((item) => item.id === row.id);
    if (rowIndex < 0) {
      return;
    }
    state.measurementRows.splice(rowIndex + 1, 0, createMeasurementRow());
    persistDraftChange();
    queueAutosave();
    renderMeasurements();
    renderSummary();
  });

  actionStack.append(removeButton, addNoteButton, addBelowButton);
  actionCell.append(actionStack);
  return actionCell;
}

function removeMeasurementRow(rowId) {
  state.measurementRows = state.measurementRows.filter(
    (measurement) => measurement.id !== rowId,
  );

  if (state.measurementRows.length === 0) {
    state.measurementRows.push(createMeasurementRow());
  }

  persistDraftChange();
  renderMeasurements();
  renderSummary();
}

// Mobile-only: a labeled Remove control at the bottom of the card, kept away
// from the Add note / Add below buttons at the top (hidden on desktop).
function buildMeasurementMobileRemoveCell(row) {
  const cell = document.createElement("td");
  cell.className = "measurement-mobile-remove-cell";
  const button = document.createElement("button");
  button.type = "button";
  button.className = "measurement-mobile-remove-button";
  button.disabled = runtime.quoteBusy;
  button.setAttribute("aria-label", row.isNote ? "Remove note" : "Remove this line");
  button.innerHTML = [
    '<svg viewBox="0 0 24 24" width="16" height="16" focusable="false" aria-hidden="true">',
    '<path fill="currentColor" d="M9 3h6l1 2h4v2H4V5h4l1-2zm1 6h2v10h-2V9zm4 0h2v10h-2V9zM6 9h2v10H6V9zm2 12h8a2 2 0 0 0 2-2V9H4v10a2 2 0 0 0 2 2z"/>',
    "</svg>",
    `<span>${row.isNote ? "Remove note" : "Remove line"}</span>`,
  ].join("");
  button.addEventListener("click", () => {
    removeMeasurementRow(row.id);
  });
  cell.append(button);
  return cell;
}

function renderMeasurements() {
  refs.measurementBody.innerHTML = "";

  if (state.measurementRows.length === 0) {
    refs.measurementBody.append(
      createEmptyStateRow(13, "Add a measurement row to begin."),
    );
    return;
  }

  const configuredMaterials = getConfiguredMaterials();
  refs.addMeasurementBtn.disabled =
    configuredMaterials.length === 0 || runtime.quoteBusy;

  const preferChevronReorder = Boolean(
    window.matchMedia?.("(pointer: coarse)")?.matches,
  );

  let measurementLineNumber = 0;

  state.measurementRows.forEach((row, rowIndex) => {
    const tr = document.createElement("tr");
    tr.classList.add("measurement-row");
    tr.dataset.measurementRowId = row.id;

    if (row.isNote) {
      tr.classList.add("measurement-note-row");
      const dragCell = buildMeasurementDragCell(row, tr, preferChevronReorder);
      const noteCell = document.createElement("td");
      noteCell.className = "measurement-note-cell";
      noteCell.colSpan = 11;
      const noteInput = document.createElement("input");
      noteInput.type = "text";
      noteInput.className = "measurement-fit-field measurement-note-input";
      noteInput.placeholder =
        "Note / custom labor line (e.g. Labor (Sewing) — DEN SHEER: W1 9P, W2 13P)";
      noteInput.value = row.note || "";
      noteInput.disabled = runtime.quoteBusy;
      noteInput.addEventListener("input", (event) => {
        row.note = event.target.value;
        persistDraftChange();
      });
      noteCell.append(noteInput);
      tr.append(
        dragCell,
        noteCell,
        buildMeasurementActionCell(row),
        buildMeasurementMobileRemoveCell(row),
      );
      refs.measurementBody.append(tr);
      return;
    }

    const motorized = isMotorizedMaterialRow(row);
    const curtainsMotorized = isCurtainsMotorizedCategory(
      getMeasurementMaterialForRow(row),
    );

    measurementLineNumber += 1;
    const rowNumber = measurementLineNumber;
    const dragCell = buildMeasurementDragCell(row, tr, preferChevronReorder);

    // Mobile-only collapsible header: "#n ROOM · LABEL / material · W × H / cost".
    const summaryCell = document.createElement("td");
    summaryCell.className = "measurement-summary-cell";
    const summaryButton = document.createElement("button");
    summaryButton.type = "button";
    summaryButton.className = "measurement-summary-button";
    const summaryNumber = document.createElement("span");
    summaryNumber.className = "measurement-summary-number";
    summaryNumber.textContent = `#${rowNumber}`;
    const summaryText = document.createElement("span");
    summaryText.className = "measurement-summary-text";
    const summaryTitle = document.createElement("span");
    summaryTitle.className = "measurement-summary-title";
    const summaryDetail = document.createElement("span");
    summaryDetail.className = "measurement-summary-detail";
    const summarySize = document.createElement("span");
    summarySize.className = "measurement-summary-size";
    summaryText.append(summaryTitle, summaryDetail, summarySize);
    const summaryCost = document.createElement("span");
    summaryCost.className = "measurement-summary-cost";
    const summaryChevron = document.createElement("span");
    summaryChevron.className = "measurement-summary-chevron";
    summaryChevron.setAttribute("aria-hidden", "true");
    summaryChevron.innerHTML =
      '<svg viewBox="0 0 24 24" width="18" height="18" focusable="false" aria-hidden="true"><path fill="currentColor" d="m7.41 8.41 4.59 4.59 4.59-4.59L18 9.83l-6 6-6-6z"/></svg>';
    summaryButton.append(summaryNumber, summaryText, summaryCost, summaryChevron);
    summaryButton.addEventListener("click", () => {
      toggleMeasurementRowExpanded(row.id);
    });
    summaryCell.append(summaryButton);

    const updateRowSummary = () => {
      const place = [row.room, row.label]
        .map((part) => String(part || "").trim())
        .filter(Boolean)
        .join(" ");
      summaryTitle.textContent = place || "New line";

      const material = getMeasurementMaterialForRow(row);
      summaryDetail.textContent = material?.category || "No material yet";

      let sizeText = "";
      if (isMotorizedMaterialRow(row)) {
        const qty = parseMotorQuantity(row.unitQuantity);
        sizeText = qty ? `${qty} qty` : "";
      } else if (row.width || row.height) {
        sizeText = `${row.width || "?"} × ${row.height || "?"}`;
      }
      summarySize.textContent = sizeText;
      summarySize.hidden = !sizeText;

      const cost = getMeasurementCost(row);
      summaryCost.textContent = row.isFree
        ? "FREE"
        : cost === null
          ? "—"
          : formatCurrency(cost);
      summaryCost.classList.toggle("is-free", Boolean(row.isFree));
      summaryButton.setAttribute(
        "aria-label",
        `Line ${rowNumber}: ${[summaryTitle.textContent, summaryDetail.textContent, sizeText, summaryCost.textContent].filter(Boolean).join(", ")}`,
      );
    };

    const roomCell = document.createElement("td");
    const roomInput = buildTextInput({
      value: row.room,
      placeholder: "",
      className: "measurement-fit-field",
      disabled: runtime.quoteBusy,
      onInput: (value) => {
        row.room = value;
        persistDraftChange();
        updateRowSummary();
      },
    });
    attachMeasurementFieldFit(roomInput);
    roomCell.append(roomInput);

    const typeCell = document.createElement("td");
    if (curtainsMotorized) {
      if (row.type !== MOTORIZED_TYPE_VALUE) {
        row.type = MOTORIZED_TYPE_VALUE;
        persistDraftChange();
      }
      const typeInput = buildTextInput({
        value: MOTORIZED_TYPE_VALUE,
        className: "measurement-fit-field",
        disabled: true,
      });
      attachMeasurementFieldFit(typeInput);
      typeCell.append(typeInput);
    } else if (motorized) {
      const typeInput = buildTextInput({
        value: row.type || "",
        placeholder: "Enter type",
        className: "measurement-fit-field",
        disabled: runtime.quoteBusy,
        onInput: (value) => {
          row.type = value;
          persistDraftChange();
        },
      });
      attachMeasurementFieldFit(typeInput);
      typeCell.append(typeInput);
    } else {
      typeCell.className = "material-combobox-cell measurement-type-cell";
      const typeStack = document.createElement("div");
      typeStack.className = "measurement-type-stack";

      const copyAboveButton = document.createElement("button");
      copyAboveButton.type = "button";
      copyAboveButton.className = "measurement-copy-above-button";
      copyAboveButton.textContent = "COPY ABOVE";
      copyAboveButton.setAttribute(
        "aria-label",
        "Copy width, height, and control from the row above",
      );
      copyAboveButton.addEventListener("click", () => {
        applyCopyAboveDimensions(row, rowIndex);
      });

      const syncCopyAboveButton = () => {
        syncMeasurementCopyAboveButton(copyAboveButton, row, rowIndex);
      };

      typeStack.append(
        buildMeasurementOptionCombobox({
          value: row.type || "",
          options: MEASUREMENT_TYPE_OPTIONS,
          placeholder: "Search type…",
          emptyMessage: "No types match your search.",
          disabled: runtime.quoteBusy,
          allowBlank: false,
          onSelect: (label) => {
            row.type = label;
            syncCopyAboveButton();
            persistDraftChange();
          },
        }),
        copyAboveButton,
      );
      syncCopyAboveButton();
      typeCell.append(typeStack);
    }

    const materialCodeCell = document.createElement("td");
    const materialCodeInput = buildTextInput({
      value: row.materialCode,
      placeholder: "Optional",
      className: "measurement-fit-field",
      disabled: runtime.quoteBusy,
      onInput: (value) => {
        row.materialCode = value;
        persistDraftChange();
      },
    });
    attachMeasurementFieldFit(materialCodeInput);
    materialCodeCell.append(materialCodeInput);

    const controlCell = document.createElement("td");
    controlCell.className = "measurement-control-cell";
    if (motorized) {
      if (row.control) {
        row.control = "";
        persistDraftChange();
      }
      const controlInput = buildTextInput({
        value: "",
        className: "measurement-fit-field",
        disabled: true,
      });
      attachMeasurementFieldFit(controlInput);
      controlCell.append(controlInput);
    } else {
      controlCell.classList.add("material-combobox-cell");
      controlCell.append(
        buildMeasurementOptionCombobox({
          value: normalizeMeasurementControl(row.control),
          options: MEASUREMENT_CONTROL_OPTIONS,
          placeholder: "Search control…",
          emptyMessage: "No controls match your search.",
          disabled: runtime.quoteBusy,
          allowBlank: true,
          onSelect: (nextValue) => {
            row.control = normalizeMeasurementControl(nextValue);
            persistDraftChange();
          },
        }),
      );
    }

    const labelCell = document.createElement("td");
    const labelInput = buildTextInput({
      value: row.label,
      placeholder: "W1",
      className: "measurement-fit-field",
      disabled: runtime.quoteBusy,
      onInput: (value) => {
        row.label = value;
        persistDraftChange();
        updateRowSummary();
      },
    });
    attachMeasurementFieldFit(labelInput);
    labelCell.append(labelInput);

    const widthCell = document.createElement("td");
    const widthInput = buildNumberInput({
      value: motorized ? "" : row.width,
      placeholder: "0",
      className: "measurement-fit-field",
      disabled: runtime.quoteBusy || motorized,
      onInput: (value) => {
        row.width = value;
        persistDraftChange();
        updateMeasurementOutputs();
        renderSummary();
      },
    });
    attachMeasurementFieldFit(widthInput);
    widthCell.append(widthInput);

    const heightCell = document.createElement("td");
    const heightInput = buildNumberInput({
      value: motorized ? "" : row.height,
      placeholder: "0",
      className: "measurement-fit-field",
      disabled: runtime.quoteBusy || motorized,
      onInput: (value) => {
        row.height = value;
        persistDraftChange();
        updateMeasurementOutputs();
        renderSummary();
      },
    });
    attachMeasurementFieldFit(heightInput);
    heightCell.append(heightInput);

    const materialCell = document.createElement("td");
    materialCell.className = "material-combobox-cell";

    const materialWrap = document.createElement("div");
    materialWrap.className = "material-combobox";

    const materialInput = document.createElement("input");
    materialInput.type = "text";
    materialInput.className = "material-combobox-input measurement-fit-field";
    materialInput.autocomplete = "off";
    materialInput.spellcheck = false;
    materialInput.placeholder = configuredMaterials.length === 0
      ? "Add configured material first"
      : "Search material…";
    materialInput.setAttribute("role", "combobox");
    materialInput.setAttribute("aria-autocomplete", "list");
    materialInput.setAttribute("aria-expanded", "false");
    materialInput.disabled = configuredMaterials.length === 0 || runtime.quoteBusy;
    attachMeasurementFieldFit(materialInput);

    const currentConfigured = configuredMaterials.find((m) => m.id === row.materialId);
    materialInput.value = currentConfigured
      ? `${currentConfigured.category} (${formatCurrency(currentConfigured.askingPrice)})`
      : "";

    const materialList = document.createElement("ul");
    materialList.className = "material-combobox-list";
    materialList.setAttribute("role", "listbox");
    materialList.hidden = true;

    let materialOutsidePointerActive = false;
    let prevMaterialId = row.materialId || "";

    const closeMaterialList = () => {
      materialList.hidden = true;
      materialInput.setAttribute("aria-expanded", "false");
      if (materialOutsidePointerActive) {
        document.removeEventListener("pointerdown", onOutsideMaterialPointerDown, true);
        materialOutsidePointerActive = false;
      }
      window.removeEventListener("scroll", onMaterialWindowScrollCapture, true);
      window.removeEventListener("resize", positionMaterialDropdown);
    };

    const positionMaterialDropdown = () => {
      if (materialList.hidden) {
        return;
      }
      const rect = materialInput.getBoundingClientRect();
      const margin = 6;
      const spaceBelow = window.innerHeight - rect.bottom - margin - 8;
      const maxH = Math.min(320, Math.max(140, spaceBelow));
      materialList.style.position = "fixed";
      materialList.style.left = `${rect.left}px`;
      materialList.style.top = `${rect.bottom + margin}px`;
      materialList.style.width = `${Math.max(rect.width, 220)}px`;
      materialList.style.maxHeight = `${maxH}px`;
      materialList.style.zIndex = "3000";
    };

    const syncMaterialInputLabelFromRow = () => {
      const selected = configuredMaterials.find((m) => m.id === row.materialId);
      materialInput.value = selected
        ? `${selected.category} (${formatCurrency(selected.askingPrice)})`
        : "";
    };

    const onMaterialWindowScrollCapture = (event) => {
      if (materialList.hidden) {
        return;
      }
      const t = event.target;
      if (t === materialList) {
        return;
      }
      if (t instanceof Node && materialList.contains(t)) {
        return;
      }
      closeMaterialList();
    };

    const onOutsideMaterialPointerDown = (event) => {
      if (materialList.hidden) {
        return;
      }
      if (event.target instanceof Node && materialWrap.contains(event.target)) {
        return;
      }
      syncMaterialInputLabelFromRow();
      closeMaterialList();
    };

    const buildMaterialOptionMain = (material) =>
      `${material.category} (${formatCurrency(material.askingPrice)})`;

    function renderMaterialListOptions() {
      materialList.innerHTML = "";
      const q = materialInput.value.trim().toLowerCase();
      const matches = (m) => buildMaterialOptionMain(m).toLowerCase().includes(q);

      const seen = new Set();
      const recentIds = runtime.recentMeasurementMaterialIds || [];
      const recent = !q
        ? recentIds
            .map((id) => configuredMaterials.find((m) => m.id === id))
            .filter(Boolean)
        : [];

      const addItem = (material, { subLabel } = {}) => {
        if (!material || seen.has(material.id)) {
          return;
        }
        seen.add(material.id);
        const li = document.createElement("li");
        li.className = "material-combobox-option";
        li.setAttribute("role", "option");

        const main = document.createElement("div");
        main.className = "material-combobox-option-main";
        main.textContent = buildMaterialOptionMain(material);

        const sub = document.createElement("div");
        sub.className = "material-combobox-option-sub";
        if (subLabel) {
          sub.textContent = subLabel;
        } else {
          sub.hidden = true;
        }

        li.append(main, sub);
        li.addEventListener("mousedown", (event) => {
          event.preventDefault();
          const picked = material;
          prevMaterialId = row.materialId || "";
          row.materialId = picked.id;
          syncMaterialInputLabelFromRow();
          closeMaterialList();

          if (picked && isMotorizedCategoryFromMaterial(picked)) {
            void openMotorQuantityDialog(row).then((result) => {
              if (!result.ok) {
                row.materialId = prevMaterialId;
                syncMaterialInputLabelFromRow();
              } else {
                row.unitQuantity = String(result.quantity);
                row.materialCode = buildMotorizedMaterialCode(result.quantity);
                if (isCurtainsMotorizedCategory(picked)) {
                  row.type = MOTORIZED_TYPE_VALUE;
                }
                row.width = "";
                row.height = "";
                row.control = "";
                pushRecentMeasurementMaterial(picked.id);
              }
              persistDraftChange();
              renderMeasurements();
              renderSummary();
            });
            return;
          }

          row.unitQuantity = "";
          pushRecentMeasurementMaterial(picked.id);
          persistDraftChange();
          renderMeasurements();
          renderSummary();
        });
        materialList.append(li);
      };

      if (recent.length > 0) {
        recent.forEach((m) => addItem(m, { subLabel: "Recent" }));
      }

      configuredMaterials
        .filter((m) => (q ? matches(m) : true))
        .forEach((m) => addItem(m));

      if (materialList.children.length === 0) {
        const empty = document.createElement("li");
        empty.className = "material-combobox-empty";
        empty.textContent = "No materials match your search.";
        materialList.append(empty);
      }
    }

    const openMaterialList = () => {
      if (configuredMaterials.length === 0 || runtime.quoteBusy) {
        return;
      }
      materialList.hidden = false;
      materialInput.setAttribute("aria-expanded", "true");
      renderMaterialListOptions();
      positionMaterialDropdown();
      window.addEventListener("scroll", onMaterialWindowScrollCapture, true);
      window.addEventListener("resize", positionMaterialDropdown);
      if (!materialOutsidePointerActive) {
        document.addEventListener("pointerdown", onOutsideMaterialPointerDown, true);
        materialOutsidePointerActive = true;
      }
    };

    materialInput.addEventListener("focus", () => {
      if (configuredMaterials.length === 0 || runtime.quoteBusy) {
        return;
      }
      prevMaterialId = row.materialId || "";
      if (row.materialId) {
        materialInput.select();
      }
      openMaterialList();
    });
    materialInput.addEventListener("input", () => {
      if (configuredMaterials.length === 0 || runtime.quoteBusy) {
        return;
      }
      renderMaterialListOptions();
      if (materialList.hidden) {
        openMaterialList();
      } else {
        positionMaterialDropdown();
      }
    });
    materialInput.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        event.preventDefault();
        syncMaterialInputLabelFromRow();
        closeMaterialList();
        materialInput.blur();
      }
    });
    materialInput.addEventListener("blur", () => {
      window.setTimeout(() => {
        if (!materialList.hidden) {
          syncMaterialInputLabelFromRow();
          closeMaterialList();
        }
      }, 0);
    });

    materialWrap.append(materialInput, materialList);
    materialCell.append(materialWrap);

    const costCell = document.createElement("td");
    costCell.className = "money-cell";
    const updateMeasurementOutputs = () => {
      updateRowSummary();
      const cost = getMeasurementCost(row);
      const squareFootage = getMeasurementSquareFootage(row);
      const motorizedRow = isMotorizedMaterialRow(row);
      const qty = parseMotorQuantity(row.unitQuantity);

      const baseCostText = cost === null ? "PHP 0.00" : formatCurrency(cost);
      costCell.textContent = row.isFree ? `${baseCostText} (FREE)` : baseCostText;

      if (motorizedRow) {
        const helper = document.createElement("span");
        helper.className = "muted-helper";
        helper.textContent = qty
          ? `${qty} quantity`
          : "Quantity required — pick this material again to enter";
        costCell.append(helper);
        return;
      }

      if (squareFootage !== null) {
        const helper = document.createElement("span");
        helper.className = squareFootage.minimumApplied
          ? "muted-helper sqft-warning"
          : "muted-helper";
        helper.textContent = squareFootage.minimumApplied
          ? `${squareFootage.rawRounded} sqft -> rounded to ${squareFootage.billed} sqft minimum`
          : `${squareFootage.billed} sqft rounded`;
        costCell.append(helper);
      }
    };
    updateMeasurementOutputs();

    const freeCell = document.createElement("td");
    freeCell.className = "measurement-free-cell";
    const freeInput = document.createElement("input");
    freeInput.type = "checkbox";
    freeInput.className = "measurement-free-checkbox";
    freeInput.checked = Boolean(row.isFree);
    freeInput.disabled = runtime.quoteBusy;
    freeInput.setAttribute("aria-label", "Complimentary line (reference cost only)");
    freeInput.addEventListener("change", (event) => {
      row.isFree = Boolean(event.target.checked);
      persistDraftChange();
      updateMeasurementOutputs();
      renderSummary();
    });
    freeCell.append(freeInput);

    const noDiscCell = document.createElement("td");
    noDiscCell.className = "measurement-no-disc-cell";
    const noDiscInput = document.createElement("input");
    noDiscInput.type = "checkbox";
    noDiscInput.className = "measurement-no-disc-checkbox";
    noDiscInput.checked = Boolean(row.excludeFromDiscount);
    noDiscInput.disabled = runtime.quoteBusy;
    noDiscInput.setAttribute("aria-label", "Exclude line from quote discount");
    noDiscInput.addEventListener("change", (event) => {
      row.excludeFromDiscount = Boolean(event.target.checked);
      persistDraftChange();
      renderSummary();
    });
    noDiscCell.append(noDiscInput);

    tr.append(
      dragCell,
      roomCell,
      labelCell,
      typeCell,
      materialCodeCell,
      controlCell,
      widthCell,
      heightCell,
      materialCell,
      freeCell,
      noDiscCell,
      costCell,
      buildMeasurementActionCell(row),
      summaryCell,
      buildMeasurementMobileRemoveCell(row),
    );
    tr.addEventListener("focusin", (event) => {
      if (event.target === summaryButton) {
        return;
      }
      runtime.expandedMeasurementRowId = row.id;
    });
    refs.measurementBody.append(tr);
  });

  syncMeasurementRowCollapse();
}

// Mobile: once a client name is filled in, the client fields fold into a one-line
// summary (name, contact, address) that opens on tap. Desktop CSS ignores this.
function syncClientDetailsFold() {
  const summary = refs.clientDetailsSummary;
  const panel = document.querySelector("#quote-workspace-panel");
  if (!summary || !panel) {
    return;
  }

  const quoteId = state.quoteMeta.id || null;
  if (quoteId !== runtime.clientDetailsQuoteId) {
    runtime.clientDetailsQuoteId = quoteId;
    runtime.clientDetailsExpanded = false;
  }

  const name = String(refs.quoteClientName?.value ?? state.quoteMeta.clientName ?? "").trim();
  const canFold = Boolean(name);
  const folded = canFold && !runtime.clientDetailsExpanded;

  summary.classList.toggle("hidden", !canFold);
  panel.classList.toggle("is-client-folded", folded);
  summary.setAttribute("aria-expanded", String(!folded));

  if (!canFold) {
    return;
  }

  refs.clientDetailsSummaryName.textContent = name;
  const detail = [refs.quoteContactNumber?.value, refs.quoteProjectName?.value]
    .map((part) => String(part || "").trim())
    .filter(Boolean)
    .join(" · ");
  refs.clientDetailsSummaryDetail.textContent = detail;
  refs.clientDetailsSummaryDetail.hidden = !detail;
  refs.clientDetailsSummaryAction.textContent = folded ? "Edit" : "Done";
}

// Admin Tools disclaimer: the checkbox shows the text box; both belong to the quote.
function syncDisclaimerControls() {
  const checkbox = refs.pdfDisclaimerCheckbox;
  const textBox = refs.pdfDisclaimerText;
  if (!checkbox || !textBox) {
    return;
  }
  const enabled = Boolean(state.quoteMeta.disclaimerEnabled);
  checkbox.checked = enabled;
  checkbox.disabled = runtime.quoteBusy;
  if (refs.pdfDisclaimerEditor) {
    refs.pdfDisclaimerEditor.hidden = !enabled;
  }
  textBox.disabled = runtime.quoteBusy;
  refs.pdfDisclaimerEditor
    ?.querySelectorAll("[data-format]")
    .forEach((button) => {
      button.disabled = runtime.quoteBusy;
    });
  if (document.activeElement !== textBox) {
    textBox.value = state.quoteMeta.disclaimerText || "";
  }
  renderDisclaimerPreview();
}

// ---- Disclaimer rich text: **bold**, *italic*, __underline__, "- " bullets ----

const DISCLAIMER_FORMAT_MARKERS = { bold: "**", italic: "*", underline: "__" };

// Wraps the selection in the format's markers (or removes them if already
// wrapped), or prefixes the selected lines with "- " for bullets.
function applyDisclaimerFormat(format) {
  const textBox = refs.pdfDisclaimerText;
  if (!textBox || textBox.disabled) {
    return;
  }
  const value = textBox.value;
  let start = textBox.selectionStart ?? value.length;
  let end = textBox.selectionEnd ?? value.length;
  let next = value;
  let selStart = start;
  let selEnd = end;

  if (format === "bullet") {
    const lineStart = value.lastIndexOf("\n", start - 1) + 1;
    const lineEndIndex = value.indexOf("\n", end);
    const lineEnd = lineEndIndex === -1 ? value.length : lineEndIndex;
    const block = value.slice(lineStart, lineEnd);
    const lines = block.split("\n");
    const allBulleted = lines.every((line) => /^\s*- /.test(line) || !line.trim());
    const updated = lines
      .map((line) => {
        if (!line.trim()) {
          return line;
        }
        return allBulleted ? line.replace(/^(\s*)- /, "$1") : `- ${line.replace(/^\s*/, "")}`;
      })
      .join("\n");
    next = value.slice(0, lineStart) + updated + value.slice(lineEnd);
    selStart = lineStart;
    selEnd = lineStart + updated.length;
  } else {
    const marker = DISCLAIMER_FORMAT_MARKERS[format];
    if (!marker) {
      return;
    }
    const before = value.slice(0, start);
    const selected = value.slice(start, end);
    const after = value.slice(end);
    const isWrapped =
      before.endsWith(marker) &&
      after.startsWith(marker) &&
      // "*" must not be half of a "**" bold marker.
      !(marker === "*" && (before.endsWith("**") || after.startsWith("**")));
    if (isWrapped) {
      next = before.slice(0, -marker.length) + selected + after.slice(marker.length);
      selStart = start - marker.length;
      selEnd = end - marker.length;
    } else {
      next = before + marker + selected + marker + after;
      selStart = start + marker.length;
      selEnd = end + marker.length;
    }
  }

  textBox.value = next;
  textBox.focus();
  textBox.setSelectionRange(selStart, selEnd);
  textBox.dispatchEvent(new Event("input", { bubbles: true }));
}

// Splits one line into styled runs. Markers toggle styles; an unmatched
// marker is kept as literal text.
function parseDisclaimerInline(line) {
  const tokens = [];
  const pattern = /(\*\*|__|\*)/g;
  let lastIndex = 0;
  let match;
  while ((match = pattern.exec(line))) {
    if (match.index > lastIndex) {
      tokens.push({ type: "text", value: line.slice(lastIndex, match.index) });
    }
    tokens.push({ type: "marker", value: match[0] });
    lastIndex = pattern.lastIndex;
  }
  if (lastIndex < line.length) {
    tokens.push({ type: "text", value: line.slice(lastIndex) });
  }

  // Markers without a partner later in the line are plain text.
  const counts = {};
  tokens.forEach((token) => {
    if (token.type === "marker") {
      counts[token.value] = (counts[token.value] || 0) + 1;
    }
  });
  const seen = {};
  tokens.forEach((token) => {
    if (token.type !== "marker") {
      return;
    }
    seen[token.value] = (seen[token.value] || 0) + 1;
    if (counts[token.value] % 2 === 1 && seen[token.value] === counts[token.value]) {
      token.type = "text";
    }
  });

  const runs = [];
  const style = { bold: false, italic: false, underline: false };
  const markerStyle = { "**": "bold", "*": "italic", __: "underline" };
  tokens.forEach((token) => {
    if (token.type === "marker") {
      const key = markerStyle[token.value];
      style[key] = !style[key];
      return;
    }
    if (!token.value) {
      return;
    }
    const lastRun = runs[runs.length - 1];
    if (
      lastRun &&
      lastRun.bold === style.bold &&
      lastRun.italic === style.italic &&
      lastRun.underline === style.underline
    ) {
      lastRun.text += token.value;
    } else {
      runs.push({ text: token.value, ...style });
    }
  });
  return runs;
}

// Groups lines into paragraphs and bullet lists.
function parseDisclaimerBlocks(text) {
  const blocks = [];
  String(text || "")
    .split(/\r?\n/)
    .forEach((rawLine) => {
      const bulletMatch = rawLine.match(/^\s*[-•]\s+(.*)$/);
      if (bulletMatch) {
        const runs = parseDisclaimerInline(bulletMatch[1].trim());
        if (!runs.length) {
          return;
        }
        const last = blocks[blocks.length - 1];
        if (last?.type === "list") {
          last.items.push(runs);
        } else {
          blocks.push({ type: "list", items: [runs] });
        }
        return;
      }
      const line = rawLine.trim();
      if (!line) {
        return;
      }
      blocks.push({ type: "paragraph", runs: parseDisclaimerInline(line) });
    });
  return blocks;
}

// pdfmake text runs. Tenor Sans has one weight, so bold/italic runs switch to
// Roboto, the same way the Terms show bold amounts.
function buildPdfDisclaimerRuns(runs) {
  return runs.map((run) => ({
    text: run.text,
    ...(run.bold || run.italic ? { font: "Roboto" } : {}),
    ...(run.bold ? { bold: true } : {}),
    ...(run.italic ? { italics: true } : {}),
    ...(run.underline ? { decoration: "underline" } : {}),
  }));
}

function renderDisclaimerRunsHtml(runs) {
  return runs
    .map((run) => {
      let html = escapeHtml(run.text);
      if (run.underline) {
        html = `<u>${html}</u>`;
      }
      if (run.italic) {
        html = `<em>${html}</em>`;
      }
      if (run.bold) {
        html = `<strong>${html}</strong>`;
      }
      return html;
    })
    .join("");
}

function renderDisclaimerPreview() {
  const preview = refs.pdfDisclaimerPreview;
  if (!preview) {
    return;
  }
  const blocks = parseDisclaimerBlocks(state.quoteMeta.disclaimerText);
  preview.closest(".admin-disclaimer-preview-wrap")?.toggleAttribute("hidden", !blocks.length);
  preview.innerHTML = blocks
    .map((block) =>
      block.type === "list"
        ? `<ul>${block.items.map((runs) => `<li>${renderDisclaimerRunsHtml(runs)}</li>`).join("")}</ul>`
        : `<p>${renderDisclaimerRunsHtml(block.runs)}</p>`,
    )
    .join("");
}

function isMeasurementRowComplete(row) {
  return !row.isNote && getMeasurementCost(row) !== null;
}

// Mobile: finished rows fold to a one-line header; one row is open at a time.
// Incomplete rows always stay open so nothing half-filled gets hidden.
function syncMeasurementRowCollapse() {
  if (!refs.measurementBody) {
    return;
  }
  state.measurementRows.forEach((row) => {
    if (row.isNote) {
      return;
    }
    const tr = refs.measurementBody.querySelector(
      `tr.measurement-row[data-measurement-row-id="${CSS.escape(String(row.id))}"]`,
    );
    if (!tr) {
      return;
    }
    const collapsed =
      row.id !== runtime.expandedMeasurementRowId && isMeasurementRowComplete(row);
    tr.classList.toggle("is-collapsed", collapsed);
    tr.classList.toggle("is-incomplete", !isMeasurementRowComplete(row));
    const button = tr.querySelector(".measurement-summary-button");
    button?.setAttribute("aria-expanded", String(!collapsed));
  });
}

function toggleMeasurementRowExpanded(rowId) {
  const row = state.measurementRows.find((item) => item.id === rowId);
  if (!row || !isMeasurementRowComplete(row)) {
    return;
  }
  runtime.expandedMeasurementRowId =
    runtime.expandedMeasurementRowId === rowId ? null : rowId;
  syncMeasurementRowCollapse();

  const tr = refs.measurementBody?.querySelector(
    `tr.measurement-row[data-measurement-row-id="${CSS.escape(String(rowId))}"]`,
  );
  if (tr && MOBILE_LAYOUT_QUERY.matches) {
    const stickyOffset = 150;
    const top = tr.getBoundingClientRect().top + window.scrollY - stickyOffset;
    if (tr.getBoundingClientRect().top < stickyOffset) {
      window.scrollTo({ top, behavior: "auto" });
    }
  }
}

function renderSummary() {
  refs.discountType.value = state.discountType;
  // Leave the box alone while it is being typed in, so the caret and the
  // live comma formatting are not overwritten on every keystroke.
  if (document.activeElement !== refs.discountValue) {
    const rawDiscount = getDiscountInputDisplayValue(state.discountValue);
    refs.discountValue.value =
      state.discountType === "amount" ? formatThousandsInputValue(rawDiscount) : rawDiscount;
  }
  refs.discountType.disabled = runtime.quoteBusy;
  refs.discountValue.disabled = runtime.quoteBusy;
  refs.discountValue.placeholder =
    state.discountType === "percent" ? "Enter percent" : "Enter amount";


  const { subtotal, discountAmount, finalTotal, downPayment, remaining, downPaymentPercent } =
    getSummaryTotals();

  document.querySelector("#subtotal-value").textContent = formatCurrency(subtotal);
  document.querySelector("#applied-discount-value").textContent =
    formatCurrency(discountAmount);
  document.querySelector("#final-total-value").textContent =
    formatCurrency(finalTotal);
  document.querySelector("#downpayment-value").textContent = formatCurrency(downPayment);
  document.querySelector("#remaining-value").textContent = formatCurrency(remaining);
  if (refs.downpaymentLabel) {
    refs.downpaymentLabel.textContent = `${downPaymentPercent}% Downpayment`;
  }
  if (refs.remainingLabel) {
    refs.remainingLabel.textContent = `${100 - downPaymentPercent}% Remaining Balance`;
  }
  renderSummaryMaterialBreakdown();
  renderActiveQuoteBar();
  renderMaterialSqftFooter();
}

function buildMaterialRollupLines() {
  const lines = [];

  for (const materialRow of getConfiguredMaterials()) {
    const label = getMaterialSetupDisplayLabel(materialRow);
    if (!label) {
      continue;
    }

    const isMotor = isMotorizedCategoryFromMaterial(materialRow);
    let billedSqft = 0;
    let billedUnits = 0;
    let retailCost = 0;
    let askingRevenue = 0;

    for (const mRow of state.measurementRows) {
      if (mRow.materialId !== materialRow.id) {
        continue;
      }

      if (isMotorizedMaterialRow(mRow)) {
        const quantity = parseMotorQuantity(mRow.unitQuantity);
        if (quantity !== null) {
          billedUnits += quantity;
        }
      } else {
        const squareFootage = getMeasurementSquareFootage(mRow);
        if (squareFootage !== null) {
          billedSqft += squareFootage.billed;
        }
      }

      if (!mRow.isFree) {
        const retail = getMeasurementRetailCost(mRow);
        const asking = getMeasurementCost(mRow);
        if (retail !== null) {
          retailCost += retail;
        }
        if (asking !== null) {
          askingRevenue += asking;
        }
      }
    }

    lines.push({
      label,
      isMotor,
      billedSqft,
      billedUnits,
      retailCost,
      askingRevenue,
      pocket: askingRevenue - retailCost,
    });
  }

  return lines;
}

function renderSummaryMaterialBreakdown() {
  if (
    !refs.summaryMaterialSection ||
    !refs.summaryMaterialBody ||
    !refs.summaryMaterialRetailTotal ||
    !refs.summaryMaterialAskingTotal ||
    !refs.summaryMaterialPocketTotal
  ) {
    return;
  }

  const lines = isQuoteWorkspaceActive() ? buildMaterialRollupLines() : [];
  refs.summaryMaterialSection.classList.toggle("hidden", lines.length === 0);
  refs.summaryMaterialBody.replaceChildren();

  const qtyFmt = new Intl.NumberFormat("en-PH", { maximumFractionDigits: 0 });
  let retailTotal = 0;
  let askingTotal = 0;

  for (const line of lines) {
    const tr = document.createElement("tr");

    const materialCell = document.createElement("td");
    materialCell.textContent = line.label;

    const qtyCell = document.createElement("td");
    qtyCell.textContent = line.isMotor
      ? `${qtyFmt.format(line.billedUnits)} units`
      : `${qtyFmt.format(line.billedSqft)} sqft`;

    const retailCell = document.createElement("td");
    retailCell.className = "money-cell";
    retailCell.textContent = formatCurrency(line.retailCost);

    const askingCell = document.createElement("td");
    askingCell.className = "money-cell";
    askingCell.textContent = formatCurrency(line.askingRevenue);

    const pocketCell = document.createElement("td");
    pocketCell.className = "money-cell";
    pocketCell.textContent = formatCurrency(line.pocket);

    tr.append(materialCell, qtyCell, retailCell, askingCell, pocketCell);
    refs.summaryMaterialBody.append(tr);

    retailTotal += line.retailCost;
    askingTotal += line.askingRevenue;
  }

  refs.summaryMaterialRetailTotal.textContent = formatCurrency(retailTotal);
  refs.summaryMaterialAskingTotal.textContent = formatCurrency(askingTotal);
  refs.summaryMaterialPocketTotal.textContent = formatCurrency(askingTotal - retailTotal);
}

function buildMaterialSqftFooterLines() {
  return buildMaterialRollupLines().map((line) => ({
    label: line.label,
    isMotor: line.isMotor,
    totalSqft: line.billedSqft,
    totalUnits: line.billedUnits,
    totalCost: line.askingRevenue,
  }));
}

function syncMaterialTotalsDockShellPadding() {
  const shell = refs.appShell;
  const dock = refs.materialSqftFooter;
  if (!shell || !dock || dock.classList.contains("hidden")) {
    shell?.style.removeProperty("padding-bottom");
    return;
  }
  const h = dock.getBoundingClientRect().height;
  shell.style.paddingBottom = `${Math.ceil(h + 16)}px`;
}

function teardownMaterialTotalsDockObserver() {
  if (materialTotalsDockResizeObserver) {
    materialTotalsDockResizeObserver.disconnect();
    materialTotalsDockResizeObserver = null;
  }
  refs.appShell?.style.removeProperty("padding-bottom");
}

function ensureMaterialTotalsDockObserver() {
  const dock = refs.materialSqftFooter;
  if (!dock || typeof ResizeObserver === "undefined") {
    return;
  }
  if (materialTotalsDockResizeObserver) {
    materialTotalsDockResizeObserver.disconnect();
  }
  materialTotalsDockResizeObserver = new ResizeObserver(() => {
    syncMaterialTotalsDockShellPadding();
  });
  materialTotalsDockResizeObserver.observe(dock);
}

function renderMaterialSqftFooter() {
  const footer = refs.materialSqftFooter;
  const list = refs.materialSqftFooterList;
  if (!footer || !list) {
    return;
  }

  const lines = isQuoteWorkspaceActive() ? buildMaterialSqftFooterLines() : [];

  const hasLoadedQuote = Boolean(state.quoteMeta.id);
  const show = hasLoadedQuote &&
    window.scrollY > ACTIVE_QUOTE_BAR_REVEAL_SCROLL_Y &&
    lines.length > 0;
  footer.classList.toggle("hidden", !show);

  list.replaceChildren();
  const qtyFmt = new Intl.NumberFormat("en-PH", { maximumFractionDigits: 0 });
  for (const item of lines) {
    const cell = document.createElement("div");
    cell.className = "material-totals-cell";
    cell.setAttribute("role", "listitem");

    const main = document.createElement("div");
    main.className = "material-totals-cell-main";
    main.textContent = item.label;

    const meta = document.createElement("div");
    meta.className = "material-totals-cell-meta";

    const qty = document.createElement("span");
    qty.className = "material-totals-cell-qty";
    qty.textContent = item.isMotor
      ? `${qtyFmt.format(item.totalUnits)} units`
      : `${qtyFmt.format(item.totalSqft)} sqft`;

    const cost = document.createElement("span");
    cost.className = "material-totals-cell-cost";
    cost.textContent = formatCurrency(item.totalCost);

    meta.append(qty, cost);
    cell.append(main, meta);
    list.append(cell);
  }

  if (!show) {
    teardownMaterialTotalsDockObserver();
    return;
  }

  requestAnimationFrame(() => {
    ensureMaterialTotalsDockObserver();
    syncMaterialTotalsDockShellPadding();
  });
}

function getConfiguredMaterials() {
  return state.selectedMaterials.filter((row) => {
    const askingPrice = parseCurrencyLikeNumber(row.askingPrice);
    return Boolean(row.category) && askingPrice !== null;
  });
}

function getMeasurementMaterialForRow(row) {
  return state.selectedMaterials.find((material) => material.id === row.materialId);
}

function isMotorizedCategoryFromMaterial(material) {
  const category = material?.category?.trim();
  if (!category) {
    return false;
  }
  const normalized = category.toLowerCase();
  return MOTORIZED_QUANTITY_CATEGORIES.some(
    (entry) => entry.toLowerCase() === normalized,
  );
}

function isCurtainsMotorizedCategory(material) {
  const category = material?.category?.trim();
  if (!category) {
    return false;
  }
  return category.toLowerCase() === MOTORIZED_MATERIAL_CATEGORY.toLowerCase();
}

function isMotorizedMaterialRow(row) {
  return isMotorizedCategoryFromMaterial(getMeasurementMaterialForRow(row));
}

function parseMotorQuantity(value) {
  const parsed = Number.parseInt(String(value ?? "").trim(), 10);
  if (!Number.isFinite(parsed) || parsed < 1) {
    return null;
  }
  return parsed;
}

function buildMotorizedMaterialCode(quantity) {
  return `X${quantity} MOTORIZED`;
}

function openMotorQuantityDialog(row) {
  const dialog = refs.motorQuantityDialog;
  const title = refs.motorQuantityTitle;
  const input = refs.motorQuantityInput;
  const form = refs.motorQuantityForm;
  const cancelBtn = refs.motorQuantityCancel;

  return new Promise((resolve) => {
    if (!dialog || !input || !form) {
      resolve({ ok: false });
      return;
    }

    const material = getMeasurementMaterialForRow(row);
    const category = material?.category?.trim();
    if (title) {
      title.textContent = category || "Motorized";
    }

    input.value = row.unitQuantity ? String(row.unitQuantity) : "";

    let settled = false;

    const cleanup = () => {
      form.removeEventListener("submit", onSubmit);
      cancelBtn?.removeEventListener("click", onCancel);
      dialog.removeEventListener("cancel", onDismiss);
    };

    const finish = (result) => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup();
      resolve(result);
    };

    const onSubmit = (event) => {
      event.preventDefault();
      const qty = parseMotorQuantity(input.value);
      if (qty === null) {
        input.focus();
        return;
      }
      dialog.close();
      finish({ ok: true, quantity: qty });
    };

    const onCancel = () => {
      dialog.close();
      finish({ ok: false });
    };

    const onDismiss = () => {
      finish({ ok: false });
    };

    form.addEventListener("submit", onSubmit);
    cancelBtn?.addEventListener("click", onCancel);
    dialog.addEventListener("cancel", onDismiss);
    dialog.showModal();
    window.requestAnimationFrame(() => input.focus());
  });
}

function getPocketValue(materialRow) {
  const askingPrice = parseCurrencyLikeNumber(materialRow.askingPrice);
  const retailPrice = parseCurrencyLikeNumber(materialRow.retailPrice);

  if (askingPrice === null || retailPrice === null) {
    return null;
  }

  return askingPrice - retailPrice;
}

function getMeasurementSquareFootage(row) {
  if (row.isNote || isMotorizedMaterialRow(row)) {
    return null;
  }

  const width = parseCurrencyLikeNumber(row.width);
  const height = parseCurrencyLikeNumber(row.height);

  if (width === null || height === null) {
    return null;
  }

  if (width <= 0 || height <= 0) {
    return null;
  }

  const rawRounded = Math.round(((width / 1000) * (height / 1000)) * 10.76);

  return {
    rawRounded,
    billed: Math.max(rawRounded, MINIMUM_SQUARE_FEET),
    minimumApplied: rawRounded < MINIMUM_SQUARE_FEET,
  };
}

function getMeasurementCost(row) {
  if (row.isNote) {
    return null;
  }

  const material = getMeasurementMaterialForRow(row);
  const askingPrice = parseCurrencyLikeNumber(material?.askingPrice);

  if (askingPrice === null) {
    return null;
  }

  if (isMotorizedMaterialRow(row)) {
    const qty = parseMotorQuantity(row.unitQuantity);
    if (qty === null) {
      return null;
    }
    return qty * askingPrice;
  }

  const squareFootage = getMeasurementSquareFootage(row);
  if (squareFootage === null) {
    return null;
  }

  return squareFootage.billed * askingPrice;
}

function getMeasurementRetailCost(row) {
  if (row.isNote) {
    return null;
  }

  if (row.isFree) {
    return 0;
  }

  const material = getMeasurementMaterialForRow(row);
  const retailPrice = parseCurrencyLikeNumber(material?.retailPrice);

  if (retailPrice === null) {
    return null;
  }

  if (isMotorizedMaterialRow(row)) {
    const qty = parseMotorQuantity(row.unitQuantity);
    if (qty === null) {
      return null;
    }
    return qty * retailPrice;
  }

  const squareFootage = getMeasurementSquareFootage(row);
  if (squareFootage === null) {
    return null;
  }

  return squareFootage.billed * retailPrice;
}

function getDiscountableSubtotal() {
  const delivery = state.quoteMeta.deliveryIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.deliveryAmount) || 0;
  const installation = state.quoteMeta.installationIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.installationAmount) || 0;
  const steam = state.quoteMeta.steamIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.steamAmount) || 0;

  return state.measurementRows.reduce((total, row) => {
    if (row.isFree || row.excludeFromDiscount) {
      return total;
    }
    const cost = getMeasurementCost(row);
    return total + (cost ?? 0);
  }, 0) + delivery + installation + steam;
}

function getSubtotal() {
  const delivery = state.quoteMeta.deliveryIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.deliveryAmount) || 0;
  const installation = state.quoteMeta.installationIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.installationAmount) || 0;
  const steam = state.quoteMeta.steamIsFree
    ? 0
    : parseCurrencyLikeNumber(state.quoteMeta.steamAmount) || 0;

  return state.measurementRows.reduce((total, row) => {
    if (row.isFree) {
      return total;
    }
    const cost = getMeasurementCost(row);
    return total + (cost ?? 0);
  }, 0) + delivery + installation + steam;
}

function getSummaryTotals() {
  const subtotal = getSubtotal();
  const discountAmount = getAppliedDiscountAmount();
  const finalTotal = Math.max(0, subtotal - discountAmount);
  const downPaymentPercent = getDownPaymentPercent();
  // Rounded to the centavo so the down payment and balance always add up to the total.
  const downPayment = Math.round(finalTotal * downPaymentPercent) / 100;
  const remaining = finalTotal - downPayment;

  return {
    subtotal,
    discountAmount,
    finalTotal,
    downPayment,
    remaining,
    downPaymentPercent,
  };
}

function normalizeDownPaymentPercent(value) {
  const percent = Number(value);
  return DOWN_PAYMENT_PERCENT_OPTIONS.includes(percent) ? percent : 50;
}

function getDownPaymentPercent() {
  return normalizeDownPaymentPercent(state.quoteMeta.downPaymentPercent);
}

function mapQuoteDownPaymentFromRow(row) {
  return { downPaymentPercent: normalizeDownPaymentPercent(row?.[DOWN_PAYMENT_COLUMN]) };
}

// Whole years from 1 to 10; anything else (blank, 0, decimals, text) falls back.
function normalizeWarrantyYears(value, fallback) {
  const text = String(value ?? "").trim();
  if (!/^\d+$/.test(text)) {
    return fallback;
  }
  const years = Number(text);
  return years >= WARRANTY_MIN_YEARS && years <= WARRANTY_MAX_YEARS ? years : fallback;
}

// "3", "3-5", "3–5" or "3 to 5" -> { from, to } (to is null for a single number).
// Returns null when either number is outside 1-10 or the range runs backwards.
function parseWarrantyYearRange(value) {
  const match = String(value ?? "")
    .trim()
    .match(/^(\d+)(?:\s*(?:-|–|—|to)\s*(\d+))?$/i);
  if (!match) {
    return null;
  }
  const from = normalizeWarrantyYears(match[1], null);
  const to = match[2] === undefined ? from : normalizeWarrantyYears(match[2], null);
  if (from === null || to === null || to < from) {
    return null;
  }
  return { from, to: to > from ? to : null };
}

// Upper end of the motor range, kept only when it is above the low end.
function normalizeWarrantyYearsTo(value, from) {
  const to = normalizeWarrantyYears(value, null);
  return to !== null && to > from ? to : null;
}

function getQuoteWarranty() {
  const motorYears = normalizeWarrantyYears(
    state.quoteMeta.warrantyMotorYears,
    WARRANTY_DEFAULTS.motorYears,
  );
  return {
    motorYears,
    motorYearsTo: normalizeWarrantyYearsTo(state.quoteMeta.warrantyMotorYearsTo, motorYears),
    mechanismYears: normalizeWarrantyYears(
      state.quoteMeta.warrantyMechanismYears,
      WARRANTY_DEFAULTS.mechanismYears,
    ),
    mechanismLifetime:
      typeof state.quoteMeta.warrantyMechanismLifetime === "boolean"
        ? state.quoteMeta.warrantyMechanismLifetime
        : WARRANTY_DEFAULTS.mechanismLifetime,
  };
}

// Quote row columns for the current warranty (also the fallback shape when the
// database has no warranty columns yet).
function buildQuoteWarrantyPayload() {
  const warranty = getQuoteWarranty();
  return {
    warranty_motor_years: warranty.motorYears,
    warranty_motor_years_to: warranty.motorYearsTo,
    warranty_mechanism_years: warranty.mechanismYears,
    warranty_mechanism_lifetime: warranty.mechanismLifetime,
  };
}

function mapQuoteWarrantyFromRow(row) {
  const motorYears = normalizeWarrantyYears(
    row?.warranty_motor_years,
    WARRANTY_DEFAULTS.motorYears,
  );
  return {
    warrantyMotorYears: motorYears,
    warrantyMotorYearsTo: normalizeWarrantyYearsTo(row?.warranty_motor_years_to, motorYears),
    warrantyMechanismYears: normalizeWarrantyYears(
      row?.warranty_mechanism_years,
      WARRANTY_DEFAULTS.mechanismYears,
    ),
    warrantyMechanismLifetime:
      typeof row?.warranty_mechanism_lifetime === "boolean"
        ? row.warranty_mechanism_lifetime
        : WARRANTY_DEFAULTS.mechanismLifetime,
  };
}

// Admin Tools dropdown. The hint warns when the database cannot store the policy yet.
function syncDownPaymentControls() {
  const select = refs.downPaymentPolicySelect;
  if (!select) {
    return;
  }
  select.value = String(getDownPaymentPercent());
  select.disabled = runtime.quoteBusy;
  if (refs.downPaymentPolicyHint) {
    const notStorable = Boolean(runtime.session) && quoteSchemaSupportChecked && !supportsDownPaymentColumn;
    refs.downPaymentPolicyHint.textContent = notStorable
      ? "Not saved with quotes yet: run the down payment SQL migration in Supabase. Until then this resets to 50% when a quote is reopened."
      : "Down payment required for this quote. The balance is the remainder. Used in the summary, the quote bar, the contract PDF and the acknowledgement receipt. Saved with this quote.";
  }
}

// Whole working days from 1 to 180; anything else falls back.
function normalizeScheduleDays(value, fallback) {
  const text = String(value ?? "").trim();
  if (!/^\d+$/.test(text)) {
    return fallback;
  }
  const days = Number(text);
  return days >= SCHEDULE_MIN_DAYS && days <= SCHEDULE_MAX_DAYS ? days : fallback;
}

// "20", "12-15", "12–15" or "12 to 15" -> { from, to } (to is null for a single number).
// Returns null when either number is outside 1-180 or the range runs backwards.
function parseScheduleDayRange(value) {
  const match = String(value ?? "")
    .trim()
    .match(/^(\d+)(?:\s*(?:-|–|—|to)\s*(\d+))?$/i);
  if (!match) {
    return null;
  }
  const from = normalizeScheduleDays(match[1], null);
  const to = match[2] === undefined ? from : normalizeScheduleDays(match[2], null);
  if (from === null || to === null || to < from) {
    return null;
  }
  return { from, to: to > from ? to : null };
}

// One range from stored values. An absent upper end (undefined: older drafts, or rows
// from before the migration) means the default range; null means a single number.
function resolveScheduleRange(from, to, defaultFrom, defaultTo) {
  if (from === undefined || from === null) {
    return { from: defaultFrom, to: defaultTo };
  }
  const low = normalizeScheduleDays(from, null);
  if (low === null) {
    return { from: defaultFrom, to: defaultTo };
  }
  const high = to === undefined ? null : normalizeScheduleDays(to, null);
  return { from: low, to: high !== null && high > low ? high : null };
}

function getQuoteSchedule() {
  return {
    leadTime: resolveScheduleRange(
      state.quoteMeta.leadTimeDays,
      state.quoteMeta.leadTimeDaysTo,
      SCHEDULE_DEFAULTS.leadTimeDays,
      SCHEDULE_DEFAULTS.leadTimeDaysTo,
    ),
    onSite: resolveScheduleRange(
      state.quoteMeta.onSiteDays,
      state.quoteMeta.onSiteDaysTo,
      SCHEDULE_DEFAULTS.onSiteDays,
      SCHEDULE_DEFAULTS.onSiteDaysTo,
    ),
  };
}

// Quote row columns for the current schedule (also the fallback shape when the
// database has no schedule columns yet).
function buildQuoteSchedulePayload() {
  const { leadTime, onSite } = getQuoteSchedule();
  return {
    lead_time_days: leadTime.from,
    lead_time_days_to: leadTime.to,
    onsite_days: onSite.from,
    onsite_days_to: onSite.to,
  };
}

function mapQuoteScheduleFromRow(row) {
  const leadTime = resolveScheduleRange(
    row?.lead_time_days,
    row?.lead_time_days_to,
    SCHEDULE_DEFAULTS.leadTimeDays,
    SCHEDULE_DEFAULTS.leadTimeDaysTo,
  );
  const onSite = resolveScheduleRange(
    row?.onsite_days,
    row?.onsite_days_to,
    SCHEDULE_DEFAULTS.onSiteDays,
    SCHEDULE_DEFAULTS.onSiteDaysTo,
  );
  return {
    leadTimeDays: leadTime.from,
    leadTimeDaysTo: leadTime.to,
    onSiteDays: onSite.from,
    onSiteDaysTo: onSite.to,
  };
}

// "12–15 working days" / "20 working days" / "1 working day" (tiles).
function formatScheduleDays({ from, to }) {
  if (to) {
    return `${from}–${to} working days`;
  }
  return `${from} working ${from === 1 ? "day" : "days"}`;
}

// "12 to 15 working days" / "20 working days" (Section 2 sentences).
function formatScheduleDaysInWords({ from, to }) {
  if (to) {
    return `${from} to ${to} working days`;
  }
  return `${from} working ${from === 1 ? "day" : "days"}`;
}

function isDefaultOnSiteSchedule({ from, to }) {
  return from === SCHEDULE_DEFAULTS.onSiteDays && to === SCHEDULE_DEFAULTS.onSiteDaysTo;
}

// Admin Tools lead time and on-site fields: "12-15" or "20".
function syncScheduleControls() {
  if (!refs.leadTimeDays || !refs.onSiteDays) {
    return;
  }
  const { leadTime, onSite } = getQuoteSchedule();
  refs.leadTimeDays.value = leadTime.to ? `${leadTime.from}-${leadTime.to}` : String(leadTime.from);
  refs.onSiteDays.value = onSite.to ? `${onSite.from}-${onSite.to}` : String(onSite.from);
  refs.leadTimeDays.disabled = runtime.quoteBusy;
  refs.onSiteDays.disabled = runtime.quoteBusy;
  if (refs.scheduleHint) {
    const notStorable =
      Boolean(runtime.session) && quoteSchemaSupportChecked && !supportsScheduleColumns;
    refs.scheduleHint.textContent = notStorable
      ? "Not saved with quotes yet: run the schedule SQL migration in Supabase. Until then this resets to 12-15 and 1-7 when a quote is reopened."
      : "Working days. One number or a range, like 12-15. Printed in the contract's Terms (tiles and Section 2). Saved with this quote.";
  }
}

// "1 year" / "3 years" / "3–5 years" (en dash for a range).
function formatWarrantyYears(years, yearsTo = null) {
  if (yearsTo) {
    return `${years}–${yearsTo} years`;
  }
  return `${years} ${years === 1 ? "year" : "years"}`;
}

// Motor field text in Admin Tools: "3" or "3-5".
function formatWarrantyYearsInput(years, yearsTo = null) {
  return yearsTo ? `${years}-${yearsTo}` : String(years);
}

const WARRANTY_MOTOR_NOTE = "Depends on brand";

// Value lines of the WARRANTY tile in the contract Terms summary strip.
// Durations in caps, like the other tiles' key terms: "Motor 3 YEARS*", "Mechanism LIFETIME".
// The motor line carries an asterisk for the small "*Depends on brand" note under the tile.
function buildWarrantyTileText(warranty) {
  const mechanism = warranty.mechanismLifetime
    ? "Mechanism LIFETIME"
    : `Mechanism ${formatWarrantyYears(warranty.mechanismYears).toUpperCase()}`;
  return warranty.showMotor
    ? `Motor ${formatWarrantyYears(warranty.motorYears, warranty.motorYearsTo).toUpperCase()}*\n${mechanism}`
    : mechanism;
}

// Admin Tools warranty fields. The mechanism years field keeps its value but is
// disabled while Lifetime is on. The hint warns when the database cannot store it yet.
function syncWarrantyControls() {
  if (!refs.warrantyMotorYears || !refs.warrantyMechanismYears || !refs.warrantyMechanismLifetime) {
    return;
  }
  const warranty = getQuoteWarranty();
  refs.warrantyMotorYears.value = formatWarrantyYearsInput(
    warranty.motorYears,
    warranty.motorYearsTo,
  );
  refs.warrantyMechanismYears.value = String(warranty.mechanismYears);
  refs.warrantyMechanismLifetime.checked = warranty.mechanismLifetime;
  refs.warrantyMotorYears.disabled = runtime.quoteBusy;
  refs.warrantyMechanismYears.disabled = runtime.quoteBusy || warranty.mechanismLifetime;
  refs.warrantyMechanismLifetime.disabled = runtime.quoteBusy;
  if (refs.warrantyHint) {
    const notStorable =
      Boolean(runtime.session) && quoteSchemaSupportChecked && !supportsWarrantyColumns;
    refs.warrantyHint.textContent = notStorable
      ? "Not saved with quotes yet: run the warranty SQL migration in Supabase. Until then this resets to the defaults when a quote is reopened."
      : "Motor takes one number or a range, like 3-5. Printed in the contract's Terms (tile and Section 5) with \"depends on brand\". Motor is left out when the quote has no motorized items. Saved with this quote.";
  }
}

function getAppliedDiscountAmount(discountableSubtotal = getDiscountableSubtotal()) {
  const rawDiscountValue = parseCurrencyLikeNumber(state.discountValue) || 0;

  if (rawDiscountValue <= 0 || discountableSubtotal <= 0) {
    return 0;
  }

  if (state.discountType === "percent") {
    const boundedPercent = Math.min(Math.max(rawDiscountValue, 0), 100);
    return discountableSubtotal * (boundedPercent / 100);
  }

  return Math.min(Math.max(rawDiscountValue, 0), discountableSubtotal);
}

// Shows why a save/export was blocked, then takes the user to the problem:
// the incomplete measurement line (opened and highlighted) or the field.
function reportQuoteValidationFailure(validation) {
  setQuoteStatus(validation.message, true);
  showAppMessage(validation.message);

  if (validation.rowId) {
    revealMeasurementRowProblem(validation.rowId, validation.message);
    return;
  }
  if (validation.field === "clientName" && refs.quoteClientName) {
    runtime.clientDetailsExpanded = true;
    syncClientDetailsFold();
    scrollElementBelowStickyBars(refs.quoteClientName);
    refs.quoteClientName.focus({ preventScroll: true });
  }
}

function scrollElementBelowStickyBars(element) {
  const stickyOffset = MOBILE_LAYOUT_QUERY.matches ? 160 : 120;
  const top = element.getBoundingClientRect().top + window.scrollY - stickyOffset;
  window.scrollTo({ top: Math.max(0, top), behavior: "smooth" });
}

function describeMeasurementRowProblem(rowId) {
  const row = state.measurementRows.find((item) => item.id === rowId);
  if (!row) {
    return "";
  }
  const material = state.selectedMaterials.find((item) => item.id === row.materialId);
  if (!material || parseCurrencyLikeNumber(material.askingPrice) === null) {
    return "This line has no material yet. Pick one in the Material field below to save or export.";
  }
  if (isMotorizedCategoryFromMaterial(material)) {
    return "This motorized line needs a quantity. Pick the material again and enter a whole number.";
  }
  if (parseCurrencyLikeNumber(row.width) === null || parseCurrencyLikeNumber(row.height) === null) {
    return "This line needs both a width and a height to save or export.";
  }
  return "";
}

function revealMeasurementRowProblem(rowId, message) {
  runtime.expandedMeasurementRowId = rowId;
  syncMeasurementRowCollapse();
  const tr = refs.measurementBody?.querySelector(
    `tr.measurement-row[data-measurement-row-id="${CSS.escape(String(rowId))}"]`,
  );
  if (!tr) {
    return;
  }

  refs.measurementBody
    .querySelectorAll(".measurement-row-problem")
    .forEach((el) => el.remove());
  refs.measurementBody
    .querySelectorAll("tr.has-problem")
    .forEach((el) => el.classList.remove("has-problem"));

  const banner = document.createElement("td");
  banner.className = "measurement-row-problem";
  banner.setAttribute("role", "alert");
  banner.textContent = describeMeasurementRowProblem(rowId) || message;
  tr.append(banner);
  tr.classList.add("has-problem");

  const clearProblem = () => {
    banner.remove();
    tr.classList.remove("has-problem");
    tr.removeEventListener("input", clearProblem);
    tr.removeEventListener("change", clearProblem);
  };
  tr.addEventListener("input", clearProblem);
  tr.addEventListener("change", clearProblem);

  scrollElementBelowStickyBars(tr);
}

function validateQuoteForSave() {
  if (!state.quoteMeta.clientName.trim()) {
    return {
      ok: false,
      field: "clientName",
      message: "Client Name is required before saving a quote.",
    };
  }

  const deliveryAmount = parseCurrencyLikeNumber(state.quoteMeta.deliveryAmount) || 0;
  if (deliveryAmount < 0) {
    return { ok: false, message: "Delivery amount cannot be negative." };
  }
  const installationAmount = parseCurrencyLikeNumber(state.quoteMeta.installationAmount) || 0;
  if (installationAmount < 0) {
    return { ok: false, message: "Installation amount cannot be negative." };
  }
  const steamAmount = parseCurrencyLikeNumber(state.quoteMeta.steamAmount) || 0;
  if (steamAmount < 0) {
    return { ok: false, message: "Steam amount cannot be negative." };
  }

  const discountValue = parseCurrencyLikeNumber(state.discountValue) || 0;
  if (discountValue < 0) {
    return { ok: false, message: "Discount cannot be negative." };
  }

  if (state.discountType === "percent" && discountValue > 100) {
    return {
      ok: false,
      message: "Percent discount must be between 0 and 100.",
    };
  }

  if (state.discountType === "amount" && discountValue > getDiscountableSubtotal()) {
    return {
      ok: false,
      message: "Amount discount cannot exceed the discountable subtotal.",
    };
  }

  const materialValidation = getMaterialDraftsForSave(true);
  if (!materialValidation.ok) {
    return materialValidation;
  }

  const measurementValidation = getMeasurementDraftsForSave(true);
  if (!measurementValidation.ok) {
    return measurementValidation;
  }

  return { ok: true };
}

function getMaterialDraftsForSave(validateOnly = false) {
  const drafts = [];

  for (const row of state.selectedMaterials) {
    const hasAnyValue =
      Boolean(row.sourceKey) ||
      Boolean(row.category) ||
      Boolean(row.division) ||
      row.retailPrice !== "" ||
      row.askingPrice !== "";

    if (!hasAnyValue) {
      continue;
    }

    const retailPrice = parseCurrencyLikeNumber(row.retailPrice);
    const askingPrice = parseCurrencyLikeNumber(row.askingPrice);

    if (!row.category || retailPrice === null || askingPrice === null) {
      return {
        ok: false,
        message:
          "Every material row must have a material, retail price, and asking price before saving.",
      };
    }

    if (!validateOnly) {
      const sourceMaterial = state.sourceMaterials.find(
        (material) => material.key === row.sourceKey,
      );

      drafts.push({
        localMaterialId: row.id,
        catalogId: sourceMaterial?.catalogId || null,
        division: row.division || sourceMaterial?.division || "",
        category: row.category,
        retailPrice,
        askingPrice,
      });
    }
  }

  return validateOnly ? { ok: true } : drafts;
}

function getMeasurementDraftsForSave(validateOnly = false) {
  const drafts = [];

  for (const row of state.measurementRows) {
    if (row.isNote) {
      if (!validateOnly) {
        drafts.push({
          isNote: true,
          note: row.note?.trim() || "",
        });
      }
      continue;
    }

    const hasAnyValue =
      Boolean(row.room) ||
      Boolean(row.type) ||
      Boolean(row.materialCode) ||
      Boolean(row.control) ||
      Boolean(row.label) ||
      row.width !== "" ||
      row.height !== "" ||
      Boolean(row.materialId) ||
      row.unitQuantity !== "";

    if (!hasAnyValue) {
      continue;
    }

    const selectedMaterial = state.selectedMaterials.find(
      (material) => material.id === row.materialId,
    );
    const askingPrice = parseCurrencyLikeNumber(selectedMaterial?.askingPrice);

    if (!selectedMaterial || askingPrice === null) {
      return {
        ok: false,
        rowId: row.id,
        message:
          "Every measurement row must use a configured material with a valid asking price before saving.",
      };
    }

    const motorized = isMotorizedCategoryFromMaterial(selectedMaterial);

    if (motorized) {
      const qty = parseMotorQuantity(row.unitQuantity);
      if (qty === null) {
        return {
          ok: false,
          message:
            "Motorized rows need a quantity. Select the material again and enter a whole number (1 or more).",
        };
      }

      const lineCost = qty * askingPrice;

      if (!validateOnly) {
        drafts.push({
          localMaterialId: selectedMaterial.id,
          room: row.room,
          type: row.type,
          materialCode: row.materialCode,
          control: "",
          label: row.label.trim(),
          width: 0,
          height: 0,
          unitQuantity: qty,
          lineCost,
          materialLabel: selectedMaterial.category,
          askingPrice,
          isFree: Boolean(row.isFree),
          excludeFromDiscount: Boolean(row.excludeFromDiscount),
        });
      }
      continue;
    }

    const width = parseCurrencyLikeNumber(row.width);
    const height = parseCurrencyLikeNumber(row.height);

    if (width === null || height === null) {
      return {
        ok: false,
        rowId: row.id,
        message:
          "Every measurement row must have width, height, and a configured material before saving.",
      };
    }

    const squareFootage = getMeasurementSquareFootage(row);
    if (squareFootage === null) {
      return {
        ok: false,
        rowId: row.id,
        message:
          "Every measurement row must have width, height, and a configured material before saving.",
      };
    }

    const lineCost = squareFootage.billed * askingPrice;

    if (!validateOnly) {
      drafts.push({
        localMaterialId: selectedMaterial.id,
        room: row.room,
        type: row.type,
        materialCode: row.materialCode,
        control: normalizeMeasurementControl(row.control),
        label: row.label.trim(),
        width,
        height,
        unitQuantity: null,
        lineCost,
        materialLabel: selectedMaterial.category,
        askingPrice,
        isFree: Boolean(row.isFree),
        excludeFromDiscount: Boolean(row.excludeFromDiscount),
      });
    }
  }

  return validateOnly ? { ok: true } : drafts;
}

function findSourceKey(catalogId, division, category) {
  const byCatalogId = state.sourceMaterials.find(
    (item) => item.catalogId && item.catalogId === catalogId,
  );
  if (byCatalogId) {
    return byCatalogId.key;
  }

  const byLabels = state.sourceMaterials.find(
    (item) => item.category === category && (item.division || "") === (division || ""),
  );

  return byLabels?.key || "";
}

function resetQuoteDraft() {
  state.quoteMeta = getDefaultQuoteMeta();
  state.discountType = "amount";
  state.discountValue = "";
  state.selectedMaterials = [createMaterialSetupRow()];
  state.measurementRows = [createMeasurementRow()];
  runtime.loadedQuoteFingerprint = "";
  clearSaveReminder();
  runtime.recentMeasurementMaterialIds = [];
}

function clearQueuedAutosave() {
  if (!runtime.autosaveTimer) {
    return;
  }

  window.clearTimeout(runtime.autosaveTimer);
  runtime.autosaveTimer = 0;
}

function clearSaveReminderTimer() {
  if (!runtime.saveReminderTimer) {
    return;
  }
  window.clearTimeout(runtime.saveReminderTimer);
  runtime.saveReminderTimer = 0;
}

function clearSaveReminderRepeatTimer() {
  if (!runtime.saveReminderRepeatTimer) {
    return;
  }
  window.clearInterval(runtime.saveReminderRepeatTimer);
  runtime.saveReminderRepeatTimer = 0;
}

function clearSaveReminder() {
  clearSaveReminderTimer();
  clearSaveReminderRepeatTimer();
  runtime.saveReminderActive = false;
  hideSaveReminderToast();
  renderSaveReminderButtons();
}

function showSaveReminderToast() {
  if (!refs.saveReminderToast) {
    return;
  }
  refs.saveReminderToast.textContent = "Unsaved changes reminder: tap Save Quote.";
  refs.saveReminderToast.classList.add("is-visible");
  window.setTimeout(() => {
    refs.saveReminderToast?.classList.remove("is-visible");
  }, 3200);
}

let saveStatusToastTimer = 0;

/** Minimal top-center save status pill; non-interactive so it never steals focus. */
function showSaveStatusToast(message, { isError = false, autoHideMs = 0 } = {}) {
  const toast = refs.saveStatusToast;
  if (!toast) {
    return;
  }
  window.clearTimeout(saveStatusToastTimer);
  toast.style.top = `${getSaveStatusToastTopPx()}px`;
  toast.textContent = message;
  toast.classList.toggle("is-error", isError);
  toast.classList.add("is-visible");
  if (autoHideMs > 0) {
    saveStatusToastTimer = window.setTimeout(() => {
      toast.classList.remove("is-visible");
    }, autoHideMs);
  }
}

/** Sits just below whichever sticky bars are currently pinned to the top, so it never covers them. */
function getSaveStatusToastTopPx() {
  let bottom = 0;
  [refs.activeQuoteBar, refs.quoteStepFloat].forEach((el) => {
    if (!el || el.classList.contains("hidden")) {
      return;
    }
    const rect = el.getBoundingClientRect();
    const stuckTop = parseFloat(getComputedStyle(el).top) || 0;
    if (rect.height > 0 && rect.top <= stuckTop + 1) {
      bottom = Math.max(bottom, rect.bottom);
    }
  });
  return Math.ceil(bottom) + 8;
}

function hideSaveStatusToast() {
  window.clearTimeout(saveStatusToastTimer);
  refs.saveStatusToast?.classList.remove("is-visible");
}

function hideSaveReminderToast() {
  refs.saveReminderToast?.classList.remove("is-visible");
}

function scheduleSaveReminder() {
  clearSaveReminderTimer();
  clearSaveReminderRepeatTimer();
  runtime.saveReminderActive = false;

  const autosaveCovers =
    AUTOSAVE_ENABLED && Boolean(state.quoteMeta.id) && !runtime.autosaveFailCount;
  if (!runtime.session || runtime.quoteBusy || autosaveCovers || !hasMeaningfulDraftChanges()) {
    hideSaveReminderToast();
    renderSaveReminderButtons();
    return;
  }

  runtime.saveReminderTimer = window.setTimeout(() => {
    runtime.saveReminderTimer = 0;
    if (!runtime.session || runtime.quoteBusy || !hasMeaningfulDraftChanges()) {
      hideSaveReminderToast();
      renderSaveReminderButtons();
      return;
    }
    runtime.saveReminderActive = true;
    showSaveReminderToast();
    runtime.saveReminderRepeatTimer = window.setInterval(() => {
      if (!shouldShowSaveReminder()) {
        clearSaveReminderRepeatTimer();
        hideSaveReminderToast();
        return;
      }
      showSaveReminderToast();
    }, SAVE_REMINDER_REPEAT_MS);
    renderSaveReminderButtons();
  }, SAVE_REMINDER_DELAY_MS);
}

function shouldShowSaveReminder() {
  return Boolean(runtime.saveReminderActive) &&
    !runtime.quoteBusy &&
    Boolean(runtime.session) &&
    hasMeaningfulDraftChanges();
}

function renderSaveReminderButtons() {
  const shouldPulse = shouldShowSaveReminder();
  refs.saveQuoteBtn?.classList.toggle(
    "save-reminder-pulse",
    shouldPulse && !refs.saveQuoteBtn.disabled,
  );
  refs.activeQuoteSaveBtn?.classList.toggle(
    "save-reminder-pulse",
    shouldPulse && !refs.activeQuoteSaveBtn.disabled,
  );
}

function canAutosaveCurrentQuote() {
  return Boolean(runtime.session && state.quoteMeta.id) &&
    !runtime.quoteBusy &&
    hasLoadedQuoteUnsavedChanges();
}

/** Schedules a debounced silent save for an already-saved quote; every edit resets the timer. */
function queueAutosave() {
  clearQueuedAutosave();

  if (!AUTOSAVE_ENABLED) {
    return;
  }

  if (!canAutosaveCurrentQuote()) {
    return;
  }

  runtime.autosaveTimer = window.setTimeout(() => {
    runtime.autosaveTimer = 0;

    if (!canAutosaveCurrentQuote()) {
      return;
    }

    void handleSaveQuote({ autosave: true });
  }, getAutosaveDelayMs());
}

function getAutosaveDelayMs() {
  if (!runtime.autosaveFailCount) {
    return AUTOSAVE_DELAY_MS;
  }
  return Math.min(AUTOSAVE_RETRY_MAX_MS, 10000 * 2 ** (runtime.autosaveFailCount - 1));
}

/** Flush pending edits when the tablet screen locks or the tab is backgrounded. */
function handleVisibilityChangeAutosave() {
  if (document.visibilityState !== "hidden" || !AUTOSAVE_ENABLED) {
    return;
  }
  if (canAutosaveCurrentQuote() && !runtime.autosaveInFlight) {
    void handleSaveQuote({ autosave: true });
  }
}

function isQuoteWorkspaceActive() {
  return runtime.quoteWorkspaceActive || Boolean(state.quoteMeta.id);
}

function hasMeaningfulDraftChanges() {
  return Boolean(
    state.quoteMeta.clientName ||
      state.quoteMeta.projectName ||
      state.quoteMeta.quoteDate ||
      state.quoteMeta.projectArchitect ||
      state.quoteMeta.contactNumber ||
      state.quoteMeta.emailAddress ||
      state.quoteMeta.notes ||
      state.discountValue ||
      state.selectedMaterials.some((row) => row.category || row.askingPrice !== "") ||
      state.measurementRows.some(
        (row) =>
          row.isNote ||
          row.room ||
          row.type ||
          row.materialCode ||
          row.control ||
          row.label ||
          row.width !== "" ||
          row.height !== "" ||
          row.materialId ||
          row.unitQuantity !== "" ||
          row.isFree ||
          row.excludeFromDiscount,
      ),
  );
}

function hasLoadedQuoteUnsavedChanges() {
  if (!state.quoteMeta.id || !runtime.loadedQuoteFingerprint) {
    return false;
  }

  return buildCurrentQuoteFingerprint() !== runtime.loadedQuoteFingerprint;
}

function buildCurrentQuoteFingerprint() {
  return JSON.stringify({
    quoteId: state.quoteMeta.id || "",
    clientName: state.quoteMeta.clientName.trim(),
    projectName: state.quoteMeta.projectName.trim(),
    quoteDate: state.quoteMeta.quoteDate,
    projectArchitect: state.quoteMeta.projectArchitect.trim(),
    projectProfessionalRole: normalizeProjectProfessionalRole(
      state.quoteMeta.projectProfessionalRole,
    ),
    contactNumber: state.quoteMeta.contactNumber.trim(),
    emailAddress: state.quoteMeta.emailAddress.trim(),
    notes: state.quoteMeta.notes.trim(),
    disclaimerEnabled: Boolean(state.quoteMeta.disclaimerEnabled),
    disclaimerText: String(state.quoteMeta.disclaimerText || "").trim(),
    downPaymentPercent: getDownPaymentPercent(),
    warranty: getQuoteWarranty(),
    schedule: getQuoteSchedule(),
    discountType: state.discountType,
    discountValue: state.discountValue,
    selectedMaterials: state.selectedMaterials.map((row) => ({
      sourceKey: row.sourceKey || "",
      category: row.category || "",
      division: row.division || "",
      retailPrice: row.retailPrice === "" ? "" : String(row.retailPrice),
      askingPrice: row.askingPrice === "" ? "" : String(row.askingPrice),
    })),
    measurementRows: state.measurementRows.map((row) => {
      if (row.isNote) {
        return {
          isNote: true,
          note: row.note || "",
        };
      }

      return {
      room: row.room || "",
      type: row.type || "",
      materialCode: row.materialCode || "",
      control: normalizeMeasurementControl(row.control),
      label: row.label || "",
      width: row.width === "" ? "" : String(row.width),
      height: row.height === "" ? "" : String(row.height),
      materialId: row.materialId || "",
      unitQuantity: row.unitQuantity === "" ? "" : String(row.unitQuantity),
      isFree: Boolean(row.isFree),
      excludeFromDiscount: Boolean(row.excludeFromDiscount),
      };
    }),
  });
}

function buildActiveQuoteTitle() {
  const parts = [];
  if (state.quoteMeta.clientName.trim()) {
    parts.push(state.quoteMeta.clientName.trim());
  }
  if (state.quoteMeta.projectName.trim()) {
    parts.push(state.quoteMeta.projectName.trim());
  }

  return parts.join(" • ") || "Saved quote";
}

function getCurrentQuoteBadgeParts() {
  const clientName = state.quoteMeta.clientName.trim();
  if (clientName) {
    const status = state.quoteMeta.id ? "(saved)" : "(draft)";
    return {
      name: clientName,
      status,
      title: `${clientName} ${status}`,
      showStatus: true,
    };
  }

  if (state.quoteMeta.id) {
    return {
      name: "Saved quote",
      status: "",
      title: "Saved quote",
      showStatus: false,
    };
  }

  const fallback = hasMeaningfulDraftChanges() ? "Unsaved draft" : "No quote selected";
  return {
    name: fallback,
    status: "",
    title: fallback,
    showStatus: false,
  };
}

function getCurrentQuoteLabel() {
  const badge = getCurrentQuoteBadgeParts();
  return badge.showStatus ? `${badge.name} ${badge.status}` : badge.name;
}

function buildQuoteCardSubtitle(quote) {
  const parts = [];
  if (quote.project_name) {
    parts.push(quote.project_name);
  }

  return parts.length > 0 ? parts.join(" • ") : "No project yet.";
}

function setAuthStatus(message, isError = false) {
  refs.authStatus.textContent = message;
  refs.authStatus.classList.toggle("is-error", isError);
}

function setQuoteStatus(message, isError = false) {
  refs.quoteStatus.textContent = message;
  refs.quoteStatus.classList.toggle("is-error", isError);
}

function formatTimeAgoShort(isoValue) {
  if (!isoValue) {
    return "";
  }
  const ms = new Date(isoValue).getTime();
  if (!Number.isFinite(ms)) {
    return "";
  }
  const delta = Date.now() - ms;
  if (!Number.isFinite(delta) || delta < 0) {
    return "";
  }
  if (delta < 10_000) {
    return "just now";
  }

  const totalMinutes = Math.floor(delta / 60_000);
  const oneDayMs = 24 * 60 * 60_000;

  if (delta > oneDayMs) {
    const days = Math.floor(totalMinutes / (24 * 60));
    const remainderMinutes = totalMinutes % (24 * 60);
    const hours = Math.floor(remainderMinutes / 60);
    const minutes = remainderMinutes % 60;
    return `${days}d ${hours}h ${minutes}m ago`;
  }

  const hours = Math.floor(totalMinutes / 60);
  const minutes = totalMinutes % 60;
  return `${hours}h ${minutes}m ago`;
}

function getQuoteSaveIndicatorState() {
  const signedIn = Boolean(runtime.session);
  const hasId = Boolean(state.quoteMeta.id);
  const unsaved = hasLoadedQuoteUnsavedChanges();

  if (!signedIn) {
    if (hasMeaningfulDraftChanges()) {
      return { text: "Unsaved (sign in to save)", tone: "warning" };
    }
    return { text: "", tone: "" };
  }
  if (runtime.quoteBusy || runtime.autosaveInFlight) {
    return { text: "Saving...", tone: "" };
  }
  if (hasId && unsaved) {
    return {
      text: shouldShowSaveReminder() ? "Unsaved changes — please save" : "Unsaved changes",
      tone: "warning",
    };
  }
  if (hasId) {
    const timeAgo = formatTimeAgoShort(state.quoteMeta.updatedAt);
    return { text: timeAgo ? `Saved ${timeAgo}` : "Saved", tone: "" };
  }
  if (hasMeaningfulDraftChanges()) {
    return { text: "Unsaved draft", tone: "warning" };
  }
  return { text: "", tone: "" };
}

function renderQuoteSaveIndicator() {
  if (!refs.quoteSaveIndicator) {
    return;
  }
  const { text, tone } = getQuoteSaveIndicatorState();
  refs.quoteSaveIndicator.textContent = text;
  refs.quoteSaveIndicator.classList.toggle("is-warning", tone === "warning");
  refs.quoteSaveIndicator.classList.toggle("is-error", tone === "error");
}

async function handleExportPdf() {
  await exportContractPdf({ printClean: false });
}

async function handlePrintClean() {
  await exportContractPdf({ printClean: true });
}

async function handlePrintBlank() {
  await exportContractPdf({ printBlank: true });
}

function getContractPdfExportCopy({ printClean = false, printBlank = false } = {}) {
  if (printBlank) {
    return {
      pdfLabel: "blank contract PDF",
      opened:
        "Blank contract PDF opened in a new tab. Use Download PDF to save it with the correct filename.",
      downloaded: "Blank contract PDF downloaded.",
      popupBlocked: "Popup blocked by browser. Blank contract PDF downloaded instead.",
    };
  }
  if (printClean) {
    return {
      pdfLabel: "clean contract PDF",
      opened:
        "Clean contract PDF opened in a new tab. Use Download PDF to save it with the correct filename.",
      downloaded: "Clean contract PDF downloaded.",
      popupBlocked: "Popup blocked by browser. Clean contract PDF downloaded instead.",
    };
  }
  return {
    pdfLabel: "contract PDF",
    opened:
      "Contract PDF opened in a new tab. Use Download PDF to save it with the correct filename.",
    downloaded: "Contract PDF downloaded.",
    popupBlocked: "Popup blocked by browser. Contract PDF downloaded instead.",
  };
}

async function exportContractPdf({ printClean = false, printBlank = false } = {}) {
  syncQuoteMetaFromInputs();
  const validation = validateQuoteForSave();
  if (!validation.ok) {
    reportQuoteValidationFailure(validation);
    return;
  }

  const pdfMake = window.pdfMake;
  if (!pdfMake?.createPdf) {
    const message = "PDF export library did not load. Refresh the page and try again.";
    setQuoteStatus(message, true);
    showAppMessage(message);
    return;
  }

  registerPdfFonts(pdfMake);

  const exportCopy = getContractPdfExportCopy({ printClean, printBlank });
  const { pdfLabel } = exportCopy;

  runtime.exportPdfBusy = true;
  renderQuoteWorkspace();
  setQuoteStatus(`Preparing ${pdfLabel} (1/3)...`);

  const popupWindow = window.open("", "_blank");

  try {
    setQuoteStatus("Loading PDF assets (2/3)...");
    const contract = buildContractPreviewData();
    const assets = await loadContractPdfAssets();
    setQuoteStatus("Rendering PDF (3/3)...");
    const documentDefinition = buildContractPdfDefinition(contract, assets, {
      organization: state.pdfOrganization,
      paymentOption: state.pdfPaymentOptions,
      hidePaymentOptions: state.pdfHidePaymentOptions,
      hideOrganization: state.pdfHideOrganization,
      printClean,
      printBlank,
    });
    const pdfBlob = await getPdfBlob(pdfMake.createPdf(documentDefinition));
    const pdfUrl = URL.createObjectURL(pdfBlob);
    const fileName = buildContractPdfFileName(contract, state.pdfOrganization, {
      printClean,
      printBlank,
      hideOrganization: state.pdfHideOrganization,
    });

    if (openPdfPreviewWindow(popupWindow, pdfUrl, fileName)) {
      popupWindow.focus();
      setQuoteStatus(exportCopy.opened);
    } else {
      triggerPdfDownload(pdfUrl, fileName);
      setQuoteStatus(popupWindow ? exportCopy.downloaded : exportCopy.popupBlocked);
    }

    schedulePdfUrlCleanup(pdfUrl, popupWindow);
  } catch (error) {
    console.error(error);
    if (popupWindow && !popupWindow.closed) {
      popupWindow.close();
    }
    const details = error?.message ? `\n\nDetails: ${error.message}` : "";
    const message = `Could not generate the ${pdfLabel}.${details}\n\nTry refreshing the page, then export again. If the issue persists, confirm you're signed in and that your internet connection is stable.`;
    setQuoteStatus(message, true);
    showAppMessage(message);
  } finally {
    runtime.exportPdfBusy = false;
    renderQuoteWorkspace();
  }
}

function registerPdfFonts(pdfMake) {
  if (pdfFontsRegistered || !pdfMake) {
    return;
  }

  if (typeof pdfMake.addFonts === "function") {
    pdfMake.addFonts(PDFMAKE_FONTS);
  } else {
    pdfMake.fonts = {
      ...(pdfMake.fonts || {}),
      ...PDFMAKE_FONTS,
    };
  }

  pdfFontsRegistered = true;
}

function isSupabaseSourceLoaded() {
  return state.sourceLabel === "Supabase material_catalog";
}

function formatDateTime(value) {
  if (!value) {
    return "recently";
  }

  try {
    return dateTimeFormatter.format(new Date(value));
  } catch (_error) {
    return value;
  }
}

function sanitizeOptionalText(value) {
  const trimmed = value?.trim();
  return trimmed ? trimmed : null;
}

function sanitizeOptionalDate(value) {
  const trimmed = value?.trim();
  return trimmed ? trimmed : null;
}

function getCurrentDateInputValue() {
  const now = new Date();
  const local = new Date(now.getTime() - now.getTimezoneOffset() * 60_000);
  return local.toISOString().slice(0, 10);
}

function isLoadedQuoteDateStale() {
  if (!state.quoteMeta.id) {
    return false;
  }

  const quoteDate = state.quoteMeta.quoteDate?.trim();
  if (!quoteDate) {
    return true;
  }

  return quoteDate !== getCurrentDateInputValue();
}

function renderQuoteDateHighlight() {
  const field = refs.quoteDate?.closest(".quote-date-field");
  if (!field || !refs.quoteDate) {
    return;
  }

  const stale = isLoadedQuoteDateStale();
  field.classList.toggle("quote-date-stale", stale);
  refs.quoteDate.setAttribute("aria-invalid", stale ? "true" : "false");
}

function syncQuoteMetaFromInputs() {
  if (!refs.quoteClientName) {
    return;
  }

  state.quoteMeta.clientName = refs.quoteClientName.value;
  state.quoteMeta.projectName = refs.quoteProjectName.value;
  state.quoteMeta.quoteDate = refs.quoteDate.value;
  state.quoteMeta.projectArchitect = refs.quoteProjectArchitect.value;
  state.quoteMeta.projectProfessionalRole = normalizeProjectProfessionalRole(
    refs.quoteProjectProfessionalRole?.value,
  );
  state.quoteMeta.contactNumber = refs.quoteContactNumber.value;
  state.quoteMeta.emailAddress = refs.quoteEmailAddress.value;
  state.quoteMeta.notes = refs.quoteNotes.value;
  state.quoteMeta.deliveryAmount =
    stripThousandsSeparators(refs.deliveryAmount?.value) || state.quoteMeta.deliveryAmount || "";
  state.quoteMeta.deliveryIsFree = Boolean(refs.deliveryFree?.checked);
  state.quoteMeta.installationAmount =
    stripThousandsSeparators(refs.installationAmount?.value) || state.quoteMeta.installationAmount || "";
  state.quoteMeta.installationIsFree = Boolean(refs.installationFree?.checked);
  state.quoteMeta.steamAmount =
    stripThousandsSeparators(refs.steamAmount?.value) || state.quoteMeta.steamAmount || "";
  state.quoteMeta.steamIsFree = Boolean(refs.steamFree?.checked);
  saveState();
}

function buildContractPreviewData() {
  const lineItems = state.measurementRows
    .map((row) => {
      if (row.isNote) {
        return {
          isNote: true,
          note: row.note?.trim() || "",
        };
      }

      const cost = getMeasurementCost(row);
      if (cost === null) {
        return null;
      }

      const motorized = isMotorizedMaterialRow(row);
      const squareFootage = motorized ? null : getMeasurementSquareFootage(row);
      return {
        room: row.room?.trim() || "",
        label: row.label?.trim() || "",
        type: row.type?.trim() || "—",
        materialCode: row.materialCode?.trim() || "—",
        control: motorized ? "—" : normalizeMeasurementControl(row.control) || "—",
        width: motorized ? "—" : formatMeasurementDimension(row.width),
        height: motorized ? "—" : formatMeasurementDimension(row.height),
        sqft: formatPdfSqftDisplay(row),
        billedSqft: squareFootage?.billed ?? null,
        srp: cost,
        isFree: Boolean(row.isFree),
        isMotorized: motorized,
      };
    })
    .filter(Boolean);

  const { subtotal, discountAmount, finalTotal, downPayment, remaining, downPaymentPercent } =
    getSummaryTotals();
  const deliveryAmount = parseCurrencyLikeNumber(state.quoteMeta.deliveryAmount) || 0;
  const installationAmount = parseCurrencyLikeNumber(state.quoteMeta.installationAmount) || 0;
  const steamAmount = parseCurrencyLikeNumber(state.quoteMeta.steamAmount) || 0;
  const discountValueRaw = String(state.discountValue ?? "").trim();
  const discountValueNumeric = parseCurrencyLikeNumber(state.discountValue) || 0;
  const hasDiscount = discountValueRaw !== "" && discountValueNumeric > 0;
  const discountType = state.discountType === "percent" ? "percent" : "amount";
  const discountPercent = discountType === "percent" ? discountValueNumeric : 0;

  return {
    clientName: state.quoteMeta.clientName.trim() || "—",
    clientAddress: state.quoteMeta.projectName.trim() || "—",
    quoteDate: formatContractDate(state.quoteMeta.quoteDate),
    projectArchitect: state.quoteMeta.projectArchitect.trim() || "—",
    projectProfessionalLabel: getProjectProfessionalLabel(
      state.quoteMeta.projectProfessionalRole,
    ),
    contactNumber: state.quoteMeta.contactNumber.trim() || "—",
    emailAddress: state.quoteMeta.emailAddress.trim() || "—",
    notes: state.quoteMeta.notes.trim(),
    disclaimerText: state.quoteMeta.disclaimerEnabled
      ? String(state.quoteMeta.disclaimerText || "").trim()
      : "",
    deliveryAmount,
    deliveryIsFree: Boolean(state.quoteMeta.deliveryIsFree),
    installationAmount,
    installationIsFree: Boolean(state.quoteMeta.installationIsFree),
    steamAmount,
    steamIsFree: Boolean(state.quoteMeta.steamIsFree),
    lineItems,
    subtotal,
    hasDiscount,
    discountAmount,
    discountType,
    discountPercent,
    finalTotal,
    downpayment: downPayment,
    remainingBalance: remaining,
    downPaymentPercent,
    remainingPercent: 100 - downPaymentPercent,
    schedule: getQuoteSchedule(),
    warranty: {
      ...getQuoteWarranty(),
      // The motor warranty only applies when a motorized item is printed on the contract.
      showMotor: lineItems.some((item) => item.isMotorized),
    },
  };
}

function loadContractPdfAssets() {
  if (contractPdfAssetsPromise) {
    return contractPdfAssetsPromise;
  }

  const luxeLogoUrl = new URL("./assets/luxeshade-logoNEW.png", window.location.href).href;
  const ndsLogoUrl = new URL("./assets/nds-trading-logo.png", window.location.href).href;
  const kkLogoUrl = new URL("./assets/kurtina-kultura-logo.png", window.location.href).href;
  contractPdfAssetsPromise = Promise.all([
    loadPdfImageAsset(luxeLogoUrl),
    loadPdfImageAsset(ndsLogoUrl),
    loadPdfImageAsset(kkLogoUrl),
  ]).then(([luxeLogo, ndsLogo, kkLogo]) => ({
    luxeLogoDataUrl: luxeLogo.dataUrl,
    luxeLogoWidth: luxeLogo.width,
    luxeLogoHeight: luxeLogo.height,
    ndsLogoDataUrl: ndsLogo.dataUrl,
    ndsLogoWidth: ndsLogo.width,
    ndsLogoHeight: ndsLogo.height,
    kkLogoDataUrl: kkLogo.dataUrl,
    kkLogoWidth: kkLogo.width,
    kkLogoHeight: kkLogo.height,
  }));
  return contractPdfAssetsPromise;
}

async function loadPdfImageAsset(url) {
  const dataUrl = await fileUrlToDataUrl(url);
  return await normalizePdfImageDataUrl(dataUrl);
}

function normalizePdfImageDataUrl(dataUrl) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      const context = canvas.getContext("2d");
      if (!context) {
        reject(new Error("Could not prepare image for PDF export."));
        return;
      }

      context.drawImage(image, 0, 0);

      resolve({
        dataUrl: canvas.toDataURL("image/png"),
        width: image.naturalWidth,
        height: image.naturalHeight,
      });
    };
    image.onerror = () => reject(new Error("Could not prepare image for PDF export."));
    image.src = dataUrl;
  });
}

function scaleImageToWidth(naturalWidth, naturalHeight, targetWidth) {
  if (!naturalWidth || !naturalHeight) {
    return { width: targetWidth, height: targetWidth };
  }

  return {
    width: targetWidth,
    height: Math.max(1, Math.round((targetWidth / naturalWidth) * naturalHeight)),
  };
}

function detectImageMimeType(bytes) {
  if (
    bytes.length >= 4 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    return "image/png";
  }

  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "image/jpeg";
  }

  return "";
}

async function fileUrlToDataUrl(url) {
  const response = await fetch(url);
  if (!response.ok) {
    throw new Error(`Failed to load asset: ${url}`);
  }

  const bytes = new Uint8Array(await response.arrayBuffer());
  const detectedMimeType = detectImageMimeType(bytes);
  const blob = new Blob([bytes], {
    type: detectedMimeType || response.headers.get("content-type") || "application/octet-stream",
  });

  return await new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error || new Error("Could not read asset."));
    reader.readAsDataURL(blob);
  });
}

function getPdfBlob(pdfDocument) {
  try {
    const result = pdfDocument.getBlob();
    if (result && typeof result.then === "function") {
      return result;
    }
  } catch (_error) {
    // Fall through to callback-style support for older builds.
  }

  return new Promise((resolve, reject) => {
    try {
      pdfDocument.getBlob(resolve);
    } catch (error) {
      reject(error);
    }
  });
}

function openPdfPreviewWindow(previewWindow, pdfUrl, fileName) {
  if (!previewWindow || previewWindow.closed) {
    return false;
  }

  const previewTitle = escapeHtml(fileName);
  const viewerUrl = `${pdfUrl}#toolbar=0&navpanes=0&scrollbar=1&view=FitH`;
  previewWindow.document.open();
  previewWindow.document.write(`<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <title>${previewTitle}</title>
    <style>
      :root {
        color-scheme: light;
      }

      * {
        box-sizing: border-box;
      }

      html, body {
        margin: 0;
        height: 100%;
        background: #efe3d3;
      }

      body {
        display: flex;
        flex-direction: column;
        font-family: "Segoe UI", Arial, sans-serif;
        color: #15110e;
      }

      .pdf-preview-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 16px;
        padding: 12px 16px;
        border-bottom: 1px solid #c9b49c;
        background: #fffaf3;
      }

      .pdf-preview-name {
        font-size: 14px;
        font-weight: 600;
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
      }

      .pdf-preview-actions {
        display: flex;
        align-items: center;
        gap: 12px;
        flex-shrink: 0;
      }

      .pdf-preview-note {
        font-size: 12px;
        color: #4f3e30;
      }

      .pdf-preview-download {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        min-height: 38px;
        padding: 0 14px;
        border-radius: 999px;
        border: 1px solid #c47a28;
        background: #c47a28;
        color: #ffffff;
        text-decoration: none;
        font-size: 13px;
        font-weight: 600;
      }

      .pdf-preview-download:hover {
        background: #a85f18;
        border-color: #a85f18;
      }

      .pdf-preview-frame {
        flex: 1;
        width: 100%;
        border: 0;
        background: #5f5a55;
      }

      @media (max-width: 720px) {
        .pdf-preview-bar {
          flex-direction: column;
          align-items: stretch;
        }

        .pdf-preview-actions {
          width: 100%;
          justify-content: space-between;
        }

        .pdf-preview-note {
          display: none;
        }
      }
    </style>
  </head>
  <body>
    <div class="pdf-preview-bar">
      <div class="pdf-preview-name">${previewTitle}</div>
      <div class="pdf-preview-actions">
        <span class="pdf-preview-note">Use Download PDF to save with the correct filename.</span>
        <a class="pdf-preview-download" data-pdf-download>Download PDF</a>
      </div>
    </div>
    <iframe class="pdf-preview-frame" data-pdf-viewer title="${previewTitle}"></iframe>
  </body>
</html>`);
  previewWindow.document.close();

  const downloadLink = previewWindow.document.querySelector("[data-pdf-download]");
  if (downloadLink) {
    downloadLink.setAttribute("href", pdfUrl);
    downloadLink.setAttribute("download", fileName);
  }

  const viewerFrame = previewWindow.document.querySelector("[data-pdf-viewer]");
  if (viewerFrame) {
    viewerFrame.setAttribute("src", viewerUrl);
  }

  return true;
}

function schedulePdfUrlCleanup(pdfUrl, previewWindow) {
  let revoked = false;
  const revokeUrl = () => {
    if (revoked) {
      return;
    }

    revoked = true;
    URL.revokeObjectURL(pdfUrl);
  };

  if (previewWindow && !previewWindow.closed) {
    previewWindow.addEventListener("beforeunload", revokeUrl, { once: true });
    window.setTimeout(revokeUrl, 30 * 60 * 1000);
    return;
  }

  window.setTimeout(revokeUrl, 60000);
}

function triggerPdfDownload(pdfUrl, fileName) {
  const link = document.createElement("a");
  link.href = pdfUrl;
  link.download = fileName;
  document.body.append(link);
  link.click();
  link.remove();
}

function buildContractPdfFileName(
  contract,
  organization = "luxe",
  {
    printClean = false,
    printBlank = false,
    hideOrganization = false,
  } = {},
) {
  const clientName = contract.clientName.replace(/\s+/g, " ").trim();
  const basePrefix = hideOrganization
    ? "Contract"
    : organization === "nds"
      ? "NDS Contract"
      : organization === "kk"
        ? "KK Contract"
        : "LUXESHADE Contract";
  const prefix = printBlank
    ? `${basePrefix} Blank`
    : printClean
      ? `${basePrefix} Clean`
      : basePrefix;
  const rawName = clientName ? `${prefix} - ${clientName}` : prefix;

  const safeName = rawName
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "")
    .replace(/\s+/g, " ")
    .trim();

  return `${safeName || prefix}.pdf`;
}

function normalizePdfOrganization(organization) {
  return organization === "nds" || organization === "kk" ? organization : "luxe";
}

function normalizePdfPaymentOptions(value) {
  return value === "monique-elena" ||
    value === "jan-monique" ||
    value === "monique" ||
    value === "jeremiah"
    ? value
    : "luxe";
}

function buildContractPaymentNoteItems() {
  return [
    {
      text: [
        { text: "Other payment methods such as " },
        { text: "checks or cash", bold: true },
        { text: " should be coordinated with the supplier as needed." },
      ],
      font: "Roboto",
    },
    {
      text: [
        { text: "For check payments, " },
        { text: "clearance must be confirmed", bold: true },
        { text: " before work or deliveries commence." },
      ],
      font: "Roboto",
    },
  ];
}

// Bank accounts for each Payment Options choice, as plain data. The Terms page draws each
// account as one boxed line: Bank · Account name · Account number.
function getContractPaymentOptionData(paymentOption = "luxe") {
  const option = normalizePdfPaymentOptions(paymentOption);
  const moniqueMetrobank = {
    bank: "Metrobank",
    name: "Monique Lorenzo Gregorio",
    number: "494-349-463-4199",
  };

  if (option === "jan-monique") {
    return {
      introRuns: null,
      accounts: [
        { bank: "BDO", name: "Jan Robert A Gregorio", number: "0065-0018-4040" },
        moniqueMetrobank,
      ],
    };
  }

  if (option === "monique-elena") {
    return {
      introRuns: null,
      accounts: [
        moniqueMetrobank,
        { bank: "BDO", name: "Ma. Elena P. Bernardo", number: "0110-1002-1573" },
      ],
    };
  }

  if (option === "monique") {
    return { introRuns: null, accounts: [moniqueMetrobank] };
  }

  if (option === "jeremiah") {
    return {
      introRuns: null,
      accounts: [{ bank: "BDO", name: "Jeremiah C Bernardo", number: "0110-1001-2906" }],
    };
  }

  return {
    introRuns: [
      "Online payment via ",
      { text: "Metrobank", bold: true },
      " is accepted.",
    ],
    accounts: [
      {
        bank: "Metrobank",
        name: "LUXEHADE CURTAINS & WINDOW BLINDS INSTALLATION SERVICES",
        number: "494-3-49463610-8",
      },
    ],
  };
}

function applyBrandTheme(organization = state.pdfOrganization) {
  const brand = normalizePdfOrganization(organization);
  document.documentElement.dataset.brand = brand;

  delete document.documentElement.dataset.luxePalette;
  delete document.documentElement.dataset.luxePop;
  try {
    window.localStorage.removeItem("luxeshade-luxe-palette-preview");
    window.localStorage.removeItem("luxeshade-luxe-pop-preview");
  } catch {
    // ignore storage failures
  }

  if (refs.pdfBrandThemeHint) {
    refs.pdfBrandThemeHint.textContent = `App theme: ${getPdfOrganizationLabel()}`;
  }
}

const UNBRANDED_PDF_COLORS = {
  textColor: "#15110e",
  borderColor: "#c9c4bd",
  accentColor: "#333333",
  lightFill: "#f3f1ed",
  accentFill: "#e8e4de",
};

function getContractPdfBranding(organization, assets, { hideOrganization = false } = {}) {
  if (hideOrganization) {
    return {
      hideOrganization: true,
      logoDataUrl: null,
      logoWidth: 0,
      logoHeight: 0,
      watermarkWidth: 0,
      watermarkHeight: 0,
      watermarkOpacity: 0,
      ...UNBRANDED_PDF_COLORS,
    };
  }

  const brand = normalizePdfOrganization(organization);
  const theme = BRAND_THEMES[brand];
  const pdf = theme.pdf;
  const logoAssets = {
    luxe: {
      dataUrl: assets.luxeLogoDataUrl,
      width: assets.luxeLogoWidth,
      height: assets.luxeLogoHeight,
    },
    nds: {
      dataUrl: assets.ndsLogoDataUrl,
      width: assets.ndsLogoWidth,
      height: assets.ndsLogoHeight,
    },
    kk: {
      dataUrl: assets.kkLogoDataUrl,
      width: assets.kkLogoWidth,
      height: assets.kkLogoHeight,
    },
  };
  const logo = logoAssets[theme.logoAssetKey];
  const headerSize = scaleImageToWidth(logo.width, logo.height, 110);
  const watermarkSize = scaleImageToWidth(logo.width, logo.height, pdf.watermarkWidth);

  return {
    hideOrganization: false,
    logoDataUrl: logo.dataUrl,
    logoWidth: headerSize.width,
    logoHeight: headerSize.height,
    watermarkWidth: watermarkSize.width,
    watermarkHeight: watermarkSize.height,
    watermarkOpacity: pdf.watermarkOpacity,
    borderColor: pdf.borderColor,
    accentColor: pdf.accentColor,
    textColor: pdf.textColor,
    lightFill: pdf.lightFill,
    accentFill: pdf.accentFill,
  };
}

const CONTRACT_TABLE_LINE_WIDTH = 0.75;
// Order details columns: AREA, TYPE, CONTROL, W x H, SQFT, AMOUNT. TYPE stretches so
// the table always spans the full content width (Letter page minus margins). AREA is
// wide enough for labels like "WINDOW 1 PANEL 1" to stay on one line.
const CONTRACT_ORDER_TABLE_WIDTHS = [98, "*", 52, 68, 34, 82];
// The clean print has no prices, so no AMOUNT column.
const CONTRACT_ORDER_CLEAN_TABLE_WIDTHS = [98, "*", 60, 80, 44];
// Totals box that sits beside the payment schedule on the first page.
const CONTRACT_TOTALS_BOX_WIDTH = 236;

// Blends hexA toward hexB by `amount` (0 = hexA, 1 = hexB). Used to derive soft
// fills, light rules and a darker accent for small text from the brand colors.
function mixHexColors(hexA, hexB, amount) {
  const parse = (hex) => {
    const clean = String(hex || "").replace("#", "");
    const full =
      clean.length === 3
        ? clean
            .split("")
            .map((char) => char + char)
            .join("")
        : clean;
    const value = parseInt(full, 16);
    return full.length === 6 && Number.isFinite(value)
      ? [(value >> 16) & 255, (value >> 8) & 255, value & 255]
      : [0, 0, 0];
  };
  const from = parse(hexA);
  const to = parse(hexB);
  const mixed = from.map((channel, index) =>
    Math.round(channel + (to[index] - channel) * amount),
  );
  return `#${mixed.map((channel) => channel.toString(16).padStart(2, "0")).join("")}`;
}

function buildContractPdfDefinition(
  contract,
  assets,
  {
    organization = "luxe",
    paymentOption = "luxe",
    hidePaymentOptions = false,
    printClean = false,
    printBlank = false,
    hideOrganization = false,
  } = {},
) {
  const pageMargin = 43.2;
  const orderTableWidths = printClean
    ? CONTRACT_ORDER_CLEAN_TABLE_WIDTHS
    : CONTRACT_ORDER_TABLE_WIDTHS;
  const branding = getContractPdfBranding(organization, assets, { hideOrganization });
  const { borderColor, accentColor, textColor, lightFill, accentFill } = branding;
  // Derived from the brand colors: a darker accent for small text (readable at print
  // size), a soft fill for the client card, and light rules between table rows.
  const accentTextColor = mixHexColors(accentColor, "#000000", 0.22);
  const mutedColor = mixHexColors(textColor, "#ffffff", 0.4);
  const softFill = mixHexColors(lightFill, "#ffffff", 0.5);
  const ruleColor = mixHexColors(borderColor, "#ffffff", 0.45);
  const normalizedOrganization = normalizePdfOrganization(organization);
  const footerBrandName =
    normalizedOrganization === "nds"
      ? "NDS Trading"
      : normalizedOrganization === "kk"
        ? "Kurtina Kultura"
        : "LUXESHADE Curtains & Blinds";

  // Order details: no vertical rules, thin rules between lines, room headings that
  // stay attached to their first line.
  const orderTableLayout = {
    hLineWidth: (lineIndex, node) => {
      const body = node.table.body;
      if (lineIndex === 0 || lineIndex === 1) {
        return 0;
      }
      if (body[lineIndex - 1]?.[0]?.isRoomRow) {
        return 0;
      }
      return 0.5;
    },
    vLineWidth: () => 0,
    hLineColor: () => ruleColor,
    paddingLeft: () => 6,
    paddingRight: () => 6,
    paddingTop: (rowIndex, node) => (node.table.body[rowIndex]?.[0]?.isRoomRow ? 10 : 6),
    paddingBottom: (rowIndex, node) => (node.table.body[rowIndex]?.[0]?.isRoomRow ? 3 : 6),
  };
  // Totals box: one thin outline, grand total row filled with the accent.
  const totalsBoxLayout = {
    hLineWidth: (lineIndex, node) =>
      lineIndex === 0 || lineIndex === node.table.body.length ? CONTRACT_TABLE_LINE_WIDTH : 0,
    vLineWidth: (lineIndex, node) =>
      lineIndex === 0 || lineIndex === node.table.widths.length ? CONTRACT_TABLE_LINE_WIDTH : 0,
    hLineColor: () => borderColor,
    vLineColor: () => borderColor,
    paddingLeft: () => 12,
    paddingRight: () => 12,
    paddingTop: (rowIndex, node) => (rowIndex === node.table.body.length - 1 ? 9 : 5),
    paddingBottom: (rowIndex, node) => (rowIndex === node.table.body.length - 1 ? 9 : 5),
  };
  // QUOTATION title row: a single accent rule underneath.
  const headerRuleLayout = {
    hLineWidth: (lineIndex, node) => (lineIndex === node.table.body.length ? 1.2 : 0),
    vLineWidth: () => 0,
    hLineColor: () => accentColor,
    paddingLeft: () => 0,
    paddingRight: () => 0,
    paddingTop: () => 0,
    paddingBottom: () => 8,
  };
  // Client card: soft fill, no lines.
  const clientCardLayout = {
    hLineWidth: () => 0,
    vLineWidth: () => 0,
    fillColor: () => softFill,
    paddingLeft: () => 16,
    paddingRight: () => 16,
    paddingTop: (rowIndex) => (rowIndex === 0 ? 12 : 4),
    paddingBottom: (rowIndex, node) => (rowIndex === node.table.body.length - 1 ? 12 : 4),
  };
  // Payment schedule rows: label left, amount right, thin rule under each.
  const scheduleRowLayout = {
    hLineWidth: (lineIndex, node) => (lineIndex === node.table.body.length ? 0.5 : 0),
    vLineWidth: () => 0,
    hLineColor: () => ruleColor,
    paddingLeft: () => 0,
    paddingRight: () => 0,
    paddingTop: () => 6,
    paddingBottom: () => 6,
  };

  const buildClientCell = (label, value, { font } = {}) => ({
    stack: [
      { text: label, fontSize: 8, characterSpacing: 0.8, color: mutedColor },
      { text: value, fontSize: 10.5, margin: [0, 2, 0, 0], ...(font ? { font } : {}) },
    ],
  });
  const buildScheduleRow = (label, amount) => ({
    table: {
      widths: ["*", "auto"],
      body: [[
        { text: label, fontSize: 9.5 },
        { text: formatPdfPesoAmount(amount), font: "Roboto", fontSize: 10, bold: true },
      ]],
    },
    layout: scheduleRowLayout,
  });
  const clientContactLine =
    [contract.contactNumber, contract.emailAddress]
      .filter((value) => value && value !== "—")
      .join("   ·   ") || "—";
  const termsSectionLayout = {
    hLineWidth: (rowIndex, node) => (rowIndex === node.table.body.length ? 0.9 : 0),
    vLineWidth: () => 0,
    hLineColor: () => accentColor,
    paddingLeft: () => 10,
    paddingRight: () => 10,
    paddingTop: () => 5,
    paddingBottom: () => 5,
  };

  const orderDetailsTableNode = {
    table: {
      headerRows: 1,
      dontBreakRows: true,
      keepWithHeaderRows: 1,
      widths: orderTableWidths,
      body: buildContractPdfOrderTableBody(contract.lineItems, {
        headerFill: lightFill,
        printClean,
        accentTextColor,
        mutedColor,
      }),
    },
    layout: orderTableLayout,
  };

  // ---- Terms & acceptance page (one page: summary strip, two columns, signatures) ----
  // 8.4pt with 1.25 line height leaves room for Section 5 (Warranty) while keeping the
  // signature box on the same page for every payment option.
  const termsBodySize = 8.4;
  const representativeLabel = hideOrganization
    ? "Company representative"
    : `${normalizedOrganization === "nds" ? "NDS Trading" : normalizedOrganization === "kk" ? "Kurtina Kultura" : "LUXESHADE"} representative`;

  const termsText = (runs, extra = {}) => ({
    text: runs,
    fontSize: termsBodySize,
    lineHeight: 1.25,
    margin: [0, 0, 0, 4],
    ...extra,
  });
  const termsTitle = (title) => ({ text: title, decoration: "underline" });
  const termsEntry = (title, body) => termsText([termsTitle(title), `: ${body}`]);
  const termsAmount = (amount) => ({
    text: formatPdfPesoAmount(amount),
    font: "Roboto",
    bold: true,
    fontSize: 9.4,
  });
  const termsSection = (number, title, children, { topMargin = 0 } = {}) => ({
    stack: [
      {
        text: `${number} · ${title.toUpperCase()}`,
        fontSize: 9.2,
        characterSpacing: 0.6,
        color: accentTextColor,
        margin: [0, topMargin, 0, 5],
      },
      ...children,
    ],
  });
  // Each bank account is one bordered line (Bank · Account name · Account number), all in
  // Roboto so the name and digits read the same way throughout.
  const paymentAccountLayout = {
    hLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
    vLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
    hLineColor: () => borderColor,
    vLineColor: () => borderColor,
    paddingLeft: () => 7,
    paddingRight: () => 7,
    paddingTop: () => 4,
    paddingBottom: () => 4,
  };
  const buildPaymentAccountBox = (account) => ({
    table: {
      widths: ["*"],
      body: [[{
        text: [
          account.bank,
          " · ",
          account.name,
          " · ",
          { text: account.number, bold: true },
        ],
        font: "Roboto",
        fontSize: termsBodySize,
        lineHeight: 1.3,
      }]],
    },
    layout: paymentAccountLayout,
    margin: [0, 0, 0, 5],
  });
  const paymentOptionData = getContractPaymentOptionData(paymentOption);

  const termsHeader = {
    table: {
      widths: ["*", "auto"],
      body: [[
        { text: "TERMS OF CONTRACT", fontSize: 16, characterSpacing: 1.8 },
        hideOrganization
          ? { text: "" }
          : {
              text: [
                { text: "Client   ", fontSize: 9, color: mutedColor },
                { text: contract.clientName, font: "Roboto", fontSize: 9.5 },
              ],
              alignment: "right",
              margin: [0, 6, 0, 0],
            },
      ]],
    },
    layout: headerRuleLayout,
    margin: [0, 0, 0, 10],
  };

  // note: optional fine print under the value (smaller, muted), like "*Depends on brand".
  const buildGlanceCell = (label, value, note = "") => ({
    stack: [
      { text: label, fontSize: 7.5, characterSpacing: 0.7, color: accentTextColor },
      { text: value, fontSize: 8, margin: [0, 2, 0, 0] },
      ...(note ? [{ text: note, fontSize: 6, color: mutedColor, margin: [0, 1, 0, 0] }] : []),
    ],
  });
  const warranty = contract.warranty || { ...WARRANTY_DEFAULTS, showMotor: false };
  const schedule = contract.schedule || {
    leadTime: { from: SCHEDULE_DEFAULTS.leadTimeDays, to: SCHEDULE_DEFAULTS.leadTimeDaysTo },
    onSite: { from: SCHEDULE_DEFAULTS.onSiteDays, to: SCHEDULE_DEFAULTS.onSiteDaysTo },
  };
  const termsGlance = {
    table: {
      // A wider warranty tile keeps "Mechanism LIFETIME" / "Mechanism 10 YEARS" on one line.
      // Every tile must stay within two lines, or the signature box moves to a new page:
      // 96pt is the widest that still keeps CANCELLATION's "NON-REFUNDABLE" on one line.
      widths: ["*", "*", "*", "*", 96],
      body: [[
        buildGlanceCell(
          "PAYMENT",
          `${contract.downPaymentPercent}% down · ${contract.remainingPercent}% on install`,
        ),
        buildGlanceCell("LEAD TIME", formatScheduleDays(schedule.leadTime)),
        buildGlanceCell("ON-SITE WORK", formatScheduleDays(schedule.onSite)),
        buildGlanceCell("CANCELLATION", "Down payment\nNON-REFUNDABLE"),
        buildGlanceCell(
          "WARRANTY",
          buildWarrantyTileText(warranty),
          warranty.showMotor ? `*${WARRANTY_MOTOR_NOTE}` : "",
        ),
      ]],
    },
    layout: {
      hLineWidth: () => 0,
      // White rules between the five tiles read as gaps.
      vLineWidth: (lineIndex) => (lineIndex === 0 || lineIndex === 5 ? 0 : 6),
      vLineColor: () => "#ffffff",
      fillColor: () => softFill,
      paddingLeft: () => 9,
      paddingRight: () => 9,
      paddingTop: () => 7,
      paddingBottom: () => 7,
    },
    margin: [0, 0, 0, 12],
  };

  const termsColumns = {
    columns: [
      {
        width: "*",
        stack: [
          termsSection("1", "Payment Schedule and Conditions", [
            termsText([
              termsTitle(`Down Payment (${contract.downPaymentPercent}%)`),
              ": ",
              termsAmount(contract.downpayment),
              ". Payable upon signing or approval of the contract.",
            ]),
            termsText([
              termsTitle(`Final Payment (${contract.remainingPercent}%)`),
              ": ",
              termsAmount(contract.remainingBalance),
              ". Payable on the same day of installation or within 24 hours upon completion of work.",
            ]),
            ...(hidePaymentOptions
              ? []
              : [
                  termsText([termsTitle("Payment Options")], { margin: [0, 0, 0, 4] }),
                  ...(paymentOptionData.introRuns
                    ? [termsText(paymentOptionData.introRuns, { font: "Roboto", margin: [0, 0, 0, 4] })]
                    : []),
                  ...paymentOptionData.accounts.map(buildPaymentAccountBox),
                  ...buildContractPaymentNoteItems().map((item) => ({
                    ...item,
                    fontSize: termsBodySize,
                    lineHeight: 1.3,
                    margin: [0, 0, 0, 3],
                  })),
                ]),
          ]),
          termsSection(
            "2",
            "Work and Delivery Lead Time",
            [
              termsEntry(
                "Fabrication and Delivery",
                `Typically ${formatScheduleDaysInWords(schedule.leadTime)}, if fabric is available, from the date of down payment or from the clearing date for check payments. This lead time covers the production and preparation of materials.`,
              ),
              termsEntry(
                "Approximate Completion Time On-Site",
                // The default 1-7 keeps the small/big project wording; a custom range is
                // stated for this project.
                `${
                  isDefaultOnSiteSchedule(schedule.onSite)
                    ? "Generally 1 to 3 working days for small projects and 3 to 7 working days for big projects, depending on scope."
                    : `Approximately ${formatScheduleDaysInWords(schedule.onSite)} for this project, depending on scope.`
                } Actual time may vary due to building administration requirements, power scheduling, access limitations, or unforeseen events.`,
              ),
              termsEntry(
                "Cooperation with Building or Project Management",
                "The customer acknowledges that certain installation activities may require coordination with building management, such as permits, elevator scheduling, and access arrangements. Delays caused by building administration rules, weather, power interruptions, or similar external factors are beyond the supplier's control.",
              ),
            ],
            { topMargin: 8 },
          ),
        ],
      },
      {
        width: "*",
        stack: [
          termsSection("3", "Installation Work", [
            termsEntry(
              "Coverage of Installation",
              "The installation includes fabrication and assembly of the contracted items and proper placement in the customer's designated area. The supplier will only be responsible for connecting and installing components directly related to the agreed work.",
            ),
            termsEntry(
              "Exclusions",
              "Electrical wiring, water lines, sanitary connections, or structural modifications not stated in the contract are excluded unless otherwise agreed in writing. Plumbing or electrical work requiring specialized trades remains the responsibility of the customer or a separately engaged licensed professional.",
            ),
            termsEntry(
              "Building Permits and Approvals",
              "The supplier shall secure the necessary building permits and condo work permits required for installation. Any associated permit fees may be charged to the customer if not included in the initial quotation.",
            ),
            termsEntry(
              "Liability",
              "The supplier will not be held liable for damage or incidents caused by existing building conditions such as defective pipes, concealed wiring, or structural issues. Damage resulting from negligence or mishandling by supplier personnel will be addressed in accordance with applicable local laws or as otherwise agreed by both parties. Fragile or delicate items should be removed or secured by the customer before installation to avoid damage.",
            ),
          ]),
          termsSection(
            "4",
            "Customer Cancellation of Order",
            [
              termsEntry(
                "No Refund Policy",
                "Once a down payment has been made, it is strictly non-refundable under any circumstances after contract signing.",
              ),
            ],
            { topMargin: 8 },
          ),
          termsSection(
            "5",
            "Warranty",
            [
              // One line each: "Motor: 3–5 years (depends on Brand)" and
              // "Mechanism: Lifetime (tracks, roller tubes, chains & brackets)".
              ...(warranty.showMotor
                ? [
                    termsEntry(
                      "Motor",
                      `${formatWarrantyYears(warranty.motorYears, warranty.motorYearsTo)} (depends on Brand)`,
                    ),
                  ]
                : []),
              termsEntry(
                "Mechanism",
                `${
                  warranty.mechanismLifetime
                    ? "Lifetime"
                    : formatWarrantyYears(warranty.mechanismYears)
                } (tracks, roller tubes, chains & brackets)`,
              ),
            ],
            { topMargin: 8 },
          ),
        ],
      },
    ],
    columnGap: 24,
  };

  const buildSignatureLine = (label) => ({
    width: "*",
    stack: [
      { text: "", margin: [0, 0, 0, 12] },
      {
        canvas: [{
          type: "line",
          x1: 0,
          y1: 0,
          x2: 148,
          y2: 0,
          lineWidth: 0.8,
          lineColor: textColor,
        }],
      },
      { text: label, fontSize: 8.5, color: mutedColor, margin: [0, 5, 0, 0] },
    ],
  });
  const termsAcceptance = {
    unbreakable: true,
    margin: [0, 12, 0, 0],
    table: {
      widths: ["*"],
      body: [[{
        stack: [
          {
            text: "By signing below, the client accepts this quotation and the terms above.",
            fontSize: 9.5,
            margin: [0, 0, 0, 6],
          },
          {
            columns: [
              buildSignatureLine("Client signature over printed name"),
              buildSignatureLine("Date signed"),
              buildSignatureLine(representativeLabel),
            ],
            columnGap: 18,
          },
        ],
      }]],
    },
    layout: {
      hLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
      vLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
      hLineColor: () => borderColor,
      vLineColor: () => borderColor,
      paddingLeft: () => 14,
      paddingRight: () => 14,
      paddingTop: () => 10,
      paddingBottom: () => 10,
    },
  };

  // Cover page (page 1 of the normal export only): logo centered a little above the
  // middle, client block in the lower right. Page numbers start after it.
  const showCoverPage =
    !printClean && !printBlank && !hideOrganization && Boolean(branding.logoDataUrl);
  const coverPageCount = showCoverPage ? 1 : 0;

  const contractPdfDefinition = {
    pageSize: "LETTER",
    pageMargins: [pageMargin, pageMargin, pageMargin, pageMargin],
    footer: printBlank
      ? undefined
      : (currentPage, pageCount) => (showCoverPage && currentPage === 1 ? null : {
        margin: [pageMargin, 8, pageMargin, 0],
        stack: [
          ...(hideOrganization
            ? []
            : [{
              canvas: [{
                type: "line",
                x1: 0,
                y1: 0,
                x2: 612 - pageMargin * 2,
                y2: 0,
                lineWidth: 0.5,
                lineColor: ruleColor,
              }],
              margin: [0, 0, 0, 6],
            }]),
          {
            columns: [
              {
                width: "*",
                text: hideOrganization ? "" : footerBrandName,
                fontSize: 8.5,
                color: mutedColor,
              },
              {
                width: "auto",
                text: `Page ${currentPage - coverPageCount} of ${pageCount - coverPageCount}`,
                fontSize: 9,
                color: accentTextColor,
                alignment: "right",
              },
            ],
          },
        ],
      }),
    defaultStyle: {
      font: "TenorSans",
      fontSize: 10,
      color: textColor,
      lineHeight: 1.25,
    },
    content: [
      ...(showCoverPage
        ? buildContractPdfCoverPage(contract, branding, {
            accentTextColor,
            mutedColor,
            borderColor,
          })
        : []),
      {
        stack: [
          ...(branding.logoDataUrl
            ? [{
              image: branding.logoDataUrl,
              width: branding.logoWidth,
              height: branding.logoHeight,
              alignment: "center",
              margin: [0, 0, 0, 10],
            }]
            : []),
          ...(hideOrganization
            ? []
            : [
          {
            table: {
              widths: ["*", "auto"],
              body: [[
                { text: "QUOTATION", fontSize: 20, characterSpacing: 2.4 },
                {
                  text: [
                    { text: "Date   ", fontSize: 9, color: mutedColor },
                    { text: contract.quoteDate, font: "Roboto", fontSize: 10 },
                  ],
                  alignment: "right",
                  margin: [0, 9, 0, 0],
                },
              ]],
            },
            layout: headerRuleLayout,
            margin: [0, 6, 0, 14],
          },
          {
            table: {
              widths: ["*", "*"],
              body: [
                [
                  buildClientCell("CLIENT", contract.clientName),
                  buildClientCell("PROJECT ADDRESS", contract.clientAddress),
                ],
                [
                  buildClientCell("CONTACT", clientContactLine, { font: "Roboto" }),
                  buildClientCell(
                    String(contract.projectProfessionalLabel || "").toUpperCase(),
                    contract.projectArchitect,
                  ),
                ],
              ],
            },
            layout: clientCardLayout,
          },
            ]),
          ...(contract.notes && !printBlank && !hideOrganization
            ? [
                {
                  stack: [
                    { text: "Notes", margin: [0, 0, 0, 4] },
                    {
                      text: contract.notes,
                      margin: [0, 0, 0, 0],
                    },
                  ],
                  margin: [0, 4, 0, 0],
                },
              ]
            : []),
          ...(printBlank
            ? []
            : [
          ...(hideOrganization
            ? []
            : [{
            text: "ORDER DETAILS",
            fontSize: 9,
            characterSpacing: 1.2,
            color: accentTextColor,
            alignment: printClean ? "center" : "left",
            margin: [0, 18, 0, 6],
          }]),
          {
            ...orderDetailsTableNode,
            ...(hideOrganization ? { margin: [0, 4, 0, 0] } : {}),
          },
          ...(printClean
            ? []
            : [{
            stack: [
              {
                columns: [
                  {
                    width: "*",
                    stack: [
                      {
                        text: "PAYMENT SCHEDULE",
                        fontSize: 9,
                        characterSpacing: 1.2,
                        color: accentTextColor,
                        margin: [0, 0, 0, 4],
                      },
                      buildScheduleRow(
                        `${contract.downPaymentPercent}% down payment, upon signing`,
                        contract.downpayment,
                      ),
                      buildScheduleRow(
                        `${contract.remainingPercent}% balance, on installation day`,
                        contract.remainingBalance,
                      ),
                      {
                        text: hidePaymentOptions
                          ? "The full terms follow in the Terms of Contract."
                          : "Bank details and the full terms follow in the Terms of Contract.",
                        color: mutedColor,
                        fontSize: 9,
                        lineHeight: 1.3,
                        margin: [0, 8, 0, 0],
                      },
                    ],
                  },
                  {
                    width: CONTRACT_TOTALS_BOX_WIDTH,
                    table: {
                      widths: ["*", "auto"],
                      body: (() => {
                        const buildTotalsRow = (
                          label,
                          value,
                          { isTotal = false, isCheckpoint = false } = {},
                        ) => {
                          const rowFill = isTotal ? accentFill : isCheckpoint ? lightFill : null;
                          return [
                            {
                              text: label,
                              fontSize: isTotal ? 11.5 : 10,
                              ...(rowFill ? { fillColor: rowFill } : {}),
                            },
                            {
                              text: value,
                              font: "Roboto",
                              alignment: "right",
                              fontSize: isTotal ? 14 : 10,
                              ...(isTotal ? { bold: true } : {}),
                              ...(rowFill ? { fillColor: rowFill } : {}),
                            },
                          ];
                        };
                        // Deductions get a leading minus sign (U+2212) so they read as subtractions.
                        const formatDeduction = (amount) => `−${formatPdfPesoAmount(amount)}`;
                        // Free services keep their list price, with a bold accent-colored (FREE) tag.
                        const formatServiceValue = (service) =>
                          service.isFree
                            ? [
                                formatPdfPesoAmount(service.amount),
                                { text: " (FREE)", bold: true, color: accentTextColor },
                              ]
                            : formatPdfPesoAmount(service.amount);

                        // Layout: Sub Total (measurements) → services at list price → Total
                        // → Discount (discount field + free services) → Grand Total.
                        const services = [
                          ["Delivery", contract.deliveryAmount, contract.deliveryIsFree],
                          ["Installation", contract.installationAmount, contract.installationIsFree],
                          ["Steam", contract.steamAmount, contract.steamIsFree],
                        ]
                          .map(([label, amount, isFree]) => ({
                            label,
                            amount: Number(amount) || 0,
                            isFree: Boolean(isFree),
                          }))
                          .filter((service) => service.amount > 0);

                        const paidServicesTotal = services
                          .filter((service) => !service.isFree)
                          .reduce((sum, service) => sum + service.amount, 0);
                        const allServicesTotal = services.reduce(
                          (sum, service) => sum + service.amount,
                          0,
                        );
                        const measurementsSubtotal = contract.subtotal - paidServicesTotal;
                        const grossTotal = measurementsSubtotal + allServicesTotal;

                        const rows = [
                          buildTotalsRow("Sub Total", formatPdfPesoAmount(measurementsSubtotal)),
                        ];

                        services.forEach((service) => {
                          rows.push(
                            buildTotalsRow(service.label, formatServiceValue(service)),
                          );
                        });

                        if (services.length) {
                          rows.push(
                            buildTotalsRow("Total", formatPdfPesoAmount(grossTotal), {
                              isCheckpoint: true,
                            }),
                          );
                        }

                        const discountAmount =
                          contract.hasDiscount && Number(contract.discountAmount) > 0
                            ? Number(contract.discountAmount)
                            : 0;
                        // One Discount row covers every deduction: the discount field plus
                        // free services (already marked (FREE) above).
                        const freeServicesTotal = allServicesTotal - paidServicesTotal;
                        const allDiscounts = discountAmount + freeServicesTotal;
                        if (allDiscounts > 0) {
                          // The % suffix only describes the row when nothing else is folded in.
                          const discountSuffix =
                            freeServicesTotal === 0 &&
                            contract.discountType === "percent" &&
                            Number(contract.discountPercent) > 0
                              ? ` (${Number(contract.discountPercent)}%)`
                              : "";
                          rows.push(
                            buildTotalsRow(`Discount${discountSuffix}`, formatDeduction(allDiscounts)),
                          );
                        }

                        rows.push(
                          buildTotalsRow("Grand Total", formatPdfPesoAmount(contract.finalTotal), {
                            isTotal: true,
                          }),
                        );

                        return rows;
                      })(),
                    },
                    layout: totalsBoxLayout,
                  },
                ],
                columnGap: 24,
              },
            ],
            id: "contract-totals-block",
            unbreakable: true,
            margin: [0, 16, 0, 0],
          }]),
          ...(contract.disclaimerText
            ? [
                {
                  // Same look as the Terms of Contract sections: shaded heading bar
                  // with an accent underline, then body paragraphs in the body style.
                  stack: [
                    {
                      table: {
                        widths: ["*"],
                        body: [[{
                          text: "DISCLAIMER",
                          bold: true,
                          fontSize: 11,
                          characterSpacing: 0.2,
                          color: textColor,
                          fillColor: lightFill,
                        }]],
                      },
                      layout: termsSectionLayout,
                      margin: [0, 0, 0, 10],
                    },
                    ...parseDisclaimerBlocks(contract.disclaimerText).map((block) =>
                      block.type === "list"
                        ? {
                            ul: block.items.map((runs) => ({
                              text: buildPdfDisclaimerRuns(runs),
                              margin: [0, 0, 0, 3],
                            })),
                            color: textColor,
                            markerColor: accentColor,
                            margin: [14, 0, 10, 5],
                          }
                        : {
                            text: buildPdfDisclaimerRuns(block.runs),
                            color: textColor,
                            alignment: "justify",
                            margin: [10, 0, 10, 5],
                          },
                    ),
                  ],
                  margin: [0, 18, 0, 22],
                  unbreakable: true,
                },
              ]
            : []),
            ]),
        ],
      },
      ...(printClean || printBlank
        ? []
        : [
      {
        id: "contract-terms-start",
        pageBreak: "before",
        stack: [termsHeader, termsGlance, termsColumns, termsAcceptance],
      },
      ]),
    ],
  };

  if (branding.logoDataUrl) {
    contractPdfDefinition.background = (currentPage, pageSize) => {
      const safePageWidth = pageSize?.width || 612;
      const safePageHeight = pageSize?.height || 792;
      // The cover gets a thin border instead of the watermark.
      if (showCoverPage && currentPage === 1) {
        return {
          canvas: [{
            type: "rect",
            x: 18,
            y: 18,
            w: safePageWidth - 36,
            h: safePageHeight - 36,
            lineWidth: 0.6,
            lineColor: borderColor,
          }],
        };
      }
      return {
        image: branding.logoDataUrl,
        width: branding.watermarkWidth,
        height: branding.watermarkHeight,
        opacity: branding.watermarkOpacity,
        absolutePosition: {
          x: (safePageWidth - branding.watermarkWidth) / 2,
          y: (safePageHeight - branding.watermarkHeight) / 2,
        },
      };
    };
  }

  return contractPdfDefinition;
}

// Contract cover page (layout C): logo centered with its middle at 40% of the page height,
// client block ("PREPARED FOR", name, accent rule, address, date) right-aligned in the
// lower third, "QUOTATION & CONTRACT" at the bottom left. Absolutely positioned, then a
// page break so the quote starts on page 2.
function buildContractPdfCoverPage(contract, branding, { accentTextColor, mutedColor }) {
  const pageWidth = 612;
  const pageHeight = 792;
  const sideMargin = 72;
  const contractPageMargin = 43.2;
  const logoWidth = 230;
  const logoHeight = branding.logoWidth
    ? (branding.logoHeight * logoWidth) / branding.logoWidth
    : 0;
  const clientName = String(contract.clientName || "").replace(/\s+/g, " ").trim();
  const address = contract.clientAddress && contract.clientAddress !== "—" ? contract.clientAddress : "";
  const accentRule = {
    width: 60,
    canvas: [{
      type: "line",
      x1: 0,
      y1: 0,
      x2: 60,
      y2: 0,
      lineWidth: 0.8,
      lineColor: branding.accentColor,
    }],
  };

  return [
    {
      image: branding.logoDataUrl,
      width: logoWidth,
      height: logoHeight,
      absolutePosition: {
        x: (pageWidth - logoWidth) / 2,
        y: pageHeight * 0.4 - logoHeight / 2,
      },
    },
    {
      absolutePosition: { x: sideMargin, y: pageHeight * 0.7 },
      // Absolutely positioned blocks run to the contract's 43.2pt page margin; the empty
      // right column pulls the right edge in to 72pt, matching "QUOTATION & CONTRACT".
      columns: [
        {
          width: "*",
          stack: [
            {
              text: "PREPARED FOR",
              fontSize: 8,
              characterSpacing: 2.4,
              color: accentTextColor,
              alignment: "right",
            },
            {
              text: clientName.toUpperCase(),
              fontSize: 22,
              characterSpacing: 2.2,
              lineHeight: 1.1,
              alignment: "right",
              margin: [0, 8, 0, 10],
            },
            { columns: [{ width: "*", text: "" }, accentRule] },
            ...(address
              ? [{ text: address, fontSize: 10, color: mutedColor, alignment: "right", margin: [0, 10, 0, 2] }]
              : [{ text: "", margin: [0, 8, 0, 0] }]),
            ...(contract.quoteDate
              ? [{ text: contract.quoteDate, fontSize: 10, color: mutedColor, alignment: "right" }]
              : []),
          ],
        },
        { width: sideMargin - contractPageMargin, text: "" },
      ],
    },
    {
      absolutePosition: { x: sideMargin, y: pageHeight - 56 },
      text: "QUOTATION & CONTRACT",
      fontSize: 8,
      characterSpacing: 2,
      color: mutedColor,
    },
    { text: "", pageBreak: "after" },
  ];
}

function buildContractPdfOrderTableBody(
  lineItems,
  {
    headerFill,
    printClean = false,
    accentTextColor = "#000000",
    mutedColor = "#6b6158",
  } = {},
) {
  const columnCount = printClean ? 5 : 6;

  // Column labels and the values under them are centered; room headings
  // (spanning rows) stay left-aligned.
  const buildHeaderCell = (text) => ({
    text,
    fillColor: headerFill,
    alignment: "center",
    fontSize: 8,
    characterSpacing: 0.9,
  });

  const headerRow = [
    buildHeaderCell("AREA"),
    buildHeaderCell("TYPE"),
    buildHeaderCell("CONTROL"),
    buildHeaderCell("W × H (MM)"),
    buildHeaderCell("SQFT"),
  ];
  if (!printClean) {
    headerRow.push(buildHeaderCell("AMOUNT"));
  }

  const body = [headerRow];

  // A row whose first cell spans the whole table (room headings).
  const buildSpanningRow = (cell) => {
    const row = [{ ...cell, colSpan: columnCount }];
    for (let spanIndex = 1; spanIndex < columnCount; spanIndex += 1) {
      row.push({});
    }
    return row;
  };

  const stripMm = (value) => String(value ?? "").replace(/\s*mm$/i, "");
  const formatSize = (item) =>
    item.width === "—" || item.height === "—"
      ? "—"
      : `${stripMm(item.width)} × ${stripMm(item.height)}`;

  let previousRoom = "";

  for (let index = 0; index < lineItems.length; index += 1) {
    const item = lineItems[index];

    // Note rows are internal to the quote builder and never print.
    if (item.isNote) {
      continue;
    }

    if (item.room && item.room !== previousRoom) {
      body.push(
        buildSpanningRow({
          text: item.room,
          isRoomRow: true,
          fontSize: 9,
          characterSpacing: 0.9,
          color: accentTextColor,
        }),
      );
    }

    previousRoom = item.room || previousRoom;

    // The material code, when there is one, sits under the type in small gray text.
    const materialCode =
      item.materialCode && item.materialCode !== "—" ? item.materialCode : "";
    const typeCell = materialCode
      ? {
          stack: [
            { text: item.type, fontSize: 9.5, alignment: "center" },
            {
              text: materialCode,
              fontSize: 8,
              color: mutedColor,
              alignment: "center",
              margin: [0, 1, 0, 0],
            },
          ],
        }
      : { text: item.type, fontSize: 9.5, alignment: "center" };

    const dataRow = [
      { text: item.label || "—", fontSize: 9.5, alignment: "center" },
      typeCell,
      { text: item.control, fontSize: 9.5, alignment: "center" },
      { text: formatSize(item), font: "Roboto", alignment: "center", fontSize: 9.5 },
      { text: item.sqft, font: "Roboto", alignment: "center", fontSize: 9.5 },
    ];
    if (!printClean) {
      dataRow.push({
        text: item.isFree
          ? [
              { text: formatPdfPesoAmount(item.srp) },
              { text: " (FREE)", bold: true, color: accentTextColor },
            ]
          : formatPdfPesoAmount(item.srp),
        font: "Roboto",
        alignment: "center",
        fontSize: 9.5,
      });
    }
    body.push(dataRow);
  }

  return body;
}

async function handleAcknowledgementReceipt({ blank = false } = {}) {
  syncQuoteMetaFromInputs();
  // The blank receipt is a form to fill in by hand: it needs no quote data, so
  // it skips validation and works even with no quote open.
  if (!blank) {
    const validation = validateQuoteForSave();
    if (!validation.ok) {
      reportQuoteValidationFailure(validation);
      return;
    }
  }

  const pdfMake = window.pdfMake;
  if (!pdfMake?.createPdf) {
    const message =
      "PDF export library did not load. Refresh the page and try again.";
    setQuoteStatus(message, true);
    showAppMessage(message);
    return;
  }

  registerPdfFonts(pdfMake);

  runtime.acknowledgementReceiptBusy = blank ? "blank" : "filled";
  renderQuoteWorkspace();
  setQuoteStatus("Preparing acknowledgement receipt (1/3)...");

  const popupWindow = window.open("", "_blank");

  try {
    setQuoteStatus("Loading PDF assets (2/3)...");
    const contract = blank ? buildBlankReceiptData() : buildContractPreviewData();
    const assets = await loadContractPdfAssets();
    setQuoteStatus("Rendering receipt (3/3)...");
    const documentDefinition = buildAcknowledgementReceiptPdfDefinition(
      contract,
      assets,
      {
        organization: state.pdfOrganization,
        hideOrganization: state.pdfHideOrganization,
        blank,
      },
    );
    const pdfBlob = await getPdfBlob(pdfMake.createPdf(documentDefinition));
    const pdfUrl = URL.createObjectURL(pdfBlob);
    const fileName = buildAcknowledgementReceiptFileName(
      contract,
      state.pdfOrganization,
      { hideOrganization: state.pdfHideOrganization, blank },
    );

    if (openPdfPreviewWindow(popupWindow, pdfUrl, fileName)) {
      popupWindow.focus();
      setQuoteStatus(
        "Acknowledgement receipt opened in a new tab. Use Download PDF to save it with the correct filename.",
      );
    } else {
      triggerPdfDownload(pdfUrl, fileName);
      setQuoteStatus(
        popupWindow
          ? "Acknowledgement receipt downloaded."
          : "Popup blocked by browser. Acknowledgement receipt downloaded instead.",
      );
    }

    schedulePdfUrlCleanup(pdfUrl, popupWindow);
  } catch (error) {
    console.error(error);
    if (popupWindow && !popupWindow.closed) {
      popupWindow.close();
    }
    const details = error?.message ? `\n\nDetails: ${error.message}` : "";
    const message = `Could not generate the acknowledgement receipt.${details}\n\nTry refreshing the page, then try again. If the issue persists, confirm you're signed in and that your internet connection is stable.`;
    setQuoteStatus(message, true);
    showAppMessage(message);
  } finally {
    runtime.acknowledgementReceiptBusy = false;
    renderQuoteWorkspace();
  }
}

// Only the payment split carries over from an open quote (50/50 otherwise);
// every client, date and amount field is left blank to write in by hand.
function buildBlankReceiptData() {
  const downPaymentPercent = getDownPaymentPercent();
  return {
    clientName: "",
    downPaymentPercent,
    remainingPercent: 100 - downPaymentPercent,
  };
}

function buildAcknowledgementReceiptFileName(
  contract,
  organization = "luxe",
  { hideOrganization = false, blank = false } = {},
) {
  const clientName = contract.clientName.replace(/\s+/g, " ").trim();
  const receiptName = blank ? "Blank Acknowledgement Receipt" : "Acknowledgement Receipt";
  const prefix = hideOrganization
    ? receiptName
    : (() => {
      const orgPrefix =
        organization === "nds"
          ? "NDS"
          : organization === "kk"
            ? "KK"
            : "LUXESHADE";
      return `${orgPrefix} ${receiptName}`;
    })();
  const rawName = clientName ? `${prefix} - ${clientName}` : prefix;

  const safeName = rawName
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "")
    .replace(/\s+/g, " ")
    .trim();

  return `${safeName || prefix}.pdf`;
}

// Receipt header logo relative to the quote's (110pt wide → about 84pt).
const RECEIPT_LOGO_SCALE = 0.76;

function buildAcknowledgementReceiptPdfDefinition(
  contract,
  assets,
  { organization = "luxe", hideOrganization = false, blank = false } = {},
) {
  // Same visual language as the Quotation PDF (buildContractPdfDefinition): title row
  // with an accent rule, soft-filled client card, small accent section labels, thin
  // outlined boxes, muted labels under signature lines, and the brand footer.
  const pageMargin = 43.2;
  const branding = getContractPdfBranding(organization, assets, { hideOrganization });
  const { borderColor, accentColor, textColor, lightFill, accentFill } = branding;
  const accentTextColor = mixHexColors(accentColor, "#000000", 0.22);
  const mutedColor = mixHexColors(textColor, "#ffffff", 0.4);
  const softFill = mixHexColors(lightFill, "#ffffff", 0.5);
  const ruleColor = mixHexColors(borderColor, "#ffffff", 0.45);
  const normalizedOrganization = normalizePdfOrganization(organization);
  const brandShortName =
    normalizedOrganization === "nds"
      ? "NDS Trading"
      : normalizedOrganization === "kk"
        ? "Kurtina Kultura"
        : "LUXESHADE";
  const footerBrandName =
    normalizedOrganization === "nds" || normalizedOrganization === "kk"
      ? brandShortName
      : "LUXESHADE Curtains & Blinds";
  const representativeLabel = hideOrganization
    ? "Received by (company representative)"
    : `Received by (${brandShortName} representative)`;

  const headerRuleLayout = {
    hLineWidth: (lineIndex, node) => (lineIndex === node.table.body.length ? 1.2 : 0),
    vLineWidth: () => 0,
    hLineColor: () => accentColor,
    paddingLeft: () => 0,
    paddingRight: () => 0,
    paddingTop: () => 0,
    paddingBottom: () => 8,
  };
  const clientCardLayout = {
    hLineWidth: () => 0,
    vLineWidth: () => 0,
    fillColor: () => softFill,
    paddingLeft: () => 16,
    paddingRight: () => 16,
    paddingTop: (rowIndex) => (rowIndex === 0 ? 12 : 4),
    paddingBottom: (rowIndex, node) => (rowIndex === node.table.body.length - 1 ? 12 : 4),
  };
  const outlinedBoxLayout = {
    hLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
    vLineWidth: () => CONTRACT_TABLE_LINE_WIDTH,
    hLineColor: () => borderColor,
    vLineColor: () => borderColor,
    paddingLeft: () => 14,
    paddingRight: () => 14,
    paddingTop: () => 9,
    paddingBottom: () => 9,
  };
  // A blank line to write on, with its muted label underneath (like the quote's
  // signature lines). The line stretches to the column width.
  const writeLineLayout = {
    hLineWidth: (lineIndex, node) => (lineIndex === node.table.body.length ? 0.8 : 0),
    vLineWidth: () => 0,
    hLineColor: () => textColor,
    paddingLeft: () => 0,
    paddingRight: () => 0,
    paddingTop: () => 0,
    paddingBottom: () => 0,
  };

  const sectionLabel = (text, extra = {}) => ({
    text,
    fontSize: 9,
    characterSpacing: 1.2,
    color: accentTextColor,
    margin: [0, 0, 0, 4],
    ...extra,
  });
  // Blank receipt: a ruled line to write on in place of a value. topGap leaves
  // room for handwriting above the line.
  const buildBlankLine = ({ topGap = 14, prefix = "" } = {}) => {
    const line = {
      table: {
        widths: ["*"],
        body: [[{ text: " ", fontSize: 2, lineHeight: 1, margin: [0, topGap, 0, 0] }]],
      },
      layout: writeLineLayout,
    };
    if (!prefix) {
      return line;
    }
    return {
      columns: [
        {
          width: "auto",
          text: prefix,
          font: "Roboto",
          bold: true,
          fontSize: 12,
          margin: [0, topGap - 10, 4, 0],
        },
        { width: "*", stack: [line] },
      ],
    };
  };
  const buildClientCell = (label, value, { font } = {}) => ({
    stack: [
      { text: label, fontSize: 8, characterSpacing: 0.8, color: mutedColor },
      blank
        ? { ...buildBlankLine({ topGap: 14 }), margin: [0, 2, 0, 0] }
        : { text: value, fontSize: 10.5, margin: [0, 2, 0, 0], ...(font ? { font } : {}) },
    ],
  });
  const buildSummaryTile = (label, amount, note, { fillColor } = {}) => ({
    stack: [
      { text: label, fontSize: 7.5, characterSpacing: 0.7, color: accentTextColor },
      blank
        ? { ...buildBlankLine({ topGap: 16, prefix: "\u20B1" }), margin: [0, 3, 0, 0] }
        : {
          text: formatPdfPesoAmount(amount),
          font: "Roboto",
          bold: true,
          fontSize: 12,
          margin: [0, 3, 0, 0],
        },
      { text: note, fontSize: 7.5, color: mutedColor, margin: [0, 1, 0, 0] },
    ],
    ...(fillColor ? { fillColor } : {}),
  });
  const buildWriteLine = (label, { topGap = 15 } = {}) => ({
    width: "*",
    stack: [
      {
        table: {
          widths: ["*"],
          body: [[{ text: " ", fontSize: 2, lineHeight: 1, margin: [0, topGap, 0, 0] }]],
        },
        layout: writeLineLayout,
      },
      { text: label, fontSize: 8, color: mutedColor, margin: [0, 4, 0, 0] },
    ],
  });

  const clientContactLine =
    [contract.contactNumber, contract.emailAddress]
      .filter((value) => value && value !== "—")
      .join("   ·   ") || "—";

  const buildPaymentReceiptBlock = ({ number, title, amount, descriptor }) => ({
    unbreakable: true,
    margin: [0, 0, 0, 10],
    table: {
      widths: ["*"],
      body: [[{
        stack: [
          {
            columns: [
              {
                width: "*",
                text: `${number} · ${title.toUpperCase()}`,
                fontSize: 9.2,
                characterSpacing: 0.6,
                color: accentTextColor,
                margin: [0, 6, 0, 0],
              },
              {
                width: "auto",
                table: {
                  // Blank: a fixed-width filled box with just the peso sign, room
                  // to write the amount in.
                  ...(blank ? { widths: [120] } : {}),
                  body: [[{
                    text: blank ? "\u20B1" : formatPdfPesoAmount(amount),
                    font: "Roboto",
                    bold: true,
                    fontSize: 13,
                    alignment: blank ? "left" : "right",
                    fillColor: accentFill,
                  }]],
                },
                layout: {
                  hLineWidth: () => 0,
                  vLineWidth: () => 0,
                  paddingLeft: () => 10,
                  paddingRight: () => 10,
                  paddingTop: () => 5,
                  paddingBottom: () => 5,
                },
              },
            ],
            columnGap: 12,
            margin: [0, 0, 0, 8],
          },
          {
            text: [
              "Received from ",
              blank
                ? { text: "_".repeat(36), color: mutedColor }
                : { text: contract.clientName, font: "Roboto", bold: true },
              " the amount above as the ",
              { text: descriptor, bold: true },
              // The project address is in the client card above; repeating it here
              // can wrap long addresses and push the second receipt to a new page.
              " for this project.",
            ],
            fontSize: 9.5,
            lineHeight: 1.35,
            margin: [0, 0, 0, 2],
          },
          {
            columns: [
              buildWriteLine("Date received"),
              buildWriteLine("Payment method"),
              buildWriteLine("Reference no."),
              buildWriteLine("Notes"),
            ],
            columnGap: 14,
          },
          {
            columns: [
              buildWriteLine(representativeLabel, { topGap: 22 }),
              buildWriteLine("Acknowledged by (client signature over printed name)", {
                topGap: 22,
              }),
            ],
            columnGap: 28,
          },
        ],
      }]],
    },
    layout: outlinedBoxLayout,
  });

  const receiptPdfDefinition = {
    pageSize: "LETTER",
    pageMargins: [pageMargin, pageMargin, pageMargin, pageMargin],
    footer: (currentPage, pageCount) => ({
      margin: [pageMargin, 8, pageMargin, 0],
      stack: [
        ...(hideOrganization
          ? []
          : [{
            canvas: [{
              type: "line",
              x1: 0,
              y1: 0,
              x2: 612 - pageMargin * 2,
              y2: 0,
              lineWidth: 0.5,
              lineColor: ruleColor,
            }],
            margin: [0, 0, 0, 6],
          }]),
        {
          columns: [
            {
              width: "*",
              text: hideOrganization ? "" : footerBrandName,
              fontSize: 8.5,
              color: mutedColor,
            },
            {
              width: "auto",
              text: `Page ${currentPage} of ${pageCount}`,
              fontSize: 9,
              color: accentTextColor,
              alignment: "right",
            },
          ],
        },
      ],
    }),
    defaultStyle: {
      font: "TenorSans",
      fontSize: 10,
      color: textColor,
      lineHeight: 1.25,
    },
    content: [
      // The logo is a little smaller than on the quote so both receipts stay on one
      // page even with a long client name and a three-line address.
      ...(branding.logoDataUrl
        ? [{
          image: branding.logoDataUrl,
          width: Math.round(branding.logoWidth * RECEIPT_LOGO_SCALE),
          height: Math.round(branding.logoHeight * RECEIPT_LOGO_SCALE),
          alignment: "center",
          margin: [0, 0, 0, 8],
        }]
        : []),
      {
        table: {
          widths: ["*", "auto"],
          body: [[
            { text: "ACKNOWLEDGEMENT RECEIPT", fontSize: 18, characterSpacing: 2.2 },
            {
              text: [
                { text: "Date   ", fontSize: 9, color: mutedColor },
                blank
                  ? { text: "_".repeat(16), fontSize: 10, color: mutedColor }
                  : { text: contract.quoteDate, font: "Roboto", fontSize: 10 },
              ],
              alignment: "right",
              margin: [0, 7, 0, 0],
            },
          ]],
        },
        layout: headerRuleLayout,
        margin: [0, 4, 0, 12],
      },
      {
        table: {
          widths: ["*", "*"],
          body: [
            [
              buildClientCell("CLIENT", contract.clientName),
              buildClientCell("PROJECT ADDRESS", contract.clientAddress),
            ],
            [
              buildClientCell("CONTACT", clientContactLine, { font: "Roboto" }),
              buildClientCell(
                blank
                  ? "ARCHITECT / INTERIOR DESIGNER"
                  : String(contract.projectProfessionalLabel || "").toUpperCase(),
                contract.projectArchitect,
              ),
            ],
          ],
        },
        layout: clientCardLayout,
      },
      sectionLabel("PAYMENT SUMMARY", { margin: [0, 12, 0, 6] }),
      {
        // Three tiles like the quote's Terms "at a glance" strip; white rules read as
        // gaps, and the contract total tile carries the accent fill.
        table: {
          widths: ["*", "*", "*"],
          body: [[
            buildSummaryTile(
              `${contract.downPaymentPercent}% DOWN PAYMENT`,
              contract.downpayment,
              "Upon signing",
            ),
            buildSummaryTile(
              `${contract.remainingPercent}% BALANCE`,
              contract.remainingBalance,
              "On installation day",
            ),
            buildSummaryTile("CONTRACT TOTAL", contract.finalTotal, "Grand total", {
              fillColor: accentFill,
            }),
          ]],
        },
        layout: {
          hLineWidth: () => 0,
          vLineWidth: (lineIndex) => (lineIndex === 0 || lineIndex === 3 ? 0 : 6),
          vLineColor: () => "#ffffff",
          fillColor: () => softFill,
          paddingLeft: () => 12,
          paddingRight: () => 12,
          paddingTop: () => 8,
          paddingBottom: () => 8,
        },
      },
      sectionLabel("ACKNOWLEDGEMENT OF PAYMENTS", { margin: [0, 14, 0, 8] }),
      buildPaymentReceiptBlock({
        number: "1",
        title: `${contract.downPaymentPercent}% Down Payment`,
        amount: contract.downpayment,
        descriptor: `${contract.downPaymentPercent}% down payment`,
      }),
      buildPaymentReceiptBlock({
        number: "2",
        title: `${contract.remainingPercent}% Final Payment`,
        amount: contract.remainingBalance,
        descriptor: `${contract.remainingPercent}% final payment`,
      }),
    ],
  };

  if (branding.logoDataUrl) {
    receiptPdfDefinition.background = (currentPage, pageSize) => {
      const safePageWidth = pageSize?.width || 612;
      const safePageHeight = pageSize?.height || 792;
      return {
        image: branding.logoDataUrl,
        width: branding.watermarkWidth,
        height: branding.watermarkHeight,
        opacity: branding.watermarkOpacity,
        absolutePosition: {
          x: (safePageWidth - branding.watermarkWidth) / 2,
          y: (safePageHeight - branding.watermarkHeight) / 2,
        },
      };
    };
  }

  return receiptPdfDefinition;
}

function formatContractDate(value) {
  const fallbackDate = new Date();

  if (!value) {
    return contractDateFormatter.format(fallbackDate);
  }

  const parsedDate = new Date(`${value}T00:00:00`);
  if (Number.isNaN(parsedDate.getTime())) {
    return contractDateFormatter.format(fallbackDate);
  }

  return contractDateFormatter.format(parsedDate);
}

function getPdfOrganizationLabel() {
  const brand = normalizePdfOrganization(state.pdfOrganization);
  if (brand === "nds") {
    return "NDS Trading";
  }
  if (brand === "kk") {
    return "Kurtina Kultura";
  }
  return "LUXESHADE";
}

function getQuoteSelectColumns() {
  const columns = supportsProjectProfessionalRoleColumn
    ? [...QUOTE_SELECT_COLUMN_LIST]
    : QUOTE_SELECT_COLUMN_LIST.filter((column) => column !== PROJECT_PROFESSIONAL_ROLE_COLUMN);

  if (supportsQuoteDisclaimerColumns) {
    columns.push(...QUOTE_DISCLAIMER_COLUMNS);
  }
  if (supportsDownPaymentColumn) {
    columns.push(DOWN_PAYMENT_COLUMN);
  }
  if (supportsWarrantyColumns) {
    columns.push(...WARRANTY_COLUMNS);
  }
  if (supportsScheduleColumns) {
    columns.push(...SCHEDULE_COLUMNS);
  }

  return columns.join(", ");
}

function getMeasurementSelectColumns() {
  const baseColumns = [
    "id",
    "quote_material_id",
    "room_section",
    "measurement_type",
    "material_code",
    "control",
    "label",
    "width_mm",
    "height_mm",
    "material_label",
    "asking_price",
    "unit_quantity",
    "line_cost",
    "line_is_free",
    "line_excludes_discount",
    "sort_order",
  ];
  if (supportsMeasurementNoteRowColumns) {
    baseColumns.push("is_note", "line_note");
  }
  return baseColumns.join(", ");
}

async function ensureQuoteSchemaSupport() {
  if (!runtime.session) {
    supportsProjectProfessionalRoleColumn = false;
    supportsMeasurementNoteRowColumns = false;
    supportsQuoteDisclaimerColumns = false;
    supportsDownPaymentColumn = false;
    supportsWarrantyColumns = false;
    supportsScheduleColumns = false;
    quoteSchemaSupportChecked = false;
    return;
  }

  if (quoteSchemaSupportChecked) {
    return;
  }

  const { error } = await supabase
    .from("quotes")
    .select(PROJECT_PROFESSIONAL_ROLE_COLUMN)
    .limit(1);

  supportsProjectProfessionalRoleColumn = !error;

  const { error: noteRowError } = await supabase
    .from("quote_measurements")
    .select("is_note, line_note")
    .limit(1);

  supportsMeasurementNoteRowColumns = !noteRowError;

  const { error: disclaimerError } = await supabase
    .from("quotes")
    .select(QUOTE_DISCLAIMER_COLUMNS.join(", "))
    .limit(1);

  supportsQuoteDisclaimerColumns = !disclaimerError;

  const { error: downPaymentError } = await supabase
    .from("quotes")
    .select(DOWN_PAYMENT_COLUMN)
    .limit(1);

  supportsDownPaymentColumn = !downPaymentError;

  const { error: warrantyError } = await supabase
    .from("quotes")
    .select(WARRANTY_COLUMNS.join(", "))
    .limit(1);

  supportsWarrantyColumns = !warrantyError;

  const { error: scheduleError } = await supabase
    .from("quotes")
    .select(SCHEDULE_COLUMNS.join(", "))
    .limit(1);

  supportsScheduleColumns = !scheduleError;
  quoteSchemaSupportChecked = true;
  syncDownPaymentControls();
  syncWarrantyControls();
  syncScheduleControls();
}

function applyOptionalQuotePayloadFields(payload) {
  if (supportsDownPaymentColumn) {
    payload[DOWN_PAYMENT_COLUMN] = getDownPaymentPercent();
  }

  if (supportsWarrantyColumns) {
    Object.assign(payload, buildQuoteWarrantyPayload());
  }

  if (supportsScheduleColumns) {
    Object.assign(payload, buildQuoteSchedulePayload());
  }

  if (supportsQuoteDisclaimerColumns) {
    payload.disclaimer_enabled = Boolean(state.quoteMeta.disclaimerEnabled);
    payload.disclaimer_text = String(state.quoteMeta.disclaimerText || "");
  }

  if (!supportsProjectProfessionalRoleColumn) {
    return payload;
  }

  payload[PROJECT_PROFESSIONAL_ROLE_COLUMN] = normalizeProjectProfessionalRole(
    state.quoteMeta.projectProfessionalRole,
  );
  return payload;
}

function mapQuoteDisclaimerFromRow(row) {
  return {
    disclaimerEnabled: Boolean(row?.disclaimer_enabled),
    disclaimerText: String(row?.disclaimer_text || ""),
  };
}

function normalizeProjectProfessionalRole(value) {
  return value === "interior_designer" ? "interior_designer" : "architect";
}

function getProjectProfessionalLabel(role) {
  return normalizeProjectProfessionalRole(role) === "interior_designer"
    ? "Project Interior Designer"
    : "Project Architect";
}

function formatPdfSqftDisplay(row) {
  if (isMotorizedMaterialRow(row)) {
    return "—";
  }

  const squareFootage = getMeasurementSquareFootage(row);
  if (squareFootage === null) {
    return "—";
  }

  return squareFootage.billed.toLocaleString("en-PH", { maximumFractionDigits: 0 });
}

function formatMeasurementDimension(value) {
  const parsedValue = parseCurrencyLikeNumber(value);
  if (parsedValue === null) {
    return "—";
  }

  return Number.isInteger(parsedValue)
    ? `${parsedValue.toLocaleString("en-PH")} mm`
    : `${parsedValue.toLocaleString("en-PH", { maximumFractionDigits: 2 })} mm`;
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

const MEASUREMENT_FIT_MIN_FONT_PX = 11;
/** Reserve space for the native dropdown arrow on `<select>` (see fit logic). */
const MEASUREMENT_FIT_SELECT_ARROW_RESERVE_PX = 28;

let measurementFitMeasureCanvas;

function getMeasurementFitMeasureContext() {
  if (!measurementFitMeasureCanvas) {
    measurementFitMeasureCanvas = document.createElement("canvas");
  }
  return measurementFitMeasureCanvas.getContext("2d");
}

function measureMeasurementFieldTextWidth(cs, text, fontSizePx) {
  const ctx = getMeasurementFitMeasureContext();
  if (!ctx) {
    return 0;
  }
  const family = cs.fontFamily || "sans-serif";
  const weight = cs.fontWeight || "400";
  const style = cs.fontStyle || "normal";
  ctx.font = `${style} ${weight} ${fontSizePx}px ${family}`;
  return ctx.measureText(text).width;
}

function getSelectMeasurementTextMaxPx(el) {
  const cs = window.getComputedStyle(el);
  const pl = parseFloat(cs.paddingLeft) || 0;
  const pr = parseFloat(cs.paddingRight) || 0;
  const inner = el.clientWidth - pl - pr;
  return Math.max(0, inner - MEASUREMENT_FIT_SELECT_ARROW_RESERVE_PX);
}

function fitMeasurementFieldToCell(el) {
  if (!el?.classList?.contains("measurement-fit-field")) {
    return;
  }

  if (!el.dataset.measurementFitFontBasePx) {
    el.style.removeProperty("font-size");
    const px = parseFloat(window.getComputedStyle(el).fontSize);
    el.dataset.measurementFitFontBasePx = String(
      Number.isFinite(px) && px > 0 ? px : 16,
    );
  }

  const basePx = Number(el.dataset.measurementFitFontBasePx) || 16;
  el.style.fontSize = `${basePx}px`;
  let size = basePx;

  if (el.tagName === "SELECT") {
    const text = el.options[el.selectedIndex]?.text ?? "";
    const cs = window.getComputedStyle(el);
    const maxW = getSelectMeasurementTextMaxPx(el);
    if (!text || maxW <= 0) {
      return;
    }
    while (
      size > MEASUREMENT_FIT_MIN_FONT_PX &&
      measureMeasurementFieldTextWidth(cs, text, size) > maxW
    ) {
      size -= 0.5;
      el.style.fontSize = `${size}px`;
    }
    return;
  }

  while (el.scrollWidth > el.clientWidth + 1 && size > MEASUREMENT_FIT_MIN_FONT_PX) {
    size -= 0.5;
    el.style.fontSize = `${size}px`;
  }
}

function attachMeasurementFieldFit(el) {
  const scheduleFit = () => {
    window.requestAnimationFrame(() => fitMeasurementFieldToCell(el));
  };

  const onCellResize = () => {
    delete el.dataset.measurementFitFontBasePx;
    scheduleFit();
  };

  el.addEventListener("input", scheduleFit);
  if (el.tagName === "SELECT") {
    el.addEventListener("change", scheduleFit);
  }

  const td = el.closest("td");
  if (td && typeof ResizeObserver !== "undefined") {
    const resizeObserver = new ResizeObserver(onCellResize);
    resizeObserver.observe(td);
  }

  scheduleFit();
}

function buildTextInput({ value, placeholder, disabled = false, onInput, className }) {
  const input = document.createElement("input");
  input.type = "text";
  input.value = value;
  input.placeholder = placeholder;
  input.disabled = disabled;
  if (className) {
    input.className = className;
  }
  input.addEventListener("input", (event) => onInput(event.target.value));
  return input;
}

function buildNumberInput({
  value,
  placeholder,
  disabled = false,
  onInput,
  className,
}) {
  const input = document.createElement("input");
  input.type = "number";
  input.min = "0";
  input.step = "0.01";
  input.inputMode = "decimal";
  input.value = value;
  input.placeholder = placeholder;
  input.disabled = disabled;
  if (className) {
    input.className = className;
  }
  input.addEventListener("input", (event) =>
    onInput(normalizeInputNumber(event.target.value)),
  );
  return input;
}

function buildEmptyBlock(copy) {
  const block = document.createElement("div");
  block.className = "empty-state-cell";
  block.textContent = copy;
  return block;
}

let appMessageTimer = 0;
let appConfirmSession = null;

// In-app replacement for window.alert: a dismissible bar at the top of the screen.
// Native pop-ups are jarring on phones and some in-app browsers never show them.
function showAppMessage(message, { tone = "error", duration } = {}) {
  const bar = document.querySelector("#app-message");
  const text = document.querySelector("#app-message-text");
  if (!bar || !text) {
    window.alert(message);
    return;
  }
  text.textContent = String(message ?? "");
  bar.dataset.tone = tone;
  bar.hidden = false;
  // Restart the entrance animation on repeat messages.
  bar.classList.remove("is-visible");
  void bar.offsetWidth;
  bar.classList.add("is-visible");

  window.clearTimeout(appMessageTimer);
  const ms = duration ?? Math.min(12000, 5000 + text.textContent.length * 40);
  appMessageTimer = window.setTimeout(hideAppMessage, ms);
}

function hideAppMessage() {
  const bar = document.querySelector("#app-message");
  window.clearTimeout(appMessageTimer);
  appMessageTimer = 0;
  if (!bar || bar.hidden) {
    return;
  }
  bar.classList.remove("is-visible");
  bar.hidden = true;
}

// In-app replacement for window.confirm. Resolves true only on the confirm button.
function confirmInApp({
  title = "Are you sure?",
  message = "",
  confirmLabel = "Continue",
  cancelLabel = "Cancel",
  danger = false,
} = {}) {
  const dialog = document.querySelector("#app-confirm-dialog");
  const form = document.querySelector("#app-confirm-form");
  const okBtn = document.querySelector("#app-confirm-ok");
  const cancelBtn = document.querySelector("#app-confirm-cancel");
  if (!dialog || !form || !okBtn || !cancelBtn || typeof dialog.showModal !== "function") {
    return Promise.resolve(window.confirm(message));
  }

  appConfirmSession?.cancel();

  document.querySelector("#app-confirm-title").textContent = title;
  document.querySelector("#app-confirm-copy").textContent = message;
  okBtn.textContent = confirmLabel;
  cancelBtn.textContent = cancelLabel;
  okBtn.className = danger ? "ghost-danger-button" : "primary-button";

  return new Promise((resolve) => {
    let settled = false;
    const finish = (value) => {
      if (settled) {
        return;
      }
      settled = true;
      form.removeEventListener("submit", onSubmit);
      cancelBtn.removeEventListener("click", onCancel);
      dialog.removeEventListener("close", onClose);
      appConfirmSession = null;
      if (dialog.open) {
        dialog.close();
      }
      resolve(value);
    };
    const onSubmit = (event) => {
      event.preventDefault();
      finish(true);
    };
    const onCancel = () => finish(false);
    // The close event is dispatched asynchronously; a late one from a previous
    // dialog can arrive after this one opened. Only treat it as a cancel when
    // the dialog really is closed (e.g. Escape key).
    const onClose = () => {
      if (dialog.open) {
        return;
      }
      finish(false);
    };

    appConfirmSession = { cancel: () => finish(false) };
    form.addEventListener("submit", onSubmit);
    cancelBtn.addEventListener("click", onCancel);
    dialog.addEventListener("close", onClose);
    dialog.showModal();
    cancelBtn.focus();
  });
}

function stripThousandsSeparators(value) {
  return String(value ?? "").replace(/,/g, "").trim();
}

function sanitizeAmountInputText(value) {
  const cleaned = String(value ?? "").replace(/[^0-9.]/g, "");
  const dotIndex = cleaned.indexOf(".");
  if (dotIndex === -1) {
    return cleaned;
  }
  const whole = cleaned.slice(0, dotIndex);
  const decimals = cleaned.slice(dotIndex + 1).replace(/\./g, "").slice(0, 2);
  return `${whole}.${decimals}`;
}

function formatThousandsInputValue(value) {
  const raw = sanitizeAmountInputText(stripThousandsSeparators(value));
  if (!raw) {
    return "";
  }
  const [whole, decimals] = raw.split(".");
  const groupedWhole = whole.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return decimals === undefined ? groupedWhole : `${groupedWhole || "0"}.${decimals}`;
}

// Reformats an amount field with thousands separators while typing and keeps the caret
// after the same digit. Returns the raw value (no commas) for state.
function applyThousandsInputFormat(input) {
  const typed = input.value;
  const caret = input.selectionStart ?? typed.length;
  const significantBeforeCaret = typed.slice(0, caret).replace(/[^0-9.]/g, "").length;
  const raw = sanitizeAmountInputText(typed);
  const formatted = formatThousandsInputValue(raw);

  if (formatted !== typed) {
    input.value = formatted;
    let seen = 0;
    let nextCaret = formatted.length;
    if (significantBeforeCaret === 0) {
      nextCaret = 0;
    } else {
      for (let index = 0; index < formatted.length; index += 1) {
        if (/[0-9.]/.test(formatted[index])) {
          seen += 1;
        }
        if (seen >= significantBeforeCaret) {
          nextCaret = index + 1;
          break;
        }
      }
    }
    try {
      input.setSelectionRange(nextCaret, nextCaret);
    } catch {
      // Some input types do not support selection; ignore.
    }
  }

  return raw;
}

// Percent-style input: digits and one decimal point (2 places), no separators.
function applyPlainDecimalInput(input) {
  const typed = input.value;
  const raw = sanitizeAmountInputText(stripThousandsSeparators(typed));
  if (raw !== typed) {
    const caret = input.selectionStart ?? typed.length;
    const removedBeforeCaret =
      typed.slice(0, caret).length - sanitizeAmountInputText(typed.slice(0, caret)).length;
    input.value = raw;
    const next = Math.max(0, Math.min(raw.length, caret - removedBeforeCaret));
    try {
      input.setSelectionRange(next, next);
    } catch {
      // Ignore inputs without selection support.
    }
  }
  return raw;
}

function normalizeInputNumber(value) {
  if (value === "" || value === null || value === undefined) {
    return "";
  }

  return value;
}

function getDiscountInputDisplayValue(value) {
  const parsedValue = parseCurrencyLikeNumber(value);
  return parsedValue === null || parsedValue === 0 ? "" : String(value);
}

function parseCurrencyLikeNumber(value) {
  if (value === "" || value === null || value === undefined) {
    return null;
  }

  const sanitized = String(value).replace(/,/g, "").trim();
  if (!sanitized) {
    return null;
  }

  const parsed = Number(sanitized);
  return Number.isFinite(parsed) ? parsed : null;
}

function formatCurrency(value) {
  return currencyFormatter.format(value || 0);
}

/** Peso sign (U+20B1) + formatted amount. Use with font: "Roboto" in pdfmake when default font is TenorSans — Tenor Sans may not embed ₱. */
function formatPdfPesoAmount(value) {
  const numericValue = Number(value);
  const safeValue = Number.isFinite(numericValue) ? numericValue : 0;
  return `\u20b1${safeValue.toLocaleString("en-PH", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}`;
}

/** Shows list price; when marked free, appends (FREE) for transparency while subtotal still treats it as zero. */
function formatPdfAdditionalChargeDisplay(amount, isFree) {
  const line = formatPdfPesoAmount(amount);
  return isFree ? `${line} (FREE)` : line;
}

function createEmptyStateRow(colspan, copy) {
  const tr = document.createElement("tr");
  const td = document.createElement("td");
  td.colSpan = colspan;
  td.className = "empty-state-cell";
  td.textContent = copy;
  tr.append(td);
  return tr;
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    const nextCharacter = text[index + 1];

    if (character === '"') {
      if (inQuotes && nextCharacter === '"') {
        cell += '"';
        index += 1;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (character === "," && !inQuotes) {
      row.push(cell);
      cell = "";
      continue;
    }

    if ((character === "\n" || character === "\r") && !inQuotes) {
      if (character === "\r" && nextCharacter === "\n") {
        index += 1;
      }

      row.push(cell);
      if (row.some((entry) => entry !== "")) {
        rows.push(row);
      }
      row = [];
      cell = "";
      continue;
    }

    cell += character;
  }

  if (cell !== "" || row.length > 0) {
    row.push(cell);
    if (row.some((entry) => entry !== "")) {
      rows.push(row);
    }
  }

  return rows;
}
