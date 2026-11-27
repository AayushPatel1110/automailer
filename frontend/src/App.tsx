import { useState } from "react";
import { useMsal, useIsAuthenticated } from "@azure/msal-react";
import {
  Mail,
  Send,
  Sparkles,
  Calendar,
  Settings,
  AlertCircle,
  CheckCircle2,
  LogOut,
  RefreshCw,
  Home,
  Thermometer,
  ShieldAlert,
} from "lucide-react";

import { loginRequest, getCustomTenantId, setCustomTenantId } from "./auth/msalConfig";
import { sendOutlookEmail } from "./services/outlookService";
import { generateLeaveEmail } from "./services/aiService";

// Helper for formatted dates (YYYY-MM-DD)
const getTodayStr = () => new Date().toISOString().split("T")[0];
const getTomorrowStr = () => {
  const d = new Date();
  d.setDate(d.getDate() + 1);
  return d.toISOString().split("T")[0];
};
const getFutureDateStr = (days: number) => {
  const d = new Date();
  d.setDate(d.getDate() + days);
  return d.toISOString().split("T")[0];
};

function getInitialAuthError(): string | null {
  const hash = window.location.hash;
  if (hash.includes("error_description=")) {
    const params = new URLSearchParams(hash.replace(/^#/, ""));
    const desc = params.get("error_description") || "";
    // Clean hash from browser bar to prevent stuck URL
    window.history.replaceState(null, "", window.location.pathname);

    if (desc.includes("AADSTS50194")) {
      return "AADSTS50194: Single-tenant or account type mismatch. If using a personal account (@outlook.com/@hotmail.com), choose 'Personal Account'. If using a work account, provide your Tenant ID.";
    } else if (desc) {
      return decodeURIComponent(desc);
    }
  }
  return null;
}

export default function App() {
  const { instance, accounts } = useMsal();
  const isAuthenticated = useIsAuthenticated();
  const account = accounts[0] || instance.getActiveAccount();

  // Settings / Contacts
  const [managerEmail, setManagerEmail] = useState(
    () => localStorage.getItem("default_manager_email") || ""
  );
  const [hrEmail, setHrEmail] = useState(
    () => localStorage.getItem("default_hr_email") || ""
  );
  const [tenantId, setTenantIdInput] = useState(getCustomTenantId);
  const [geminiApiKey, setGeminiApiKey] = useState(
    () => localStorage.getItem("gemini_api_key") || ""
  );
  const [ccHr, setCcHr] = useState(true);
  const [showSettings, setShowSettings] = useState(false);

  // Form State
  const [type, setType] = useState("Sick Leave");
  const [startDate, setStartDate] = useState(getTodayStr());
  const [endDate, setEndDate] = useState(getTodayStr());
  const [reason, setReason] = useState("");
  const [tone, setTone] = useState<"formal" | "concise" | "urgent">("formal");

  // Generated Email state
  const [generatedSubject, setGeneratedSubject] = useState("");
  const [generatedBody, setGeneratedBody] = useState("");
  const [isGenerating, setIsGenerating] = useState(false);

  // Status & Feedback
  const [loading, setLoading] = useState(false);
  const [status, setStatus] = useState<{ type: "success" | "error" | "info"; msg: string } | null>(null);
  const [authError, setAuthError] = useState<string | null>(getInitialAuthError);

  // Save contacts to localStorage
  const saveSettings = () => {
    localStorage.setItem("default_manager_email", managerEmail.trim());
    localStorage.setItem("default_hr_email", hrEmail.trim());
    if (geminiApiKey) {
      localStorage.setItem("gemini_api_key", geminiApiKey.trim());
    } else {
      localStorage.removeItem("gemini_api_key");
    }
    setCustomTenantId(tenantId);
    setShowSettings(false);
    setStatus({ type: "success", msg: "Settings saved successfully!" });
    // If tenant changed, reload to reinitialize MSAL with new authority
    if (tenantId !== getCustomTenantId()) {
      window.location.reload();
    }
  };

  const [loginMode, setLoginMode] = useState<"work" | "personal" | "multitenant">("work");

  const getRequestAuthority = (overrideAuthority?: string) => {
    if (overrideAuthority) return overrideAuthority;
    if (loginMode === "personal") return "https://login.microsoftonline.com/consumers";
    if (loginMode === "multitenant") return "https://login.microsoftonline.com/organizations";
    if (tenantId.trim()) return `https://login.microsoftonline.com/${tenantId.trim()}`;
    return undefined;
  };

  const handleLoginRedirect = async (overrideAuthority?: string) => {
    setAuthError(null);
    try {
      const authority = getRequestAuthority(overrideAuthority);
      await instance.loginRedirect({
        ...loginRequest,
        ...(authority ? { authority } : {}),
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      setAuthError(msg);
    }
  };

  const handleLoginPopup = async (overrideAuthority?: string) => {
    setAuthError(null);
    try {
      const authority = getRequestAuthority(overrideAuthority);
      await instance.loginPopup({
        ...loginRequest,
        ...(authority ? { authority } : {}),
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      if (msg.includes("timed_out")) {
        setAuthError(
          "Popup timed out: Brave Shields blocked the popup communication. Please click 'Sign in with Redirect' below."
        );
      } else {
        setAuthError(msg);
      }
    }
  };

  const handleLogout = async () => {
    await instance.logoutPopup().catch(console.error);
  };

  // Generate Email Draft
  const handleGenerateAI = async (
    customType?: string,
    customStart?: string,
    customEnd?: string,
    customReason?: string
  ) => {
    setIsGenerating(true);
    setStatus(null);

    const activeType = customType || type;
    const activeStart = customStart || startDate;
    const activeEnd = customEnd || endDate;
    const activeReason = customReason !== undefined ? customReason : reason;

    try {
      const email = await generateLeaveEmail({
        type: activeType,
        startDate: activeStart,
        endDate: activeEnd,
        reason: activeReason,
        tone,
        senderName: account?.name || account?.username || "Employee",
      });

      setGeneratedSubject(email.subject);
      setGeneratedBody(email.body);
    } catch (err) {
      setStatus({
        type: "error",
        msg: err instanceof Error ? err.message : "Failed to generate AI email",
      });
    } finally {
      setIsGenerating(false);
    }
  };

  // Quick 1-Click Preset action
  const applyPresetAndGenerate = async (
    presetType: string,
    start: string,
    end: string,
    defaultReason: string
  ) => {
    setType(presetType);
    setStartDate(start);
    setEndDate(end);
    setReason(defaultReason);

    await handleGenerateAI(presetType, start, end, defaultReason);
  };

  // Send Email via Microsoft Graph API
  const handleSendEmail = async () => {
    if (!account) {
      setStatus({ type: "error", msg: "Please connect Outlook first." });
      return;
    }

    if (!managerEmail) {
      setStatus({ type: "error", msg: "Please specify Manager's Email in fields or settings." });
      return;
    }

    if (!generatedSubject || !generatedBody) {
      setStatus({ type: "error", msg: "Please generate or write the email body first." });
      return;
    }

    setLoading(true);
    setStatus(null);

    try {
      await sendOutlookEmail(
        instance,
        account,
        managerEmail,
        generatedSubject,
        generatedBody,
        ccHr ? hrEmail : undefined
      );

      setStatus({
        type: "success",
        msg: `Email sent to ${managerEmail}${ccHr && hrEmail ? ` (CC: ${hrEmail})` : ""} successfully!`,
      });
    } catch (err) {
      setStatus({
        type: "error",
        msg: err instanceof Error ? err.message : "Failed to send email via Outlook",
      });
    } finally {
      setLoading(false);
    }
  };

  // --- Login Screen ---
  if (!isAuthenticated) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4">
        <div className="max-w-md w-full bg-white rounded-2xl shadow-xl border border-slate-200 p-8">
          <div className="flex items-center justify-center w-14 h-14 bg-blue-100 text-blue-600 rounded-2xl mx-auto mb-5">
            <Mail className="w-8 h-8" />
          </div>

          <h1 className="text-2xl font-bold text-center text-slate-800 mb-2">
            1-Click Outlook Mailer
          </h1>
          <p className="text-sm text-center text-slate-500 mb-6">
            Auto-generate professional leave, WFH, and sick emails with AI and dispatch them via Outlook in one click.
          </p>

          {authError && (
            <div className="mb-6 p-4 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs">
              <div className="flex items-start gap-2 mb-2">
                <AlertCircle className="w-5 h-5 flex-shrink-0 text-amber-600" />
                <div className="font-semibold text-sm">Account Type or Tenant Mismatch</div>
              </div>
              <p className="mb-2 leading-relaxed">{authError}</p>
            </div>
          )}

          {/* Account Type Selector Tabs */}
          <div className="mb-5">
            <label className="block text-xs font-semibold text-slate-600 mb-2">
              Select Your Microsoft Account Type:
            </label>
            <div className="grid grid-cols-3 gap-1.5 p-1 bg-slate-100 rounded-xl text-xs">
              <button
                type="button"
                onClick={() => setLoginMode("work")}
                className={`py-2 px-1 rounded-lg font-medium transition text-center ${
                  loginMode === "work"
                    ? "bg-white text-blue-700 shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Work (Single)
              </button>
              <button
                type="button"
                onClick={() => setLoginMode("personal")}
                className={`py-2 px-1 rounded-lg font-medium transition text-center ${
                  loginMode === "personal"
                    ? "bg-white text-blue-700 shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Personal
              </button>
              <button
                type="button"
                onClick={() => setLoginMode("multitenant")}
                className={`py-2 px-1 rounded-lg font-medium transition text-center ${
                  loginMode === "multitenant"
                    ? "bg-white text-blue-700 shadow-sm"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Multitenant
              </button>
            </div>
          </div>

          {loginMode === "work" && (
            <div className="mb-5 bg-blue-50/60 p-3.5 rounded-xl border border-blue-100 space-y-2 text-xs">
              <label className="block font-semibold text-slate-700">
                Azure Directory (Tenant) ID:
              </label>
              <input
                type="text"
                placeholder="Paste Directory (tenant) ID from Azure Overview"
                value={tenantId}
                onChange={(e) => {
                  setTenantIdInput(e.target.value);
                  setCustomTenantId(e.target.value);
                }}
                className="w-full text-xs px-3 py-2 border border-slate-300 rounded-lg bg-white focus:ring-1 focus:ring-blue-500 focus:outline-none"
              />
              <p className="text-[11px] text-slate-500 leading-normal">
                📍 Found in: <strong>Azure Portal &rarr; App registrations &rarr; Outlook Automation &rarr; Overview</strong> (copy "Directory (tenant) ID").
              </p>
            </div>
          )}

          {loginMode === "personal" && (
            <div className="mb-5 bg-slate-50 p-3 rounded-xl border border-slate-200 text-xs text-slate-600 leading-relaxed">
              💡 For <strong>@outlook.com, @hotmail.com, or @live.com</strong> accounts, this connects via Microsoft's <code>/consumers</code> endpoint.
            </div>
          )}

          {loginMode === "multitenant" && (
            <div className="mb-5 bg-slate-50 p-3 rounded-xl border border-slate-200 text-xs text-slate-600 leading-relaxed">
              💡 Connects using <code>/organizations</code> endpoint for any work/school account across any organization.
            </div>
          )}

          <div className="space-y-2">
            <button
              onClick={() => handleLoginRedirect()}
              className="w-full flex items-center justify-center gap-2 bg-blue-600 hover:bg-blue-700 text-white font-medium py-3 px-4 rounded-xl transition duration-150 shadow-sm"
            >
              <Mail className="w-4 h-4" />
              Sign in with Redirect (Recommended for Brave)
            </button>

            <button
              onClick={() => handleLoginPopup()}
              className="w-full text-center text-xs text-slate-500 hover:text-slate-800 py-1.5 transition font-medium"
            >
              Or try with Popup Window
            </button>
          </div>

          <div className="mt-4 p-2.5 rounded-lg bg-slate-50 border border-slate-200 text-[11px] text-slate-600">
            🦁 <strong>Brave Browser:</strong> Popups get blocked by Brave Shields resulting in timeout. Use <strong>"Sign in with Redirect"</strong> above or turn off Brave Shields for localhost.
          </div>

          <div className="mt-6 pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-400">
            <span>Powered by Microsoft Graph API</span>
            <button
              onClick={() => {
                const custom = prompt(
                  "Enter Azure Directory (Tenant) ID (leave empty for /common):",
                  getCustomTenantId()
                );
                if (custom !== null) {
                  setCustomTenantId(custom);
                  window.location.reload();
                }
              }}
              className="text-blue-500 hover:underline flex items-center gap-1"
            >
              <Settings className="w-3 h-3" /> Tenant Settings
            </button>
          </div>
        </div>
      </div>
    );
  }

  // --- Main Authenticated Dashboard ---
  return (
    <div className="min-h-screen bg-slate-100 p-4 sm:p-8">
      <div className="max-w-4xl mx-auto space-y-6">
        
        {/* Header Bar */}
        <div className="bg-white p-5 rounded-2xl shadow-sm border border-slate-200 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-blue-100 text-blue-600 rounded-xl flex items-center justify-center font-bold">
              <Mail className="w-5 h-5" />
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-800">1-Click Outlook AI Mailer</h1>
              <p className="text-xs text-slate-500">
                Connected as: <span className="font-semibold text-slate-700">{account?.username}</span>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 self-end sm:self-auto">
            <button
              onClick={() => setShowSettings(!showSettings)}
              className="flex items-center gap-1.5 text-xs text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 px-3 py-2 rounded-lg font-medium transition"
            >
              <Settings className="w-3.5 h-3.5" />
              Settings
            </button>
            <button
              onClick={handleLogout}
              className="flex items-center gap-1.5 text-xs text-red-600 hover:text-red-700 bg-red-50 hover:bg-red-100 px-3 py-2 rounded-lg font-medium transition"
            >
              <LogOut className="w-3.5 h-3.5" />
              Logout
            </button>
          </div>
        </div>

        {/* Settings Modal / Drawer */}
        {showSettings && (
          <div className="bg-white p-6 rounded-2xl shadow-md border border-blue-200 space-y-4">
            <h2 className="text-md font-bold text-slate-800 flex items-center gap-2">
              <Settings className="w-4 h-4 text-blue-600" /> Default Contacts & AI Configuration
            </h2>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-sm">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Default Manager's Email
                </label>
                <input
                  type="email"
                  placeholder="manager@company.com"
                  value={managerEmail}
                  onChange={(e) => setManagerEmail(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg p-2.5 text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Default HR Email (for CC)
                </label>
                <input
                  type="email"
                  placeholder="hr@company.com"
                  value={hrEmail}
                  onChange={(e) => setHrEmail(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg p-2.5 text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Gemini API Key (Optional)
                </label>
                <input
                  type="password"
                  placeholder="AIzaSy... (smart fallback used if blank)"
                  value={geminiApiKey}
                  onChange={(e) => setGeminiApiKey(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg p-2.5 text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Azure Tenant ID (Optional for Single-Tenant)
                </label>
                <input
                  type="text"
                  placeholder="e.g. 72f988bf-86f1-41af-91ab-2d7cd011db47"
                  value={tenantId}
                  onChange={(e) => setTenantIdInput(e.target.value)}
                  className="w-full border border-slate-300 rounded-lg p-2.5 text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                />
              </div>
            </div>

            <div className="flex justify-end gap-2 pt-2">
              <button
                onClick={() => setShowSettings(false)}
                className="px-4 py-2 text-xs font-medium text-slate-600 hover:bg-slate-100 rounded-lg"
              >
                Cancel
              </button>
              <button
                onClick={saveSettings}
                className="px-4 py-2 text-xs font-medium bg-blue-600 hover:bg-blue-700 text-white rounded-lg shadow-sm"
              >
                Save Settings
              </button>
            </div>
          </div>
        )}

        {/* 1-Click Quick Presets */}
        <div className="bg-white p-5 rounded-2xl shadow-sm border border-slate-200">
          <div className="flex items-center gap-2 mb-3">
            <Sparkles className="w-4 h-4 text-amber-500" />
            <h2 className="text-sm font-bold text-slate-800 uppercase tracking-wide">
              1-Click Instant Presets
            </h2>
          </div>
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <button
              onClick={() =>
                applyPresetAndGenerate(
                  "Sick Leave",
                  getTodayStr(),
                  getTodayStr(),
                  "Sudden viral fever and migraine, resting to recover"
                )
              }
              className="flex flex-col items-start p-3 rounded-xl border border-rose-200 bg-rose-50/60 hover:bg-rose-100/70 text-rose-800 transition text-left"
            >
              <div className="flex items-center gap-1.5 font-semibold text-sm">
                <Thermometer className="w-4 h-4 text-rose-600" /> Sick (Today)
              </div>
              <span className="text-[11px] text-rose-600 mt-1">Single-day illness notice</span>
            </button>

            <button
              onClick={() =>
                applyPresetAndGenerate(
                  "Work From Home",
                  getTodayStr(),
                  getTodayStr(),
                  "Personal commitments at home; fully available on Teams/Slack"
                )
              }
              className="flex flex-col items-start p-3 rounded-xl border border-indigo-200 bg-indigo-50/60 hover:bg-indigo-100/70 text-indigo-800 transition text-left"
            >
              <div className="flex items-center gap-1.5 font-semibold text-sm">
                <Home className="w-4 h-4 text-indigo-600" /> WFH (Today)
              </div>
              <span className="text-[11px] text-indigo-600 mt-1">Available online all day</span>
            </button>

            <button
              onClick={() =>
                applyPresetAndGenerate(
                  "Work From Home",
                  getTomorrowStr(),
                  getTomorrowStr(),
                  "Home maintenance / scheduled inspection; reachable as usual"
                )
              }
              className="flex flex-col items-start p-3 rounded-xl border border-blue-200 bg-blue-50/60 hover:bg-blue-100/70 text-blue-800 transition text-left"
            >
              <div className="flex items-center gap-1.5 font-semibold text-sm">
                <Calendar className="w-4 h-4 text-blue-600" /> WFH (Tomorrow)
              </div>
              <span className="text-[11px] text-blue-600 mt-1">Planned remote day</span>
            </button>

            <button
              onClick={() =>
                applyPresetAndGenerate(
                  "Emergency Leave",
                  getTodayStr(),
                  getFutureDateStr(1),
                  "Unforeseen urgent family matter requiring immediate attention"
                )
              }
              className="flex flex-col items-start p-3 rounded-xl border border-amber-200 bg-amber-50/60 hover:bg-amber-100/70 text-amber-800 transition text-left"
            >
              <div className="flex items-center gap-1.5 font-semibold text-sm">
                <ShieldAlert className="w-4 h-4 text-amber-600" /> Emergency
              </div>
              <span className="text-[11px] text-amber-600 mt-1">Urgent personal matter</span>
            </button>
          </div>
        </div>

        {/* Custom Input & AI Generation Grid */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
          
          {/* Left Column: Form Controls */}
          <div className="lg:col-span-5 bg-white p-6 rounded-2xl shadow-sm border border-slate-200 space-y-4">
            <h2 className="text-md font-bold text-slate-800 flex items-center gap-2">
              <Calendar className="w-4 h-4 text-blue-600" /> Request Details
            </h2>

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">
                Leave / Request Type
              </label>
              <select
                className="w-full border border-slate-300 p-2.5 rounded-lg text-sm bg-white focus:ring-1 focus:ring-blue-500 focus:outline-none"
                value={type}
                onChange={(e) => setType(e.target.value)}
              >
                <option>Sick Leave</option>
                <option>Work From Home</option>
                <option>Casual Leave / PTO</option>
                <option>Emergency Leave</option>
                <option>Half Day (First Half)</option>
                <option>Half Day (Second Half)</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">
                Recipient (Manager Email)
              </label>
              <input
                required
                type="email"
                className="w-full border border-slate-300 p-2.5 rounded-lg text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                placeholder="manager@company.com"
                value={managerEmail}
                onChange={(e) => setManagerEmail(e.target.value)}
              />
            </div>

            <div className="flex items-center justify-between pt-1">
              <label className="text-xs font-semibold text-slate-600">CC to HR:</label>
              <div className="flex items-center gap-2">
                <input
                  type="checkbox"
                  id="ccHrCheckbox"
                  checked={ccHr}
                  onChange={(e) => setCcHr(e.target.checked)}
                  className="rounded text-blue-600 focus:ring-blue-500"
                />
                <label htmlFor="ccHrCheckbox" className="text-xs text-slate-600 cursor-pointer">
                  {hrEmail ? `CC: ${hrEmail}` : "CC HR (Set in settings)"}
                </label>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">Start Date</label>
                <input
                  type="date"
                  className="w-full border border-slate-300 p-2 rounded-lg text-xs focus:ring-1 focus:ring-blue-500 focus:outline-none"
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">End Date</label>
                <input
                  type="date"
                  min={startDate}
                  className="w-full border border-slate-300 p-2 rounded-lg text-xs focus:ring-1 focus:ring-blue-500 focus:outline-none"
                  value={endDate}
                  onChange={(e) => setEndDate(e.target.value)}
                />
              </div>
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">
                Reason / Extra Details
              </label>
              <textarea
                className="w-full border border-slate-300 p-2.5 rounded-lg text-sm focus:ring-1 focus:ring-blue-500 focus:outline-none"
                rows={3}
                placeholder="e.g. fever and doctor consultation, or urgent personal work..."
                value={reason}
                onChange={(e) => setReason(e.target.value)}
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Email Tone</label>
              <div className="flex gap-2 text-xs">
                {(["formal", "concise", "urgent"] as const).map((t) => (
                  <button
                    key={t}
                    type="button"
                    onClick={() => setTone(t)}
                    className={`flex-1 py-1.5 px-2 rounded-lg border font-medium capitalize transition ${
                      tone === t
                        ? "bg-blue-50 border-blue-600 text-blue-700"
                        : "border-slate-200 text-slate-600 hover:bg-slate-50"
                    }`}
                  >
                    {t}
                  </button>
                ))}
              </div>
            </div>

            <button
              type="button"
              disabled={isGenerating}
              onClick={() => handleGenerateAI()}
              className="w-full flex items-center justify-center gap-2 bg-slate-900 hover:bg-black text-white p-3 rounded-xl font-medium text-sm transition shadow-sm disabled:opacity-50"
            >
              {isGenerating ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin" /> Generating AI Draft...
                </>
              ) : (
                <>
                  <Sparkles className="w-4 h-4 text-amber-400" /> Generate with AI
                </>
              )}
            </button>
          </div>

          {/* Right Column: AI Live Preview & Send */}
          <div className="lg:col-span-7 bg-white p-6 rounded-2xl shadow-sm border border-slate-200 flex flex-col justify-between">
            <div className="space-y-4">
              <div className="flex items-center justify-between border-b pb-3 border-slate-100">
                <h2 className="text-md font-bold text-slate-800 flex items-center gap-2">
                  <Mail className="w-4 h-4 text-blue-600" /> Email Live Preview
                </h2>
                {generatedBody && (
                  <span className="text-[11px] bg-green-50 text-green-700 font-medium px-2 py-0.5 rounded-full border border-green-200">
                    Draft Ready
                  </span>
                )}
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1">Subject:</label>
                <input
                  type="text"
                  className="w-full border border-slate-200 font-medium text-slate-800 p-2.5 rounded-lg text-sm bg-slate-50 focus:bg-white focus:ring-1 focus:ring-blue-500 focus:outline-none"
                  placeholder="Click a preset or 'Generate with AI' to compose..."
                  value={generatedSubject}
                  onChange={(e) => setGeneratedSubject(e.target.value)}
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-500 mb-1">Message Body:</label>
                <textarea
                  className="w-full border border-slate-200 text-slate-800 p-3 rounded-lg text-sm font-sans leading-relaxed bg-slate-50 focus:bg-white focus:ring-1 focus:ring-blue-500 focus:outline-none"
                  rows={11}
                  placeholder="The generated email will appear here. You can edit it freely before sending."
                  value={generatedBody}
                  onChange={(e) => setGeneratedBody(e.target.value)}
                />
              </div>
            </div>

            <div className="pt-4 space-y-3">
              {status && (
                <div
                  className={`p-3 rounded-xl text-xs flex items-center gap-2 ${
                    status.type === "success"
                      ? "bg-green-50 text-green-800 border border-green-200"
                      : "bg-red-50 text-red-800 border border-red-200"
                  }`}
                >
                  {status.type === "success" ? (
                    <CheckCircle2 className="w-4 h-4 flex-shrink-0 text-green-600" />
                  ) : (
                    <AlertCircle className="w-4 h-4 flex-shrink-0 text-red-600" />
                  )}
                  <span>{status.msg}</span>
                </div>
              )}

              <button
                type="button"
                disabled={loading || !generatedBody || !managerEmail}
                onClick={handleSendEmail}
                className="w-full flex items-center justify-center gap-2 bg-blue-600 hover:bg-blue-700 text-white p-3.5 rounded-xl font-semibold text-sm transition shadow-sm disabled:opacity-50"
              >
                {loading ? (
                  <>
                    <RefreshCw className="w-4 h-4 animate-spin" /> Sending via Outlook...
                  </>
                ) : (
                  <>
                    <Send className="w-4 h-4" /> 1-Click Send via Outlook
                  </>
                )}
              </button>
            </div>
          </div>

        </div>

      </div>
    </div>
  );
}
