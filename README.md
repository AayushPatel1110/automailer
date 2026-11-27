# AutoMailer 🚀

A modern, standalone 1-click email automator for **Microsoft Outlook / Office 365**. Automatically generates professional leave, sick leave, and work-from-home requests with AI and dispatches them directly via Microsoft Graph API.

---

## ✨ Features

- **⚡ 1-Click Quick Presets**:
  - Sick Leave (Today)
  - Work From Home (Today / Tomorrow)
  - Medical Leave (2+ Days)
  - Emergency / Urgent Leave
- **🤖 Dual AI Engine**:
  - **Google Gemini API** (`gemini-2.5-flash`) for intelligent context-aware drafts with adjustable tones (*Formal*, *Concise*, *Urgent*).
  - **Smart Template Fallback**: Works seamlessly out of the box even without an API key.
- **✉️ Direct Outlook Integration**:
  - Authenticated via Microsoft Entra ID (MSAL).
  - Sends high-reputation HTML formatted emails using Microsoft Graph API (`/me/sendMail`).
  - Supports **CC to HR** automatically.
- **🛡️ Brave / Modern Browser Compatible**:
  - Uses Redirect Authentication to prevent popup blockers and shields from hanging.
  - Multi-tenant, single-tenant, and personal (`@outlook.com`) account support.
- **💾 Local Storage Persistence**:
  - Remembers your Manager's Email, HR's Email, and configuration so you only set them once.

---

## 🛠️ Tech Stack

- **React 19** + **TypeScript** + **Vite 8**
- **Tailwind CSS v4**
- **@azure/msal-react** & **@azure/msal-browser**
- **Microsoft Graph API**
- **Lucide React** Icons

---

## 🚀 Getting Started

### 1. Clone & Install
```bash
git clone https://github.com/AayushPatel1110/automailer.git
cd automailer/frontend
npm install
```

### 2. Configure Environment
Create a `.env` file in the `frontend/` folder (or copy from `.env.example`):
```env
VITE_ENTRA_CLIENT_ID=your-azure-client-id
VITE_ENTRA_AUTHORITY=https://login.microsoftonline.com/common
VITE_ENTRA_TENANT_ID=

# Optional: Gemini API Key for advanced AI drafts
VITE_GEMINI_API_KEY=
```

### 3. Run Development Server
```bash
npm run dev
```
Open [http://localhost:5173](http://localhost:5173) in your browser.
