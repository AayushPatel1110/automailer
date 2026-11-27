import { type Configuration, LogLevel } from "@azure/msal-browser";

export function getCustomTenantId(): string {
    return (
        localStorage.getItem("entra_tenant_id") ||
        import.meta.env.VITE_ENTRA_TENANT_ID ||
        ""
    );
}

export function setCustomTenantId(tenantId: string) {
    if (tenantId && tenantId.trim()) {
        localStorage.setItem("entra_tenant_id", tenantId.trim());
    } else {
        localStorage.removeItem("entra_tenant_id");
    }
}

export function getAuthority(): string {
    const tenantId = getCustomTenantId();
    if (tenantId) {
        return `https://login.microsoftonline.com/${tenantId}`;
    }
    return import.meta.env.VITE_ENTRA_AUTHORITY || "https://login.microsoftonline.com/common";
}

export const msalConfig: Configuration = {
    auth: {
        clientId: import.meta.env.VITE_ENTRA_CLIENT_ID || "",
        authority: getAuthority(),
        redirectUri: window.location.origin,
    },

    cache: {
        cacheLocation: "localStorage",
    },

    system: {
        loggerOptions: {
            logLevel: LogLevel.Warning,
            piiLoggingEnabled: false,
        },
    },
};

export const loginRequest = {
    scopes: ["Mail.Send", "User.Read"],
};
