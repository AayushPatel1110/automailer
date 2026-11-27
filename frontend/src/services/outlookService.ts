import {
    type IPublicClientApplication,
    type AccountInfo,
    InteractionRequiredAuthError,
} from "@azure/msal-browser";

import { loginRequest } from "../auth/msalConfig";

const GRAPH_URL = "https://graph.microsoft.com/v1.0/me/sendMail";

export async function sendOutlookEmail(
    instance: IPublicClientApplication,
    account: AccountInfo,
    recipient: string,
    subject: string,
    body: string,
    ccRecipient?: string
) {
    let tokenResponse;
    try {
        tokenResponse = await instance.acquireTokenSilent({
            ...loginRequest,
            account,
        });
    } catch (err) {
        if (err instanceof InteractionRequiredAuthError) {
            tokenResponse = await instance.acquireTokenPopup(loginRequest);
        } else {
            throw err;
        }
    }

    const toRecipients = recipient
        .split(",")
        .map((r) => r.trim())
        .filter(Boolean)
        .map((addr) => ({ emailAddress: { address: addr } }));

    const ccRecipients = ccRecipient
        ? ccRecipient
              .split(",")
              .map((r) => r.trim())
              .filter(Boolean)
              .map((addr) => ({ emailAddress: { address: addr } }))
        : [];

    // Format plain text into clean, professional HTML to avoid spam filtering
    const htmlBody = `
<div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; font-size: 15px; line-height: 1.6; color: #1e293b;">
    ${body
        .split("\n\n")
        .map((p) => `<p style="margin: 0 0 14px 0;">${p.replace(/\n/g, "<br/>")}</p>`)
        .join("")}
</div>
    `.trim();

    const response = await fetch(GRAPH_URL, {
        method: "POST",

        headers: {
            Authorization: `Bearer ${tokenResponse.accessToken}`,
            "Content-Type": "application/json",
        },

        body: JSON.stringify({
            message: {
                subject,

                body: {
                    contentType: "HTML",
                    content: htmlBody,
                },

                toRecipients,
                ...(ccRecipients.length > 0 ? { ccRecipients } : {}),
            },

            saveToSentItems: true,
        }),
    });

    if (!response.ok) {
        const error = await response.json().catch(() => ({}));
        throw new Error(
            error.error?.message || `Email sending failed (HTTP ${response.status})`
        );
    }

    return true;
}