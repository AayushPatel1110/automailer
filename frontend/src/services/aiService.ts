export interface EmailGenerateOptions {
    type: string;
    startDate: string;
    endDate?: string;
    reason: string;
    tone?: "formal" | "concise" | "urgent";
    senderName?: string;
    handoverContact?: string;
    apiKey?: string;
}

export interface GeneratedEmail {
    subject: string;
    body: string;
}

/**
 * Generates an email subject and body using either Gemini AI or a smart fallback engine.
 */
export async function generateLeaveEmail(options: EmailGenerateOptions): Promise<GeneratedEmail> {
    const geminiKey = options.apiKey || import.meta.env.VITE_GEMINI_API_KEY || localStorage.getItem("gemini_api_key");

    if (geminiKey) {
        try {
            return await generateWithGemini(options, geminiKey);
        } catch (error) {
            console.warn("Gemini API call failed, falling back to smart template engine:", error);
        }
    }

    return generateWithSmartTemplate(options);
}

async function generateWithGemini(options: EmailGenerateOptions, apiKey: string): Promise<GeneratedEmail> {
    const isSingleDay = !options.endDate || options.endDate === options.startDate;
    const dateRangeStr = isSingleDay
        ? `on ${options.startDate}`
        : `from ${options.startDate} to ${options.endDate}`;

    const prompt = `You are an expert executive communication assistant. 
Write a professional workplace email for an employee submitting a "${options.type}" request.

Parameters:
- Request Type: ${options.type}
- Duration: ${dateRangeStr}
- Specific reason/context: ${options.reason || "Standard request"}
- Tone: ${options.tone || "formal"}
- Sender Name: ${options.senderName || "The Employee"}
- Backup/Handover person: ${options.handoverContact || "None specified"}

Requirements:
- Subject line must be crisp, clear, and include the request type and dates (e.g. "Leave Application - [Dates] - [Name]").
- The email body should be courteous, clear, mention availability on phone/Teams/Slack if applicable, and offer handover reassurance.
- Output JSON ONLY in the following format:
{
  "subject": "Your subject line here",
  "body": "Your email body here"
}`;

    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`;
    const response = await fetch(endpoint, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: {
                responseMimeType: "application/json",
                temperature: 0.3,
            },
        }),
    });

    if (!response.ok) {
        throw new Error(`Gemini API error: ${response.statusText}`);
    }

    const data = await response.json();
    const text = data?.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!text) {
        throw new Error("Empty response from AI");
    }

    const parsed = JSON.parse(text);
    return {
        subject: parsed.subject || `${options.type} - ${options.startDate}`,
        body: parsed.body || "",
    };
}

function generateWithSmartTemplate(options: EmailGenerateOptions): GeneratedEmail {
    const { type, startDate, endDate, reason, tone = "formal", senderName = "Regards", handoverContact } = options;
    const isSingleDay = !endDate || endDate === startDate;
    const dateStr = isSingleDay ? startDate : `${startDate} to ${endDate}`;

    let subject = "";
    let body = "";

    const cleanType = type.toLowerCase();

    if (cleanType.includes("sick") || cleanType.includes("medical")) {
        subject = `Sick Leave Notification - ${dateStr} - ${senderName}`;
        if (tone === "concise") {
            body = `Dear Manager,

I am writing to notify you that I am unwell today (${dateStr}) and will be unable to work. 

I will keep you updated on my recovery and resume duties as soon as I am feeling better. In case of an urgent matter, please feel free to reach me on my mobile.

Thank you for your understanding.

Best regards,
${senderName}`;
        } else {
            body = `Dear Manager,

I am writing to formally request sick leave for ${isSingleDay ? `today, ${startDate}` : `the period from ${startDate} to ${endDate}`}, as I am suffering from ${reason || "an acute illness"} and need medical rest to recover.

${handoverContact ? `I have briefed ${handoverContact} regarding any ongoing urgent priorities.` : "I will ensure any pending urgent deliverables are addressed promptly upon my return."}

I will remain available via phone for urgent emergencies if needed. Thank you for your support and understanding.

Warm regards,
${senderName}`;
        }
    } else if (cleanType.includes("wfh") || cleanType.includes("work from home")) {
        subject = `Work From Home Request - ${dateStr} - ${senderName}`;
        body = `Dear Manager,

I would like to request permission to work from home on ${dateStr}.

Reason: ${reason || "Personal commitments requiring my presence at home"}.

I will be fully available during regular working hours across Slack, Microsoft Teams, and email, with no disruption to ongoing tasks.

Thank you for accommodating this request.

Best regards,
${senderName}`;
    } else if (cleanType.includes("emergency") || cleanType.includes("urgent")) {
        subject = `Urgent: Emergency Leave Request - ${dateStr} - ${senderName}`;
        body = `Dear Manager,

Please accept this email as an emergency leave application for ${dateStr} due to an unexpected personal emergency (${reason || "unforeseen family matter"}).

I will do my best to check emails periodically and will resume work as soon as the situation is resolved.

Thank you for your understanding and prompt consideration.

Sincerely,
${senderName}`;
    } else {
        // General Leave / PTO / Vacation
        subject = `Leave Application: ${type} (${dateStr}) - ${senderName}`;
        body = `Dear Manager,

I am writing to formally apply for ${type.toLowerCase()} for ${isSingleDay ? startDate : `from ${startDate} to ${endDate}`}.

${reason ? `Reason: ${reason}\n\n` : ""}${handoverContact ? `I have coordinated with ${handoverContact} to handle any critical tasks during my absence.` : "I have planned my tasks ahead to ensure smooth coverage during my time off."}

Kindly approve my leave request. Please let me know if you need any additional information.

Thank you,
${senderName}`;
    }

    return { subject, body };
}
