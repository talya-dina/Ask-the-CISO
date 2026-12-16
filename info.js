function openNewEmail(type) {
    alert("נלחץ הכפתור: " + type.label);

    if (typeof Office === "undefined") {
        alert("Office אינו מוגדר (undefined)");
        return;
    }

    if (!Office.context || !Office.context.mailbox) {
        alert("Office.context.mailbox לא זמין בהקשר הזה");
        return;
    }

    if (typeof Office.context.mailbox.displayNewMessageForm !== "function") {
        alert("displayNewMessageForm אינה פונקציה בהקשר הזה");
        return;
    }

    const uniqueId = Date.now();
    const fullSubject = `OFIRSEC Security (ID: ${uniqueId}) - ${type.subject} [SEC-REQ]`;
    const tableHtml = generateCyberTable(type);

    alert("קורא ל-displayNewMessageForm...");

    Office.context.mailbox.displayNewMessageForm(
        {
            toRecipients: ["info@ofirsec.co.il"],
            subject: fullSubject,
            htmlBody: tableHtml
        },
        (result) => {
            alert("חזר callback. סטטוס: " + (result ? result.status : "אין result"));
            if (result && result.status === Office.AsyncResultStatus.Failed) {
                alert("שגיאה: " + (result.error ? result.error.message : JSON.stringify(result.error)));
            }
        }
    );
}
