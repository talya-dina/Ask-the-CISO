const requestTypes = [
    {
        id: "internet",
        label: "יציאה מיוחדת לאינטרנט",
        subject: "בקשה ליציאה מיוחדת של רכיב לאינטרנט",
        questions: [
            "שם הרכיב שנדרש לצאת לאינטרנט",
            "כתובות הIP של הרכיב הנדרש לצאת (במידה וקיימת כתובת קבועה)",
            "רשימת האתרים/ כתובות ה IP אליהם השירות נדרש לצאת",
            "תיאור הצורך ביציאה לאינטרנט (במידה ונדרש לכלל האינטרנט יש לנמק)",
            "פורט נדרש ליציאה לעולם",
            "הסבר על סיבת הפורט הספציפי"
        ]
    },
    {
        id: "privileges",
        label: "הרשאות פריבילגיות",
        subject: "בקשה למתן הרשאות פריבילגיות ברשת",
        questions: [
            "מטרת ההרשאה והגדרות התפקיד",
            "לאיזה קבוצות חזקות המשתמש יצטרף",
            "מייל המשתמש",
            "תפקיד",
            "באיזה סביבה המשתמש ימצא (פנימית / עננית / אפליקטיבית)"
        ]
    },
    {
        id: "generic",
        label: "משתמש גנרי / סרביס",
        subject: "בקשה לפתיחת משתמש גנרי (לרבות סרביס)",
        questions: [
            "שם המשתמש הגנרי",
            "תפקיד המשתמש / סיבה לפתיחתו",
            "הרשאות נדרשות",
            "עמדות או מערכות אליהם יהיה רשאי לגשת"
        ]
    },
    {
        id: "software",
        label: "תוכנה / מערכת חדשה",
        subject: "בקשה לתוכנה/תוסף /מערכת חדשה",
        questions: [
            "שם התוכנה",
            "שם החברה",
            "קישור לאתר הרלוונטי",
            "סוג התוכנה (מקומית / עננית / לא ידוע)",
            "האם נדרש רשיון/חינמי",
            "מטרת התוכנה",
            "אילו משתמשים צפויים להשתמש בתוכנה",
            "תיאור הצורך בתוכנה"
        ]
    },
    {
        id: "gritta",
        label: "תיעוד גריטה",
        subject: "תיעוד גריטה",
        questions: [
            "תאריך ביצוע הגריטה",
            "שם מבצע הגריטה",
            "מקום ביצוע הגריטה",
            "הרכיב שנגרט",
            "המידע שהיה על הרכיב"
        ]
    },
    {
        id: "survey",
        label: "פרסום טופס או סקר",
        subject: "פרסום טופס או סקר",
        questions: [
            "שם המחלקה",
            "תאריך פתיחת הטופס",
            "תאריך סגירת הטופס",
            "שם הטופס / סקר",
            "הנתונים שיאספו בטופס / סקר",
            "כתובות לטופס / סקר",
            "מערכת עליה מתבסס הטופס / סקר"
        ]
    },
    {
        id: "open_source",
        label: "בקשה לקוד פתוח",
        subject: "בקשה לאישור ושימוש בתוכנת קוד פתוח (Open Source)",
        questions: [
            "שם המערכת",
            "סוג המערכת",
            "כתובת האתר הרשמי",
            "דף ההורדה",
            "מטרת המערכת",
            "פירוט מורחב על המערכת",
            "פירוט הבקשה והשימוש המתבקש במערכת",
            "היכן תותקן המערכת",
            "הרשאות גישה למערכת",
            "סוג רישוי",
            "מספר עדכונים",
            "מספר גרסה",
            "תאריך עדכון אחרון",
            "קריאות פתוחות",
            "קריאות סגורות"
        ]
    },
    {
        id: "general",
        label: "אישור כללי אחר",
        subject: "אישור כללי/אחר",
        questions: [
            "פירוט פרטי האישור והצורך בו"
        ]
    }
];

function renderButtons() {
    const list = document.getElementById("button-list");
    if (!list) return;

    list.innerHTML = "";
    requestTypes.forEach((type) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "request-btn";
        btn.textContent = type.label;
        btn.addEventListener("click", () => handleRequestClick(type));
        list.appendChild(btn);
    });
}

if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", renderButtons);
} else {
    renderButtons();
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(() => {
        renderButtons();
    });
}

function showDraftConfirmModal(onConfirmReplace) {
    const existing = document.getElementById("draft-confirm-overlay");
    if (existing) existing.remove();

    const overlay = document.createElement("div");
    overlay.id = "draft-confirm-overlay";
    overlay.style.cssText = `
        position: fixed;
        inset: 0;
        background: rgba(0, 0, 0, 0.35);
        display: flex;
        align-items: center;
        justify-content: center;
        padding: 16px;
        z-index: 9999;
        direction: rtl;
    `;

    const box = document.createElement("div");
    box.style.cssText = `
        background: #ffffff;
        border-radius: 12px;
        padding: 20px;
        max-width: 340px;
        width: 100%;
        box-shadow: 0 12px 30px rgba(0, 0, 0, 0.18);
        text-align: right;
        font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
    `;

    box.innerHTML = `
        <h3 style="margin: 0 0 8px 0; font-size: 16px; color: #05335c;">כבר קיים מלל במייל הנוכחי</h3>
        <p style="margin: 0 0 16px 0; font-size: 13.5px; color: #505050; line-height: 1.5;">
            נראה שכבר כתבת משהו בטיוטה. להחליף את התוכן הקיים בטופס הבקשה, או לשמור על המייל כמו שהוא?
        </p>
        <div style="display: flex; gap: 10px; justify-content: flex-start;">
            <button id="confirm-replace-btn" type="button" style="flex: 1; padding: 10px 12px; border: none; border-radius: 8px; background: #0078d4; color: #fff; font-weight: 600; cursor: pointer;">
                החלף לטופס
            </button>
            <button id="cancel-replace-btn" type="button" style="flex: 1; padding: 10px 12px; border: 1px solid #d0d7de; border-radius: 8px; background: #f6f8fa; color: #323130; font-weight: 600; cursor: pointer;">
                שמור על המייל
            </button>
        </div>
    `;

    overlay.appendChild(box);
    document.body.appendChild(overlay);

    document.getElementById("cancel-replace-btn").addEventListener("click", () => {
        overlay.remove();
    });

    document.getElementById("confirm-replace-btn").addEventListener("click", () => {
        overlay.remove();
        onConfirmReplace();
    });
}

function injectIntoCurrentCompose(item, type, fullSubject, tableHtml) {
    item.body.setAsync(
        tableHtml,
        { coercionType: Office.CoercionType.Html },
        (result) => {
            if (result && result.status === Office.AsyncResultStatus.Failed) {
                alert("שגיאה בהזרקת הטופס למייל: " + (result.error ? result.error.message : "שגיאה לא ידועה"));
                return;
            }

            if (item.subject && typeof item.subject.setAsync === "function") {
                item.subject.setAsync(fullSubject);
            }

            if (item.to && typeof item.to.getAsync === "function" && typeof item.to.addAsync === "function") {
                const targetEmail = "info@ofirsec.co.il";
                item.to.getAsync((toResult) => {
                    const currentRecipients =
                        toResult && toResult.status === Office.AsyncResultStatus.Succeeded && Array.isArray(toResult.value)
                            ? toResult.value
                            : [];

                    const alreadyExists = currentRecipients.some(
                        (r) => r && typeof r.emailAddress === "string" && r.emailAddress.toLowerCase() === targetEmail.toLowerCase()
                    );

                    if (!alreadyExists) {
                        item.to.addAsync([{ emailAddress: targetEmail, displayName: "OFIRSEC" }]);
                    }
                });
            }
        }
    );
}

function handleRequestClick(type) {
    if (typeof Office === "undefined" || !Office.context || !Office.context.mailbox) {
        alert("הפעולה זמינה רק מתוך Outlook.");
        return;
    }

    const uniqueId = Date.now();
    const fullSubject = `OFIRSEC Security (ID: ${uniqueId}) - ${type.subject} [SEC-REQ]`;
    const tableHtml = generateCyberTable(type);
    const item = Office.context.mailbox.item;

    if (item && item.body && typeof item.body.setAsync === "function") {
        if (typeof item.body.getAsync === "function") {
            item.body.getAsync(Office.CoercionType.Text, (getResult) => {
                const existingText =
                    getResult && getResult.status === Office.AsyncResultStatus.Succeeded && typeof getResult.value === "string"
                        ? getResult.value.trim()
                        : "";

                if (existingText.length > 0) {
                    showDraftConfirmModal(() => {
                        injectIntoCurrentCompose(item, type, fullSubject, tableHtml);
                    });
                } else {
                    injectIntoCurrentCompose(item, type, fullSubject, tableHtml);
                }
            });
        } else {
            injectIntoCurrentCompose(item, type, fullSubject, tableHtml);
        }
        return;
    }

    if (typeof Office.context.mailbox.displayNewMessageForm === "function") {
        Office.context.mailbox.displayNewMessageForm(
            {
                toRecipients: ["info@ofirsec.co.il"],
                subject: fullSubject,
                htmlBody: tableHtml
            },
            (result) => {
                if (result && result.status === Office.AsyncResultStatus.Failed) {
                    alert("שגיאה בפתיחת המייל: " + (result.error ? result.error.message : "שגיאה לא ידועה"));
                }
            }
        );
        return;
    }

    alert("הפעולה אינה נתמכת בהקשר הנוכחי של Outlook.");
}

function generateCyberTable(type) {
    const cleanTitle = type.label.replace(/[^\u0590-\u05FF\s/()-]/g, "").trim();

    const rows = type.questions
        .map((q) => `
            <tr>
                <td style="border: 1px solid #dbe6f2; padding: 14px 12px; background-color: #f4f8fc; color: #1f385c; font-weight: bold; width: 38%; text-align: right; font-size: 13.5px; vertical-align: middle; word-break: break-word; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">${q}</td>
                <td style="border: 1px solid #dbe6f2; padding: 14px 12px; background-color: #ffffff; text-align: right; color: #111111; font-size: 15px; width: 62%; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">&nbsp;</td>
            </tr>
        `)
        .join("");

    return `
        <div dir="rtl" style="font-family: 'Segoe UI', Tahoma, Arial, sans-serif; background-color: #f4f7f9; text-align: right; padding: 30px 12px;">
            <table cellpadding="0" cellspacing="0" border="0" style="background-color: #ffffff; width: 100%; max-width: 600px; border: 1px solid #dce6f1; border-radius: 16px; margin: 0 auto; direction: rtl; text-align: right;">
                <tbody>
                    <tr>
                        <td height="6" style="background-color: #0a67b5; font-size: 1px; line-height: 1px;">&nbsp;</td>
                    </tr>
                    <tr>
                        <td style="padding: 28px 24px; direction: rtl; text-align: right;">
                            <h2 style="margin: 0 0 8px 0; font-size: 21px; color: #05335c; font-weight: 700; line-height: 1.3; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">
                                טופס בקשה: ${cleanTitle}
                            </h2>
                            <div style="width: 45px; height: 3px; background-color: #5bb8c9; border-radius: 2px; margin-bottom: 14px;"></div>

                            <p style="margin: 0 0 14px 0; font-size: 14px; color: #505050; line-height: 1.5; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">
                                אנא מלאו את הפרטים בשדות מטה והשיבו למייל זה.
                            </p>

                            <p style="margin: 0 0 22px 0; font-size: 13px; color: #d93025; font-weight: bold; border-top: 1px dashed rgba(217, 48, 37, 0.2); padding-top: 12px; line-height: 1.4; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">
                                חובה למלא את כלל הסעיפים על מנת שיתקבל מענה לבקשה.
                            </p>

                            <table dir="rtl" cellpadding="0" cellspacing="0" border="0" style="width: 100%; border-collapse: collapse; background-color: #ffffff; border: 1px solid #cfe0f2;">
                                <tbody>
                                    ${rows}
                                </tbody>
                            </table>
                        </td>
                    </tr>
                </tbody>
            </table>

            <table cellpadding="0" cellspacing="0" border="0" style="width: 100%; max-width: 600px; margin: 22px auto 0 auto; direction: rtl;">
                <tbody>
                    <tr>
                        <td style="text-align: center;">
                            <p style="margin: 0; font-size: 15px; font-weight: bold; color: #001529; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">תודה רבה על שיתוף הפעולה!</p>
                            <p style="margin: 4px 0 12px 0; color: #0a67b5; font-size: 13.5px; font-weight: bold; font-family: 'Segoe UI', Tahoma, Arial, sans-serif;">צוות אבטחת מידע OFIRSEC</p>
                            <img src="https://ofirsec.co.il/wp-content/uploads/2024/06/logo-big-cyber-1-1-1024x448.png" alt="OFIRSEC Logo" width="150" style="width: 150px; height: auto; display: block; margin: 0 auto; border: 0;">
                        </td>
                    </tr>
                </tbody>
            </table>
        </div>
    `;
}
