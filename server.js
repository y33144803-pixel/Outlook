/**
 * express - מסגרת לשרת אינטרנט
 * cors - מאפשר גישה חוצת-מקורות (Cross-Origin Resource Sharing)
 * body-parser - מנתח את גוף הבקשות HTTP
 * path - כלי לעבודה עם נתיבי קבצים
 * fs - מודול לעבודה עם מערכת הקבצים
 * child_process - הרצת פקודות מערכת
 */
const express = require('express');
const cors = require('cors');
const bodyParser = require('body-parser');
const path = require('path');
const fs = require('fs');
const { exec } = require('child_process');

// יצירת אפליקציית Express
const app = express();
// הגדרת פורט ברירת מחדל ל-3000, אלא אם מוגדר אחרת
const PORT = process.env.PORT || 3000;

// Middleware - שכבות ביניים
app.use(cors()); // מאפשר גישה מכל דומיין
app.use(bodyParser.json({ limit: '50mb' })); // מגביל את גודל הבקשה ל-50MB
app.use(express.static(path.join(__dirname))); // מגיש קבצים סטטיים מתיקיית הפרויקט

// נתיבים (Routes)
// דף הבית - מחזיר את קובץ ה-HTML הראשי
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'index.html'));
});

/**
 * נקודת קצה ליצירת טיוטות מייל
 * מקבלת את פרטי הטופס ויוצרת טיוטה ב-Outlook
 */
app.post('/api/create-drafts', async (req, res) => {
    console.log('קיבלתי בקשת יצירת טיוטות חדשה');
    
    try {
        // פירוק פרטי הבקשה
        const { 
            subject = '',      // נושא המייל
            recipients = [],   // רשימת נמענים
            message = '',      // תוכן ההודעה
            fileName = null,   // שם הקובץ המצורף
            fileData = null    // תוכן הקובץ המקודד ב-base64
        } = req.body;
        
        // בדיקת תקינות קלט - וידוא שיש לפחות נמען אחד
        if (!Array.isArray(recipients) || recipients.length === 0) {
            return res.status(400).json({ 
                success: false, 
                message: 'נדרש למלא לפחות נמען אחד' 
            });
        }

        // יצירת תיקייה זמנית לקבצים אם לא קיימת
        const tempDir = path.join('C:', 'temp_outlook_drafts');
        if (!fs.existsSync(tempDir)) {
            fs.mkdirSync(tempDir, { recursive: true });
            console.log(`נוצרה תיקייה זמנית חדשה ב: ${tempDir}`);
        }

        // טיפול בקובץ מצורף אם קיים
        let tempFilePath = null;
        if (fileData && fileName) {
            try {
                // יצירת נתיב מלא לקובץ הזמני
                tempFilePath = path.join(tempDir, fileName);
                
                // ניקוי המידע מקידוד base64
                const base64Data = fileData.includes('base64,') 
                    ? fileData.split('base64,')[1] 
                    : fileData;
                    
                // המרה מ-base64 לבינארי
                const fileBuffer = Buffer.from(base64Data, 'base64');
                
                // שמירת הקובץ הזמני
                fs.writeFileSync(tempFilePath, fileBuffer);
                console.log(`שמרתי קובץ זמני ב: ${tempFilePath}`);
            } catch (fileError) {
                console.error('שגיאה בשמירת קובץ זמני:', fileError);
                return res.status(500).json({
                    success: false,
                    message: 'שגיאה בשמירת קובץ זמני',
                    error: fileError.message
                });
            }
        }

        try {
            // שליחת תשובה מיידית ללקוח - לא מחכים לסיום הפעלת הסקריפטים
            res.json({ 
                success: true,
                message: 'פתיחת טיוטות...'
            });

            // מערך לתיעוד תוצאות השליחה (לצורכי לוג בלבד)
            const results = [];

            // פונקציה לטיפול בהשלמת שליחות
            const handleCompletion = (recipient, success, message) => {
                results.push({ recipient, success, message });
                console.log(`טיפול בפנייה ל-${recipient}: ${success ? 'הצלחה' : 'כישלון'} - ${message}`);
                
                // מחיקת הקובץ הזמני אם זו הפעולה האחרונה
                if (results.length === recipients.length && tempFilePath) {
                    try { 
                        fs.unlinkSync(tempFilePath); 
                        console.log('נמחק קובץ זמני:', tempFilePath);
                    } catch (e) {
                        console.error('שגיאה במחיקת קובץ זמני:', e);
                    }
                }
            };
            for (const recipient of recipients) {
                // יצירת סקריפט VBS פשוט ויעיל
                const vbsScript = `
                    Option Explicit
                    On Error Resume Next
                    
                    ' הגדרת משתנים
                    Dim objOutlook, objMail, objShell
                    
                    ' יצירת אובייקט אאוטלוק
                    Set objOutlook = CreateObject("Outlook.Application")
                    
                    ' בדיקה אם האובייקט נוצר בהצלחה
                    If objOutlook Is Nothing Then
                        ' ניסיון חלופי לפתיחת Outlook
                        Set objShell = CreateObject("WScript.Shell")
                        objShell.Run "outlook"
                        WScript.Sleep 5000
                        Set objOutlook = CreateObject("Outlook.Application")
                        
                        If objOutlook Is Nothing Then
                            WScript.Quit 1
                        End If
                    End If
                    
                    ' יצירת הודעת דואר חדשה
                    Set objMail = objOutlook.CreateItem(0) ' 0 = olMailItem
                    
                    ' הגדרת פרטי ההודעה
                    objMail.Subject = "${subject.replace(/"/g, '""')}"
                    objMail.To = "${recipient}"
                    objMail.Body = "${message.replace(/\r\n/g, '" & vbCrLf & "').replace(/"/g, '""')}"
                    
                    ' הוספת קובץ מצורף אם קיים
                    ${tempFilePath ? `
                    Dim objFSO
                    Set objFSO = CreateObject("Scripting.FileSystemObject")
                    If objFSO.FileExists("${tempFilePath.replace(/\\/g, '\\\\')}") Then
                        On Error Resume Next
                        objMail.Attachments.Add "${tempFilePath.replace(/\\/g, '\\\\')}"
                        If Err.Number <> 0 Then
                            WScript.Echo "שגיאה בהוספת קובץ מצורף: " & Err.Description
                        End If
                        On Error Goto 0
                    End If
                    ` : ''}
                    
                    ' הצגת חלון ההודעה
                    objMail.Display True
                    
                    ' ניקוי משתנים
                    Set objMail = Nothing
                    Set objOutlook = Nothing
                    
                    WScript.Quit 0
                `;
                
                // יצירת תיקייה זמנית אם לא קיימת
                if (!fs.existsSync(tempDir)) {
                    fs.mkdirSync(tempDir, { recursive: true });
                }
                
                // יצירת שם קובץ VBS ייחודי
                const vbsPath = path.join(tempDir, `draft_${Date.now()}.vbs`);
                
                try {
                    // שמירת קובץ ה-VBS הזמני
                    fs.writeFileSync(vbsPath, vbsScript, 'utf8');
                    console.log(`נוצר קובץ VBS זמני: ${vbsPath}`);
                    
                    // שליחת תשובה מיידית ללקוח
                    res.json({ 
                        success: true,
                        message: 'פתיחת טיוטות...'
                    });
                    
                    // שמירת הקובץ עם קידוד UTF-16 LE (Unicode) שנתמך טוב יותר ב-VBS
                    fs.writeFileSync(vbsPath, vbsScript, { encoding: 'utf16le' });
                    console.log(`נוצר קובץ VBS זמני: ${vbsPath}`);
                    
                    // הרצת הפקודה עם אפשרויות מתאימות
                    // שימוש ב-wscript במקום cscript כדי למנוע חלון קונסולה
                    const command = `start "" /b wscript.exe //nologo "${vbsPath.replace(/\\/g, '\\\\')}"`;
                    console.log(`מפעיל פקודה: ${command}`);
                    
                    // הרצת הסקריפט עם טיפול בשגיאות
                    const child = exec(command, { windowsHide: true }, (error, stdout, stderr) => {
                        // הדפסת פלט אם קיים
                        if (stdout) console.log(`פלט: ${stdout}`);
                        if (stderr) console.error(`שגיאה: ${stderr}`);
                        
                        // מחיקת קובץ ה-VBS לאחר השימוש
                        try { 
                            if (fs.existsSync(vbsPath)) {
                                fs.unlinkSync(vbsPath);
                                console.log(`נמחק קובץ VBS זמני: ${vbsPath}`);
                            }
                        } catch (e) {
                            console.error('שגיאה במחיקת קובץ VBS:', e);
                        }
                        
                        // טיפול בתוצאות ההרצה
                        if (error) {
                            console.error(`שגיאה בשליחת ל-${recipient}:`, error.message);
                            handleCompletion(recipient, false, error.message);
                        } else {
                            console.log(`נפתחה טיוטה בהצלחה עבור: ${recipient}`);
                            handleCompletion(recipient, true, 'נפתחה טיוטה בהצלחה');
                        }
                    });
                    
                    // טיפול בשגיאות בזמן הריצה
                    child.on('error', (error) => {
                        console.error(`שגיאה בהרצת הסקריפט: ${error.message}`);
                        handleCompletion(recipient, false, `שגיאה בהרצת הסקריפט: ${error.message}`);
                    });
                    
                } catch (error) {
                    console.error(`שגיאה ביצירת או הרצת הסקריפט: ${error.message}`);
                    handleCompletion(recipient, false, `שגיאה ביצירת או הרצת הסקריפט: ${error.message}`);
                    
                    // ניסיון למחוק את הקובץ הזמני גם במקרה של שגיאה
                    try {
                        if (fs.existsSync(vbsPath)) {
                            fs.unlinkSync(vbsPath);
                        }
                    } catch (e) {
                        console.error('שגיאה בניקוי קבצים זמניים:', e);
                    }
                }
                
                // המתנה קצרה בין שליחות למניעת עומס על המערכת
                console.log(`ממתין 500 מילישניות לפני השליחה הבאה...`);
                await new Promise(resolve => setTimeout(resolve, 500));
            }

        } catch (innerError) {
            // טיפול בשגיאות כללי בתהליך יצירת הטיוטות
            console.error('שגיאה ביצירת הטיוטה:', innerError);
            return res.status(500).json({
                success: false,
                message: 'שגיאה ביצירת הטיוטה',
                error: innerError.message
            });
        }

    } catch (error) {
        // טיפול בשגיאות בלתי צפויות
        console.error('שגיאה כללית ביצירת טיוטות:', error);
        res.status(500).json({ 
            success: false, 
            message: 'אירעה שגיאה כללית בשרת',
            error: process.env.NODE_ENV === 'development' ? error.message : 'שגיאה פנימית בשרת'
        });
    }
});

/**
 * Middleware לטיפול בשגיאות
 * תופס כל שגיאה שלא נתפסה קודם לכן
 */
app.use((err, req, res, next) => {
    console.error('שגיאה כללית בשרת:', err);
    
    // שליחת תשובת שגיאה ללקוח
    res.status(500).json({
        success: false,
        message: 'אירעה שגיאה כללית בשרת',
        // הצגת פרטי השגיאה רק בסביבת פיתוח
        error: process.env.NODE_ENV === 'development' ? err.message : {}
    });
});

/**
 * הפעלת שרת ה-Web
 * פותח את השרת ומאזין לפורט המוגדר
 */
app.listen(PORT, () => {
    console.log(`🚀 השרת רץ בכתובת: http://localhost:${PORT}`);
    console.log('📁 תיקיית קבצים זמניים:', path.join('C:', 'temp_outlook_drafts'));
    
    // וידוא שהתיקייה הזמנית קיימת
    const tempDir = path.join('C:', 'temp_outlook_drafts');
    if (!fs.existsSync(tempDir)) {
        fs.mkdirSync(tempDir, { recursive: true });
        console.log('📂 נוצרה תיקייה זמנית חדשה ב:', tempDir);
    }
    
    console.log('✅ השרת מוכן וממתין לבקשות...');
});