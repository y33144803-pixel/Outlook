/**
 * קוד זה מטפל באינטראקציות בצד הלקוח של אפליקציית יצירת טיוטות המייל
 * הקוד רץ בדפדפן של המשתמש ומתקשר עם השרת לשליחת פרטי הטופס
 */

document.addEventListener('DOMContentLoaded', () => {
    // אלמנטים מהדף
    const form = document.getElementById('emailForm');
    const fileInput = document.getElementById('attachment');
    const submitBtn = document.querySelector('button[type="submit"]');
    
    // משתנה למניעת שליחות כפולות
    let isSubmitting = false;
    
    /**
     * מאזין לאירוע שליחת הטופס
     * @param {Event} e - אירוע השליחה
     */
    form.addEventListener('submit', async (e) => {
        // מניעת שליחות כפולות
        if (isSubmitting) {
            console.log('הטופס כבר בשליחה...');
            return;
        }
        isSubmitting = true; // סימון שהטופס בשליחה
        
        e.preventDefault();
        const originalBtnText = submitBtn.textContent;
        
        try {
            // איפוס מצב קודם והכנת הממשק למצב טעינה
            submitBtn.disabled = true;
            submitBtn.textContent = 'יוצר טיוטות...';
            console.log('מתחיל תהליך יצירת טיוטות...');
            
            // בדיקת קלט חובה - וידוא שהוזנו נמענים
            const recipientsInput = document.getElementById('recipients').value.trim();
            if (!recipientsInput) {
                throw new Error('נא למלא שדה נמען');
            }

            // איסוף ועיבוד נתוני הטופס
            const formData = {
                subject: document.getElementById('subject').value || '', // נושא המייל
                recipients: recipientsInput.split(',')
                    .map(email => email.trim()) // ניקוי רווחים מיותרים
                    .filter(Boolean), // הסרת ערכים ריקים
                message: document.getElementById('message').value || '' // תוכן ההודעה
            };

            // טיפול בקובץ מצורף אם המשתמש בחר אחד
            if (fileInput.files && fileInput.files[0]) {
                try {
                    console.log('קורא קובץ מצורף...');
                    formData.fileName = fileInput.files[0].name; // שם הקובץ
                    // קריאת תוכן הקובץ לקידוד base64
                    formData.fileData = await readFileAsBase64(fileInput.files[0]);
                    console.log('הקובץ נקרא בהצלחה');
                } catch (fileError) {
                    console.error('שגיאה בקריאת הקובץ:', fileError);
                    throw new Error('שגיאה בקריאת הקובץ המצורף');
                }
            }

            console.log('שולח בקשת שרת...', {
                recipients: formData.recipients,
                hasAttachment: !!formData.fileData
            });

            // שליחת הבקשה לשרת עם הגבלת זמן
            const controller = new AbortController();
            // הגדרת timeout של 5 דקות לביטול הבקשה אם לוקח יותר מדי זמן
            const timeoutId = setTimeout(() => controller.abort(), 300000);

            try {
                console.log('שולח בקשת POST לשרת...');
                const response = await fetch('http://localhost:3000/api/create-drafts', {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json',
                    },
                    body: JSON.stringify(formData), // המרה ל-JSON
                    signal: controller.signal // מאפשר ביטול הבקשה
                });
                clearTimeout(timeoutId); // ביטול ה-timeout כי קיבלנו תשובה

                console.log('תגובה מהשרת התקבלה:', response.status);
                
                // בדיקת האם התשובה הצליחה
                if (!response.ok) {
                    // ניסיון לחלץ מידע שגיאה מהתשובה
                    const errorData = await response.json().catch(() => ({}));
                    throw new Error(errorData.message || `שגיאת שרת: ${response.status}`);
                }

                // קריאת התשובה מהשרת
                const result = await response.json();
                console.log('תוצאה:', result);
                
                // בדיקת האם הפעולה הצליחה
                if (result.success) {
                    // הצגת הודעה למשתמש על פתיחת הטיוטה
                    alert('פותח טיוטה חדשה ב-Outlook...');
                    
                    // איפוס הטופס לאחר הצלחה
                    form.reset();
                } else {
                    // עיבוד שגיאות מפורט מהשרת
                    const errorMessage = result.results 
                        ? result.results
                            .filter(r => !r.success) // סינון רק שגיאות
                            .map(r => `${r.recipient}: ${r.message || 'שגיאה לא ידועה'}`) // מיפוי להודעות קריאות
                            .join('\n') // חיבור השגיאות לשורות נפרדות
                        : result.message || 'אירעה שגיאה ביצירת הטיוטות';
                    
                    throw new Error(errorMessage);
                }
            } catch (error) {
                // טיפול בשגיאות זמן אמת
                if (error.name === 'AbortError') {
                    throw new Error('פסק הזמן להמתנה תם. נסה שוב מאוחר יותר.');
                }
                throw error; // העברת השגיאה הלאה לטיפול חיצוני
            }

        } catch (error) {
            // טיפול בשגיאות כללי
            console.error('שגיאה:', error);
            alert('אירעה שגיאה: ' + error.message);
        } finally {
            // איפוס מצב הטופס בכל מקרה (גם בהצלחה וגם בשגיאה)
            submitBtn.disabled = false; // הפעלת הכפתור מחדש
            submitBtn.textContent = originalBtnText; // החזרת הטקסט המקורי
            isSubmitting = false; // איפוס סטטוס השליחה
            console.log('איפוס מצב הטופס הושלם');
        }
    });
});

/**
 * פונקציית עזר לקריאת קובץ לקידוד base64
 * @param {File} file - אובייקט קובץ מהקלט
 * @returns {Promise<string>} Promise שמתקלקל עם מחרוזת base64
 */
function readFileAsBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        
        // טיפול בהצלחת הקריאה
        reader.onload = (e) => {
            console.log('הקובץ נקרא בהצלחה');
            // מחזיר את הנתונים בקידוד base64
            resolve(e.target.result);
        };
        
        // טיפול בשגיאות
        reader.onerror = (error) => {
            console.error('שגיאה בקריאת הקובץ:', error);
            reject(error);
        };
        
        // התחלת קריאת הקובץ
        reader.readAsDataURL(file); // קורא את הקובץ כמחרוזת base64
    });
}