/**
 * ฟังก์ชันเริ่มต้นสำหรับ Web App
 */
function doGet() {
    return HtmlService.createTemplateFromFile('index')
        .evaluate()
        .setTitle('ระบบบัญชีสวนยางพารา')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * ฟังก์ชันสำหรับการรวมไฟล์ HTML
 */
function include(filename) {
    return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * ตัวแปรหลักสำหรับระบุ Google Sheet ID
 */
const SPREADSHEET_ID = '1hWeqFn0oDyR5yzW3CFIMR3b0oXt4eEoCgjF1mK-CqYQ';

// --- ตั้งค่าเพิ่มเติม (ใส่ข้อมูลของคุณหลังจากได้ Token/ID มาแล้ว) ---
const TELEGRAM_BOT_TOKEN = '8689785428:AAHpQ4yuQOejOypmPVfZyK5SsW2gML2th4w';
const TELEGRAM_CHAT_ID = '-5011278376';
const DRIVE_FOLDER_NAME = 'RubberLedger_Images';

/**
 * ฟังก์ชันกลางสำหรับดึง Spreadsheet (เผื่อกรณีสลับไฟล์ในอนาคต)
 */
function getSS() {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * ฟังก์ชันสร้างโครงสร้างฐานข้อมูลใน Google Sheet
 */
function setupDatabase() {
    const ss = getSS();

    // 1. สร้างตารางบันทึกรายการ (Transactions) - เพิ่มคอลัมน์ ImageURL
    let transactionSheet = ss.getSheetByName('Transactions');
    if (!transactionSheet) {
        transactionSheet = ss.insertSheet('Transactions');
        transactionSheet.appendRow(['ID', 'วันที่', 'ประเภท', 'หมวดหมู่', 'จำนวนเงิน', 'หมายเหตุ', 'ImageURL']);
        transactionSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#e0e0e0');
        transactionSheet.setFrozenRows(1);
    } else {
        // ถ้ามีอยู่แล้ว ตรวจสอบว่ามีคอลัมน์รูปไหม
        if (transactionSheet.getLastColumn() < 7) {
            transactionSheet.getRange(1, 7).setValue('ImageURL').setFontWeight('bold').setBackground('#e0e0e0');
        }
    }

    // 2. สร้างตารางหมวดหมู่ (เหมือนเดิม)
    let categorySheet = ss.getSheetByName('Categories');
    if (!categorySheet) {
        categorySheet = ss.insertSheet('Categories');
        categorySheet.appendRow(['ประเภท', 'หมวดหมู่']);
        categorySheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#e0e0e0');
        const defaultCategories = [
            ['รายได้', 'ขายยางก้อนถ้วย'], ['รายได้', 'ขายน้ำยางสด'], ['รายได้', 'ขายขี้ยาง'],
            ['รายจ่าย', 'ค่าปุ๋ย'], ['รายจ่าย', 'ค่าจ้างคนกรีด'], ['รายจ่าย', 'ค่าอุปกรณ์'], ['รายจ่าย', 'ค่าน้ำมัน'],
        ];
        categorySheet.getRange(2, 1, defaultCategories.length, 2).setValues(defaultCategories);
        categorySheet.setFrozenRows(1);
    }

    // 3. สร้างตารางผู้ใช้ (เหมือนเดิม)
    let userSheet = ss.getSheetByName('Users');
    if (!userSheet) {
        userSheet = ss.insertSheet('Users');
        userSheet.appendRow(['Username', 'Password', 'Role', 'Name']);
        userSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#e0e0e0');
        const defaultUsers = [
            ['admin', 'admin123', 'admin', 'ผู้ดูแลระบบ'],
            ['audit', 'audit123', 'audit', 'ผู้ตรวจสอบ'],
            ['staff', 'staff123', 'data_entry', 'คนงาน'],
            ['viewer', 'viewer123', 'viewer', 'ผู้ชม'],
        ];
        userSheet.getRange(2, 1, defaultUsers.length, 4).setValues(defaultUsers);
    }

    // 4. สร้างโฟลเดอร์เก็บรูปใน Drive (ถ้ายังไม่มี)
    const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
    if (!folders.hasNext()) {
        DriveApp.createFolder(DRIVE_FOLDER_NAME);
    }

    return "บันทึกโครงสร้างฐานข้อมูลและระบบไฟล์สำเร็จ!";
}

/**
 * ฟังก์ชันสำหรับการตรวจสอบการเข้าสู่ระบบ
 */
function checkLogin(username, password) {
    const ss = getSS();
    const sheet = ss.getSheetByName('Users');
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        if (data[i][0] == username && data[i][1] == password) {
            return {
                status: 'success',
                user: {
                    username: data[i][0],
                    role: data[i][2],
                    name: data[i][3]
                }
            };
        }
    }
    return { status: 'error', message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
}

/**
 * ฟังก์ชันบันทึกรายการใหม่ (เพิ่มการตรวจสอบสิทธิ์และ Telegram)
 */
function addTransaction(data, role, imageFile) {
    if (role === 'audit' || role === 'viewer') {
        return { status: 'error', message: 'คุณไม่มีสิทธิ์บันทึกข้อมูล' };
    }

    const ss = getSS();
    const sheet = ss.getSheetByName('Transactions');
    const id = new Date().getTime();

    let imageUrl = '';
    if (imageFile) {
        imageUrl = uploadToDrive(imageFile.data, imageFile.name);
    }

    sheet.appendRow([
        id,
        data.date,
        data.type,
        data.category,
        data.amount,
        data.note,
        imageUrl
    ]);

    // แจ้งเตือน Telegram
    if (TELEGRAM_BOT_TOKEN && TELEGRAM_CHAT_ID) {
        const msg = `🧾 *มีการบันทึกใหม่*\nวันที่: ${data.date}\nประเภท: ${data.type}\nหมวดหมู่: ${data.category}\nจำนวนเงิน: ${parseFloat(data.amount).toLocaleString()} บาท\nหมายเหตุ: ${data.note || '-'}`;
        sendTelegram(msg);
    }

    return { status: 'success', message: 'บันทึกข้อมูลเรียบร้อยแล้ว' };
}

/**
 * ฟังก์ชันส่ง Telegram
 */
function sendTelegram(message) {
    const url = `https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`;
    const options = {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify({
            chat_id: TELEGRAM_CHAT_ID,
            text: message,
            parse_mode: 'Markdown'
        })
    };
    try { UrlFetchApp.fetch(url, options); } catch (e) { console.error(e); }
}

/**
 * ฟังก์ชันอัปโหลดรูป
 */
function uploadToDrive(base64Data, filename) {
    const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(DRIVE_FOLDER_NAME);

    const splitData = base64Data.split(',');
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const decodedData = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(decodedData, contentType, filename);

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
}

/**
 * ฟังก์ชันดึงข้อมูลหมวดหมู่
 */
function getCategories() {
    const ss = getSS();
    const sheet = ss.getSheetByName('Categories');
    const data = sheet.getDataRange().getValues();
    data.shift(); // ลบหัวตาราง

    return data.map(row => ({
        type: row[0],
        name: row[1]
    }));
}

/**
 * ฟังก์ชันดึงข้อมูลสรุป
 */
function getSummary(startDate, endDate) {
    const ss = getSS();
    const sheet = ss.getSheetByName('Transactions');
    const data = sheet.getDataRange().getValues();
    data.shift();

    let income = 0;
    let expense = 0;

    data.forEach(row => {
        const rowDate = new Date(row[1]);
        // กรองวันที่ถ้ามีการส่งมา
        if (startDate && rowDate < new Date(startDate)) return;
        if (endDate && rowDate > new Date(endDate)) return;

        const amount = parseFloat(row[4]);
        if (row[2] === 'รายได้') income += amount;
        else if (row[2] === 'รายจ่าย') expense += amount;
    });

    return {
        income: income,
        expense: expense,
        balance: income - expense
    };
}

/**
 * ฟังก์ชันดึงรายการทั้งหมด (สำหรับ Audit และ Admin)
 */
function getAllTransactions() {
    const ss = getSS();
    const sheet = ss.getSheetByName('Transactions');
    const data = sheet.getDataRange().getValues();
    const headers = data.shift(); // ดึงหัวตารางออก

    return {
        headers: headers,
        rows: data.reverse() // เอาข้อมูลล่าสุดขึ้นก่อน
    };
}

/**
 * ฟังก์ชันวิเคราะห์ข้อมูลเชิงลึก
 */
function getDetailedAnalysis(startDate, endDate) {
    const ss = getSS();
    const sheet = ss.getSheetByName('Transactions');
    const data = sheet.getDataRange().getValues();
    data.shift();

    const monthlyData = {};
    const categoryStats = { income: {}, expense: {} };

    data.forEach(row => {
        const date = new Date(row[1]);
        if (startDate && date < new Date(startDate)) return;
        if (endDate && date > new Date(endDate)) return;

        const month = `${date.getFullYear()}-${(date.getMonth() + 1).toString().padStart(2, '0')}`;
        const type = row[2];
        const category = row[3];
        const amount = parseFloat(row[4]);

        // วิเคราะห์รายเดือน
        if (!monthlyData[month]) {
            monthlyData[month] = { income: 0, expense: 0 };
        }
        if (type === 'รายได้') monthlyData[month].income += amount;
        else if (type === 'รายจ่าย') monthlyData[month].expense += amount;

        // วิเคราะห์ตามหมวดหมู่
        const catGroup = type === 'รายได้' ? categoryStats.income : categoryStats.expense;
        catGroup[category] = (catGroup[category] || 0) + amount;
    });

    // จัดรูปแบบข้อมูลสำหรับ Chart
    const months = Object.keys(monthlyData).sort();
    const incomeTrend = months.map(m => monthlyData[m].income);
    const expenseTrend = months.map(m => monthlyData[m].expense);

    return {
        months: months,
        incomeTrend: incomeTrend,
        expenseTrend: expenseTrend,
        categoryStats: categoryStats,
        insights: generateInsights(monthlyData, categoryStats)
    };
}

/**
 * ฟังก์ชันสร้างข้อแนะนำ (Insights) แบบง่าย
 */
function generateInsights(monthlyData, categoryStats) {
    const insights = [];

    // ตรวจสอบรายจ่ายสูงสุด
    const expenses = categoryStats.expense;
    let topExpense = { name: '', amount: 0 };
    for (let cat in expenses) {
        if (expenses[cat] > topExpense.amount) {
            topExpense = { name: cat, amount: expenses[cat] };
        }
    }

    if (topExpense.amount > 0) {
        insights.push(`📊 รายจ่ายหลักของคุณคือ **${topExpense.name}** ซึ่งคิดเป็นจำนวน ${topExpense.amount.toLocaleString()} บาท`);
    }

    // ตรวจสอบแนวโน้มเดือนล่าสุด
    const months = Object.keys(monthlyData).sort();
    if (months.length >= 2) {
        const lastMonth = monthlyData[months[months.length - 1]];
        const prevMonth = monthlyData[months[months.length - 2]];
        const diff = lastMonth.income - prevMonth.income;

        if (diff > 0) {
            insights.push(`📈 เดือนนี้รายได้เพิ่มขึ้นจากเดือนที่แล้ว ${diff.toLocaleString()} บาท ยอดเยี่ยมมาก!`);
        } else if (diff < 0) {
            insights.push(`📉 เดือนนี้รายได้ลดลง ${Math.abs(diff).toLocaleString()} บาท เมื่อเทียบกับเดือนก่อน`);
        }
    }

    return insights.length ? insights : ["กรุณาเริ่มบันทึกข้อมูลเพื่อรับข้อแนะนำเชิงลึก"];
}

/**
 * ฟังก์ชันจัดการผู้ใช้
 */
function getUsersList() {
    const ss = getSS();
    const sheet = ss.getSheetByName('Users');
    return sheet.getDataRange().getValues();
}

function saveUser(userData) {
    const ss = getSS();
    const sheet = ss.getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === userData.username) {
            sheet.getRange(i + 1, 1, 1, 4).setValues([[userData.username, userData.password, userData.role, userData.name]]);
            return "อัปเดตข้อมูลผู้ใช้สำเร็จ";
        }
    }
    sheet.appendRow([userData.username, userData.password, userData.role, userData.name]);
    return "เพิ่มผู้ใช้ใหม่สำเร็จ";
}

function deleteUser(username) {
    if (username === 'admin') return "ไม่สามารถลบ Admin หลักได้";
    const ss = getSS();
    const sheet = ss.getSheetByName('Users');
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === username) {
            sheet.deleteRow(i + 1);
            return "ลบผู้ใช้ออกแล้ว";
        }
    }
}
