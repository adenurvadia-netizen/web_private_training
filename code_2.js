/**
 * GEOACCESS INDONESIA | PRIVATE TRAINING SYSTEM
 * Optimized Server-side Script
 */

function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Geoaccess Indonesia | Private Training')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * OPTIMASI 1: Gunakan cache untuk data spreadsheet jika sering dipanggil.
 * Mengurangi waktu pembacaan baris demi baris.
 */
function cekEmailRegistrasi(emailInput) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailLower = emailInput.toLowerCase().trim();
  
  // Ambil data sekaligus (Batch Read)
  const data = ss.getSheetByName("Form Responses 1").getDataRange().getValues();
  
  // Gunakan filter/find yang efisien pada array (bukan pada sheet)
  const row = data.find(r => r[5] && r[5].toString().toLowerCase().trim() === emailLower);
  
  if (!row) return null;

  const tutorNama = row[1];
  if (!tutorNama || tutorNama.toString().trim() === "") {
    return { status: "no_tutor" };
  }

  // Ambil data Tutor
  const dataTutor = ss.getSheetByName("Sheet1").getDataRange().getValues();
  const tutorRow = dataTutor.find(r => r[0] === tutorNama);
  
  let calId = null;
  if (tutorRow && tutorRow[1]) {
    const url = tutorRow[1];
    // RegEx yang lebih cepat untuk ekstraksi CID
    const match = url.match(/[?&]cid=([^&]+)/);
    if (match) {
      calId = decodeURIComponent(match[1]);
      // Cek apakah perlu decode Base64
      if (!calId.includes('@')) {
        try { 
          calId = Utilities.newBlob(Utilities.base64Decode(calId)).getDataAsString(); 
        } catch(e) { console.error("ID Calendar Decode Error"); }
      }
    }
  }

  return { status: "success", tutor: tutorNama, tutorCalendar: calId };
}

/**
 * OPTIMASI 2: Penanganan tanggal lebih ringkas.
 */
function getDisabledDates(tutorCalendar, month, year) {
  try {
    if (!tutorCalendar) return [];
    const calendar = CalendarApp.getCalendarById(tutorCalendar);
    const startDate = new Date(year, month, 1);
    const endDate = new Date(year, month + 1, 0, 23, 59, 59);
    
    // Hanya ambil event AllDay untuk efisiensi
    const events = calendar.getEvents(startDate, endDate);
    const disabledDates = new Set(); // Gunakan Set agar otomatis unik (lebih cepat dari array.push + Set)

    events.forEach(e => {
      if (e.isAllDayEvent()) {
        let current = new Date(e.getStartTime());
        const end = new Date(e.getEndTime());
        while (current < end) {
          disabledDates.add(Utilities.formatDate(current, "GMT+7", "yyyy-MM-dd"));
          current.setDate(current.getDate() + 1);
        }
      }
    });
    return Array.from(disabledDates);
  } catch (e) { return []; }
}

/**
 * OPTIMASI 3: Map data minimal untuk dikirim ke client-side.
 */
function getBusyTimes(tutorCalendar, dateStr) {
  try {
    if (!tutorCalendar) return [];
    const calendar = CalendarApp.getCalendarById(tutorCalendar);
    const selectedDate = new Date(dateStr);
    
    const startOfDay = new Date(selectedDate.setHours(0,0,0,0));
    const endOfDay = new Date(selectedDate.setHours(23,59,59,999));
    
    // Filter event yang bukan AllDay saja untuk menghemat bandwidth data
    return calendar.getEvents(startOfDay, endOfDay)
      .filter(e => !e.isAllDayEvent()) 
      .map(e => ({
        start: e.getStartTime().getTime(),
        end: e.getEndTime().getTime()
      }));
  } catch (e) { return []; }
}

/**
 * OPTIMASI 4: Gunakan Calendar API v3 (Advanced Service) secara konsisten
 * karena jauh lebih cepat daripada CalendarApp untuk 'insert'.
 */
function prosesPendaftaran(nama, email, tutorCalendar, summary, topik) {
  try {
    const items = summary.split(" | ");
    
    // Loop pendaftaran
    items.forEach(item => {
      const [d, tPart] = item.split(" @ ");
      const tRange = tPart.split(" - ")[0]; 
      const start = new Date(d + "T" + tRange.replace('.', ':') + ":00");
      const end = new Date(start.getTime() + (3 * 60 * 60 * 1000));

      const resource = {
        summary: `Private: ${topik} - ${nama}`,
        description: `<b>Topik:</b> ${topik}<br><b>Email:</b> ${email}<br><br>` +
                     `------------------------------------------<br>` +
                     `<b>LINK ZOOM:</b><br><br><br><br>` + 
                     `------------------------------------------`,
        start: { dateTime: start.toISOString() },
        end: { dateTime: end.toISOString() },
        attendees: [{ email: email }]
      };

      // Pastikan 'Calendar' Advanced Service sudah diaktifkan di Project Settings
      Calendar.Events.insert(resource, tutorCalendar, { 
        sendUpdates: "all" 
      });
    });
    return true;
  } catch (e) { 
    console.error("Proses Gagal: " + e.message);
    return false; 
  }
}