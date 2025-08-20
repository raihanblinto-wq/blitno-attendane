require('dotenv').config();
const { Client, GatewayIntentBits } = require('discord.js');
const { google } = require('googleapis');

const client = new Client({
  intents: [
    GatewayIntentBits.Guilds,
    GatewayIntentBits.GuildMessages,
    GatewayIntentBits.MessageContent
  ]
});

// Google Sheets setup
const auth = new google.auth.GoogleAuth({
  keyFile: process.env.GOOGLE_CREDENTIALS_JSON,
  scopes: ['https://www.googleapis.com/auth/spreadsheets']
});
const sheets = google.sheets({ version: 'v4', auth });
const SHEET_ID = process.env.SHEET_ID;

// Office timings (BD time)
const OFFICE_START = { hour: 8, minute: 30 }; // 8:30 AM
const OFFICE_END   = { hour: 17, minute: 0 }; // 5:00 PM

// Helper: get current BD time
function getBDTime() {
  const now = new Date();
  const utc = now.getTime() + now.getTimezoneOffset() * 60000;
  return new Date(utc + 6 * 60 * 60 * 1000); // UTC+6 = Bangladesh
}

// Format BD time as 12-hour with seconds (e.g., "4:05:07 PM")
function formatTime12WithSeconds(date) {
  let h = date.getHours();
  const m = date.getMinutes();
  const s = date.getSeconds();
  const ampm = h >= 12 ? 'PM' : 'AM';
  h = h % 12;
  if (h === 0) h = 12;
  return `${h}:${m.toString().padStart(2,'0')}:${s.toString().padStart(2,'0')} ${ampm}`;
}

// Parse "h:mm:ss AM/PM" back to Date in BD timezone
function parseTime12ToBDDate(dateString, time12) {
  const m = time12 && time12.trim().match(/^'?(\d{1,2}):(\d{2}):(\d{2})\s*(AM|PM)$/i);
  if (!m) return null;

  let hour = parseInt(m[1], 10);
  const minute = parseInt(m[2], 10);
  const second = parseInt(m[3], 10);
  const ampm = m[4].toUpperCase();

  hour = hour % 12;
  if (ampm === 'PM') hour += 12;

  return new Date(`${dateString} ${hour}:${minute}:${second} GMT+0600`);
}

// Convert minutes to "X hr Y min"
function formatDuration(minutes) {
  const hr = Math.floor(minutes / 60);
  const min = minutes % 60;
  return `${hr > 0 ? hr + ' hr ' : ''}${min} min`;
}

// Calculate difference in minutes
function diffMinutes(later, earlier) {
  return Math.floor((later - earlier) / 1000 / 60);
}

client.on('messageCreate', async (message) => {
  if (message.author.bot) return;

  const content = message.content.toUpperCase();
  if (content !== 'IN' && content !== 'OUT') return;

  const date = getBDTime(); // BD time
  const day = date.toLocaleString('en-US', { weekday: 'long' });
  const month = date.toLocaleString('default', { month: 'long' });
  const dateString = date.toLocaleDateString(); // e.g. 8/16/2025
  const name = message.author.username;
  const time12s = formatTime12WithSeconds(date); // e.g., "4:35:07 PM"

  try {
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: SHEET_ID,
      range: 'Sheet1!A:L',
    });
    const rows = res.data.values || [];

    let rowIndex = rows.findIndex(r => r[3] === name && r[1] === dateString);

    if (rowIndex !== -1) {
      const row = rows[rowIndex];

      // Log IN/OUT (force as text with apostrophe)
      if (content === 'IN')  row[4] = "'" + time12s;
      if (content === 'OUT') row[5] = "'" + time12s;

      // Present/Absent
      if (row[4] && row[5]) {
        row[6] = 'Yes';
        row[7] = '';
      } else {
        row[6] = '';
        row[7] = 'Yes';
      }

      // Late Time
      if (row[4]) {
        const inTime = parseTime12ToBDDate(dateString, row[4]);
        const officeStart = new Date(`${dateString} ${OFFICE_START.hour}:${OFFICE_START.minute}:00 GMT+0600`);
        let lateMin = inTime ? diffMinutes(inTime, officeStart) : 0;
        if (lateMin < 0) lateMin = 0;
        row[9] = formatDuration(lateMin);
      }

      // Overtime
      if (row[5]) {
        const outTime = parseTime12ToBDDate(dateString, row[5]);
        const officeEnd = new Date(`${dateString} ${OFFICE_END.hour}:${OFFICE_END.minute}:00 GMT+0600`);
        let overMin = outTime ? diffMinutes(outTime, officeEnd) : 0;
        if (overMin < 0) overMin = 0;
        row[8] = formatDuration(overMin);
      }

      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID,
        range: `Sheet1!A${rowIndex + 1}:L${rowIndex + 1}`,
        valueInputOption: 'USER_ENTERED',
        resource: { values: [row] }
      });

    } else {
      // New row
      const inTime  = content === 'IN'  ? "'" + time12s : '';
      const outTime = content === 'OUT' ? "'" + time12s : '';
      const present = (inTime && outTime) ? 'Yes' : '';
      const absent  = (!inTime || !outTime) ? 'Yes' : '';

      let lateMin = 0;
      if (inTime) {
        const inDate = parseTime12ToBDDate(dateString, inTime);
        const officeStart = new Date(`${dateString} ${OFFICE_START.hour}:${OFFICE_START.minute}:00 GMT+0600`);
        lateMin = Math.max(inDate ? diffMinutes(inDate, officeStart) : 0, 0);
      }

      let overMin = 0;
      if (outTime) {
        const outDate = parseTime12ToBDDate(dateString, outTime);
        const officeEnd = new Date(`${dateString} ${OFFICE_END.hour}:${OFFICE_END.minute}:00 GMT+0600`);
        overMin = Math.max(outDate ? diffMinutes(outDate, officeEnd) : 0, 0);
      }

      const weekTotal = "";
      const monthTotal = "";

      const row = [
        month,                    // A: Month
        dateString,               // B: Date
        day,                      // C: Day
        name,                     // D: Employee Name
        inTime,                   // E: IN (12h with seconds as text)
        outTime,                  // F: OUT (12h with seconds as text)
        present,                  // G: Present
        absent,                   // H: Absent
        formatDuration(overMin),  // I: Overtime
        formatDuration(lateMin),  // J: Late Time
        weekTotal,                // K: Weekly Total
        monthTotal                // L: Monthly Total
      ];

      await sheets.spreadsheets.values.append({
        spreadsheetId: SHEET_ID,
        range: 'Sheet1!A:L',
        valueInputOption: 'USER_ENTERED',
        resource: { values: [row] }
      });
    }

    console.log(`Logged ${content} for ${name}`);
  } catch (err) {
    console.error('Error writing to sheet', err);
  }
});

client.login(process.env.DISCORD_TOKEN);
