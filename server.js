/**
 * Line Limousine Booking API (Node.js / Express)
 * - Sends a booking email to info@linelimo.com
 * - Sends a professional confirmation email to the customer
 * - Attaches an ICS calendar invite (REQUEST) so Outlook auto-adds to the info@ calendar
 * 
 * ENV required (see .env.example):
 *  SMTP_HOST=smtp.office365.com
 *  SMTP_PORT=587
 *  SMTP_USER=info@linelimo.com
 *  SMTP_PASS=********
 *  FROM_NAME=Line Limousine
 *  BASE_TIMEZONE=America/New_York
 *  CORS_ORIGIN=https://www.linelimo.com   (or your preview URL)
 */
import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import nodemailer from "nodemailer";
import crypto from "crypto";

dotenv.config();
const app = express();
app.use(express.json({limit:"1mb"}));
app.use(cors({
  origin: (process.env.CORS_ORIGIN || "*").split(",").map(s=>s.trim()),
  methods: ["POST", "OPTIONS"],
}));

const RE_EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const TZ = process.env.BASE_TIMEZONE || "America/New_York";

function toDateTimeLocal(dateStr, timeStr){
  const [y,m,d] = dateStr.split("-").map(Number);
  const [hh,mm] = timeStr.split(":").map(Number);
  return new Date(y, (m-1), d, hh, mm, 0);
}

function pad(n){ return String(n).padStart(2,"0"); }

function formatICSDateUTC(date){
  const yyyy = date.getUTCFullYear();
  const mm = pad(date.getUTCMonth()+1);
  const dd = pad(date.getUTCDate());
  const hh = pad(date.getUTCHours());
  const mi = pad(date.getUTCMinutes());
  const ss = pad(date.getUTCSeconds());
  return `${yyyy}${mm}${dd}T${hh}${mi}${ss}Z`;
}

function buildICS({start, end, summary, description, location, organizerEmail, organizerName, attendeeEmail, attendeeName}){
  const uid = crypto.randomUUID() + "@linelimo.com";
  const dtstamp = formatICSDateUTC(new Date());
  const dtstart = formatICSDateUTC(start);
  const dtend = formatICSDateUTC(end);
  const orgCN = organizerName ? `CN=${organizerName}:` : "";
  const attCN = attendeeName ? `CN=${attendeeName};` : "";
  const esc = s => (s||"").replace(/([,;])/g, "\\$1").replace(/\n/g,"\\n");

  return [
    "BEGIN:VCALENDAR",
    "PRODID:-//Line Limousine//Booking//EN",
    "VERSION:2.0",
    "CALSCALE:GREGORIAN",
    "METHOD:REQUEST",
    "BEGIN:VEVENT",
    `UID:${uid}`,
    `DTSTAMP:${dtstamp}`,
    `DTSTART:${dtstart}`,
    `DTEND:${dtend}`,
    `SUMMARY:${esc(summary)}`,
    `DESCRIPTION:${esc(description)}`,
    `LOCATION:${esc(location)}`,
    `ORGANIZER;${orgCN}MAILTO:${organizerEmail}`,
    `ATTENDEE;${attCN}ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:MAILTO:${attendeeEmail}`,
    "END:VEVENT",
    "END:VCALENDAR"
  ].join("\r\n");
}

function professionalCustomerMessage(name){
  return `Dear ${name},

Your booking with Line Limousine is confirmed. We appreciate your trust and look forward to delivering a smooth, comfortable, and on-time experience.

This email includes your trip details for your review. If you need any adjustments, simply reply to this message and our team will assist you right away.

We look forward to serving you,
Line Limousine`;
}

function buildDetailsPlain(data){
  const stops = (data.stops||[]).filter(Boolean);
  return [
    `Service: ${data.service}`,
    data.duration ? `Duration: ${data.duration} hour(s)` : null,
    data.passengers ? `Passengers: ${data.passengers}` : null,
    `Pickup: ${data.pickupDate} ${data.pickupTime}`,
    `Pickup Address: ${data.pickupAddress}`,
    stops.length ? `Stops:\n  - ${stops.join("\n  - ")}` : null,
    `Drop-off Address: ${data.dropoffAddress}`,
    data.flightNumber ? `Flight #: ${data.flightNumber}` : null,
    data.notes ? `Notes: ${data.notes}` : null,
    `Customer: ${data.firstName} ${data.lastName}`,
    `Email: ${data.email}`, `Phone: ${data.phone}`
  ].filter(Boolean).join("\n");
}

function buildDetailsHTML(data){
  const stops = (data.stops||[]).filter(Boolean);
  return `
  <div style="font-family:system-ui,-apple-system,Segoe UI,Roboto,Helvetica,Arial;color:#111">
    <h2 style="margin:0 0 8px">New Booking Details</h2>
    <p><strong>Service:</strong> ${data.service}</p>
    ${data.duration ? `<p><strong>Duration:</strong> ${data.duration} hour(s)</p>` : ""}
    ${data.passengers ? `<p><strong>Passengers:</strong> ${data.passengers}</p>` : ""}
    <p><strong>Pickup:</strong> ${data.pickupDate} ${data.pickupTime}</p>
    <p><strong>Pickup Address:</strong> ${data.pickupAddress}</p>
    ${stops.length? `<p><strong>Stops:</strong><br>${stops.map(s=>`• ${s}`).join("<br>")}</p>`:""}
    <p><strong>Drop-off Address:</strong> ${data.dropoffAddress}</p>
    ${data.flightNumber? `<p><strong>Flight #:</strong> ${data.flightNumber}</p>`:""}
    ${data.notes? `<p><strong>Notes:</strong> ${data.notes}</p>`:""}
    <p><strong>Customer:</strong> ${data.firstName} ${data.lastName} — ${data.email} — ${data.phone}</p>
  </div>`;
}

function validatePayload(b){
  const req = (k)=> (b[k] && String(b[k]).trim().length>0);
  const errors = [];
  ["service","pickupDate","pickupTime","pickupAddress","dropoffAddress","firstName","lastName","email","phone"].forEach(k=>{
    if(!req(k)) errors.push(`Missing: ${k}`);
  });
  if (b.email && !RE_EMAIL.test(b.email)) errors.push("Invalid email");
  return errors;
}

function endFromStartAndDuration(start, maybeHours){
  const end = new Date(start);
  const hours = Number(maybeHours || 1);
  end.setHours(end.getHours() + (isFinite(hours)&&hours>0? hours: 1));
  return end;
}

async function sendMail({to, subject, html, text, ics}){
  const transporter = nodemailer.createTransport({
    host: process.env.SMTP_HOST || "smtp.office365.com",
    port: Number(process.env.SMTP_PORT || 587),
    secure: false,
    auth: {
      user: process.env.SMTP_USER,
      pass: process.env.SMTP_PASS,
    }
  });

  const fromName = process.env.FROM_NAME || "Line Limousine";
  const from = `"${fromName}" <${process.env.SMTP_USER}>`;

  const attachments = ics ? [{
    filename: "booking.ics",
    content: ics,
    contentType: "text/calendar; method=REQUEST"
  }] : [];

  return transporter.sendMail({ from, to, subject, html, text, attachments });
}

app.post("/api/book", async (req, res) => {
  try{
    const b = req.body || {};
    if (b.company) return res.status(200).json({ok:true});

    const errors = validatePayload(b);
    if (errors.length) return res.status(400).json({error: errors.join(", ") });

    const startLocal = toDateTimeLocal(b.pickupDate, b.pickupTime);
    const endLocal = endFromStartAndDuration(startLocal, (["SUV Hourly","Stretch Limo"].includes(b.service) ? b.duration : 1));

    const summary = `Booking: ${b.service} — ${b.firstName} ${b.lastName}`;
    const description = buildDetailsPlain(b);
    const location = b.pickupAddress;
    const organizerEmail = process.env.SMTP_USER;
    const organizerName = process.env.FROM_NAME || "Line Limousine";
    const attendeeEmail = b.email;
    const attendeeName = `${b.firstName} ${b.lastName}`;

    const ics = buildICS({
      start: new Date(startLocal.getTime() - startLocal.getTimezoneOffset()*60000),
      end:   new Date(endLocal.getTime()   - endLocal.getTimezoneOffset()*60000),
      summary, description, location,
      organizerEmail, organizerName, attendeeEmail, attendeeName
    });

    await sendMail({
      to: organizerEmail,
      subject: `New Booking — ${b.service} — ${b.pickupDate} ${b.pickupTime} — ${b.firstName} ${b.lastName}`,
      html: buildDetailsHTML(b),
      text: description,
      ics
    });

    await sendMail({
      to: attendeeEmail,
      subject: `Your Line Limousine booking is confirmed — ${b.pickupDate} ${b.pickupTime}`,
      html: buildDetailsHTML(b) + `<p style="font-family:system-ui;margin-top:16px">${professionalCustomerMessage(b.firstName)}</p>`,
      text: buildDetailsPlain(b) + "\n\n" + professionalCustomerMessage(b.firstName),
      ics
    });

    res.json({ok:true});
  } catch(err){
    console.error(err);
    res.status(500).json({error: "Internal error"});
  }
});

// Optional healthcheck
app.get("/", (req, res) => res.send("OK"));

const port = process.env.PORT || 8080;
app.listen(port, ()=> console.log("Booking API listening on :" + port));
