QUICK START

1) Frontend (booking.html)
   - Drop booking.html into your GoDaddy site (HTML section) or host it on any static hosting.
   - If your API is not on the same origin, add BEFORE the script:
       <script>window.BOOKING_BACKEND="https://YOUR-API-URL";</script>

2) Backend (Node.js)
   - Deploy server.js + package.json to a Node host (Render, Railway, Fly.io, Azure, etc.).
   - Set environment variables (see .env.example). For Microsoft 365, the SMTP config here works.
   - Start the server: `npm install && npm run start`

3) What happens on submit
   - info@linelimo.com gets a detailed email + ICS invite.
   - Customer gets a professional confirmation email + ICS invite.
   - Outlook typically auto-adds meeting invites to the calendar; ensure "Automatically process meeting requests" is ON for the info@ mailbox.

4) Optional
   - If you prefer Microsoft Graph to create calendar events directly, we can add it later.
