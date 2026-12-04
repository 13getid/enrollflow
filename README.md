# FollowUp Desk

## 1. Run it
    pip install -r requirements.txt
    cp .env.example .env      # then fill in the values
    python app.py             # open http://localhost:5000

## 2. Use it
1. **Applicants** tab: upload the client's Excel/CSV (needs email, payment and training-date columns).
2. **Email Templates** tab: edit the 4 starter templates or add your own (day range + "when to use" text).
3. Turn on **Auto-pilot**. Every AUTO_INTERVAL_MIN minutes the app finds paid applicants with a date, sorts upcoming trainings first, lets Claude pick the right template for how many days remain (day ranges are the fallback), and sends. Nobody presses send. Each applicant gets each template once.

## 3. Stop emails going to spam (this matters more than the code)
- Send from the client's **own domain** through a transactional provider (Brevo, SendGrid, Mailgun, Amazon SES). Do not use a personal Gmail/Yahoo account.
- In the provider dashboard, verify the domain and add the **SPF, DKIM and DMARC** DNS records it gives you. Without these, spam placement is almost guaranteed.
- Only email people who applied. Keep wording plain, avoid ALL CAPS, many links and "free/urgent" language, and use a real reply-to address.
- Start with small batches for the first days, then increase.

## 4. Confirm delivery
In the provider dashboard add a webhook pointing to
`https://YOUR-PUBLIC-URL/webhook/events?token=YOUR_WEBHOOK_TOKEN` and enable delivered, bounce, blocked, spam and opened events.
Deploy the app on a public server (Render, Railway, a VPS) or use `ngrok http 5000` while testing.
No system can see inside a recipient's inbox; "delivered" plus no spam complaint is the reliable signal.
