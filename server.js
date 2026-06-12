import 'dotenv/config';
import express from 'express';
import { fileURLToPath } from 'url';
import { dirname, join } from 'path';
import Anthropic from '@anthropic-ai/sdk';

const __dirname = dirname(fileURLToPath(import.meta.url));
const app = express();

app.use(express.json());
app.use(express.static(__dirname, { index: 'index.html' }));

async function sendEmail(accessToken, subject, htmlBody) {
  const res = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
    method: 'POST',
    headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      message: {
        subject,
        body: { contentType: 'HTML', content: htmlBody },
        toRecipients: [{ emailAddress: { address: 'stephen@axioma-corp.com' } }]
      },
      saveToSentItems: true
    })
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || `Graph API ${res.status}`);
  }
}

app.post('/api/generate-briefing', async (req, res) => {
  const { notes, accessToken } = req.body;
  if (!notes || !accessToken) return res.status(400).json({ error: 'notes and accessToken are required' });
  if (!process.env.ANTHROPIC_API_KEY) return res.status(500).json({ error: 'ANTHROPIC_API_KEY not configured' });

  try {
    const client = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY });
    const today = new Date().toLocaleDateString('en-GB', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });

    const systemPrompt = `You are a professional executive assistant for Stephen Geerman, Managing Director of AXIOMA.
Transform raw meeting notes into a clean, structured meeting briefing email.

Today is ${today}.

Output a JSON object with these fields:
{
  "subject": "Meeting Briefing: [topic] — [date]",
  "sections": [
    { "title": "Meeting Overview", "content": "1-2 sentence summary of the meeting" },
    { "title": "Attendees", "content": "bullet list of people mentioned" },
    { "title": "Key Discussion Points", "content": "bullet list of main topics discussed" },
    { "title": "Decisions Made", "content": "bullet list of decisions (omit section if none)" },
    { "title": "Action Items", "content": "bullet list with owner and deadline if mentioned" },
    { "title": "Next Steps", "content": "bullet list of what happens next" }
  ]
}

Rules:
- Be concise and professional
- Infer the date from context or use today's date
- Omit sections where there is nothing to report
- Output ONLY the JSON object, no markdown, no code fences`;

    const message = await client.messages.create({
      model: 'claude-sonnet-4-6',
      max_tokens: 1024,
      messages: [{ role: 'user', content: notes }],
      system: systemPrompt
    });

    let parsed;
    try { parsed = JSON.parse(message.content[0]?.text?.trim() || ''); }
    catch { throw new Error('Could not parse briefing. Try again.'); }

    // Build HTML email body
    const html = `
<div style="font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;max-width:600px;color:#1a1a1a">
  <div style="background:#c8a84b;padding:16px 24px;border-radius:8px 8px 0 0">
    <h1 style="margin:0;font-size:18px;color:#000;font-weight:700">AXIOMA — Meeting Briefing</h1>
    <p style="margin:4px 0 0;font-size:12px;color:#5a4010">${today}</p>
  </div>
  <div style="background:#f9f9f9;padding:24px;border:1px solid #e0e0e0;border-top:none;border-radius:0 0 8px 8px">
    ${parsed.sections.map(s => `
      <div style="margin-bottom:20px">
        <h2 style="font-size:13px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:#c8a84b;margin:0 0 8px">${s.title}</h2>
        <div style="font-size:14px;line-height:1.7;color:#333;white-space:pre-line">${s.content}</div>
      </div>
    `).join('')}
    <hr style="border:none;border-top:1px solid #e0e0e0;margin:24px 0 16px">
    <p style="font-size:11px;color:#999;margin:0">Sent from AXIOMA Meeting Briefing · Auto-generated</p>
  </div>
</div>`;

    await sendEmail(accessToken, parsed.subject, html);

    res.json({ success: true, subject: parsed.subject, sections: parsed.sections });

  } catch (err) {
    console.error('Generate briefing error:', err);
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/health', (_, res) => res.json({ ok: true }));
app.use((req, res) => res.sendFile(join(__dirname, 'index.html')));

const PORT = process.env.PORT || 3004;
app.listen(PORT, () => console.log(`AXIOMA Meeting Briefing running on port ${PORT}`));
