# API & WhatsApp Automation Setup Guide

## REST API Endpoints
| Endpoint | Method | Purpose |
| :--- | :--- | :--- |
| `/` | `GET` | Serves interactive web UI (supports `/?s=<token>` stateless shared snapshots) |
| `/health` | `GET` | Health status, VBA template & add-in readiness |
| `/api/analyze` | `POST` | Multipart `.xlsx`/`.xlsm`/`.csv` upload → cleaned schema, KPIs, charts, `shareToken` |
| `/api/sample` | `GET` | Instant sample SaaS sales KPI payload |
| `/api/share/{token}` | `GET` | Decodes a stateless compressed dashboard snapshot |
| `/api/export` | `POST` | Generates `.xlsm` (with VBA) or `.xlsx` applying user-edited `branding` JSON |
| `/api/addin/download` | `GET` | Downloads `KPI_Builder.xlam` |
| `/api/whatsapp/simulate` | `POST` | Previews WhatsApp summary text, Vercel URL, and `.xlsm` attachment size |
| `/webhook/whatsapp` | `GET` | Meta WhatsApp Cloud API verification challenge |
| `/webhook/whatsapp` | `POST` | Processes incoming Meta JSON or Twilio form `.xlsx`/`.csv` webhooks |

---

## Vercel Environment Variables
Add these in **Vercel Project → Settings → Environment Variables** (see `config/.env.example`):

| Variable | Required For | Description |
| :--- | :--- | :--- |
| `APP_BASE_URL` | WhatsApp links | Your deployed URL (e.g. `https://your-app.vercel.app`) |
| `MAX_UPLOAD_MB` | Security | Max upload size in MB (default `25`) |
| `WHATSAPP_VERIFY_TOKEN` | Meta Webhook | Arbitrary secret string you also enter in Meta Developer Portal |
| `WHATSAPP_ACCESS_TOKEN` | Meta Replies | Permanent/system user Graph API token (`whatsapp_business_messaging`) |
| `WHATSAPP_PHONE_NUMBER_ID` | Meta Replies | Phone Number ID from Meta WhatsApp API Setup |
| `WHATSAPP_APP_SECRET` | Meta Security | Optional App Secret to verify `X-Hub-Signature-256` HMAC headers |
| `TWILIO_ACCOUNT_SID` | Twilio (optional) | Twilio Account SID if using Twilio Sandbox instead of Meta Cloud API |
| `TWILIO_AUTH_TOKEN` | Twilio (optional) | Twilio Auth Token for downloading media attachments |

---

## Meta WhatsApp Cloud API Setup (5 Steps)
1. Create an app at https://developers.facebook.com/ and add the **WhatsApp** product.
2. Go to **WhatsApp → Configuration → Webhook → Edit**:
   - **Callback URL:** `https://<your-vercel-domain>/webhook/whatsapp`
   - **Verify Token:** Same value as `WHATSAPP_VERIFY_TOKEN` in Vercel.
3. Click **Verify and Save**, then subscribe to the **`messages`** webhook field.
4. Set `WHATSAPP_ACCESS_TOKEN`, `WHATSAPP_PHONE_NUMBER_ID`, and `APP_BASE_URL` in Vercel and redeploy.
5. Send any `.xlsx` or `.csv` document to your WhatsApp Business test number—the bot replies with key KPI metrics, a direct interactive dashboard link, and the `.xlsm` report!
