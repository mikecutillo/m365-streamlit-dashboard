# m365-streamlit-dashboard

**Microsoft 365 intelligence dashboard — mailbox analysis, OneDrive management, calendar integration.**

A Streamlit-based M365 management dashboard with MSAL OAuth authentication. Get unified visibility across your Microsoft 365 ecosystem from a single, dark-themed interface.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=flat&logo=streamlit&logoColor=white)
![Microsoft Graph](https://img.shields.io/badge/Microsoft_Graph-0078D4?style=flat&logo=microsoft&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly-3F4F75?style=flat&logo=plotly&logoColor=white)

---

## Features

**Mailbox Analysis**
- Inbox stats: message count, storage, top senders
- Unread message tracking
- Folder organization overview

**OneDrive Management**
- Storage usage and quota tracking
- File browser and organization
- Recently modified files list

**Calendar Integration**
- Upcoming events view
- Event details and attendee info
- Calendar stats (busiest days, meeting frequency)

**Dark Theme**
- Professional dark UI for extended use
- Multi-tab navigation (Home, Mailbox, Drive, Calendar, Settings)

---

## Setup

```bash
git clone https://github.com/mikecutillo/m365-streamlit-dashboard
cd m365-streamlit-dashboard
pip install -r requirements.txt
cp .env.example .env   # add your Azure app registration details
streamlit run app.py
```

**Azure App Registration:**
1. Go to [Azure Portal](https://portal.azure.com/) → App registrations → New registration
2. Set redirect URI to `http://localhost:8501/callback`
3. Create a client secret
4. Grant permissions: Mail.Read, Files.Read.All, Calendars.Read
5. Add credentials to `.env`

---

## Tech Stack

| Layer | Technology |
|-------|-----------|
| UI | Streamlit |
| Auth | MSAL (Microsoft ADAL) |
| API | Microsoft Graph |
| Charts | Plotly |
| Data | Pandas |

---

## License

MIT
