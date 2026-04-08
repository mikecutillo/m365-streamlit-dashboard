"""
M365 Command Center — Streamlit Dashboard
Mailbox analysis, OneDrive management, and calendar visibility
via Microsoft Graph API with MSAL device code authentication.

Required env vars (set in .env):
  AZURE_CLIENT_ID  — your Azure AD app registration client ID
  AZURE_TENANT_ID  — your tenant ID, or "common" for multi-tenant
"""
import os
import streamlit as st
import utils.graph as graph

from dotenv import load_dotenv
load_dotenv()

# ── Page setup ────────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="M365 Command Center",
    page_icon="🏢",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
.block-container { padding-top: 1.5rem; }
button[data-baseweb="tab"] { font-size: 0.95rem; font-weight: 600; }
</style>
""", unsafe_allow_html=True)

# ── Auth ──────────────────────────────────────────────────────────────────────

if "token" not in st.session_state:
    try:
        st.session_state["token"] = graph.get_token()
    except RuntimeError as e:
        st.error(str(e))
        st.info("Set AZURE_CLIENT_ID (and optionally AZURE_TENANT_ID) in your .env file.")
        st.stop()

token = st.session_state.get("token")

if not token:
    st.title("🏢 M365 Command Center")
    st.info("Sign in with your Microsoft account to continue.")

    if "device_flow" not in st.session_state:
        if st.button("🔐 Login with Microsoft", type="primary"):
            try:
                app, flow = graph.start_device_flow()
                if "error" in flow:
                    st.error(f"Could not start login: {flow.get('error_description')}")
                else:
                    st.session_state["device_flow"] = flow
                    st.session_state["device_flow_app"] = app
                    st.rerun()
            except RuntimeError as e:
                st.error(str(e))
    else:
        flow = st.session_state["device_flow"]
        code = flow["user_code"]
        url = f"{flow['verification_uri']}?otc={code}"

        st.markdown(
            f"""
            <div style='margin:1rem 0'>
                <a href="{url}" target="_blank">
                    <button style='
                        background:#0078d4; color:white; border:none; padding:0.7rem 1.5rem;
                        border-radius:6px; font-size:1rem; cursor:pointer; font-weight:600;
                    '>🔐 Click here to sign in with Microsoft</button>
                </a>
                <p style='color:#9CA3AF; margin-top:0.5rem; font-size:0.85rem;'>
                    Opens Microsoft login — code <strong style='color:white'>{code}</strong> is pre-filled.
                    Return here and click the button below once done.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("✅ I've signed in — continue", type="primary"):
            with st.spinner("Verifying…"):
                try:
                    token = graph.complete_device_flow(
                        st.session_state["device_flow_app"],
                        st.session_state["device_flow"],
                    )
                    st.session_state["token"] = token
                    del st.session_state["device_flow"]
                    del st.session_state["device_flow_app"]
                    st.rerun()
                except Exception as e:
                    st.error(f"Login failed: {e}")
        if st.button("Cancel"):
            del st.session_state["device_flow"]
            del st.session_state["device_flow_app"]
            st.rerun()
    st.stop()

# ── Header ────────────────────────────────────────────────────────────────────

title_col, user_col = st.columns([7, 2])
with title_col:
    st.title("🏢 M365 Command Center")
with user_col:
    ok, me = graph.get(f"/me", token)
    display_name = me.get("displayName", "Signed in") if ok else "Signed in"
    st.markdown(
        f"""
        <div style='text-align:right; padding-top:0.8rem; line-height:1.4'>
            <span style='font-size:0.8rem; color:#9CA3AF;'>SIGNED IN AS</span><br>
            <code style='font-size:0.9rem;'>{display_name}</code>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.button("Sign out", key="signout"):
        graph.logout()
        for k in ["token", "device_flow", "device_flow_app"]:
            st.session_state.pop(k, None)
        st.rerun()

st.divider()

# ── Tabs ──────────────────────────────────────────────────────────────────────

tab_outlook, tab_onedrive, tab_calendar = st.tabs([
    "📧  Outlook",
    "☁️  OneDrive",
    "📅  Calendar",
])

# ── Outlook tab ───────────────────────────────────────────────────────────────

with tab_outlook:
    st.subheader("Mailbox Overview")

    col1, col2 = st.columns(2)
    with col1:
        if st.button("Load mailbox stats"):
            ok, folders = graph.get_all("/me/mailFolders", token)
            if ok:
                inbox = next((f for f in folders if f.get("displayName") == "Inbox"), None)
                if inbox:
                    total = inbox.get("totalItemCount", 0)
                    unread = inbox.get("unreadItemCount", 0)
                    st.metric("Inbox Total", f"{total:,}")
                    st.metric("Unread", f"{unread:,}")
            else:
                st.error(f"Failed to load folders: {folders}")

    with col2:
        st.markdown("**Recent messages**")
        if st.button("Load recent messages"):
            ok, data = graph.get(
                "/me/messages",
                token,
                params={"$top": 20, "$select": "subject,from,receivedDateTime,isRead", "$orderby": "receivedDateTime desc"}
            )
            if ok:
                msgs = data.get("value", [])
                for msg in msgs:
                    sender = msg.get("from", {}).get("emailAddress", {}).get("address", "?")
                    subject = msg.get("subject", "(no subject)")
                    read_marker = "" if msg.get("isRead") else "🔵 "
                    st.write(f"{read_marker}**{subject}** — {sender}")
            else:
                st.error(f"Failed to load messages: {data}")

# ── OneDrive tab ──────────────────────────────────────────────────────────────

with tab_onedrive:
    st.subheader("OneDrive Storage")

    if st.button("Load storage info"):
        ok, drive = graph.get("/me/drive", token)
        if ok:
            quota = drive.get("quota", {})
            total = quota.get("total", 0)
            used = quota.get("used", 0)
            remaining = quota.get("remaining", 0)

            c1, c2, c3 = st.columns(3)
            c1.metric("Total", f"{total // (1024**3)} GB")
            c2.metric("Used", f"{used // (1024**3)} GB")
            c3.metric("Free", f"{remaining // (1024**3)} GB")

            st.progress(used / total if total > 0 else 0)
        else:
            st.error(f"Failed to load drive: {drive}")

    st.divider()
    st.subheader("Recent Files")
    if st.button("Load recent files"):
        ok, items = graph.get(
            "/me/drive/recent",
            token,
            params={"$top": 20}
        )
        if ok:
            files = items.get("value", [])
            for f in files:
                name = f.get("name", "?")
                size_bytes = f.get("size", 0)
                size_label = f"{size_bytes / 1024:.0f} KB" if size_bytes < 1024**2 else f"{size_bytes / 1024**2:.1f} MB"
                modified = f.get("lastModifiedDateTime", "")[:10]
                st.write(f"📄 **{name}** — {size_label} — {modified}")
        else:
            st.error(f"Failed to load files: {items}")

# ── Calendar tab ──────────────────────────────────────────────────────────────

with tab_calendar:
    st.subheader("Upcoming Events")

    import datetime
    now = datetime.datetime.utcnow().isoformat() + "Z"
    end = (datetime.datetime.utcnow() + datetime.timedelta(days=14)).isoformat() + "Z"

    if st.button("Load next 2 weeks"):
        ok, data = graph.get(
            "/me/calendarView",
            token,
            params={
                "startDateTime": now,
                "endDateTime": end,
                "$top": 20,
                "$select": "subject,start,end,organizer,location",
                "$orderby": "start/dateTime",
            }
        )
        if ok:
            events = data.get("value", [])
            if not events:
                st.info("No upcoming events in the next 2 weeks.")
            for event in events:
                subject = event.get("subject", "(no subject)")
                start = event.get("start", {}).get("dateTime", "")[:16].replace("T", " ")
                organizer = event.get("organizer", {}).get("emailAddress", {}).get("name", "?")
                loc = event.get("location", {}).get("displayName", "")
                loc_label = f" — {loc}" if loc else ""
                st.write(f"📅 **{subject}** — {start}{loc_label} *(organized by {organizer})*")
        else:
            st.error(f"Failed to load calendar: {data}")
