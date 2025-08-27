import streamlit as st
import requests
import json
from datetime import datetime
from langchain_openai import ChatOpenAI
from docx import Document
from io import BytesIO
from collections import defaultdict

# ---------------------
# Page configuration
# ---------------------
st.set_page_config(
    page_title="AI Release Notes Generator",
    page_icon="📝",
    layout="wide"
)

# ---------------------
# Custom CSS
# ---------------------
st.markdown("""
<style>
.main-header { font-size: 2.5rem; color: #1f77b4; text-align: center; margin-bottom: 2rem; }
.section-header { color: #2e7d32; border-bottom: 2px solid #2e7d32; padding-bottom: 0.5rem; }
.ticket-card { background-color: #f8f9fa; padding: 1rem; border-radius: 0.5rem; border-left: 4px solid #1f77b4; margin-bottom: 1rem; }
.success-box { background-color: #d4edda; border: 1px solid #c3e6cb; color: #155724; padding: 1rem; border-radius: 0.5rem; margin: 1rem 0; }
.generate-btn { display: block; margin-left: auto; margin-right: auto; font-size: 1.5rem; padding: 1rem 2rem; }
</style>
""", unsafe_allow_html=True)

# ---------------------
# Title
# ---------------------
st.markdown('<h1 class="main-header">🚀 AI Release Notes Generator</h1>', unsafe_allow_html=True)
st.markdown("Transform your Jira tickets into professional release notes with AI")

# ---------------------
# Session State
# ---------------------
if 'tickets' not in st.session_state: st.session_state.tickets = []
if 'processed_notes' not in st.session_state: st.session_state.processed_notes = []
if 'processing_complete' not in st.session_state: st.session_state.processing_complete = False
if 'ticket_edits' not in st.session_state: st.session_state.ticket_edits = {}
if 'options' not in st.session_state: st.session_state.options = {}
if 'fix_versions' not in st.session_state: st.session_state.fix_versions = ""
if 'openai_key' not in st.session_state: st.session_state.openai_key = ""

# ---------------------
# Helper Functions
# ---------------------
def extract_text_from_adf(adf_content):
    if not isinstance(adf_content, dict): return str(adf_content)
    text_parts = []
    def extract_from_node(node):
        if isinstance(node, dict):
            if node.get("type") == "text": text_parts.append(node.get("text",""))
            elif "content" in node:
                for child in node["content"]: extract_from_node(child)
        elif isinstance(node, list):
            for item in node: extract_from_node(item)
    extract_from_node(adf_content)
    return " ".join(text_parts).strip()

def load_jira_tickets(base_url, email, api_token, project_key, fix_versions):
    try:
        escaped_versions = [fv.replace('"', '\\"') for fv in fix_versions]
        jql_versions = " OR ".join([f'fixVersion = "{fv}"' for fv in escaped_versions])
        jql = f'project = {project_key} AND ({jql_versions}) ORDER BY key ASC'
        url = f"{base_url}/rest/api/2/search"
        params = {"jql": jql, "maxResults": 200, "fields":"key,summary,description,issuetype,fixVersions,customfield_10061,epic"}
        response = requests.get(url, params=params, auth=(email, api_token))
        if response.status_code != 200: st.error(f"Jira API Error: {response.status_code}"); return []
        data = response.json()
        tickets=[]
        for issue in data.get("issues", []):
            desc_field = issue["fields"].get("description")
            description = extract_text_from_adf(desc_field) if isinstance(desc_field, dict) else str(desc_field) if desc_field else ""
            existing = issue["fields"].get("customfield_10061", "") or ""
            epic_key = ""
            epic_field = issue["fields"].get("epic")
            if epic_field and isinstance(epic_field, dict): epic_key = epic_field.get("key","")
            ticket = {
                "key": issue.get("key",""),
                "summary": issue["fields"].get("summary",""),
                "description": description,
                "issue_type": issue["fields"].get("issuetype",{}).get("name","Other"),
                "fix_versions": [v.get("name","") for v in issue["fields"].get("fixVersions",[])],
                "existing_release_notes": existing,
                "epic_key": epic_key
            }
            tickets.append(ticket)
        return tickets
    except Exception as e:
        st.error(f"❌ Error loading tickets: {str(e)}")
        return []

def build_prompt(ticket, options):
    prompt = f"You are a professional technical writer creating customer-facing release notes.\n"
    prompt += "Return valid JSON: { \"key\": \"\", \"title\": \"\", \"release_note\": \"\", \"key_features\": [] }\n\n"
    prompt += f"Ticket info:\nTitle: {ticket['summary']}\n"
    if ticket['description']: prompt += f"Description: {ticket['description'][:500]}...\n"
    if ticket['existing_release_notes']: prompt += f"Existing Release Notes: {ticket['existing_release_notes']}\n"
    if options.get("audience"): prompt += f"Audience: {options['audience']}\n"
    if options.get("tone"): prompt += f"Tone: {options['tone']}\n"
    if options.get("sections"): prompt += f"Include sections: {options['sections']}\n"
    if options.get("length"): prompt += f"Length: {options['length']}\n"
    return prompt

def generate_release_note(ticket, llm, options):
    try:
        response = llm.invoke(build_prompt(ticket, options))
        content = response.content.strip()
        if content.startswith('```json'): content=content[7:-3]
        elif content.startswith('```'): content=content[3:-3]
        result=json.loads(content)
        result.setdefault("key",ticket['key'])
        result.setdefault("title",ticket['summary'])
        result.setdefault("release_note","Release note generation failed")
        result.setdefault("key_features",[])
        return result
    except Exception as e:
        st.warning(f"{ticket['key']} generation failed: {str(e)}")
        return {"key":ticket['key'],"title":ticket['summary'],"release_note":"Failed","key_features":[]}

def generate_markdown(tickets, version):
    lines=[f"# Release Notes - Version {version}\n"]
    for t in tickets:
        note=st.session_state.ticket_edits.get(t["key"], t.get("release_note",""))
        lines.append(f"### {t['key']}: {t['summary']}")
        lines.append(note)
        if t.get("key_features"):
            lines.append("\n**Key Features:**")
            lines.extend([f"- {f}" for f in t["key_features"]])
        lines.append("")
    return "\n".join(lines)

def generate_docx(tickets, version):
    doc=Document()
    doc.add_heading(f'Release Notes - Version {version}',0)
    for t in tickets:
        note=st.session_state.ticket_edits.get(t["key"], t.get("release_note",""))
        doc.add_heading(f"{t['key']}: {t['summary']}",level=1)
        doc.add_paragraph(note)
        if t.get("key_features"):
            doc.add_paragraph("Key Features:",style='Heading 3')
            for f in t["key_features"]: p=doc.add_paragraph(); p.style='List Bullet'; p.add_run(f)
    buf=BytesIO(); doc.save(buf); buf.seek(0)
    return buf

def validate_jira_key(base_url, email, api_token):
    try:
        response = requests.get(f"{base_url}/rest/api/2/myself", auth=(email, api_token))
        return response.status_code == 200
    except:
        return False

def validate_openai_key(key):
    try:
        llm = ChatOpenAI(api_key=key, model="gpt-4o-mini")
        llm.invoke("Test")
        return True
    except:
        return False

# ---------------------
# Tabs
# ---------------------
tab = st.tabs(["Configuration & Tickets","Generate Notes","Help & Test"])

# ---------------------
# Tab 1: Configuration & Tickets
# ---------------------
with tab[0]:
    col1, col2 = st.columns([1,1])
    with col1:
        st.markdown('<h3 class="section-header">🔧 Configuration</h3>',unsafe_allow_html=True)
        with st.form("config_form"):
            jira_url=st.text_input("Jira Base URL", "https://yourcompany.atlassian.net")
            project_key=st.text_input("Project Key", "TNG4")
            email=st.text_input("Jira Email", "your.email@company.com")
            api_token=st.text_input("Jira API Token", type="password", placeholder="API token here")
            fix_versions=st.text_input("Fix Versions (comma-separated)", "v1.2.0, v1.2.1")
            openai_key=st.text_input("OpenAI API Key", type="password")
            st.subheader("🎛 Customize Output (Optional)")
            audience = st.selectbox("Audience", ["", "Internal", "Customers", "Partners"])
            tone = st.selectbox("Tone", ["", "Formal", "Friendly", "Technical", "Marketing"])
            sections = st.multiselect("Sections to include", ["Key Features", "Bug Fixes", "Improvements", "Known Issues"])
            length = st.radio("Length", [ "Short Summary", "Detailed Notes"])
            submitted=st.form_submit_button("Load Tickets")
            if submitted and all([jira_url,project_key,email,api_token,fix_versions,openai_key]):
                st.session_state.options = {
                    "audience": audience,
                    "tone": tone,
                    "sections": sections,
                    "length": length
                }
                fix_version_list=[v.strip() for v in fix_versions.split(",") if v.strip()]
                with st.spinner("Loading tickets from Jira..."):
                    tickets=[]
                    for v in fix_version_list:
                        t=load_jira_tickets(jira_url,email,api_token,project_key,[v])
                        tickets.extend(t)
                    if tickets:
                        st.session_state.tickets=tickets
                        st.session_state.fix_versions=fix_versions
                        st.session_state.openai_key=openai_key
                        st.session_state.processing_complete=False
                        st.success(f"✅ Loaded {len(tickets)} tickets!")

    with col2:
        st.markdown('<h3 class="section-header">📊 Ticket Preview</h3>',unsafe_allow_html=True)
        if st.session_state.tickets:
            st.info(f"Found {len(st.session_state.tickets)} tickets")
            for t in st.session_state.tickets[:5]:
                with st.expander(f"{t['key']}: {t['summary'][:50]}..."):
                    st.write(f"**Type:** {t['issue_type']}")
                    st.write(f"**Fix Versions:** {', '.join(t['fix_versions'])}")
                    st.write(f"**Description:** {t['description'][:200]}...")
                    if t['existing_release_notes']: st.write(f"**Existing Notes:** {t['existing_release_notes'][:200]}...")
            if len(st.session_state.tickets) > 5:
                with st.expander(f"Show {len(st.session_state.tickets)-5} more tickets"):
                    for t in st.session_state.tickets[5:]:
                        with st.expander(f"{t['key']}: {t['summary'][:50]}..."):
                            st.write(f"**Type:** {t['issue_type']}")
                            st.write(f"**Fix Versions:** {', '.join(t['fix_versions'])}")
                            st.write(f"**Description:** {t['description'][:200]}...")
                            if t['existing_release_notes']: st.write(f"**Existing Notes:** {t['existing_release_notes'][:200]}...")

# ---------------------
# Tab 2: Generate Notes
# ---------------------
with tab[1]:
    st.markdown('<h3 class="section-header">🤖 Generate Release Notes</h3>',unsafe_allow_html=True)
    if st.session_state.tickets and not st.session_state.processing_complete:
        if st.button("🚀 Generate Release Notes", key="generate_btn"):
            llm=ChatOpenAI(api_key=st.session_state.openai_key, model="gpt-4o-mini", temperature=0.3)
            processed_notes=[]
            progress=st.progress(0); status_text=st.empty()
            for i, t in enumerate(st.session_state.tickets):
                status_text.text(f"Processing {t['key']} ({i+1}/{len(st.session_state.tickets)})")
                note = generate_release_note(t, llm, st.session_state.options)
                t.update(note)
                processed_notes.append(t)
                progress.progress((i+1)/len(st.session_state.tickets))
            st.session_state.processed_notes = processed_notes
            st.session_state.processing_complete = True
            status_text.text("✅ Processing complete!")
            st.success("🎉 Release notes generated successfully!")

    # Inline editing + export
    if st.session_state.processing_complete:
        st.markdown('<h3 class="section-header">📝 Generated Release Notes</h3>',unsafe_allow_html=True)
        for t in st.session_state.processed_notes:
            note = st.session_state.ticket_edits.get(t["key"], t.get("release_note",""))
            with st.expander(f"{t['key']}: {t['summary']}"):
                new_note = st.text_area("Release Note", value=note, key=f"note_{t['key']}")
                st.session_state.ticket_edits[t["key"]] = new_note

        st.markdown('<h3 class="section-header">📄 Export Options</h3>',unsafe_allow_html=True)
        col1, col2, col3 = st.columns(3)
        with col1:
            if st.button("📋 Generate Markdown"):
                md = generate_markdown(st.session_state.processed_notes, st.session_state.fix_versions)
                st.download_button(
                    "⬇️ Download Markdown",
                    md,
                    file_name=f"release_notes_{st.session_state.fix_versions.replace(',','_').replace(' ','')}.md",
                    mime="text/markdown"
                )
        with col2:
            if st.button("📄 Generate DOCX"):
                docx_buf = generate_docx(st.session_state.processed_notes, st.session_state.fix_versions)
                st.download_button(
                    "⬇️ Download DOCX",
                    docx_buf.getvalue(),
                    file_name=f"release_notes_{st.session_state.fix_versions.replace(',','_').replace(' ','')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
        with col3:
            if st.button("🔄 Reset"):
                st.session_state.tickets=[]
                st.session_state.processed_notes=[]
                st.session_state.processing_complete=False
                st.session_state.ticket_edits={}
                st.experimental_rerun()

# ---------------------
# Tab 3: Help & Test (Live API validation + Test run)
# ---------------------
with tab[2]:
    st.markdown('<h3 class="section-header">📚 Instructions & Help</h3>',unsafe_allow_html=True)

    # Accordion 1: Jira API Key instructions
    with st.expander(" How to get a Jira API Key"):
        st.markdown("""
        - Log in to Jira.
        - Click on your avatar → Account settings → Security → API Tokens.
        - Generate a new token and copy it.
        - Use it in this app in the **Jira API Token** field.
        - [Jira API Docs](https://developer.atlassian.com/cloud/jira/platform/rest/v2/intro/)
        """)

    # Accordion 2: OpenAI API Key instructions
    with st.expander(" How to get an OpenAI API Key"):
        st.markdown("""
        - Go to [OpenAI API Keys](https://platform.openai.com/account/api-keys)
        - Create a new key and copy it.
        - Use it in this app in the **OpenAI API Key** field.
        - [OpenAI API Docs](https://platform.openai.com/docs/api-reference/introduction)
        """)

    # Accordion 3: Additional tips
    with st.expander(" Additional Tips for Better AI Results"):
        st.markdown("""
        - Make sure your Jira user has access to the correct projects and fix versions.
        - Use short and descriptive summaries for better AI results.
        - Adjust **audience**, **tone**, **sections**, and **length** for customized release notes.
        - You can test with a single ticket first to validate AI output.
        """)

    with st.expander("Version Selection Help"):
        st.write("To select the correct Fix Versions from Jira:")
        st.markdown("- Go to your Jira project → Releases")
        st.markdown("- Copy the version names you want to include (comma-separated)")
        st.markdown("[Jira API Docs](https://developer.atlassian.com/cloud/jira/platform/rest/v2/intro/)")

    # ⚡ Optional: Live API Key Input & Test Run (same tab)
    st.subheader("🔑 Enter API Keys for Live Validation")
    jira_url_test = st.text_input("Jira Base URL (for test)", value=st.session_state.get('jira_url','https://yourcompany.atlassian.net'))
    email_test = st.text_input("Jira Email (for test)", value=st.session_state.get('email',''))
    api_token_test = st.text_input("Jira API Token (for test)", type="password")
    openai_key_test = st.text_input("OpenAI API Key (for test)", type="password")

    # Live API validation
    if jira_url_test and email_test and api_token_test:
        try:
            if validate_jira_key(jira_url_test, email_test, api_token_test):
                st.success("✅ Jira API Key Valid")
            else:
                st.error("❌ Jira API Key Invalid")
        except:
            st.error("❌ Jira API Key Validation Failed")

    if openai_key_test:
        try:
            if validate_openai_key(openai_key_test):
                st.success("✅ OpenAI API Key Valid")
            else:
                st.error("❌ OpenAI API Key Invalid")
        except:
            st.error("❌ OpenAI API Key Validation Failed")

    st.subheader("⚡ Optional Test Run")
    if st.session_state.tickets:
        test_ticket = st.selectbox(
            "Select a ticket for test AI generation",
            st.session_state.tickets,
            format_func=lambda x: f"{x['key']}: {x['summary'][:50]}"
        )
        test_options = st.session_state.options if st.session_state.options else {}
        if st.button("Generate Test Release Note"):
            if openai_key_test:
                llm = ChatOpenAI(api_key=openai_key_test, model="gpt-4o-mini", temperature=0.3)
                test_note = generate_release_note(test_ticket, llm, test_options)
                st.markdown(f"**Generated Release Note:**\n\n{test_note['release_note']}")
            else:
                st.error("Please provide a valid OpenAI API key for the test run.")
    else:
        st.info("Load tickets in the Configuration tab first to run a test generation.")

  

  