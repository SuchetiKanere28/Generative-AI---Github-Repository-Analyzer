# App.py - Enhanced UI Version with Light Background
import streamlit as st
import requests
import os
import re
import json
import time
import ast
import nbformat
from PyPDF2 import PdfReader
from docx import Document
from pptx import Presentation
from datetime import datetime
from typing import Dict
from io import BytesIO

# ------------------- GITHUB ANALYZER ------------------- #
class GitHubAnalyzer:
    def __init__(self, token: str = ""):
        self.github_token = token or os.getenv("GITHUB_TOKEN", "")
        self.headers = {"Authorization": f"token {self.github_token}"} if self.github_token else {}
        self.request_delay = 0.2

    def extract_repo_info(self, github_url: str):
        patterns = [
            r"github\.com/([^/]+)/([^/#?]+)",
            r"git@github\.com:([^/]+)/([^/.]+)\.git",
            r"https://github\.com/([^/]+)/([^/#?]+)\.git",
        ]
        for p in patterns:
            m = re.search(p, github_url)
            if m:
                return m.group(1), m.group(2).strip()
        return None, None

    def make_github_request(self, url: str, params: Dict = None, raw: bool = False, binary: bool = False):
        try:
            time.sleep(self.request_delay)
            r = requests.get(url, headers=self.headers, params=params)
            if r.status_code >= 400:
                return None, f"HTTP {r.status_code}: {r.text[:200]}"
            if binary:
                return r.content, None
            return r.text if raw else r.json(), None
        except Exception as e:
            return None, str(e)

    def get_repo_metadata(self, owner, repo):
        return self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}")

    def get_languages(self, owner, repo):
        data, err = self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}/languages")
        return {} if err or not data else data

    def get_readme(self, owner, repo):
        url = f"https://api.github.com/repos/{owner}/{repo}/readme"
        data, err = self.make_github_request(url)
        if err or not data:
            for branch in ("main", "master"):
                raw_url = f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/README.md"
                txt, err2 = self.make_github_request(raw_url, raw=True)
                if not err2 and txt:
                    return txt
            return ""
        download = data.get("download_url")
        if download:
            txt, err2 = self.make_github_request(download, raw=True)
            return txt if not err2 else ""
        return ""

    def get_full_tree(self, owner, repo):
        meta, err = self.get_repo_metadata(owner, repo)
        if err:
            return None, err
        branch = meta.get("default_branch", "main")
        url = f"https://api.github.com/repos/{owner}/{repo}/git/trees/{branch}?recursive=1"
        data, err = self.make_github_request(url)
        if err:
            return None, err
        return data.get("tree", []), None

    def get_raw_file(self, owner, repo, path, binary=False):
        meta, err = self.get_repo_metadata(owner, repo)
        if err:
            return None, err
        branch = meta.get("default_branch", "main")
        url = f"https://raw.githubusercontent.com/{owner}/{repo}/{branch}/{path}"
        return self.make_github_request(url, raw=True, binary=binary)

    def get_latest_commit_date(self, owner, repo):
        commits, err = self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}/commits")
        if err or not commits:
            return None
        try:
            date = commits[0]["commit"]["committer"]["date"]
            return datetime.fromisoformat(date.replace("Z", "+00:00"))
        except Exception:
            return None

    def get_commits(self, owner, repo, limit=30):
        """Fetch recent commits"""
        data, err = self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}/commits", params={"per_page": limit})
        return [] if err or not data else data

    def get_contributors(self, owner, repo):
        """Fetch top contributors"""
        data, err = self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}/contributors", params={"per_page": 30})
        return [] if err or not data else data

    def get_issues(self, owner, repo, state="open", limit=30):
        """Fetch open issues"""
        data, err = self.make_github_request(f"https://api.github.com/repos/{owner}/{repo}/issues", params={"state": state, "per_page": limit})
        return [] if err or not data else [i for i in data if "pull_request" not in i]

# ------------------- ENTITY SUMMARIZER ------------------- #
def explain_entity(name, docstring, content=None, kind="function"):
    if docstring:
        clean_doc = " ".join(docstring.strip().splitlines())
        return clean_doc
    name = name.lower()
    explanation = "Performs key logic relevant to its purpose."
    if "load" in name:
        explanation = "Loads data or resources required for the project."
    elif "train" in name:
        explanation = "Trains a model or performs learning on provided data."
    elif "predict" in name:
        explanation = "Generates predictions based on input data."
    elif "process" in name:
        explanation = "Processes or transforms data."
    elif "save" in name:
        explanation = "Saves output or models."
    elif "plot" in name:
        explanation = "Creates visualizations."
    elif "validate" in name:
        explanation = "Validates inputs or results."

    if kind == "class":
        return f"Defines a class '{name}', managing functionality. {explanation}"
    elif kind == "method":
        return f"Defines a method '{name}', performing an operation. {explanation}"
    else:
        return f"Defines a function '{name}'. {explanation}"

# ------------------- FILE ANALYZER ------------------- #
class DeepFileAnalyzer:
    def __init__(self, repo_files, github_analyzer, owner, repo):
        self.repo_files = repo_files
        self.github = github_analyzer
        self.owner = owner
        self.repo = repo

    def detect_language(self, path):
        _, ext = os.path.splitext(path.lower())
        return {
            ".py": "Python",
            ".ipynb": "Jupyter Notebook",
            ".pdf": "PDF",
            ".pptx": "PowerPoint",
            ".docx": "Word Document",
            ".txt": "Text",
            ".md": "Markdown",
        }.get(ext, "Other")

    def analyze_python(self, path, content):
        result = {"path": path, "language": "Python", "entities": []}
        try:
            tree = ast.parse(content)
            for node in tree.body:
                if isinstance(node, ast.FunctionDef):
                    result["entities"].append({
                        "type": "Function",
                        "name": node.name,
                        "summary": explain_entity(node.name, ast.get_docstring(node))
                    })
                elif isinstance(node, ast.ClassDef):
                    result["entities"].append({
                        "type": "Class",
                        "name": node.name,
                        "summary": explain_entity(node.name, ast.get_docstring(node), kind="class")
                    })
                    for sub in node.body:
                        if isinstance(sub, ast.FunctionDef):
                            result["entities"].append({
                                "type": "Method",
                                "name": f"{node.name}.{sub.name}",
                                "summary": explain_entity(sub.name, ast.get_docstring(sub), kind="method")
                            })
        except Exception as e:
            result["entities"].append({"type": "Error", "name": path, "summary": str(e)})
        return result

    def analyze_ipynb(self, path, content):
        try:
            nb = nbformat.reads(content, as_version=4)
            cells = []
            for cell in nb.cells:
                if cell.cell_type == "markdown":
                    cells.append(cell.source)
                elif cell.cell_type == "code":
                    cells.append(f"Code: {cell.source[:150]}")
            return {"path": path, "language": "Jupyter Notebook", "summary": "\n".join(cells[:10])[:1500]}
        except Exception as e:
            return {"path": path, "language": "Jupyter Notebook", "summary": f"Error: {e}"}

    def analyze_binary(self, path, content, kind):
        try:
            bio = BytesIO(content)
            if kind == "PDF":
                reader = PdfReader(bio)
                text = " ".join([p.extract_text() or "" for p in reader.pages])
            elif kind == "Word Document":
                doc = Document(bio)
                text = " ".join(p.text for p in doc.paragraphs)
            elif kind == "PowerPoint":
                prs = Presentation(bio)
                text = " ".join(shape.text for slide in prs.slides for shape in slide.shapes if hasattr(shape, "text"))
            else:
                text = ""
            return {"path": path, "language": kind, "summary": text[:1500] or "No readable content."}
        except Exception as e:
            return {"path": path, "language": kind, "summary": f"Error reading {kind}: {e}"}

    def analyze_text(self, path, content):
        lines = [l.strip() for l in content.splitlines() if l.strip()]
        return {"path": path, "language": "Text", "summary": " ".join(lines[:20]) or "No text."}

    def analyze_file(self, path, content):
        lang = self.detect_language(path)
        if lang == "Python":
            return self.analyze_python(path, content)
        elif lang == "Jupyter Notebook":
            return self.analyze_ipynb(path, content)
        elif lang in ["PDF", "Word Document", "PowerPoint"]:
            return self.analyze_binary(path, content, lang)
        elif lang in ["Text", "Markdown"]:
            return self.analyze_text(path, content)
        else:
            return {"path": path, "language": lang, "summary": "Unsupported or binary file."}

# ------------------- REPOSITORY ANALYZER ------------------- #
class RepositoryAnalyzer:
    def __init__(self, github_analyzer):
        self.github = github_analyzer

    @st.cache_data(ttl=300)
    def analyze_repository_deep(_self, owner, repo, file_limit=30):
        tree, err = _self.github.get_full_tree(owner, repo)
        if err:
            return {"success": False, "error": err}
        files = [t for t in tree if t.get("type") == "blob"]
        analyzer = DeepFileAnalyzer(files, _self.github, owner, repo)
        results = []
        for f in files[:file_limit]:
            path = f["path"]
            is_binary = any(path.lower().endswith(ext) for ext in [".pdf", ".docx", ".pptx"])
            content, err = _self.github.get_raw_file(owner, repo, path, binary=is_binary)
            if err or not content:
                continue
            if not is_binary:
                content = content if isinstance(content, str) else content.decode("utf-8", errors="ignore")
            results.append(analyzer.analyze_file(path, content))
        meta, _ = _self.github.get_repo_metadata(owner, repo)
        readme = _self.github.get_readme(owner, repo)
        langs = _self.github.get_languages(owner, repo)
        commits = _self.github.get_commits(owner, repo)
        contributors = _self.github.get_contributors(owner, repo)
        issues = _self.github.get_issues(owner, repo)
        return {
            "success": True,
            "files": results,
            "meta": meta,
            "readme": readme,
            "languages": langs,
            "commits": commits,
            "contributors": contributors,
            "issues": issues,
        }

# ------------------- ENHANCED STREAMLIT UI WITH LIGHT BACKGROUND ------------------- #
APP_CSS = """
<style>
    /* Improved light background theme with better contrast */
    .main {
        background-color: #ffffff;
    }
    
    /* Enhanced text visibility */
    .stMarkdown, .stText, .stHeader, .stSubheader, .stCode {
        color: #1a1a1a !important;
    }
    
    /* Main styling with better contrast */
    .main-header {
        background: linear-gradient(135deg, #2c3e50 0%, #34495e 100%);
        padding: 2.5rem;
        border-radius: 12px;
        color: white;
        margin-bottom: 2rem;
        box-shadow: 0 6px 20px rgba(0,0,0,0.15);
        border: 1px solid #bdc3c7;
    }
    
    /* Enhanced Card styling with better text contrast */
    .metric-card {
        background: #ffffff;
        padding: 1.5rem;
        border-radius: 10px;
        box-shadow: 0 3px 12px rgba(0,0,0,0.1);
        border-left: 5px solid #3498db;
        margin-bottom: 1.2rem;
        transition: all 0.3s ease;
        color: #2c3e50;
        border: 1px solid #e1e8ed;
    }
    
    .metric-card h3, .metric-card h4 {
        color: #2c3e50 !important;
        font-weight: 700;
        margin-bottom: 0.8rem;
    }
    
    .metric-card p, .metric-card div {
        color: #34495e !important;
        font-weight: 500;
        line-height: 1.5;
    }
    
    .metric-card strong {
        color: #2c3e50 !important;
        font-weight: 700;
    }
    
    .metric-card code {
        background: #ecf0f1;
        color: #2c3e50;
        padding: 2px 6px;
        border-radius: 4px;
        font-weight: 600;
        border: 1px solid #bdc3c7;
    }
    
    .metric-card:hover {
        transform: translateY(-3px);
        box-shadow: 0 6px 20px rgba(0,0,0,0.15);
        border-left: 5px solid #2980b9;
    }

    /* Enhanced Info & success cards */
    .info-card, .success-card {
        background: linear-gradient(135deg, #ecf0f1 0%, #dfe6e9 100%);
        color: #2c3e50 !important;
        padding: 1.8rem;
        border-radius: 12px;
        margin-bottom: 1.2rem;
        border: 2px solid #bdc3c7;
        box-shadow: 0 3px 10px rgba(0,0,0,0.08);
    }

    .info-card h2, .success-card h2 {
        color: #2c3e50 !important;
        font-weight: 700;
    }

    .info-card p, .success-card p {
        color: #34495e !important;
        font-weight: 500;
    }

    /* Enhanced KPI styling */
    .kpi-container {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        gap: 1.2rem;
        margin: 1.8rem 0;
    }

    .kpi-card {
        background: linear-gradient(135deg, #ffffff 0%, #f8f9fa 100%);
        padding: 1.8rem;
        border-radius: 12px;
        text-align: center;
        box-shadow: 0 4px 12px rgba(0,0,0,0.1);
        border-top: 5px solid #3498db;
        color: #2c3e50;
        border: 1px solid #e1e8ed;
        transition: all 0.3s ease;
    }

    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 18px rgba(0,0,0,0.15);
    }

    .kpi-value {
        font-size: 2.2rem;
        font-weight: 800;
        color: #2c3e50;
        margin: 0.8rem 0;
        text-shadow: 0 1px 2px rgba(0,0,0,0.1);
    }

    .kpi-label {
        font-size: 0.95rem;
        color: #5d6d7e;
        text-transform: uppercase;
        letter-spacing: 0.8px;
        font-weight: 600;
    }

    /* Enhanced Progress bars */
    .progress-container {
        background: #f8f9fa;
        border-radius: 10px;
        padding: 1.2rem;
        margin: 1.2rem 0;
        color: #2c3e50;
        border: 1px solid #e1e8ed;
        box-shadow: 0 2px 8px rgba(0,0,0,0.06);
    }

    .progress-bar {
        background: linear-gradient(90deg, #3498db, #2980b9);
        height: 10px;
        border-radius: 5px;
        margin: 0.8rem 0;
        box-shadow: inset 0 1px 3px rgba(0,0,0,0.2);
    }

    /* Enhanced File tree styling with better contrast */
    .file-item {
        background: #ffffff;
        padding: 1.2rem;
        margin: 0.6rem 0;
        border-radius: 8px;
        border-left: 4px solid #3498db;
        transition: all 0.3s ease;
        color: #2c3e50;
        border: 1px solid #e1e8ed;
        box-shadow: 0 2px 6px rgba(0,0,0,0.08);
    }

    .file-item strong {
        color: #2c3e50;
        font-weight: 700;
        font-size: 1.05rem;
    }

    .file-item .file-language {
        background: #3498db;
        color: white !important;
        padding: 3px 10px;
        border-radius: 15px;
        font-size: 0.85rem;
        font-weight: 600;
        margin-left: 10px;
        border: 1px solid #2980b9;
    }

    .file-item:hover {
        background: #f8f9fa;
        transform: translateX(5px);
        border-left: 4px solid #2980b9;
        color: #2c3e50;
        box-shadow: 0 4px 12px rgba(0,0,0,0.12);
    }

    /* Enhanced Contributor cards */
    .contributor-card {
        background: linear-gradient(135deg, #ffffff 0%, #f8f9fa 100%);
        padding: 1.2rem;
        border-radius: 10px;
        box-shadow: 0 3px 10px rgba(0,0,0,0.1);
        text-align: center;
        margin: 0.6rem;
        transition: all 0.3s ease;
        color: #2c3e50;
        border: 1px solid #e1e8ed;
    }

    .contributor-card:hover {
        transform: translateY(-3px);
        box-shadow: 0 6px 18px rgba(0,0,0,0.15);
        background: #ffffff;
    }

    .contributor-card strong {
        color: #2c3e50;
        font-weight: 700;
    }

    .contributor-card .contributions {
        color: #5d6d7e;
        font-weight: 600;
        font-size: 0.9rem;
    }

    /* Enhanced Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 2px;
        background: #f8f9fa;
        padding: 5px;
        border-radius: 10px;
    }

    .stTabs [data-baseweb="tab"] {
        height: 55px;
        white-space: pre-wrap;
        background-color: #ecf0f1;
        border-radius: 8px;
        gap: 1px;
        padding: 12px 20px;
        color: #2c3e50 !important;
        font-weight: 600;
        border: 1px solid #bdc3c7;
        transition: all 0.3s ease;
    }

    .stTabs [aria-selected="true"] {
        background-color: #3498db;
        color: white !important;
        border-bottom: 3px solid #2980b9;
        box-shadow: 0 2px 8px rgba(52, 152, 219, 0.3);
    }

    .stTabs [data-baseweb="tab"]:hover {
        color: #2c3e50 !important;
        background-color: #dfe6e9;
        border-color: #95a5a6;
    }

    /* Enhanced Sidebar sections */
    .sidebar-section {
        background: #ffffff;
        padding: 1.5rem;
        border-radius: 12px;
        margin: 1rem 0;
        box-shadow: 0 3px 10px rgba(0,0,0,0.08);
        color: #2c3e50;
        border: 1px solid #e1e8ed;
    }

    .sidebar-section h3 {
        color: #2c3e50;
        font-weight: 700;
        border-bottom: 2px solid #3498db;
        padding-bottom: 0.5rem;
        margin-bottom: 1rem;
    }

    /* General text color improvements */
    html, body, .stApp, .stMarkdown, .stText, .stHeader, .stSubheader {
        color: #2c3e50 !important;
    }

    /* Enhanced Buttons */
    .stButton button {
        background: linear-gradient(135deg, #3498db 0%, #2980b9 100%);
        color: white;
        border: none;
        border-radius: 8px;
        padding: 0.7rem 1.5rem;
        font-weight: 600;
        box-shadow: 0 2px 6px rgba(52, 152, 219, 0.3);
        transition: all 0.3s ease;
        border: 1px solid #2980b9;
    }

    .stButton button:hover {
        background: linear-gradient(135deg, #2980b9 0%, #2471a3 100%);
        color: white;
        box-shadow: 0 4px 12px rgba(52, 152, 219, 0.4);
        transform: translateY(-1px);
    }

    /* Enhanced input fields */
    .stTextInput input, .stTextArea textarea {
        background: #ffffff !important;
        color: #2c3e50 !important;
        border: 2px solid #bdc3c7 !important;
        border-radius: 8px !important;
        padding: 0.8rem !important;
        font-weight: 500 !important;
    }

    .stTextInput input:focus, .stTextArea textarea:focus {
        border-color: #3498db !important;
        box-shadow: 0 0 0 2px rgba(52, 152, 219, 0.2) !important;
    }

    /* Enhanced expanders */
    .streamlit-expanderHeader {
        background: #f8f9fa !important;
        color: #2c3e50 !important;
        font-weight: 600 !important;
        border: 1px solid #e1e8ed !important;
        border-radius: 8px !important;
        padding: 1rem !important;
    }

    .streamlit-expanderContent {
        background: #ffffff !important;
        color: #2c3e50 !important;
        border: 1px solid #e1e8ed !important;
        border-top: none !important;
        border-radius: 0 0 8px 8px !important;
    }

    /* Better contrast for metrics */
    [data-testid="metric-container"] {
        background: #ffffff !important;
        border: 1px solid #e1e8ed !important;
        border-radius: 10px !important;
        padding: 1rem !important;
        box-shadow: 0 2px 6px rgba(0,0,0,0.08) !important;
    }

    [data-testid="metric-label"] {
        color: #5d6d7e !important;
        font-weight: 600 !important;
    }

    [data-testid="metric-value"] {
        color: #2c3e50 !important;
        font-weight: 800 !important;
    }

    [data-testid="metric-delta"] {
        font-weight: 600 !important;
    }
</style>
"""


def create_kpi_metrics(metrics_data):
    """Create KPI metrics display"""
    cols = st.columns(4)
    with cols[0]:
        st.metric(
            label="⭐ Stars", 
            value=metrics_data.get('stars', 0),
            delta=metrics_data.get('stars_growth', None)
        )
    with cols[1]:
        st.metric(
            label="🍴 Forks", 
            value=metrics_data.get('forks', 0),
            delta=metrics_data.get('forks_growth', None)
        )
    with cols[2]:
        st.metric(
            label="👀 Watchers", 
            value=metrics_data.get('watchers', 0)
        )
    with cols[3]:
        st.metric(
            label="🐛 Issues", 
            value=metrics_data.get('issues', 0)
        )

def create_language_chart(languages):
    """Create visual language distribution"""
    if languages:
        total = sum(languages.values())
        st.subheader("📊 Language Distribution")
        
        for lang, bytes_count in list(languages.items())[:8]:  # Top 8 languages
            percentage = (bytes_count / total) * 100
            col1, col2, col3 = st.columns([2, 6, 2])
            with col1:
                st.write(f"**{lang}**")
            with col2:
                st.progress(percentage / 100)
            with col3:
                st.write(f"{percentage:.1f}%")

def create_contributor_grid(contributors):
    """Create contributor grid with avatars"""
    if contributors:
        st.subheader("👥 Top Contributors")
        cols = st.columns(4)
        for idx, contributor in enumerate(contributors[:8]):
            with cols[idx % 4]:
                with st.container():
                    st.markdown(
                        f"""
                        <div class='contributor-card fade-in'>
                            <img src='{contributor.get('avatar_url', '')}' width='60' style='border-radius:50%; margin-bottom:10px;'>
                            <div style='color: #495057;'><strong>{contributor.get('login', 'Unknown')}</strong></div>
                            <div style='font-size:0.8rem; color:#6c757d;'>Commits: {contributor.get('contributions', 0)}</div>
                        </div>
                        """, 
                        unsafe_allow_html=True
                    )

def create_file_tree(files):
    """Create interactive file tree view"""
    st.subheader("📁 Project Structure")
    
    for file in files[:15]:  # Show first 15 files
        path = file.get("path", "")
        language = file.get("language", "Unknown")
        
        with st.container():
            st.markdown(
                f"""
                <div class='file-item fade-in'>
                    <div style='display: flex; justify-content: space-between; align-items: center;'>
                        <div style='color: #495057;'>
                            <strong>{path}</strong>
                            <span style='background: #e9ecef; padding: 2px 8px; border-radius: 12px; font-size: 0.8rem; margin-left: 10px; color: #495057; border: 1px solid #dee2e6;'>
                                {language}
                            </span>
                        </div>
                    </div>
                </div>
                """, 
                unsafe_allow_html=True
            )

def main():
    st.set_page_config(
        page_title="Deep GitHub Analyzer", 
        page_icon="🔍", 
        layout="wide",
        initial_sidebar_state="expanded"
    )
    st.markdown(APP_CSS, unsafe_allow_html=True)

    # Enhanced Header with light theme
    st.markdown(
        """
        <div class='main-header fade-in'>
            <h1 style='margin:0; font-size:2.5rem; color: white;'>🔍 Deep GitHub Repository Analyzer</h1>
            <p style='margin:0; font-size:1.2rem; opacity:0.9; color: white;'>Advanced academic research tool for comprehensive repository analysis</p>
        </div>
        """, 
        unsafe_allow_html=True
    )

    # Enhanced Sidebar
    with st.sidebar:
        st.markdown(
            """
            <div class='sidebar-section'>
                <h3 style='color: #495057;'>🎯 Analysis Features</h3>
            </div>
            """, 
            unsafe_allow_html=True
        )
        
        # Analysis Features
        features = [
            ("🔍 Code Structure", "AST-based parsing & entity extraction"),
            ("📊 Tech Stack", "Language distribution & dependencies"),
            ("🔄 Project Activity", "Commit history & contributor analysis"),
            ("📈 Health Metrics", "Maintenance status & community engagement"),
            ("🎯 Use Cases", "Application scenarios & potential uses")
        ]
        
        for icon, feature in features:
            st.write(f"{icon} {feature}")
        
        st.markdown("---")
        
        # Configuration Section
        st.markdown(
            """
            <div class='sidebar-section'>
                <h3 style='color: #495057;'>⚙️ Configuration</h3>
            </div>
            """, 
            unsafe_allow_html=True
        )
        
        token_input = st.text_input(
            "GitHub Token (optional)", 
            type="password",
            help="Add token for higher rate limits and private repos"
        )
        
        file_limit = st.slider(
            "Files to Analyze", 
            min_value=5, 
            max_value=100, 
            value=30,
            help="More files = deeper analysis but slower performance"
        )
        
        col1, col2 = st.columns(2)
        with col1:
            clear_cache = st.button("🔄 Clear Cache", use_container_width=True)
        with col2:
            example_repo = st.button("📚 Examples", use_container_width=True)
        
        if clear_cache:
            st.cache_data.clear()
            st.success("Cache cleared successfully!")
        
        if example_repo:
            st.info("Try: https://github.com/psf/requests or https://github.com/pallets/flask")

    # Main Input Section
    col1, col2 = st.columns([3, 1])
    with col1:
        github_url = st.text_input(
            "Enter GitHub Repository URL",
            "https://github.com/psf/requests",
            help="Paste any GitHub repository URL for analysis"
        )
    with col2:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        analyze = st.button("🚀 Launch Analysis", use_container_width=True)

    # Build analyzer instance
    gh = GitHubAnalyzer(token_input.strip())

    if analyze and github_url:
        owner, repo = gh.extract_repo_info(github_url)

        if not owner or not repo:
            st.error("❌ Invalid GitHub URL. Please check the format and try again.")
            return

        repo_an = RepositoryAnalyzer(gh)

        # Analysis with progress
        with st.spinner("🔬 Conducting deep repository analysis..."):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            for i in range(100):
                progress_bar.progress(i + 1)
                time.sleep(0.01)
            
            result = repo_an.analyze_repository_deep(owner, repo, file_limit=file_limit)

        if not result.get("success"):
            st.error(f"❌ Analysis failed: {result.get('error', 'Unknown error')}")
            return

        # Success Banner
        st.markdown(
            f"""
            <div class='success-card fade-in'>
                <h2 style='margin:0; color: #155724;'>✅ Analysis Complete!</h2>
                <p style='margin:0; color: #155724; opacity:0.9;'>Successfully analyzed {owner}/{repo} with {len(result.get('files', []))} files processed</p>
            </div>
            """, 
            unsafe_allow_html=True
        )

        meta = result.get("meta", {}) or {}
        
        # Enhanced Tabs
        tab1, tab2, tab3, tab4 = st.tabs([
            "📊 Dashboard", 
            "📁 Code Analysis", 
            "👥 Community", 
            "🔍 Deep Insights"
        ])

        # ---------- TAB 1: DASHBOARD ----------
        with tab1:
            # KPI Metrics
            metrics_data = {
                'stars': meta.get("stargazers_count", 0),
                'forks': meta.get("forks_count", 0),
                'watchers': meta.get("watchers_count", 0),
                'issues': meta.get("open_issues_count", 0)
            }
            create_kpi_metrics(metrics_data)
            
            # Repository Overview Cards
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown(
                    f"""
                    <div class='metric-card fade-in'>
                        <h3 style='color: #495057;'>📋 Repository Overview</h3>
                        <p style='color: #6c757d;'><strong style='color: #495057;'>Description:</strong> {meta.get('description', 'No description available')}</p>
                        <p style='color: #6c757d;'><strong style='color: #495057;'>Default Branch:</strong> <code>{meta.get('default_branch', 'main')}</code></p>
                        <p style='color: #6c757d;'><strong style='color: #495057;'>License:</strong> {(meta.get('license') or {}).get('name', 'Not specified')}</p>
                        <p style='color: #6c757d;'><strong style='color: #495057;'>Created:</strong> {str(meta.get('created_at', 'N/A'))[:10]}</p>
                        <p style='color: #6c757d;'><strong style='color: #495057;'>Updated:</strong> {str(meta.get('updated_at', 'N/A'))[:10]}</p>
                    </div>
                    """, 
                    unsafe_allow_html=True
                )
            
            with col2:
                # Language Distribution
                languages = result.get("languages", {})
                if languages:
                    create_language_chart(languages)
                else:
                    st.info("No language data available")

        # ---------- TAB 2: CODE ANALYSIS ----------
        with tab2:
            create_file_tree(result.get("files", []))
            
            # Detailed File Analysis
            st.subheader("🔍 Detailed File Analysis")
            if result["files"]:
                for file in result["files"][:10]:  # Show first 10 detailed analyses
                    with st.expander(f"📄 {file.get('path')} - {file.get('language', 'Unknown')}"):
                        if file.get("language") == "Python":
                            for entity in file.get("entities", []):
                                st.write(f"**{entity.get('type')}:** `{entity.get('name')}`")
                                st.info(f"*{entity.get('summary')}*")
                        else:
                            st.write(file.get("summary", "No summary available"))
            else:
                st.info("No files were analyzed within the configured limit.")

        # ---------- TAB 3: COMMUNITY ----------
        with tab3:
            col1, col2 = st.columns(2)
            
            with col1:
                # Contributors
                create_contributor_grid(result.get("contributors", []))
            
            with col2:
                # Recent Activity
                st.subheader("🕒 Recent Commits")
                commits = result.get("commits", [])
                if commits:
                    for commit in commits[:5]:
                        commit_data = commit.get("commit", {})
                        st.write(f"**{commit_data.get('message', '')[:80]}...**")
                        st.caption(f"By {commit_data.get('author', {}).get('name', 'Unknown')} on {commit_data.get('author', {}).get('date', '')[:10]}")
                        st.markdown("---")
                else:
                    st.info("No commit data available")
                
                # Issues
                st.subheader("🐛 Recent Issues")
                issues = result.get("issues", [])
                if issues:
                    for issue in issues[:5]:
                        st.write(f"**#{issue.get('number')}** {issue.get('title', '')}")
                        st.caption(f"By {issue.get('user', {}).get('login', 'Unknown')} | {issue.get('state', '').title()}")
                        st.markdown("---")
                else:
                    st.info("No recent issues found")

        # ---------- TAB 4: DEEP INSIGHTS ----------
        with tab4:
            col1, col2 = st.columns(2)
            
            with col1:
                # Project Health Assessment
                st.subheader("🩺 Project Health")
                latest_commit = gh.get_latest_commit_date(owner, repo)
                if latest_commit:
                    delta_days = (datetime.utcnow() - latest_commit.replace(tzinfo=None)).days
                    
                    if delta_days <= 7:
                        health_status = "🟢 Excellent"
                        health_desc = "Active development with recent commits"
                    elif delta_days <= 30:
                        health_status = "🟡 Good"
                        health_desc = "Moderate activity level"
                    elif delta_days <= 90:
                        health_status = "🟠 Fair"
                        health_desc = "Limited recent activity"
                    else:
                        health_status = "🔴 Stale"
                        health_desc = "No recent commits, may be abandoned"
                    
                    st.markdown(
                        f"""
                        <div class='metric-card'>
                            <h3 style='color: #495057;'>{health_status}</h3>
                            <p style='color: #6c757d;'>{health_desc}</p>
                            <p style='color: #6c757d;'><strong style='color: #495057;'>Last commit:</strong> {latest_commit.strftime('%Y-%m-%d')}</p>
                            <p style='color: #6c757d;'><strong style='color: #495057;'>Days since last commit:</strong> {delta_days}</p>
                        </div>
                        """, 
                        unsafe_allow_html=True
                    )
            
            with col2:
                # README Preview
                st.subheader("📖 README Preview")
                readme = result.get("readme", "")
                if readme:
                    st.markdown(f"```markdown\n{readme}\n```")
                else:
                    st.info("No README found for this repository")


    else:
        # Welcome State
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            st.markdown(
                """
                <div class='info-card' style='text-align:center;'>
                    <h2 style='color: #495057;'>🎯 Get Started</h2>
                    <p style='color: #495057;'>Enter a GitHub repository URL above to begin your analysis</p>
                </div>
                """, 
                unsafe_allow_html=True
            )
            
            st.markdown(
                """
                <div style='text-align:center; margin-top:2rem;'>
                    <h3 style='color: #495057;'>📚 What You'll Discover</h3>
                </div>
                """, 
                unsafe_allow_html=True
            )
            
            # Feature Grid
            features = st.columns(3)
            with features[0]:
                st.markdown(
                    """
                    <div class='metric-card' style='text-align:center;'>
                        <h4 style='color: #495057;'>🔍 Code Quality</h4>
                        <p style='color: #6c757d;'>Structure, patterns, and best practices analysis</p>
                    </div>
                    """, 
                    unsafe_allow_html=True
                )
            with features[1]:
                st.markdown(
                    """
                    <div class='metric-card' style='text-align:center;'>
                        <h4 style='color: #495057;'>📈 Project Health</h4>
                        <p style='color: #6c757d;'>Activity levels and maintenance status</p>
                    </div>
                    """, 
                    unsafe_allow_html=True
                )
            with features[2]:
                st.markdown(
                    """
                    <div class='metric-card' style='text-align:center;'>
                        <h4 style='color: #495057;'>👥 Community</h4>
                        <p style='color: #6c757d;'>Contributors and collaboration patterns</p>
                    </div>
                    """, 
                    unsafe_allow_html=True
                )

if __name__ == "__main__":
    main()