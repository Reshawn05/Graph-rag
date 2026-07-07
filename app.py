import os
import streamlit as st
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()

def load_css(filename: str) -> str:
    """Reads the contents of an external CSS file from static/css/."""
    css_path = Path(__file__).parent / "static" / "css" / filename
    try:
        return css_path.read_text(encoding="utf-8")
    except Exception:
        return ""

# ─── Static File Server for Active Documents ─────────────────────────────────
import threading
import http.server
import socketserver

_STATIC_SERVER_PORT = None

def get_static_server_port():
    global _STATIC_SERVER_PORT
    if _STATIC_SERVER_PORT is not None:
        return _STATIC_SERVER_PORT
        
    Path("./static").mkdir(exist_ok=True)
    
    def run_server():
        global _STATIC_SERVER_PORT
        class SafeHandler(http.server.SimpleHTTPRequestHandler):
            def __init__(self, *args, **kwargs):
                super().__init__(*args, directory="./static", **kwargs)
            def log_message(self, format, *args):
                pass

            def do_GET(self):
                from urllib.parse import urlparse
                parsed_path = urlparse(self.path).path
                filepath = Path("./static") / parsed_path.lstrip("/")

                if filepath.is_file():
                    suffix = filepath.suffix.lower()
                    
                    # 1. Render Word Documents inline as HTML
                    if suffix == ".docx":
                        try:
                            import docx
                            doc = docx.Document(filepath)
                            html_parts = [
                                "<html><head>",
                                "<meta charset='utf-8'>",
                                "<title>" + filepath.name + "</title>",
                                f"<style>{load_css('docx_preview.css')}</style>",
                                "</head><body>",
                                "<div class='doc-card'>",
                                f"<h1>{filepath.name}</h1>",
                                "<hr>"
                            ]
                            for p in doc.paragraphs:
                                text = p.text.strip()
                                if text:
                                    html_parts.append(f"<p>{text}</p>")
                                html_parts.append("</div></body></html>")
                            html_content = "\n".join(html_parts)
                            
                            self.send_response(200)
                            self.send_header("Content-Type", "text/html; charset=utf-8")
                            self.end_headers()
                            self.wfile.write(html_content.encode("utf-8"))
                            return
                        except Exception as e:
                            pass

                    # 2. Render Excel Spreadsheets inline as HTML Tables
                    elif suffix in [".xlsx", ".xls"]:
                        try:
                            import pandas as pd
                            df_dict = pd.read_excel(filepath, sheet_name=None)
                            html_parts = [
                                "<html><head>",
                                "<meta charset='utf-8'>",
                                "<title>" + filepath.name + "</title>",
                                f"<style>{load_css('excel_preview.css')}</style>",
                                "</head><body>",
                                "<div class='doc-card'>",
                                f"<h1>{filepath.name}</h1>",
                                "<hr>"
                            ]
                            for sheet_name, df in df_dict.items():
                                html_parts.append(f"<h2>Sheet: {sheet_name}</h2>")
                                table_html = df.to_html(index=False, border=0)
                                html_parts.append(table_html)
                            html_parts.append("</div></body></html>")
                            html_content = "\n".join(html_parts)
                            
                            self.send_response(200)
                            self.send_header("Content-Type", "text/html; charset=utf-8")
                            self.end_headers()
                            self.wfile.write(html_content.encode("utf-8"))
                            return
                        except Exception as e:
                            pass

                    # 3. Serve PDFs inline explicitly
                    elif suffix == ".pdf":
                        try:
                            self.send_response(200)
                            self.send_header("Content-Type", "application/pdf")
                            self.send_header("Content-Disposition", "inline")
                            self.end_headers()
                            with open(filepath, "rb") as f:
                                self.wfile.write(f.read())
                            return
                        except Exception:
                            pass

                    # 4. Serve Text, MD, CSV, TSV as enhanced HTML showing color swatches
                    elif suffix in [".txt", ".md", ".csv", ".tsv", ".json"]:
                        try:
                            content = filepath.read_text(encoding="utf-8", errors="replace")
                            # Serve raw JSON as application/json so tools can consume it
                            if suffix == ".json":
                                self.send_response(200)
                                self.send_header("Content-Type", "application/json; charset=utf-8")
                                self.end_headers()
                                self.wfile.write(content.encode("utf-8"))
                                return

                            # For plain text/markdown/csv/tsv: produce a minimal HTML page
                            import re, html

                            escaped = html.escape(content)

                            # Match common hex color formats: #RGB, #RRGGBB, #RRGGBBAA (case-insensitive)
                            color_re = re.compile(r'(?i)#(?:[0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})')

                            def repl(m):
                                hexcode = m.group(0)
                                # Inline swatch + code
                                return (
                                    f'<span class="color-inline" style="display:inline-flex;align-items:center;gap:6px">'
                                    f'<span style="display:inline-block;width:14px;height:14px;border:1px solid rgba(0,0,0,0.08);background:{hexcode};border-radius:3px;vertical-align:middle"></span>'
                                    f'<code style="background:transparent;border:none;padding:0;margin:0;font-family:monospace">{hexcode}</code>'
                                    f'</span>'
                                )

                            rendered = color_re.sub(repl, escaped)

                            html_page = (
                                "<html><head><meta charset=\"utf-8\"><title>" + filepath.name + "</title>"
                                f"<style>{load_css('text_preview.css')}</style></head><body>"
                                f"<h1>{filepath.name}</h1><pre>" + rendered + "</pre></body></html>"
                            )

                            self.send_response(200)
                            self.send_header("Content-Type", "text/html; charset=utf-8")
                            self.end_headers()
                            self.wfile.write(html_page.encode("utf-8"))
                            return
                        except Exception:
                            pass

                # Fallback to default SimpleHTTPRequestHandler
                super().do_GET()
                
        socketserver.TCPServer.allow_reuse_address = True
        for port in range(8502, 8530):
            try:
                server = socketserver.TCPServer(("", port), SafeHandler)
                _STATIC_SERVER_PORT = port
                server.serve_forever()
                break
            except Exception:
                continue
                
    t = threading.Thread(target=run_server, daemon=True)
    t.start()
    
    import time
    for _ in range(15):
        if _STATIC_SERVER_PORT is not None:
            break
        time.sleep(0.05)
    return _STATIC_SERVER_PORT or 8502

# ─── Page Config ──────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Research Assistant",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── CSS ──────────────────────────────────────────────────────────────────────

st.markdown(f"<style>{load_css('main.css')}</style>", unsafe_allow_html=True)

# reload comment 17

import streamlit.components.v1 as _components

# ─── Expander Icon JS Tagger ──────────────────────────────────────────────────
# st.markdown strips <script> tags. Use components.html which runs in an iframe.
# window.parent.document accesses the main Streamlit page DOM from the iframe.
_components.html("""
<script>
(function() {
    function tagExpanders() {
        var doc = window.parent.document;
        var sidebar = doc.querySelector('section[data-testid="stSidebar"]');
        if (!sidebar) return;
        var expanders = sidebar.querySelectorAll('[data-testid="stExpander"]');
        if (expanders.length > 0) {
            expanders[0].classList.remove('expander-rag-settings');
            expanders[0].classList.add('expander-workspace');
        }
        if (expanders.length > 1) {
            expanders[1].classList.remove('expander-workspace');
            expanders[1].classList.add('expander-rag-settings');
        }
    }
    var obs = new MutationObserver(tagExpanders);
    obs.observe(window.parent.document.body, { childList: true, subtree: true });
    tagExpanders();
    setTimeout(tagExpanders, 500);
    setTimeout(tagExpanders, 1500);
})();
</script>
""", height=0)

# ─── Session State ────────────────────────────────────────────────────────────

def init_state():
    defaults = {
        "messages":       [],
        "rag":            None,
        "ingested":       False,
        "ingest_stats_list": [],
        "active_sources": [],
        "query_mode":     "hybrid",
        "api_key":        os.getenv("GEMINI_API_KEY", "") or os.getenv("OPENAI_API_KEY", "") or os.getenv("GROQ_API_KEY", ""),
        "provider":       "Gemini",
        "summary_thread": None,
        "suggestion_hash": None,
        "workspace":      "default",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()

USER_AVATAR = "data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='32' height='32' viewBox='0 0 32 32'><circle cx='16' cy='16' r='16' fill='%23eff6ff'/><g transform='translate(4, 4)' stroke='%232563eb' stroke-width='2' fill='none' stroke-linecap='round' stroke-linejoin='round'><path d='M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2'/><circle cx='12' cy='7' r='4'/></g></svg>"
ASSISTANT_AVATAR = "data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='32' height='32' viewBox='0 0 32 32'><circle cx='16' cy='16' r='16' fill='%23f5f3ff'/><g transform='translate(4, 4)' stroke='%237c3aed' stroke-width='2' fill='none' stroke-linecap='round' stroke-linejoin='round'><path d='M12 8V4H8'/><rect width='16' height='12' x='4' y='8' rx='2'/><path d='M2 14h2'/><path d='M20 14h2'/><path d='M15 13v2'/><path d='M9 13v2'/></g></svg>"

def get_workspace_path(workspace_name: str) -> str:
    """Return the filesystem directory path for a workspace."""
    if workspace_name == "default":
        return "./graph_store"
    else:
        p = Path("./graph_store") / "workspaces" / workspace_name
        p.mkdir(parents=True, exist_ok=True)
        return str(p)

@st.cache_resource
def get_rag_instance(persist_dir: str):
    from graph_pipeline import GraphRAG
    import os
    rag = GraphRAG(persist_dir=persist_dir)
    # Check for both JSON (new) and PKL (legacy) state files
    if os.path.exists(os.path.join(persist_dir, "graph_state.json")) or os.path.exists(os.path.join(persist_dir, "graph_state.pkl")):
        try:
            rag.load_state()
        except Exception as e:
            print(f"Failed to load RAG state: {e}")
    return rag

# ─── Restore State on Startup ────────────────────────────────────────────────
if "workspace" not in st.session_state:
    st.session_state.workspace = "default"

workspace_path = get_workspace_path(st.session_state.workspace)

if st.session_state.rag is None:
    try:
        rag = get_rag_instance(workspace_path)
        st.session_state.rag = rag
        if rag._ingested_sources:
            st.session_state.ingested = True
            st.session_state.active_sources = list(rag._ingested_sources.keys())
    except Exception as e:
        print(f"Failed to auto-restore RAG state for workspace '{st.session_state.workspace}': {e}")


# ─── Visualization Helpers ────────────────────────────────────────────────────

def extract_relevant_entities(answer: str, candidate_entities: list) -> list:
    """Find which candidate entities are mentioned in the answer text (case-insensitive)."""
    import re
    if not candidate_entities:
        return []
    answer_lower = answer.lower()
    matched = []
    # Sort candidate_entities by length descending to match longer entities first
    for ent in sorted(candidate_entities, key=len, reverse=True):
        pattern = r'\b' + re.escape(ent.lower()) + r'\b'
        if re.search(pattern, answer_lower):
            if ent not in matched:
                matched.append(ent)
    return matched


def select_top_connected_entities(matched_entities: list, graph, max_entities: int = 15) -> list:
    """
    Select entities for visualization:
    - Include all matched entities.
    - If the number of matched entities is less than 4, pad it with their most connected
      neighbors in the graph (or overall central nodes) to guarantee a graph with 4+ entities.
    - Limit to max_entities only if the list is extremely long.
    """
    selected = []
    seen = set()
    
    # 1. Add all matched entities present in the graph
    for ent in matched_entities:
        if ent in graph and ent not in seen:
            selected.append(ent)
            seen.add(ent)
            
    # 2. Pad to at least 4 entities if the graph has enough nodes
    if len(selected) < 4 and graph.number_of_nodes() > 0:
        # Try to find neighbors of currently selected nodes
        neighbors = set()
        for node in selected:
            if node in graph:
                neighbors.update(graph.neighbors(node))
        neighbors = neighbors - seen
        
        # Sort neighbors by degree & count
        neighbors_sorted = sorted(
            list(neighbors),
            key=lambda e: (graph.degree(e), graph.nodes[e].get("count", 0)),
            reverse=True
        )
        
        for n in neighbors_sorted:
            selected.append(n)
            seen.add(n)
            if len(selected) >= 4:
                break
                
        # If still < 4 (e.g. no neighbors or not enough neighbors), pad with highest degree nodes overall
        if len(selected) < 4:
            overall_sorted = sorted(
                list(graph.nodes()),
                key=lambda e: (graph.degree(e) if e in graph else 0, graph.nodes[e].get("count", 0) if e in graph else 0),
                reverse=True
            )
            for node in overall_sorted:
                if node not in seen:
                    selected.append(node)
                    seen.add(node)
                    if len(selected) >= 4:
                        break
                        
    # 3. Limit to max_entities if needed
    if len(selected) > max_entities:
        selected = sorted(
            selected,
            key=lambda e: (graph.degree(e) if e in graph else 0, graph.nodes[e].get("count", 0) if e in graph else 0),
            reverse=True
        )[:max_entities]
        
    return selected


def find_relationship_details(u: str, v: str, rag) -> tuple:
    """
    Find context of relationship between u and v from their shared document chunks.
    Returns: (None, concise_relationship_label)
    """
    import re
    if not rag:
        return None, "connected to"
    try:
        u_chunks = rag._entity_to_chunks.get(u, set())
        v_chunks = rag._entity_to_chunks.get(v, set())
        shared = u_chunks.intersection(v_chunks)
        
        if not shared:
            shared = u_chunks if u_chunks else v_chunks
            
        if not shared:
            return None, "connected to"
            
        chunk_lookup = rag._make_chunk_lookup()
        u_lower = u.lower()
        v_lower = v.lower()
        
        # Try to find a sentence containing both
        for key in shared:
            chunk = chunk_lookup.get(key)
            if not chunk:
                continue
            # Simple sentence splitting
            sentences = re.split(r'(?<=[.!?])\s+', chunk.text)
            for sentence in sentences:
                sent_lower = sentence.lower()
                if u_lower in sent_lower and v_lower in sent_lower:
                    full_text = sentence.strip().replace("\n", " ").replace('"', '&quot;').replace("'", "&apos;")
                    
                    # Try to extract concise verb/relationship between them via NLP
                    concise_label = None
                    try:
                        nlp = rag._get_nlp()
                        doc = nlp(sentence)
                        u_indices = [t.i for t in doc if t.text.lower() in u_lower]
                        v_indices = [t.i for t in doc if t.text.lower() in v_lower]
                        
                        if u_indices and v_indices:
                            start = min(min(u_indices), min(v_indices))
                            end = max(max(u_indices), max(v_indices))
                            
                            verbs = []
                            preps = []
                            for i in range(start + 1, end):
                                t = doc[i]
                                if t.pos_ in ("VERB", "AUX"):
                                    verbs.append(t.text.lower())
                                elif t.pos_ in ("ADP", "PART"):
                                    preps.append(t.text.lower())
                                    
                            if verbs:
                                concise_label = " ".join(verbs)
                                if preps:
                                    concise_label += " " + " ".join(preps[:2])
                    except Exception:
                        pass
                        
                    # Pattern/regex based fallback
                    if not concise_label or len(concise_label.split()) > 3:
                        u_pos = sent_lower.find(u_lower)
                        v_pos = sent_lower.find(v_lower)
                        if u_pos != -1 and v_pos != -1:
                            s_idx = min(u_pos + len(u_lower), v_pos + len(v_lower))
                            e_idx = max(u_pos, v_pos)
                            middle = sent_lower[s_idx:e_idx].strip()
                            
                            patterns = [
                                (r"\b(built on top of|built on|based on)\b", "built on"),
                                (r"\b(is a part of|part of|subset of)\b", "part of"),
                                (r"\b(implemented by|implemented in|written in)\b", "implemented by"),
                                (r"\b(used for|used in|uses|use)\b", "uses"),
                                (r"\b(consists of|contains|containing|has)\b", "contains"),
                                (r"\b(retrieves from|retrieved by|retrieves)\b", "retrieves from"),
                                (r"\b(generated by|generates|generating)\b", "generates"),
                                (r"\b(supports|supported by)\b", "supports"),
                                (r"\b(interacts with|connected to|related to)\b", "connected to")
                            ]
                            for regex, label in patterns:
                                if re.search(regex, middle):
                                    concise_label = label
                                    break
                                    
                            if not concise_label:
                                words = middle.split()
                                verbs_in_middle = [w for w in words if w in ("is", "are", "was", "were", "uses", "has", "have", "contains", "provides", "requires", "enables", "creates", "helps", "defines", "solves", "implements", "builds")]
                                if verbs_in_middle:
                                    concise_label = verbs_in_middle[0]
                                elif 0 < len(words) <= 3:
                                    concise_label = middle
                                else:
                                    concise_label = "connected to"
                        else:
                            concise_label = "connected to"
                            
                    if concise_label:
                        concise_label = concise_label.strip().lower()
                        words = concise_label.split()
                        if len(words) > 3:
                            concise_label = " ".join(words[:3])
                    else:
                        concise_label = "connected to"
                        
                    return None, concise_label
                    
        # Fallback to first shared chunk
        first_key = list(shared)[0]
        first_chunk = chunk_lookup.get(first_key)
        if first_chunk:
            return None, "connected to"
            
    except Exception as e:
        print(f"Error finding relationship details: {e}")
        
    return None, "connected to"


def generate_graph_data(entities: list, graph, rag=None) -> dict:
    """Generate node/edge data structures for Vis.js rendering."""
    if not entities:
        return {"nodes": [], "edges": []}
        
    nodes = []
    edges = []
    
    max_count = 1
    for ent in entities:
        if ent in graph:
            max_count = max(max_count, graph.nodes[ent].get("count", 1))
            
    for ent in entities:
        count = graph.nodes[ent].get("count", 1) if ent in graph else 1
        # Calculate size based on mentions
        size = 12 + (count / max_count) * 16
        
        nodes.append({
            "id": ent,
            "label": ent.title(),
            "size": size,
            "title": f"<strong>Entity:</strong> {ent.title()}<br><strong>Mentions:</strong> {count}"
        })
        
    added_edges = set()
    for i, u in enumerate(entities):
        for v in entities[i+1:]:
            if u in graph and v in graph and graph.has_edge(u, v):
                edge_key = tuple(sorted([u, v]))
                if edge_key not in added_edges:
                    added_edges.add(edge_key)
                    _, concise_label = find_relationship_details(u, v, rag)
                    
                    edges.append({
                        "from": u,
                        "to": v,
                        "label": concise_label,
                        "title": concise_label,
                    })
                    
    return {"nodes": nodes, "edges": edges}


def render_vis_graph(graph_data: dict) -> str:
    """Generate HTML rendering code for Vis.js network graph."""
    import json
    nodes_json = json.dumps(graph_data["nodes"])
    edges_json = json.dumps(graph_data["edges"])
    
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <script type="text/javascript" src="https://unpkg.com/vis-network/standalone/umd/vis-network.min.js"></script>
        <style type="text/css">
            #mynetwork {{
                width: 100%;
                height: 100%;
                border: none;
                background-color: #f8fafc;
                border-radius: 8px;
            }}
            body, html {{
                margin: 0;
                padding: 0;
                width: 100%;
                height: 100%;
                overflow: hidden;
                font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
            }}
            div.vis-network div.vis-tooltip {{
                background-color: #1e293b;
                color: #f8fafc;
                border: none;
                border-radius: 6px;
                padding: 8px 12px;
                font-size: 12px;
                box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
            }}
        </style>
    </head>
    <body>
        <div id="mynetwork"></div>
        <script type="text/javascript">
            const rawNodes = {nodes_json};
            const rawEdges = {edges_json};
            
            const nodes = rawNodes.map(node => ({{
                id: node.id,
                label: node.label,
                value: node.size,
                title: node.title,
                shape: 'dot',
                color: {{
                    background: '#eff6ff',
                    border: '#3b82f6',
                    highlight: {{
                        background: '#3b82f6',
                        border: '#1d4ed8'
                    }},
                    hover: {{
                        background: '#dbeafe',
                        border: '#2563eb'
                    }}
                }},
                font: {{
                    color: '#1e293b',
                    size: 13,
                    face: 'inherit',
                    strokeWidth: 3,
                    strokeColor: '#f8fafc'
                }},
                shadow: true
            }}));
            
            const edges = rawEdges.map(edge => ({{
                from: edge.from,
                to: edge.to,
                label: edge.label,
                title: edge.title,
                width: 1.5,
                color: {{
                    color: '#94a3b8',
                    highlight: '#3b82f6',
                    hover: '#64748b'
                }},
                font: {{
                    color: '#475569',
                    size: 10,
                    align: 'middle',
                    face: 'inherit',
                    strokeWidth: 2,
                    strokeColor: '#f8fafc'
                }},
                smooth: {{
                    type: 'dynamic',
 Roundness: 0.5
                }}
            }}));
            
            const container = document.getElementById('mynetwork');
            const data = {{
                nodes: new vis.DataSet(nodes),
                edges: new vis.DataSet(edges)
            }};
            const options = {{
                nodes: {{
                    scaling: {{
                        min: 14,
                        max: 30
                    }}
                }},
                edges: {{
                    hoverWidth: 1.5,
                    selectionWidth: 1.5
                }},
                interaction: {{
                    hover: true,
                    zoomView: true,
                    dragView: true,
                    dragNodes: true,
                    tooltipDelay: 200
                }},
                physics: {{
                    enabled: true,
                    solver: 'barnesHut',
                    barnesHut: {{
                        gravitationalConstant: -2000,
                        centralGravity: 0.3,
                        springLength: 95,
                        springConstant: 0.04,
                        damping: 0.09,
                        avoidOverlap: 0.1
                    }},
                    stabilization: {{
                        enabled: true,
                        iterations: 150,
                        updateInterval: 25
                    }}
                }}
            }};
            const network = new vis.Network(container, data, options);
        </script>
    </body>
    </html>
    """
    return html


def generate_mermaid_code(entities: list, graph, rag=None) -> str:
    """Generate Mermaid flowchart code with nodes and relationships, styled for the app's theme."""
    if not entities:
        return ""
        
    ent_to_id = {ent: f"e{i}" for i, ent in enumerate(entities)}
    lines = ["flowchart LR"]
    
    # Add theme styles
    lines.append("    classDef default fill:#11998e15,stroke:#11998e,stroke-width:1.5px,font-family:Helvetica,font-size:12px,color:#2c3e50;")
    lines.append("    linkStyle default stroke:#11998e55,stroke-width:1.2px;")
    
    # Add nodes
    for ent, eid in ent_to_id.items():
        label = ent.title().replace('"', '\\"')
        lines.append(f'    {eid}["{label}"]')
        
    # Add edges
    added_edges = set()
    for i, u in enumerate(entities):
        for v in entities[i+1:]:
            if u in graph and v in graph and graph.has_edge(u, v):
                uid = ent_to_id[u]
                vid = ent_to_id[v]
                edge_key = tuple(sorted([uid, vid]))
                if edge_key not in added_edges:
                    added_edges.add(edge_key)
                    
                    # Fetch relationship description snippet & short title
                    _, concise_label = find_relationship_details(u, v, rag)
                    label_html = f'<span class="edge-tooltip">{concise_label}</span>'
                    lines.append(f'    {uid} -- "{label_html}" --- {vid}')
                    
    return "\n".join(lines)


def render_mermaid(code: str) -> str:
    """Generate HTML rendering code for Mermaid.js that compiles in the client's browser with interactive tooltips."""
    html = f"""
    <html>
      <head>
        <script type="module">
          import mermaid from 'https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.esm.min.mjs';
          mermaid.initialize({{
            startOnLoad: true,
            theme: 'neutral',
            securityLevel: 'loose',
            flowchart: {{
              useMaxWidth: true,
              htmlLabels: true
            }}
          }});
        </script>
        <style>
{load_css('mermaid_preview.css')}
        </style>
      </head>
      <body>
        <div class="mermaid">
{code}
        </div>
        
        <script>
          window.addEventListener('load', () => {{
            // Wait for Mermaid to finish rendering elements
            setTimeout(() => {{
              document.querySelectorAll('.edgeLabel .edge-tooltip').forEach(span => {{
                // 1. Target the closest edgeLabel container group
                const gLabel = span.closest('.edgeLabel');
                if (gLabel) {{
                  // Hide label by default
                  gLabel.style.opacity = '1';
                  gLabel.style.transition = 'opacity 0.2s ease';
                  gLabel.style.pointerEvents = 'none'; // Prevent text from capturing mouse pointer
                }}
                
                // 2. Find matching edge path group by checking class list overlaps (node e0, e1 identifiers)
                let matchingPathGroup = null;
                const classes = Array.from(gLabel.classList);
                
                // Keep classes that look like e0, e1, LS-e0, L-e1, transition-e0 etc.
                const nodeClasses = classes.filter(c => {{
                  const lower = c.toLowerCase();
                  return lower.includes('-e') || lower.startsWith('ls-') || /\be\d+\b/.test(lower);
                }});
                
                if (nodeClasses.length >= 2) {{
                  // Find all path groups that share BOTH node identifiers
                  const allPaths = document.querySelectorAll('.edgePath');
                  for (const pathGroup of allPaths) {{
                    let matchCount = 0;
                    for (const nc of nodeClasses) {{
                      if (pathGroup.classList.contains(nc)) {{
                        matchCount++;
                      }}
                    }}
                    if (matchCount >= 2) {{
                      matchingPathGroup = pathGroup;
                      break;
                    }}
                  }}
                }}
                
                // Fallback: If class matching fails, use index matching
                if (!matchingPathGroup) {{
                  const allLabels = Array.from(document.querySelectorAll('.edgeLabel'));
                  const index = allLabels.indexOf(gLabel);
                  if (index !== -1) {{
                    const allPaths = document.querySelectorAll('.edgePath');
                    matchingPathGroup = allPaths[index];
                  }}
                }}
                
                // 3. Register hover events on the matched edge path group
                if (matchingPathGroup) {{
                  const path = matchingPathGroup.querySelector('path');
                  if (path) {{
                    path.style.cursor = 'pointer';
                    path.style.strokeWidth = '2px';
                    
                    // Show on hover over path group
                    matchingPathGroup.addEventListener('mouseenter', () => {{
                      path.style.stroke = '#2563eb';
                      path.style.strokeWidth = '3px';
                      if (gLabel) gLabel.style.opacity = '1';
                    }});
                    
                    // Hide when leaving path group
                    matchingPathGroup.addEventListener('mouseleave', () => {{
                      path.style.stroke = '';
                      path.style.strokeWidth = '2px';
                      if (gLabel) gLabel.style.opacity = '0';
                    }});
                  }}
                }}
              }});
            }}, 1500); // 1.5s delay to ensure full render
          }});
        </script>
      </body>
    </html>
    """
    return html


def get_mermaid_height(mermaid_code: str) -> int:
    """Calculate iframe height dynamically based on the size of the Mermaid graph."""
    if not mermaid_code:
        return 150
    # Count node definitions (lines containing '["')
    num_nodes = sum(1 for line in mermaid_code.splitlines() if '["' in line)
    # Count relationship links (lines containing ' -- "')
    num_edges = sum(1 for line in mermaid_code.splitlines() if ' -- "' in line)
    
    calculated_height = 150 + (num_nodes * 15) + (num_edges * 10)
    return max(180, min(calculated_height, 480))


# ─── LLM helpers ──────────────────────────────────────────────────────────────

def make_llm_fn(provider: str, api_key: str, max_tokens: int = 256):
    """Return a simple llm_fn(prompt) -> str for use during ingestion (summaries)."""
    def llm_fn(prompt: str) -> str:
        p = provider.lower()
        if p == "groq":
            from groq import Groq
            client = Groq(api_key=api_key)
            resp   = client.chat.completions.create(
                model="llama-3.3-70b-versatile",
                messages=[{"role": "user", "content": prompt}],
                max_tokens=max_tokens,
                temperature=0.3,
            )
            return resp.choices[0].message.content
        elif p == "gemini":
            from google import genai
            from google.genai import types
            client = genai.Client(api_key=api_key)
            resp = client.models.generate_content(
                model='gemini-2.5-flash',
                contents=prompt,
                config=types.GenerateContentConfig(
                    max_output_tokens=max_tokens,
                    temperature=0.3,
                )
            )
            return resp.text
        else:
            from openai import OpenAI
            client = OpenAI(api_key=api_key)
            resp   = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{"role": "user", "content": prompt}],
                max_tokens=max_tokens,
                temperature=0.3,
            )
            return resp.choices[0].message.content
    return llm_fn


def trigger_background_summaries():
    if st.session_state.get("ingested") and st.session_state.get("rag") is not None:
        rag = st.session_state.rag
        if st.session_state.api_key and not rag.has_summaries():
            if st.session_state.get("summary_thread") is None or not st.session_state.summary_thread.is_alive():
                provider = st.session_state.provider
                api_key = st.session_state.api_key
                
                def bg_work():
                    try:
                        llm_fn = make_llm_fn(provider, api_key)
                        rag.generate_summaries(llm_fn)
                    except Exception as e:
                        print(f"Error in background summary generation: {e}")
                    finally:
                        try:
                            st.rerun()
                        except Exception:
                            pass
                
                import threading
                from streamlit.runtime.scriptrunner import add_script_run_ctx
                
                t = threading.Thread(target=bg_work, daemon=True)
                add_script_run_ctx(t)
                st.session_state.summary_thread = t
                t.start()

trigger_background_summaries()



def parse_suggestions(text: str) -> list:
    import json
    import re
    text = text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\n", "", text)
        text = re.sub(r"\n```$", "", text)
    text = text.strip()
    try:
        parsed = json.loads(text)
        if isinstance(parsed, list) and len(parsed) > 0:
            return [str(item).strip() for item in parsed[:4]]
    except Exception:
        pass
    
    questions = []
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue
        line = re.sub(r'^[\d\.\-\*\s"\'\-\+]+', '', line)
        line = line.strip('"\' ')
        if line:
            questions.append(line)
        if len(questions) == 4:
            break
    return questions


def call_llm(messages: list, context: str, mode: str, provider: str, api_key: str) -> str:
    if api_key.lower().startswith("mock"):
        return f"This is a mock response (using RAG mode: {mode}) based on the context. Dr. Smith supervises Alice, who collaborates with David and Bob. Meanwhile, Dr. Johnson supervises Bob, and Carol collaborates with Emma while being supervised by Dr. Williams."

    active_sources = st.session_state.get("active_sources", [])
    source_list    = ", ".join(active_sources) if active_sources else "unknown"

    mode_instruction = {
        "local":          "You have been given entity-graph-expanded excerpts most relevant to the question.",
        "global":         "You have been given thematic community summaries and associated excerpts. Focus on synthesizing themes.",
        "hybrid":         "You have been given both entity-specific excerpts and thematic community summaries. Combine both for a comprehensive answer.",
        "global_fallback":"Community summaries are not available yet; excerpts were retrieved via standard retrieval.",
    }.get(mode, "")

    # ==============================================================================
    # SYSTEM PROMPT FOR THE KNOWLEDGE GRAPH RAG CHAT ASSISTANT
    # ==============================================================================
    system_prompt = f"""You are an intelligent assistant analyzing documents using a Knowledge Graph enhanced RAG system.
    Sources loaded: {source_list}

    {mode_instruction}
    RULES:
    1. Answer the question directly and precisely. Provide a complete, fully formed answer up to the question, and ensure every sentence is grammatically complete, ends with a period, and does not end with dangling phrases (e.g., do NOT end sentences with "such as", "for example", "specifically", or similar dangling phrasing).
2. Answer ONLY using information from the provided context below. Do NOT guess, extrapolate, or use outside knowledge.
    3. If the context doesn't contain enough information, say: "This topic isn't sufficiently covered in the available documents."
    4. Do NOT include any reference numbers, source citations, document tags, page numbers, or bracketed annotations (e.g., do NOT output 'Page X', 'In [source]', '[24251429 rp]', or similar markers). Deliver raw, clean text answers only.
    5. For global/thematic questions, synthesize across the provided topic summaries.
    RETRIEVED CONTEXT (Knowledge Graph enhanced):
    {context}"""


    full_messages = [{"role": m["role"], "content": m["content"]} for m in messages[:-1]]
    full_messages.append({"role": "user", "content": messages[-1]["content"]})

    p = provider.lower()
    if p == "groq":
        from groq import Groq
        client = Groq(api_key=api_key)
        resp   = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[{"role": "system", "content": system_prompt}] + full_messages,
            max_tokens=1024,
            temperature=0.3,
        )
        return resp.choices[0].message.content
    elif p == "gemini":
        from google import genai
        from google.genai import types
        client = genai.Client(api_key=api_key)
        
        contents = []
        for m in full_messages:
            role = 'user' if m['role'] == 'user' else 'model'
            contents.append(types.Content(
                role=role,
                parts=[types.Part.from_text(text=m['content'])]
            ))
            
        resp = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=contents,
            config=types.GenerateContentConfig(
                system_instruction=system_prompt,
                max_output_tokens=1024,
                temperature=0.3,
            )
        )
        return resp.text
    else:
        from openai import OpenAI
        client = OpenAI(api_key=api_key)
        resp   = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "system", "content": system_prompt}] + full_messages,
            max_tokens=1024,
            temperature=0.3,
        )
        return resp.choices[0].message.content
# ─── Document Viewer Dialog ──────────────────────────────────────────────────
@st.dialog("Document Viewer", width="large")
def show_document_dialog(filepath: Path):
    suffix = filepath.suffix.lower()
    
    if suffix == ".docx":
        try:
            import docx
            doc = docx.Document(filepath)
            st.markdown(f"### **{filepath.name}**")
            st.divider()
            for p in doc.paragraphs:
                text = p.text.strip()
                if text:
                    st.write(text)
        except Exception as e:
            st.error(f"Failed to load Word document: {e}")
            
    elif suffix in [".xlsx", ".xls"]:
        try:
            import pandas as pd
            df_dict = pd.read_excel(filepath, sheet_name=None)
            st.markdown(f"### **{filepath.name}**")
            st.divider()
            for sheet_name, df in df_dict.items():
                st.markdown(f"#### **Sheet: {sheet_name}**")
                st.dataframe(df, use_container_width=True)
        except Exception as e:
            st.error(f"Failed to load Excel spreadsheet: {e}")
            
    elif suffix in [".txt", ".md", ".csv", ".tsv", ".json"]:
        try:
            content = filepath.read_text(encoding="utf-8", errors="replace")
            st.markdown(f"### **{filepath.name}**")
            st.divider()
            if suffix == ".md":
                st.markdown(content)
            elif suffix == ".json":
                st.json(content)
            else:
                st.code(content, language="text")
        except Exception as e:
            st.error(f"Failed to load text file: {e}")
            
    elif suffix == ".pdf":
        try:
            import pypdf
            reader = pypdf.PdfReader(filepath)
            st.markdown(f"### **{filepath.name}**")
            st.divider()
            for idx, page in enumerate(reader.pages):
                text = page.extract_text()
                if text:
                    st.markdown(f"**Page {idx + 1}**")
                    st.write(text)
                    st.divider()
        except Exception as e:
            st.error(f"Failed to read PDF file: {e}")
            
    else:
        st.warning(f"Unsupported file view for {filepath.name}")


# ─── Sidebar ──────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("""
    <div class="sidebar-header">
        <div class="sidebar-logo-icon">
            <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-sparkles"><path d="m12 3-1.912 5.813a2 2 0 0 1-1.275 1.275L3 12l5.813 1.912a2 2 0 0 1 1.275 1.275L12 21l1.912-5.813a2 2 0 0 1 1.275-1.275L21 12l-5.813-1.912a2 2 0 0 1-1.275-1.275Z"/><path d="m5 3 1 2.5L8.5 6 6 7 5 9.5 4 7 1.5 6 4 5.5Z"/><path d="m19 17 1 2.5 2.5.5-2.5 1-1 2.5-1-2.5-2.5-1 2.5-1Z"/></svg>
        </div>
        <div>
            <div class="sidebar-logo-title">Research Assistant</div>
            <div class="sidebar-logo-sub">Knowledge Graph RAG</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="sidebar-section-title">Workspaces</div>', unsafe_allow_html=True)
    
    # List existing workspaces
    workspaces_dir = Path("./graph_store") / "workspaces"
    existing_workspaces = ["default"]
    if workspaces_dir.exists():
        existing_workspaces.extend([d.name for d in workspaces_dir.iterdir() if d.is_dir()])
        
    if st.session_state.workspace not in existing_workspaces:
        existing_workspaces.append(st.session_state.workspace)
        
    selected_ws = st.selectbox(
        "Active Workspace",
        options=existing_workspaces,
        index=existing_workspaces.index(st.session_state.workspace),
        key="selected_workspace_dropdown"
    )
    
    if selected_ws != st.session_state.workspace:
        st.session_state.workspace = selected_ws
        # Reset session state for workspace switch
        st.session_state.rag = None
        st.session_state.ingested = False
        st.session_state.active_sources = []
        st.session_state.messages = []
        st.session_state.ingest_stats_list = []
        st.session_state.suggestion_hash = None
        st.rerun()
        
    st.markdown('<div class="workspace-expander"></div>', unsafe_allow_html=True)
    with st.expander("Create New Workspace", expanded=False):
        new_ws_name = st.text_input("Workspace Name", key="new_workspace_input")
        st.markdown('<div class="btn-create-workspace"></div>', unsafe_allow_html=True)
        if st.button("Create Workspace", use_container_width=True):
            clean_name = "".join([c for c in new_ws_name if c.isalnum() or c in ("-", "_")]).strip()
            if clean_name and clean_name != "default":
                st.session_state.workspace = clean_name
                st.session_state.rag = None
                st.session_state.ingested = False
                st.session_state.active_sources = []
                st.session_state.messages = []
                st.session_state.ingest_stats_list = []
                st.session_state.suggestion_hash = None
                st.success(f"Workspace '{clean_name}' created!")
                st.rerun()
            elif clean_name == "default":
                st.error("Cannot create workspace named 'default'.")
            else:
                st.error("Invalid workspace name.")

    st.markdown('<div class="sidebar-section-title config-title">Configuration</div>', unsafe_allow_html=True)

    st.selectbox(
        "LLM Provider",
        ["Gemini", "OpenAI", "Groq"],
        key="provider"
    )

    api_key_label = {
        "Gemini": "Gemini API Key",
        "OpenAI": "OpenAI API Key",
        "Groq": "Groq API Key"
    }.get(st.session_state.provider, "API Key")
    
    st.text_input(
        api_key_label,
        key="api_key",
        type="password",
        placeholder="Enter the API key..."
    )

    st.markdown('<div class="rag-settings-expander"></div>', unsafe_allow_html=True)
    with st.expander("RAG Settings", expanded=False):
        chunk_size = st.slider("Chunk Size (tokens)", 200, 800, 500, 50)
        overlap    = st.slider("Overlap (tokens)",     20, 150,  80, 10)
        top_k      = st.slider("Retrieve Top-K",        5,  30,  20,  5)
        top_n      = st.slider("Rerank to Top-N",        2,  10,   5,  1)

    # ── File Upload ────────────────────────────────────────────────────────────
    
with st.sidebar:



    uploaded_files = st.file_uploader(
        label="Upload Files",
        label_visibility="visible",
        type=[
            "pdf",
            "docx",
            "json",
            "csv",
            "tsv",
            "xlsx",
            "xls",
            "html",
            "htm",
            "txt",
            "md",
        ],
        accept_multiple_files=True,
    )

    if uploaded_files:
        already = st.session_state.active_sources or []

        pending = [
            f for f in uploaded_files
            if Path(f.name).stem not in already
        ]

        if st.button(
            "Ingest",
            use_container_width=True,
            type="primary",
            disabled=not pending,
        ):

            if st.session_state.rag is None:
                st.session_state.rag = get_rag_instance("./graph_store")
            
            # Update configuration parameters on the existing instance
            st.session_state.rag.chunk_size = chunk_size
            st.session_state.rag.overlap = overlap
            st.session_state.rag.top_k_retrieve = top_k
            st.session_state.rag.top_n_rerank = top_n

            progress = st.progress(0, text="Processing files...")

            for i, uf in enumerate(pending):
                progress.progress(
                    i / len(pending),
                    text=f"{uf.name}",
                )

                static_dir = Path("./static")
                static_dir.mkdir(exist_ok=True)

                static_path = static_dir / uf.name
                static_path.write_bytes(uf.getvalue())

                try:
                    stats = st.session_state.rag.ingest(
                        str(static_path),
                        llm_fn=None,
                    )
                    st.session_state.ingest_stats_list.append(stats)

                except Exception as e:
                    st.error(f"{uf.name}: {e}")

            progress.progress(1.0, text="Completed")

            st.session_state.ingested = True
            st.session_state.active_sources = list(
                st.session_state.rag._ingested_sources.keys()
            )

            st.success(f"{len(pending)} file(s) processed")
            st.rerun()

    # ── Active Sources ─────────────────────────────────────────────────────────
    if st.session_state.active_sources:
        st.markdown('<div class="sidebar-section-title">Active Documents</div>', unsafe_allow_html=True)
        import glob
        for src in st.session_state.active_sources:
            # Truncate long document names for display to keep them on one line
            display_name = src if len(src) <= 25 else src[:22] + "..."
            
            # Find file in static/ or tmp/ to get filename with extension
            matches = glob.glob(f"./static/{src}.*") + glob.glob(f"./tmp/{src}.*")
            if matches:
                first_match = Path(matches[0])
                if first_match.parent.name == "tmp":
                    static_dir = Path("./static")
                    static_dir.mkdir(exist_ok=True)
                    dest = static_dir / first_match.name
                    if not dest.exists():
                        import shutil
                        shutil.copy(first_match, dest)
                    filepath = dest
                else:
                    filepath = first_match
                st.markdown('<div class="active-doc-card"></div>', unsafe_allow_html=True)
                if st.button(display_name, key=f"btn_view_{src}", use_container_width=True):
                    show_document_dialog(filepath)
            else:
                st.markdown(f'<div class="active-doc-card"><span class="active-doc-tag">{display_name}</span></div>', unsafe_allow_html=True)

    # ── Graph Stats ────────────────────────────────────────────────────────────
    if st.session_state.ingested and st.session_state.rag:
        st.markdown('<div class="sidebar-section-title">Graph Statistics</div>', unsafe_allow_html=True)
        gs   = st.session_state.rag.get_graph_stats()
        cols = st.columns(2)
        
        entities_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-database stat-box-svg"><ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M3 5V19A9 3 0 0 0 21 19V5"/><path d="M3 12A9 3 0 0 0 21 12"/></svg>'
        edges_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-link stat-box-svg"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg>'
        communities_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-users stat-box-svg"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>'
        density_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-trending-up stat-box-svg"><polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/></svg>'

        for (label, val, icon), col in zip(
            [("Entities", gs["nodes"], entities_svg), ("Edges", gs["edges"], edges_svg),
             ("Communities", gs["communities"], communities_svg), ("Density", gs["density"], density_svg)],
            cols * 2
        ):
            col.markdown(f"""<div class="stat-box">
                <div class="stat-header-row">
                    <span class="stat-icon">{icon}</span>
                    <span class="stat-number">{val}</span>
                </div>
                <div class="stat-label">{label}</div>
            </div><br>""", unsafe_allow_html=True)

    col_clear, col_reset = st.columns(2)
    with col_clear:
        st.markdown('<div class="btn-clear-chat"></div>', unsafe_allow_html=True)
        if st.button("Clear Chat", use_container_width=True):
            st.session_state.messages = []
            st.rerun()

    with col_reset:
        st.markdown('<div class="btn-reset"></div>', unsafe_allow_html=True)
        if st.button("Reset ", use_container_width=True):
            # Call reset on RAG if it exists
            if "rag" in st.session_state and st.session_state.rag:
                try:
                    st.session_state.rag.reset()
                except Exception as e:
                    print(f"Error resetting RAG instance: {e}")

            # Clear Streamlit resource caches to release references
            st.cache_resource.clear()

            import shutil
            shutil.rmtree("./graph_store", ignore_errors=True)
            shutil.rmtree("./tmp", ignore_errors=True)
            
            # Clear static folder except static/css codebase directory
            static_path = Path("./static")
            if static_path.exists():
                for p in static_path.iterdir():
                    if p.name != "css":
                        if p.is_dir():
                            shutil.rmtree(p, ignore_errors=True)
                        else:
                            p.unlink(missing_ok=True)
                            
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()


# ─── Main UI ──────────────────────────────────────────────────────────────────

st.markdown('<div class="main-header" align=center><svg xmlns="http://www.w3.org/2000/svg" width="70" height="70" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-sparkles sparkles-icon"><path d="m12 3-1.912 5.813a2 2 0 0 1-1.275 1.275L3 12l5.813 1.912a2 2 0 0 1 1.275 1.275L12 21l1.912-5.813a2 2 0 0 1 1.275-1.275L21 12l-5.813-1.912a2 2 0 0 1-1.275-1.275Z"/><path d="m5 3 1 2.5L8.5 6 6 7 5 9.5 4 7 1.5 6 4 5.5Z"/><path d="m19 17 1 2.5 2.5.5-2.5 1-1 2.5-1-2.5-2.5-1 2.5-1Z"/></svg>Research Assistant</div>', unsafe_allow_html=True)

if not st.session_state.ingested:
    st.warning("Please upload at least one document to continue.")
else:
    rag     = st.session_state.rag
    sources = st.session_state.active_sources
    src_str = " · ".join(f"`{s}`" for s in sources)

    # Initialize active_page in state if not exists
    if "active_page" not in st.session_state:
        st.session_state.active_page = "Chat"

    # ── Tabs ──────────────────────────────────────────────────────────────────
    active_page = st.radio(
        "Page Navigation",
        ["Chat", "Dashboard"],
        label_visibility="collapsed",
        horizontal=True,
        index=0 if st.session_state.active_page == "Chat" else 1
    )
    st.session_state.active_page = active_page

    # ── Chat Tab ───────────────────────────────────────────────────────────────
    if st.session_state.active_page == "Chat":
        # Query mode selector
        st.session_state.query_mode = st.radio(
            "Query Mode",
            ["hybrid", "local", "global"],
            horizontal=True,
            format_func=lambda m: {
                "local":  "Local",
                "global": "Global",
                "hybrid": "Hybrid"
            }[m]
        )

        # Render history
        for msg in st.session_state.messages:
            avatar = USER_AVATAR if msg["role"] == "user" else ASSISTANT_AVATAR
            with st.chat_message(msg["role"], avatar=avatar):
                st.markdown(msg["content"])

                if msg["role"] == "assistant":
                    if msg.get("graph_data"):
                        st.markdown("#### **Interactive Entity Map**")
                        import streamlit.components.v1 as components
                        components.html(render_vis_graph(msg["graph_data"]), height=380)
                    elif msg.get("mermaid_code"):
                        st.markdown("#### **Entity Relationship Map**")
                        import streamlit.components.v1 as components
                        graph_height = get_mermaid_height(msg["mermaid_code"])
                        components.html(render_mermaid(msg["mermaid_code"]), height=graph_height)

                    if msg.get("mode"):
                        mode_css = f"mode-{msg['mode'].split('_')[0]}"
                        st.markdown(f'<span class="{mode_css}">Mode: {msg["mode"]}</span>', unsafe_allow_html=True)

                    if msg.get("summaries"):
                        with st.expander("Community Summaries Used", expanded=False):
                            for s in msg["summaries"]:
                                st.markdown(f'<div class="summary-box">{s}</div>', unsafe_allow_html=True)

                    if msg.get("hits"):
                        with st.expander(f"View {len(msg['hits'])} Source Excerpts", expanded=False):
                            for j, (text, meta, score) in enumerate(msg["hits"], 1):
                                src = meta.get("source", "unknown")
                                ref_badge = ""
                                if meta.get("page_num"):
                                    ref_badge = f'<span class="page-badge">Page {meta.get("page_num")}</span>'
                                st.markdown(
                                    f'<div class="chunk-box">'
                                    f'<span class="source-badge">{src}</span> '
                                    f'{ref_badge} '
                                    f'<span class="source-score"> · Score: {score:.3f}</span>'
                                    f'<br><br>{text}</div>',
                                    unsafe_allow_html=True
                                )

        # Suggestions & Empty State
        show_empty_state = (
            not st.session_state.messages
            and not st.session_state.get("_prefill")
            and not st.session_state.get("user_query")
            and st.session_state.ingested
        )
        if show_empty_state:
            st.markdown("""
            <div class="empty-state-container">
                <div class="empty-state-icon">
                    <svg xmlns="http://www.w3.org/2000/svg" width="30" height="30" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-message-square"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>
                </div>
                <h2 class="empty-state-heading">How can I help you today?</h2>
                <p class="empty-state-subtext">Ask questions, explore entity relationships, or analyze communities built from your documents.</p>
            </div>
            """, unsafe_allow_html=True)

            active_sources = st.session_state.active_sources or []
            document_hash = hash(tuple(sorted(active_sources)))

            if (
                "suggestions" not in st.session_state 
                or not st.session_state.suggestions 
                or st.session_state.get("suggestion_hash") != document_hash
            ):
                if st.session_state.api_key:
                    with st.spinner("Generating suggestion questions from your document..."):
                        try:
                            # Sample up to 5 chunks from the document
                            chunks = st.session_state.rag._all_chunks
                            sample_chunks = []
                            if chunks:
                                step = max(1, len(chunks) // 5)
                                sample_chunks = [chunks[i] for i in range(0, len(chunks), step)[:5]]
                            
                            if sample_chunks:
                                context_text = "\n\n".join([c.text for c in sample_chunks])
                                prompt = (
                                    f"You are a professional research assistant analyzing a newly uploaded document.\n"
                                    f"Here are representative excerpts from the document:\n"
                                    f"---\n"
                                    f"{context_text}\n"
                                    f"---\n"
                                    f"Based on these excerpts, generate exactly four highly specific, relevant, and engaging research questions "
                                    f"that can be answered directly using this document.\n\n"
                                    f"Guidelines:\n"
                                    f"1. Avoid generic questions like 'What is the main idea?' or 'What does the document say?'.\n"
                                    f"2. Each question should be less than 15 words.\n"
                                    f"3. Make the questions deep, insightful, and directly related to the key facts, concepts, or data mentioned in the excerpts.\n"
                                    f"4. Ensure the questions are diverse, covering different aspects of the text.\n"
                                    f"5. Complete every question dont leave it incomplete.\n"
                                    f"6. if there are no documents uploaded by the user, don't generate any suggestions\n"
                                    f"6. The question should only be a question dont add question marks or quotes.\n\n"
                                )
                                sug_llm = make_llm_fn(st.session_state.provider, st.session_state.api_key, max_tokens=1024)
                                resp_text = sug_llm(prompt)
                                st.session_state.suggestions = parse_suggestions(resp_text)
                                st.session_state.suggestion_hash = document_hash
                            else:
                                st.session_state.suggestions = []
                                st.session_state.suggestion_hash = document_hash
                        except Exception as e:
                            st.session_state.suggestions = []
                            st.session_state.suggestion_hash = document_hash
                            print(f"Error generating suggestions: {e}")
                else:
                    st.session_state.suggestions = []
                    st.session_state.suggestion_hash = None

            if st.session_state.get("suggestions"):
                st.markdown("**Try asking:**")
                cols = st.columns(2)
                for i, sug in enumerate(st.session_state.suggestions):
                    if cols[i % 2].button(sug, key=f"sug_{i}", use_container_width=True):
                        st.session_state._prefill = sug
                        st.rerun()

        # Chat input
        user_input = st.chat_input("Ask anything about the documents...", key="user_query")
        if not user_input and st.session_state.get("_prefill"):
            user_input = st.session_state.pop("_prefill")

        if user_input:
            if not st.session_state.api_key:
                st.error("Please enter your API key in the sidebar.")
                st.stop()

            st.session_state.messages.append({"role": "user", "content": user_input})
            with st.chat_message("user", avatar=USER_AVATAR):
                st.markdown(user_input)

            with st.chat_message("assistant", avatar=ASSISTANT_AVATAR):
                mode = st.session_state.query_mode
                with st.spinner(f"Running {mode} graph query..."):
                    try:
                        result  = rag.query(user_input, mode=mode)
                        context = rag.format_context(result)

                        actual_mode = result.get("mode", mode)
                        summaries   = result.get("summaries", [])
                        entities    = result.get("entities", [])
                        hits        = result.get("hits", [])

                        with st.spinner("Generating answer..."):
                            answer = call_llm(
                                st.session_state.messages,
                                context,
                                actual_mode,
                                st.session_state.provider,
                                st.session_state.api_key
                            )

                        st.markdown(answer)

                        # Generate Entity Relationship Visualization
                        relevant_entities = extract_relevant_entities(answer, list(rag.graph.nodes()))
                        if not relevant_entities:
                            relevant_entities = entities
                        selected_entities = select_top_connected_entities(relevant_entities, rag.graph, max_entities=15)
                        graph_data = generate_graph_data(selected_entities, rag.graph, rag)
                        
                        if graph_data["nodes"]:
                            st.markdown("#### **Interactive Entity Map**")
                            import streamlit.components.v1 as components
                            components.html(render_vis_graph(graph_data), height=380)

                        mode_css = f"mode-{actual_mode.split('_')[0]}"
                        st.markdown(f'<span class="{mode_css}">Mode: {actual_mode}</span>', unsafe_allow_html=True)

                        if summaries:
                            with st.expander("Community Summaries Used", expanded=False):
                                for s in summaries:
                                    st.markdown(f'<div class="summary-box">{s}</div>', unsafe_allow_html=True)

                        with st.expander(f"View {len(hits)} Source Excerpts", expanded=False):
                            for j, (text, meta, score) in enumerate(hits, 1):
                                src = meta.get("source", "unknown")
                                ref_badge = ""
                                if meta.get("page_num"):
                                    ref_badge = f'<span class="page-badge">Page {meta.get("page_num")}</span>'
                                st.markdown(
                                    f'<div class="chunk-box">'
                                    f'<span class="source-badge">{src}</span> '
                                    f'{ref_badge} '
                                    f'<span class="source-score"> · Score: {score:.3f}</span>'
                                    f'<br><br>{text}</div>',
                                    unsafe_allow_html=True
                                )

                        st.session_state.messages.append({
                            "role":      "assistant",
                            "content":   answer,
                            "mode":      actual_mode,
                            "summaries": summaries,
                            "entities":  entities,
                            "hits":      hits,
                            "graph_data": graph_data
                        })

                    except Exception as e:
                        # Classify the error into a user-friendly message
                        err_str = str(e)
                        err_lower = err_str.lower()
                        
                        if "resource_exhausted" in err_lower or "429" in err_lower or "rate_limit" in err_lower or "quota" in err_lower:
                            user_msg = (
                                "⚠️ **API Rate Limit Exceeded**\n\n"
                                "The API rate limit or billing quota has been reached. "
                                "Please wait a moment before asking again, or verify your API key's limits."
                            )
                        elif "invalid api key" in err_lower or "authentication" in err_lower or "401" in err_lower or "api_key" in err_lower:
                            user_msg = (
                                "🔑 **Invalid API Key**\n\n"
                                "The provided API key could not be authenticated. "
                                "Please check your API key in the sidebar."
                            )
                        elif "context_length" in err_lower or "token_limit" in err_lower or "maximum context" in err_lower or "max tokens" in err_lower:
                            user_msg = (
                                "📏 **Context Limit Exceeded**\n\n"
                                "The document contents and prompt exceed the model's maximum allowed tokens. "
                                "Try switching RAG modes or asking a more focused question."
                            )
                        elif "connection" in err_lower or "timeout" in err_lower or "network" in err_lower or "unreachable" in err_lower:
                            user_msg = (
                                "🌐 **Connection Error**\n\n"
                                "Unable to connect to the LLM service provider. "
                                "Please check your network connection and try again."
                            )
                        else:
                            # Clean up general errors to be readable
                            clean_error = err_str.split('\n')[0]
                            user_msg = (
                                "🔍 **An Unexpected Error Occurred**\n\n"
                                f"`{clean_error}`\n\n"
                                "Please verify your setup or try submitting your query again."
                            )
                            
                        # Log full exception to console for debugging
                        import traceback
                        traceback.print_exc()
                        
                        # Display clean error message
                        st.error(user_msg)
                        
                        st.session_state.messages.append({
                            "role": "assistant",
                            "content": user_msg,
                            "mode": actual_mode if 'actual_mode' in locals() else mode
                        })

    # ── Knowledge Graph Tab ────────────────────────────────────────────────────
    else:
        st.markdown("### Knowledge Graph Overview")
        
        # Determine Status
        if st.session_state.rag.has_summaries():
            num_summaries = sum(1 for cd in st.session_state.rag._communities.values() if cd.get("summary") and not cd.get("summary").startswith("No summary yet."))
            status_html = f"""
            <div class="status-box status-ready">
                <span class="status-indicator status-indicator-ready"></span>
                <span class="status-ready-text">Community Summaries Status: Ready ({num_summaries} summaries)</span>
            </div>
            """
        elif st.session_state.get("summary_thread") is not None and st.session_state.summary_thread.is_alive():
            status_html = """
            <div class="status-box status-generating">
                <span class="status-indicator status-indicator-generating"></span>
                <span class="status-generating-text">Community Summaries Status: Generating...</span>
            </div>
            """
        elif not st.session_state.api_key:
            status_html = """
            <div class="status-box status-error">
                <span class="status-indicator status-indicator-error"></span>
                <span class="status-error-text">Community Summaries Status: API key required</span>
            </div>
            """
        else:
            status_html = """
            <div class="status-box status-pending">
                <span class="status-indicator status-indicator-pending"></span>
                <span class="status-pending-text">Community Summaries Status: Pending / Retrying</span>
            </div>
            """
        st.markdown(status_html, unsafe_allow_html=True)

        gs = rag.get_graph_stats()
        c1, c2, c3, c4 = st.columns(4)
        
        entities_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-database stat-box-svg"><ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M3 5V19A9 3 0 0 0 21 19V5"/><path d="M3 12A9 3 0 0 0 21 12"/></svg>'
        edges_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-link stat-box-svg"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg>'
        communities_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-users stat-box-svg"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>'
        density_svg = '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" class="lucide lucide-trending-up stat-box-svg"><polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/></svg>'

        for col, (label, val, icon) in zip(
            [c1, c2, c3, c4],
            [("Entities", gs["nodes"], entities_svg), ("Co-occurrence Edges", gs["edges"], edges_svg),
             ("Communities", gs["communities"], communities_svg), ("Graph Density", gs["density"], density_svg)]
        ):
            col.markdown(f"""<div class="stat-box">
                <div class="stat-header-row">
                    <span class="stat-icon">{icon}</span>
                    <span class="stat-number">{val}</span>
                </div>
                <div class="stat-label">{label}</div>
            </div>""", unsafe_allow_html=True)

        col_ent, col_comm = st.columns([1, 2])

        with col_ent:
            st.markdown("#### Top Entities by Mentions")
            top_ents = rag.get_top_entities(n=30)
            if top_ents:
                html_rows = "".join(
                    f'<tr class="top-entities-tr">'
                    f'<td class="top-entities-td-name">{ent}</td>'
                    f'<td class="top-entities-td-count">{mentions}</td>'
                    f'</tr>'
                    for ent, mentions in top_ents
                )
                st.markdown(
                    f'<div class="top-entities-container">'
                    f'<table class="top-entities-table">'
                    f'<thead class="top-entities-thead">'
                    f'<tr><th class="top-entities-th-left">Entity</th>'
                    f'<th class="top-entities-th-right">Mentions</th></tr>'
                    f'</thead>'
                    f'<tbody>{html_rows}</tbody>'
                    f'</table>'
                    f'</div>',
                    unsafe_allow_html=True
                )
            else:
                st.info("No entities extracted yet.")

        with col_comm:
            st.markdown("#### Community Clusters")
            communities = rag.get_community_list()
            if communities:
                for comm in communities[:15]:  # show top 15 communities
                    with st.expander(
                        f"Community {comm['id']} · {comm['size']} entities · {comm['num_chunks']} chunks",
                        expanded=False
                    ):
                        entity_tags = " ".join(
                            f'<span class="entity-tag">{e}</span>'
                            for e in comm["top_entities"]
                        )
                        st.markdown(f"**Top entities:** {entity_tags}", unsafe_allow_html=True)
                        st.markdown(f'<div class="summary-box">{comm["summary"]}</div>', unsafe_allow_html=True)
            else:
                st.info("No communities detected yet.")

        if not rag.has_summaries():
            st.warning(
                "Community summaries have not been generated yet. "
                "They are generating in the background if an API key is present."
            )
