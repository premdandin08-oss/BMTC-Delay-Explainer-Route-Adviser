from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# ---- Base style ----
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

PURPLE = RGBColor(0x8B, 0x5C, 0xF6)

def heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = PURPLE
    return h

def para(text, bold=False, italic=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    return p

def bullet(text):
    return doc.add_paragraph(text, style='List Bullet')

def numbered(text):
    return doc.add_paragraph(text, style='List Number')

def add_table(headers, rows, caption=None):
    if caption:
        para(caption, bold=True)
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Light Grid Accent 1'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, htext in enumerate(headers):
        hdr[i].text = htext
        for pr in hdr[i].paragraphs:
            for r in pr.runs:
                r.bold = True
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = str(val)
    return table

# ================= TITLE PAGE =================
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = title.add_run('BMTC Delay Explainer & Route Advisor')
r.font.size = Pt(24)
r.bold = True
r.font.color.rgb = PURPLE

sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub.add_run('A GenAI-Powered Smart Transit Communication System')
r.font.size = Pt(14)
r.italic = True

sub2 = doc.add_paragraph()
sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub2.add_run('GenAI Project Report\nDepartment of Computer Applications (BCA)\nSubmitted in partial fulfillment of the GenAI subject requirements')
r.font.size = Pt(11)

doc.add_page_break()

# ================= CHAPTER 1 =================
heading('Chapter 1 – Introduction', 1)

heading('1.1 Introduction to Generative AI', 2)
para('Generative AI (GenAI) is a branch of artificial intelligence that enables machines to create new content — '
     'text, images, audio, video, and code — by learning patterns from large datasets. Unlike traditional AI that '
     'primarily classifies or predicts, GenAI generates original, human-like output by understanding context and '
     'intent. Large Language Models (LLMs) such as Google Gemini are a prominent example of GenAI, capable of '
     'understanding and producing natural language across multiple languages.')

para('In this project, Generative AI is applied to the public transport domain to solve a real-world civic problem: '
     'the lack of clear, timely, and multilingual communication to commuters during bus delays. The system uses '
     'Google Gemini, an LLM, to transform raw, technical delay data (route number, cause, duration) into polite, '
     'passenger-friendly announcements that are easy for daily commuters to understand.')

heading('1.2 Need for the Project', 2)
para('Public transport users in Bengaluru, served by the Bangalore Metropolitan Transport Corporation (BMTC), '
     'frequently face unexplained delays caused by heavy rain, traffic congestion, vehicle breakdowns, road '
     'construction, accidents, and technical issues. Commuters at bus stops often receive little or no proactive '
     'communication about why a bus is late or how long the delay will last. This leads to frustration, missed '
     'connections, and a poor travel experience.')

para('There is also a language barrier. Many BMTC commuters are more comfortable reading and listening in Kannada, '
     'the local language of Karnataka, yet most official transit communication is in English. A system that can '
     'generate delay explanations and translate them into Kannada, along with voice output, significantly improves '
     'accessibility and inclusiveness.')

heading('1.3 Motivation', 2)
para('The motivation behind this project is to build a smart, GenAI-enabled transit assistant that:')

bullet('Explains delays in simple, empathetic language instead of raw technical codes.')
bullet('Generates multilingual announcements (English and Kannada) so information reaches more commuters.')
bullet('Provides voice output so visually impaired or non-literate commuters can hear delay updates.')
bullet('Suggests alternate routes to help passengers reach their destinations despite disruptions.')
bullet('Produces official incident reports for transport authorities to maintain auditable compliance records.')
bullet('Demonstrates how GenAI can be combined with classical algorithms (Dijkstra) and rule-based logic to build '
       'a practical, end-to-end smart mobility solution.')

# ================= CHAPTER 2 =================
doc.add_page_break()
heading('Chapter 2 – Problem Statement and Objectives', 1)

heading('2.1 Problem Statement', 2)
para('Commuters using BMTC buses frequently experience unexplained delays with limited communication from transit '
     'authorities. Raw transit data (e.g., "Route 335E, Delay 45 mins") is confusing and frustrating for daily '
     'commuters who lack spoken guidance, Kannada translations, and alternative route advice. There is a need for '
     'an intelligent system that can automatically generate clear, empathetic, multilingual delay announcements and '
     'route advisories during disruptions.')

heading('2.2 Objectives', 2)
bullet('To develop a GenAI-powered system that generates passenger-friendly delay announcements in English.')
bullet('To translate announcements into Kannada using machine translation with an LLM fallback.')
bullet('To synthesize announcements into voice output (English and Kannada) using text-to-speech.')
bullet('To suggest alternate routes based on delay severity using rule-based logic.')
bullet('To demonstrate shortest-path routing using Dijkstra’s algorithm on a stop-graph.')
bullet('To generate official incident reports for transport authorities.')
bullet('To provide an interactive Streamlit dashboard for transport staff and commuters.')

# ================= CHAPTER 3 =================
doc.add_page_break()
heading('Chapter 3 – Literature Survey', 1)

para('A review of existing research and related projects in the domain of intelligent transit systems and Generative AI:', 1)

add_table(
    ['#', 'Existing Work / Research Area', 'Key Approach', 'Limitation / Research Gap'],
    [
        ['1', 'Traditional Transit Information Systems', 'Static schedules and SMS/email alerts', 'Not real-time; no AI-generated explanations; single language'],
        ['2', 'Rule-Based Delay Prediction', 'If/else heuristics on historical delay data', 'Cannot generate natural language; rigid and not contextual'],
        ['3', 'LLM-Based Customer Service Chatbots', 'Generative AI for answering passenger queries', 'Often generic; not tailored to transit delay announcements'],
        ['4', 'Multilingual NMT (Neural Machine Translation)', 'Google Translate / deep-translator for language conversion', 'May fail under rate limits; no built-in LLM fallback for transit domain'],
        ['5', 'Dijkstra / Graph-Based Route Optimization', 'Shortest-path algorithms on road networks', 'Purely computational; no GenAI communication layer'],
    ],
    caption='Table 3.1: Literature survey summary'
)

heading('3.1 Research Gaps Identified', 2)
bullet('Most existing systems either compute delay/route OR generate text, but rarely combine GenAI communication '
       'with classical route optimization in one dashboard.')
bullet('Few systems provide fallback mechanisms when translation or LLM APIs hit rate limits.')
bullet('Limited focus on regional Indian languages (e.g., Kannada) in transit announcements with voice output.')
bullet('No integrated incident reporting module that pairs GenAI announcements with official compliance logs.')

para('This project addresses these gaps by integrating Google Gemini (GenAI) for announcement generation and '
     'translation fallback, Dijkstra’s algorithm for route optimization, rule-based heuristics for delay severity, '
     'and gTTS for multilingual voice output — all within a single Streamlit interface.', 1)

# ================= CHAPTER 4 =================
doc.add_page_break()
heading('Chapter 4 – System Analysis', 1)

heading('4.1 Existing System', 2)
para('Currently, BMTC and similar transit authorities rely on manual announcements at bus stops, static timetables, '
     'and occasional SMS alerts. These are:')
bullet('Reactive rather than proactive.')
bullet('Mostly in English, excluding Kannada-speaking commuters.')
bullet('Not generated using AI, so they lack empathy and simplicity.')
bullet('Without alternate route suggestions or voice output for accessibility.')

heading('4.2 Proposed System', 2)
para('The proposed BMTC Delay Explainer & Route Advisor is an interactive GenAI-powered web application that:')
bullet('Accepts route, delay cause, and duration as user input.')
bullet('Computes delay severity deterministically (Minor / Moderate / Critical).')
bullet('Uses Google Gemini (an LLM) to generate a polite, under-80-words English announcement.')
bullet('Translates the announcement to Kannada via deep-translator with Gemini LLM fallback.')
bullet('Converts both announcements to speech (MP3) using gTTS.')
bullet('Suggests an alternate route based on delay duration using rule-based heuristics.')
bullet('Computes the shortest path between stops using Dijkstra’s algorithm.')
bullet('Generates an official incident report for authorities.')
bullet('Displays everything in a styled Streamlit dashboard.')

heading('4.3 Advantages of the Proposed System', 2)
bullet('Clear, empathetic, AI-generated announcements instead of raw technical data.')
bullet('Multilingual support (English + Kannada) improves inclusiveness.')
bullet('Voice output aids visually impaired and non-literate commuters.')
bullet('Graceful fallback ensures the system never crashes when APIs are unavailable.')
bullet('Combines GenAI with deterministic logic — LLMs only where language generation is needed.')
bullet('Incident reports provide auditable records for transport controllers.')

# ================= CHAPTER 5 =================
doc.add_page_break()
heading('Chapter 5 – System Requirements', 1)

heading('5.1 Hardware Requirements', 2)
add_table(
    ['Component', 'Requirement'],
    [
        ['Processor', 'Any modern CPU (Intel Core i3 / AMD Ryzen 3 or higher)'],
        ['RAM', 'Minimum 4 GB (8 GB recommended)'],
        ['Storage', 'At least 2 GB free disk space'],
        ['GPU', 'Not required (all computation runs on CPU / cloud APIs)'],
        ['Internet', 'Required to access Gemini API, deep-translator, and gTTS'],
    ],
    caption='Table 5.1: Hardware requirements'
)

heading('5.2 Software Requirements', 2)
add_table(
    ['Component', 'Requirement'],
    [
        ['Operating System', 'Windows 10/11, macOS, or Linux'],
        ['Python', 'Python 3.10 or higher'],
        ['Editor / IDE', 'VS Code or Jupyter Notebook'],
        ['Runtime', 'Streamlit web framework'],
        ['LLM API', 'Google Gemini API (google-generativeai)'],
        ['Translation', 'deep-translator (Google Translate) with Gemini fallback'],
        ['Text-to-Speech', 'gTTS (Google Text-to-Speech)'],
        ['Environment', 'python-dotenv for API key management'],
    ],
    caption='Table 5.2: Software requirements'
)

heading('5.3 Required Python Libraries', 2)
add_table(
    ['Library', 'Purpose'],
    [
        ['streamlit', 'Interactive dashboard UI'],
        ['pandas', 'Dataset handling (routes.csv)'],
        ['google-generativeai', 'Gemini LLM integration (GenAI)'],
        ['python-dotenv', 'Environment variable management'],
        ['deep-translator', 'English to Kannada translation'],
        ['gtts', 'Text-to-speech audio generation'],
    ],
    caption='Table 5.3: Required Python libraries'
)

para('Note: A GPU is not required because the GenAI model (Gemini) runs on Google’s cloud servers, and all local '
     'processing (pandas, Dijkstra, gTTS) is CPU-based.', italic=True)

# ================= CHAPTER 6 =================
doc.add_page_break()
heading('Chapter 6 – System Design', 1)

heading('6.1 System Architecture', 2)
para('The system follows a modular, single-responsibility architecture. Data flows from the Streamlit UI through '
     'seven stages:', 1)

steps = [
    ('1', 'Streamlit UI (app.py)', 'User selects route, delay cause, duration, source & destination stops.'),
    ('2', 'dataset_loader.py', 'Loads BMTC routes from routes.csv using pandas (column projection).'),
    ('3', 'delay_processor.py', 'Computes delay severity (Minor / Moderate / Critical) deterministically.'),
    ('4', 'ai_engine.py', 'Sends a structured prompt to Google Gemini LLM to generate an English announcement.'),
    ('5', 'translator.py', 'Translates announcement to Kannada (deep-translator with Gemini fallback).'),
    ('6', 'voice_generator.py', 'Converts English and Kannada text to MP3 audio using gTTS.'),
    ('7', 'dijkstra_route.py + route_advisor.py', 'Computes shortest path (Dijkstra) and alternate route advice.'),
    ('8', 'report_generator.py', 'Generates an official incident report text.'),
]
for num, mod, desc in steps:
    para(f'{num}. {mod} — {desc}')

heading('6.2 Flowchart', 2)
para('Start → User Inputs (Route, Cause, Delay, Source, Destination) → Delay Severity → Gemini LLM → '
     'English Announcement → Kannada Translation → Voice Output (gTTS) → Alternate Route (Heuristic) → '
     'Shortest Path (Dijkstra) → Incident Report → Display Dashboard → End.', 1)

heading('6.3 Use Case Diagram', 2)
para('Actors: Commuter / Transport Staff.', 1)
bullet('Generate Delay Announcement — triggers Gemini announcement, translation, and voice.')
bullet('View Alternate Route — receives heuristic route suggestion and Dijkstra shortest path.')
bullet('Generate Incident Report — receives official compliance report text.')

heading('6.4 Sequence Diagram', 2)
para('User → Streamlit: inputs route/cause/delay. Streamlit → delay_processor: severity. Streamlit → ai_engine: '
     'Gemini prompt → Gemini: English announcement. Streamlit → translator: Kannada (deep-translator / Gemini). '
     'Streamlit → voice_generator: gTTS MP3 files. Streamlit → dijkstra_route / route_advisor: paths. '
     'Streamlit → report_generator: incident report. Streamlit → User: dashboard display.', 1)

heading('6.5 Data Flow Diagram', 2)
para('Input Data (routes.csv + user selections) → Processing Modules → GenAI / Algorithm Outputs → '
     'Dashboard Display (announcements, audio, routes, report).', 1)

# ================= CHAPTER 7 =================
doc.add_page_break()
heading('Chapter 7 – Methodology', 1)

heading('7.1 Selected GenAI Model', 2)
para('The project uses Google Gemini 1.5 Flash, a Large Language Model (LLM) hosted on Google’s cloud. Gemini Flash '
     'is optimized for speed and cost-efficiency, making it suitable for generating short passenger announcements '
     'and translations on demand.')

heading('7.2 Model Architecture', 2)
para('Gemini is a transformer-based LLM. The project interacts with it through the Google Generative AI API using '
     'prompt engineering. The model does not get fine-tuned; instead, the behaviour is controlled entirely through '
     'the prompt (system role, requirements, and negative constraints).')

heading('7.3 Dataset Description', 2)
para('Dataset: BMTC Route Dataset (data/routes.csv).', 1)
bullet('Contains 4,200+ Bangalore bus route records.')
bullet('Relevant columns used: route_id and route_long_name (e.g., "335E - Krishnarajendra Market - Kamanahalli").')
bullet('Column projection retains only the two columns needed by the dropdown, reducing memory usage.')
bullet('The dataset is static (not real-time), serving as a demonstration corpus.')

heading('7.4 Preprocessing Techniques', 2)
bullet('Column projection: keeping only route_id and route_long_name.')
bullet('Delay mapping: converting human-readable delay labels ("15 mins", "3 Hours") to integer minutes.')
bullet('Prompt sanitization: stripping markdown symbols (*, _, #, `) from LLM output so gTTS does not read them aloud.')
bullet('Fallback logic: static announcement text when the Gemini API is unavailable.')

# ================= CHAPTER 8 =================
doc.add_page_break()
heading('Chapter 8 – Implementation', 1)

heading('8.1 Module-Wise Explanation', 2)

heading('app.py — Main Streamlit Dashboard', 2)
para('Entry point of the application. Configures the page (purple theme via custom CSS), loads the route dataset, '
     'renders input widgets (route, delay cause, duration, source/destination stops), computes severity, and on '
     'button click orchestrates: announcement generation (Gemini), Kannada translation, voice generation (gTTS), '
     'alternate route advice, Dijkstra shortest path, and incident report. Renders a two-column dashboard with '
     'English/Kannada announcements, audio players, route suggestions, and the report.')

heading('config.py — Configuration', 2)
para('Loads environment variables via python-dotenv and exposes GEMINI_API_KEY. Keeps secrets out of source code.')

heading('modules/dataset_loader.py — Data Layer', 2)
para('Loads routes.csv using pandas and performs column projection to return only route_id and route_long_name '
     'for the dropdown binding.')

heading('modules/delay_processor.py — Deterministic Severity', 2)
para('Computes delay severity using pure if/else logic: <10 mins = Minor, <30 mins = Moderate, >=30 mins or '
     '"Never" = Critical. Deliberately NOT using an LLM because this is a zero-cost, instant, reliable threshold '
     'comparison.')

heading('modules/ai_engine.py — GenAI Announcement Generation', 2)
para('The core GenAI module. Configures the Gemini client, builds a structured prompt with system role '
     '("official BMTC Public Transport Communication Assistant") and requirements (mention route, cause, duration; '
     'apologize; under 80 words; plain spoken text; no markdown/asterisks). Implements a model cascade fallback '
     'across gemini-flash-latest, gemini-3.8-flash, gemini-3.5-flash-lite. On total failure, returns a static '
     'fallback announcement so the app never crashes.')

heading('modules/translator.py — Multilingual Translation', 2)
para('Translates English to Kannada using deep-translator (Google Translate). If the translation service hits a '
     'rate limit, it automatically falls back to the Gemini LLM for translation. If both fail, returns a static '
     'Kannada fallback message.')

heading('modules/voice_generator.py — Text-to-Speech', 2)
para('Cleans markdown symbols from text using regex, then synthesizes MP3 audio using gTTS for English (en) and '
     'Kannada (kn) languages. Returns the audio file path for playback in Streamlit.')

heading('modules/route_advisor.py — Rule-Based Route Advice', 2)
para('Suggests an alternate route based on delay duration: >=40 mins → Metro/Parallel BMTC (+15 min); >=20 mins → '
     'Alternate BMTC Service (+8 min); else → Continue Current Route (+3 min). Purely heuristic, not GenAI.')

heading('modules/dijkstra_route.py — Shortest-Path Routing', 2)
para('Defines a stop-graph (Majestic, SilkBoard, Indiranagar, MG Road, BTM, Koramangala) as an adjacency list and '
     'implements Dijkstra’s algorithm using heapq (min-heap priority queue) to find the shortest travel time and '
     'path between source and destination. Classical algorithm, not GenAI.')

heading('modules/report_generator.py — Incident Reporting', 2)
para('Formats an official BMTC incident report text block with route, cause, delay duration, severity, recommended '
     'action, and status for transport authorities.')

heading('8.2 Tech Stack Summary', 2)
add_table(
    ['Layer', 'Technology', 'Role'],
    [
        ['Frontend / UI', 'Streamlit + CSS', 'Interactive dashboard'],
        ['Data', 'pandas + routes.csv', 'Route dataset loading'],
        ['GenAI (LLM)', 'Google Gemini 1.5 Flash', 'Announcement + translation generation'],
        ['Translation', 'deep-translator + Gemini fallback', 'English → Kannada'],
        ['Voice', 'gTTS', 'Text-to-speech MP3'],
        ['Routing (heuristic)', 'route_advisor.py', 'Alternate route advice'],
        ['Routing (optimal)', 'Dijkstra + heapq', 'Shortest path'],
        ['Reporting', 'report_generator.py', 'Incident report'],
        ['Config', 'python-dotenv', 'API key management'],
    ],
    caption='Table 8.1: Tech stack'
)

# ================= CHAPTER 9 =================
doc.add_page_break()
heading('Chapter 9 – Results and Discussion', 1)

heading('9.1 Input Screenshots', 2)
para('Input screen: The user selects a route from the dropdown (populated from routes.csv), chooses a delay cause '
     '(Heavy Rain, Traffic, Vehicle Breakdown, Construction, Accident, Technical Issue, Road Block, Other), picks '
     'a delay duration (15 mins to 1 Month or Never), and selects source & destination stops for Dijkstra routing. '
     'Clicking "Generate AI Announcement" triggers the pipeline.', 1)

heading('9.2 Generated Output Screenshots', 2)
para('Output screen: A two-column dashboard displays:')
bullet('English Announcement (Gemini-generated) with English audio player.')
bullet('Kannada Announcement (translated) with Kannada audio player.')
bullet('Alternate Route suggestion with estimated extra time.')
bullet('Dijkstra Shortest Path (e.g., Majestic → SilkBoard → Koramangala, 23 mins).')
bullet('Incident Report code block for authorities.')

heading('9.3 Output Analysis', 2)
para('Sample output for Route 335E, Cause: Heavy Rain, Delay: 45 mins, Severity: Critical:')
bullet('English Announcement: A polite, under-80-word apology mentioning the route, 45-minute delay, and heavy rain cause.')
bullet('Kannada Translation: Same content in Kannada script.')
bullet('Voice: Two MP3 files (english.mp3, kannada.mp3) playable in-browser.')
bullet('Alternate Route: "Use Metro / Parallel BMTC Route", +15 minutes (because delay >= 40 mins).')
bullet('Dijkstra Path: Majestic → SilkBoard → Koramangala = 23 mins (shortest).')
bullet('Incident Report: Formatted official compliance record.')

heading('9.4 Performance Evaluation', 2)
add_table(
    ['Metric', 'Observation'],
    [
        ['Announcement quality', 'Clear, empathetic, under 80 words, plain spoken text'],
        ['Translation', 'Kannada script generated; LLM fallback works on translator rate limit'],
        ['Voice output', 'MP3 generated for both English and Kannada'],
        ['Dijkstra correctness', 'Majestic→Koramangala = 23 mins via SilkBoard (verified optimal)'],
        ['Route advisor heuristic', 'Correct tier-based suggestions for <20, 20–40, >=40 min delays'],
        ['Fallback reliability', 'Static announcement/report returned when Gemini API unavailable'],
        ['No crash on missing API key', 'App degrades gracefully to deterministic/static outputs'],
    ],
    caption='Table 9.1: Performance evaluation'
)

heading('9.5 Discussion of Results', 2)
para('The project successfully demonstrates that Generative AI can be practically applied to civic transport '
     'communication. Gemini produces human-like announcements that are far more commuter-friendly than raw delay '
     'codes. The deterministic severity processor and Dijkstra algorithm provide reliable, instant computation '
     'without API cost, while GenAI is reserved for language generation where it adds the most value. The fallback '
     'chain (deep-translator → Gemini → static) ensures the application remains functional even during API outages '
     'or rate limits.', 1)

# ================= CHAPTER 10 =================
doc.add_page_break()
heading('Chapter 10 – Testing', 1)

add_table(
    ['Test Case', 'Input', 'Expected Outcome', 'Status'],
    [
        ['TC01', 'Route + Heavy Rain + 45 mins', 'Critical severity; Gemini announcement generated', 'Pass'],
        ['TC02', 'Route + Traffic + 15 mins', 'Moderate severity; announcement generated', 'Pass'],
        ['TC03', 'Route + Breakdown + 5 mins', 'Minor severity; announcement generated', 'Pass'],
        ['TC04', 'Kannada translation', 'English text → Kannada script output', 'Pass'],
        ['TC05', 'Voice generation', 'MP3 files created for en & kn', 'Pass'],
        ['TC06', 'Dijkstra Majestic→Koramangala', '23 mins via SilkBoard', 'Pass'],
        ['TC07', 'Route advisor delay=45', 'Metro/Parallel route, +15 min', 'Pass'],
        ['TC08', 'Route advisor delay=15', 'Continue current route, +3 min', 'Pass'],
        ['TC09', 'Missing GEMINI_API_KEY', 'Fallback static announcement; no crash', 'Pass'],
        ['TC10', 'Incident report generation', 'Formatted report with all fields', 'Pass'],
    ],
    caption='Table 10.1: Test cases and outcomes'
)

# ================= CHAPTER 11 =================
doc.add_page_break()
heading('Chapter 11 – Conclusion and Future Enhancement', 1)

heading('11.1 Summary of Completed Work', 2)
para('The BMTC Delay Explainer & Route Advisor was successfully developed as an end-to-end GenAI-powered smart '
     'transit communication system. It generates empathetic, multilingual delay announcements using Google Gemini, '
     'translates them to Kannada, synthesizes voice output, suggests alternate routes, computes shortest paths via '
     'Dijkstra’s algorithm, and produces official incident reports — all through an interactive Streamlit dashboard.')

heading('11.2 Project Achievements', 2)
bullet('Integrated a production-grade LLM (Gemini) for civic communication.')
bullet('Demonstrated responsible GenAI use: LLMs only for language tasks, deterministic logic for thresholds.')
bullet('Implemented robust fallback chains for translation and LLM APIs.')
bullet('Delivered bilingual (English/Kannada) voice-enabled announcements.')
bullet('Combined classical graph algorithms with GenAI in a single application.')

heading('11.3 Current Limitations', 2)
bullet('Requires an active internet connection and a valid Gemini API key for GenAI features.')
bullet('Uses a static routes.csv dataset rather than live BMTC real-time data.')
bullet('Dijkstra graph is a small hardcoded demonstration network, not the full BMTC network.')
bullet('gTTS requires internet for speech synthesis.')
bullet('No user authentication or admin authorization for incident reports.')

heading('11.4 Possible Improvements', 2)
bullet('Integrate real-time BMTC transit data and GTFS-RT feeds.')
bullet('Replace the hardcoded Dijkstra graph with the full BMTC stop network.')
bullet('Add dynamic route optimization using live traffic data.')
bullet('Expand multilingual support beyond Kannada (Hindi, Tamil, etc.).')
bullet('Deploy as a mobile application.')
bullet('Add admin login and incident report persistence to a database.')

# ================= CHAPTER 12 =================
doc.add_page_break()
heading('Chapter 12 – References', 1)

heading('12.1 Official Documentation and APIs', 2)
bullet('Google AI Studio & Gemini API Guide — https://ai.google.dev/gemini-api/docs')
bullet('Streamlit Official Documentation — https://docs.streamlit.io/')
bullet('Deep Translator Library Reference — https://deep-translator.readthedocs.io/')
bullet('Google Text-to-Speech (gTTS) Documentation — https://gtts.readthedocs.io/')
bullet('python-dotenv — https://pypi.org/project/python-dotenv/')
bullet('pandas — https://pandas.pydata.org/')

heading('12.2 Books', 2)
bullet('Introduction to Algorithms (CLRS) — Chapter on Single-Source Shortest Paths (Dijkstra’s algorithm)')

heading('12.3 Websites and APIs', 2)
bullet('BMTC (Bangalore Metropolitan Transport Corporation) — https://www.bmtc.co.in')
bullet('Google AI Developers Community / Discord — https://discord.gg/google-ai')
bullet('r/Streamlit — https://reddit.com/r/Streamlit')

# ================= GEN AI CONCEPTS SUMMARY =================
doc.add_page_break()
heading('Appendix – GenAI Concepts Used in This Project', 1)

para('This section explicitly identifies where Generative AI concepts have been applied in the project:', 1)

add_table(
    ['#', 'GenAI Concept', 'Where It Is Used', 'Implementation Detail'],
    [
        ['1', 'Large Language Model (LLM)', 'modules/ai_engine.py', 'Google Gemini 1.5 Flash generates passenger announcements via the generate_content API.'],
        ['2', 'Prompt Engineering', 'modules/ai_engine.py', 'System role ("official BMTC assistant"), requirements (route/cause/duration/apology/<80 words), and negative constraint (no markdown/asterisks) shape model output.'],
        ['3', 'Model Cascade / Fallback', 'modules/ai_engine.py & modules/translator.py', 'Tries multiple Gemini model names (gemini-flash-latest, gemini-3.8-flash, gemini-3.5-flash-lite) with try/except; falls back to static text if all fail.'],
        ['4', 'LLM as Translator (fallback)', 'modules/translator.py', 'When deep-translator hits rate limits, Gemini translates the announcement into Kannada script.'],
        ['5', 'Negative Constraint Prompting', 'modules/ai_engine.py & modules/voice_generator.py', 'Explicitly instructing the model not to use asterisks/markdown because gTTS would read them aloud; regex strips any residual symbols before TTS.'],
        ['6', 'Context Injection (Prompt Variables)', 'modules/ai_engine.py', 'Route, cause, delay, and severity are injected into the prompt as dynamic variables to ground generation in user input.'],
    ],
    caption='Table A.1: GenAI concept mapping'
)

para('Non-GenAI components (for contrast): pandas data loading, deterministic if/else delay severity, '
     'deep-translator (neural machine translation, not generative), gTTS text-to-speech, rule-based route advisor, '
     'and Dijkstra’s shortest-path algorithm.', italic=True)

doc.save(r'D:\BCA\BMTC-Delay-Explainer-Route-Adviser\BMTC_GenAI_Project_Report.docx')
print('REPORT SAVED: BMTC_GenAI_Project_Report.docx')
