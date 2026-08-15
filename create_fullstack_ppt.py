from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE

OUT = "Expense_Tracker_Fullstack_Brainware_University.pptx"

NAVY = "10243A"
TEAL = "00A6A6"
MINT = "DFF7F2"
ORANGE = "F59E0B"
GREEN = "079669"
RED = "EF5B68"
PAPER = "F7FBFC"
WHITE = "FFFFFF"
GREY = "5D6B7A"
LIGHT = "E8F0F2"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
prs.core_properties.title = "Expense Tracker Full-Stack Website"
prs.core_properties.subject = "Brainware University Presentation"
prs.core_properties.author = "Expense Tracker Project"
prs.core_properties.keywords = "MERN, React, Node.js, Express, MongoDB, UI/UX, Full-Stack"
prs.core_properties.comments = "Presentation for a full-stack expense tracker website with all technologies."


def rgb(hex_value):
    return RGBColor.from_string(hex_value)


def set_bg(slide, color=PAPER):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def add_rect(slide, x, y, w, h, fill=WHITE, line=LIGHT, radius=True, transparency=0):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.fill.transparency = transparency
    shape.line.color.rgb = rgb(line)
    shape.line.width = Pt(1)
    return shape


def add_text(slide, x, y, w, h, text="", size=22, color=GREY, bold=False,
             align=PP_ALIGN.LEFT, font="Aptos", margin=0.06, valign=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    if valign is not None:
        tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.name = font
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = rgb(color)
    return box


def add_rich_text(slide, x, y, w, h, lines, size=18, color=GREY, margin=0.08):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        if isinstance(line, str):
            line = {"text": line}
        p.text = line.get("text", "")
        p.level = line.get("level", 0)
        p.font.name = line.get("font", "Aptos")
        p.font.size = Pt(line.get("size", size))
        p.font.bold = line.get("bold", False)
        p.font.color.rgb = rgb(line.get("color", color))
        p.space_after = Pt(line.get("space_after", 8))
    return box


def add_bullets(slide, x, y, w, h, items, size=18, color=GREY):
    lines = []
    for item in items:
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        lines.append({"text": text, "level": level, "size": size, "color": color, "space_after": 8})
    box = add_rich_text(slide, x, y, w, h, lines, size=size, color=color)
    for p in box.text_frame.paragraphs:
        p.text = "• " + p.text if p.level == 0 else "– " + p.text
    return box


def add_title(slide, eyebrow, title, slide_no, total):
    add_text(slide, 0.72, 0.36, 7.5, 0.35, eyebrow.upper(), 10, TEAL, True)
    add_text(slide, 0.72, 0.78, 11.5, 0.85, title, 31, NAVY, True)
    add_footer(slide, slide_no, total)


def add_footer(slide, slide_no, total):
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.72), Inches(7.12), Inches(11.9), Pt(1))
    line.fill.solid(); line.fill.fore_color.rgb = rgb(LIGHT); line.line.fill.background()
    add_text(slide, 0.72, 7.16, 7, 0.22, "Expense Tracker | Full-Stack Website", 8, GREY)
    add_text(slide, 11.0, 7.16, 1.6, 0.22, f"{slide_no:02d} / {total:02d}", 8, GREY, align=PP_ALIGN.RIGHT)


def add_chip(slide, x, y, text, fill=MINT, color=TEAL):
    shape = add_rect(slide, x, y, 1.65, 0.36, fill=fill, line=fill)
    tf = shape.text_frame; tf.clear(); tf.margin_left = Inches(.05); tf.margin_right = Inches(.05); tf.margin_top = Inches(.02); tf.margin_bottom = Inches(.02)
    p = tf.paragraphs[0]; p.text = text; p.alignment = PP_ALIGN.CENTER; p.font.name = "Aptos"; p.font.size = Pt(10); p.font.bold = True; p.font.color.rgb = rgb(color)
    return shape


def add_card(slide, x, y, w, h, heading, body, accent=TEAL):
    add_rect(slide, x, y, w, h)
    add_text(slide, x + .18, y + .15, w - .36, .35, heading, 15, accent, True)
    add_text(slide, x + .18, y + .55, w - .36, h - .65, body, 13, GREY)


def add_connector(slide, x1, y1, x2, y2, color=TEAL):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = rgb(color)
    conn.line.width = Pt(2)
    try:
        conn.line.end_arrowhead = MSO_LINE.ARROWHEAD
    except Exception:
        pass
    return conn


def new_slide(bg=PAPER):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, bg)
    return slide


TOTAL = 14

# 1 Cover
s = new_slide()
add_rect(s, 0.0, 0.0, 13.333, 0.09, fill=TEAL, line=TEAL, radius=False)
add_text(s, 0.85, 0.8, 7.8, .35, "BRAINWARE UNIVERSITY · FULL-STACK WEBSITE PRESENTATION", 11, TEAL, True)
add_text(s, 0.85, 1.25, 9.5, 1.6, "Expense Tracker", 54, NAVY, True)
add_text(s, 0.88, 2.8, 8.6, .75, "A MERN stack application for recording, viewing, and managing personal income and expenses.", 20, GREY)
for i, chip in enumerate(["React", "Node.js", "Express", "MongoDB", "Mongoose"]):
    add_chip(s, 0.88 + i * 1.78, 3.75, chip)
add_rect(s, 9.5, 1.15, 2.95, 4.7, fill=WHITE, line=LIGHT)
add_text(s, 9.8, 1.42, 2.35, .35, "LIVE DASHBOARD", 10, TEAL, True)
add_text(s, 9.8, 1.88, 2.35, .4, "Expense Tracker", 20, NAVY, True)
add_text(s, 9.8, 2.5, 1.1, .25, "BALANCE", 9, GREY, True)
add_text(s, 9.8, 2.76, 1.8, .55, "$1,850", 28, NAVY, True)
add_rect(s, 9.8, 3.5, 2.35, .58, fill=WHITE, line=LIGHT, radius=False)
add_text(s, 9.95, 3.63, .9, .25, "INCOME", 8, GREY, True)
add_text(s, 11.0, 3.59, .8, .28, "$2,500", 12, GREEN, True, align=PP_ALIGN.RIGHT)
add_rect(s, 9.8, 4.08, 2.35, .58, fill=WHITE, line=LIGHT, radius=False)
add_text(s, 9.95, 4.21, .9, .25, "EXPENSE", 8, GREY, True)
add_text(s, 11.0, 4.17, .8, .28, "$650", 12, RED, True, align=PP_ALIGN.RIGHT)
add_text(s, 9.8, 5.1, 1.3, .3, "Salary", 12, NAVY, True)
add_text(s, 11.2, 5.1, .9, .3, "+$2,500", 12, GREEN, True, align=PP_ALIGN.RIGHT)
add_text(s, 9.8, 5.45, 1.3, .3, "Rent", 12, NAVY, True)
add_text(s, 11.2, 5.45, .9, .3, "-$650", 12, RED, True, align=PP_ALIGN.RIGHT)
add_footer(s, 1, TOTAL)

# 2 Agenda
s = new_slide(); add_title(s, "Presentation Roadmap", "What this presentation covers", 2, TOTAL)
agenda = [
    ("01", "Project overview", "Problem, users, and objectives"),
    ("02", "Technology stack", "Frontend, backend, database, tools"),
    ("03", "Architecture", "How the full stack communicates"),
    ("04", "Implementation", "UI, state, API, model, and persistence"),
    ("05", "UI/UX", "Design principles and interaction flow"),
    ("06", "Demo and future scope", "Live journey, validation, next steps"),
]
for i, (num, head, body) in enumerate(agenda):
    x = 0.85 + (i % 3) * 4.05
    y = 1.8 + (i // 3) * 2.15
    add_rect(s, x, y, 3.55, 1.65)
    add_text(s, x + .2, y + .17, .6, .35, num, 15, TEAL, True)
    add_text(s, x + .2, y + .56, 3.05, .35, head, 17, NAVY, True)
    add_text(s, x + .2, y + 1.0, 3.05, .42, body, 12, GREY)

# 3 Overview
s = new_slide(); add_title(s, "Project Overview", "A simple system for daily money management", 3, TOTAL)
add_card(s, .85, 1.75, 3.7, 1.55, "Problem", "Users need a quick way to track income and spending without complex finance software.", RED)
add_card(s, 4.8, 1.75, 3.7, 1.55, "Solution", "A focused dashboard where users add transactions and immediately see updated totals.", TEAL)
add_card(s, 8.75, 1.75, 3.7, 1.55, "Outcome", "The project demonstrates end-to-end full-stack development from browser to database.", GREEN)
add_text(s, .85, 3.75, 11.6, .42, "Core Features", 22, NAVY, True)
add_bullets(s, .95, 4.25, 5.5, 1.8, ["Add income or expense transactions", "View a transaction history", "Delete incorrect entries", "See balance, income, and expense totals"], 16)
add_bullets(s, 6.55, 4.25, 5.5, 1.8, ["Persist data in MongoDB", "Consume a REST API from React", "Use shared state for instant UI updates", "Run frontend and backend together"], 16)

# 4 Stack
s = new_slide(); add_title(s, "Technology Stack", "The MERN ecosystem plus supporting libraries", 4, TOTAL)
stacks = [
    ("M · MongoDB", "NoSQL document database for transaction records", "Database"),
    ("E · Express", "Web framework for REST endpoints and middleware", "Backend"),
    ("R · React", "Component-based UI library for the dashboard", "Frontend"),
    ("N · Node.js", "JavaScript runtime for server-side execution", "Runtime"),
]
for i, (head, body, tag) in enumerate(stacks):
    x = .85 + i * 3.05
    add_rect(s, x, 1.75, 2.75, 2.0)
    add_text(s, x + .18, 1.95, 2.35, .4, head, 17, NAVY, True)
    add_chip(s, x + .18, 2.42, tag)
    add_text(s, x + .18, 2.9, 2.35, .7, body, 12, GREY)
add_text(s, .85, 4.25, 11.7, .4, "Supporting Technologies", 21, NAVY, True)
add_bullets(s, .95, 4.78, 5.5, 1.5, ["Axios — HTTP client", "Mongoose — schema and validation", "Context API + useReducer — shared state", "React Hooks — state and lifecycle"], 14)
add_bullets(s, 6.6, 4.78, 5.5, 1.5, ["Nodemon — server reload", "Concurrently — run both apps", "Morgan — request logging", "Dotenv — environment configuration"], 14)

# 5 Architecture
s = new_slide(); add_title(s, "System Architecture", "A complete request travels through five layers", 5, TOTAL)
labels = [("React UI", "Input + display"), ("Global State", "Context + reducer"), ("Axios", "HTTP client"), ("Express API", "Routes + controllers"), ("MongoDB", "Mongoose model")]
for i, (head, sub) in enumerate(labels):
    x = .7 + i * 2.55
    add_rect(s, x, 2.1, 2.0, 1.15, fill=MINT, line="A7E4D9")
    add_text(s, x + .1, 2.32, 1.8, .3, head, 15, NAVY, True, align=PP_ALIGN.CENTER)
    add_text(s, x + .1, 2.72, 1.8, .28, sub, 10, GREY, align=PP_ALIGN.CENTER)
    if i < len(labels) - 1:
        add_connector(s, x + 2.02, 2.68, x + 2.48, 2.68)
add_card(s, .85, 4.0, 3.6, 1.55, "Presentation Layer", "React renders components and listens for user events.", TEAL)
add_card(s, 4.85, 4.0, 3.6, 1.55, "Application Layer", "Express controllers process requests and return JSON.", ORANGE)
add_card(s, 8.85, 4.0, 3.6, 1.55, "Data Layer", "MongoDB stores the transaction documents permanently.", GREEN)
add_text(s, .85, 6.0, 11.6, .45, "This separation keeps responsibilities clear: UI manages interaction, API manages logic, and database manages persistence.", 15, GREY)

# 6 Frontend UI
s = new_slide(); add_title(s, "Frontend Implementation", "React components build a focused dashboard", 6, TOTAL)
add_rect(s, .85, 1.65, 4.3, 4.65, fill=WHITE, line=LIGHT)
add_text(s, 1.12, 1.9, 3.6, .4, "Expense Tracker", 23, NAVY, True)
add_text(s, 1.12, 2.52, 1.4, .25, "YOUR BALANCE", 9, GREY, True)
add_text(s, 1.12, 2.8, 2.1, .55, "$1,850.00", 29, NAVY, True)
add_rect(s, 1.12, 3.55, 3.65, .7, fill=WHITE, line=LIGHT, radius=False)
add_text(s, 1.32, 3.72, 1.1, .25, "INCOME", 9, GREY, True)
add_text(s, 3.4, 3.68, .95, .3, "$2,500", 13, GREEN, True, align=PP_ALIGN.RIGHT)
add_rect(s, 1.12, 4.25, 3.65, .7, fill=WHITE, line=LIGHT, radius=False)
add_text(s, 1.32, 4.42, 1.1, .25, "EXPENSE", 9, GREY, True)
add_text(s, 3.4, 4.38, .95, .3, "$650", 13, RED, True, align=PP_ALIGN.RIGHT)
add_text(s, 1.12, 5.2, 1.2, .3, "Salary", 12, NAVY, True)
add_text(s, 3.55, 5.2, .9, .3, "+$2,500", 12, GREEN, True, align=PP_ALIGN.RIGHT)
add_text(s, 1.12, 5.55, 1.2, .3, "Rent", 12, NAVY, True)
add_text(s, 3.55, 5.55, .9, .3, "-$650", 12, RED, True, align=PP_ALIGN.RIGHT)
components = [("Header", "Page identity"), ("Balance", "Total signed amount"), ("IncomeExpenses", "Income and expense summary"), ("TransactionList", "Fetches and renders history"), ("Transaction", "Single item and delete action"), ("AddTransaction", "Form input and submission")]
for i, (head, body) in enumerate(components):
    x = 5.45 + (i % 2) * 3.55
    y = 1.65 + (i // 2) * 1.55
    add_card(s, x, y, 3.25, 1.25, head, body, TEAL)

# 7 State management
s = new_slide(); add_title(s, "State Management", "Context API and useReducer keep the UI synchronized", 7, TOTAL)
add_text(s, .85, 1.65, 5.3, .4, "Shared State", 21, NAVY, True)
add_card(s, .85, 2.15, 5.3, 1.25, "state.transactions", "Array of all transaction documents received from the API.", TEAL)
add_card(s, .85, 3.62, 5.3, 1.25, "state.error", "Stores API or validation errors for user feedback.", RED)
add_card(s, .85, 5.09, 5.3, 1.25, "state.loading", "Tracks initial transaction loading state.", ORANGE)
add_text(s, 6.55, 1.65, 5.5, .4, "Action Flow", 21, NAVY, True)
flow = [("User event", "submit or delete"), ("Axios request", "GET / POST / DELETE"), ("API response", "JSON transaction data"), ("dispatch()", "action + payload"), ("AppReducer", "updates state immutably"), ("React UI", "re-renders totals and list")]
for i, (head, sub) in enumerate(flow):
    y = 2.12 + i * .7
    add_rect(s, 6.6, y, 2.15, .5, fill=MINT, line="A7E4D9")
    add_text(s, 6.7, y + .1, 1.95, .25, head, 11, NAVY, True, align=PP_ALIGN.CENTER)
    add_text(s, 8.9, y + .1, 2.9, .25, sub, 11, GREY)
    if i < len(flow) - 1:
        add_connector(s, 7.67, y + .52, 7.67, y + .68)

# 8 Backend
s = new_slide(); add_title(s, "Backend Implementation", "Express routes expose three REST operations", 8, TOTAL)
api = [
    ("GET", "/api/v1/transactions", "Returns all transactions", GREEN),
    ("POST", "/api/v1/transactions", "Creates and validates a transaction", TEAL),
    ("DELETE", "/api/v1/transactions/:id", "Removes a transaction by MongoDB _id", RED),
]
for i, (method, path, desc, color) in enumerate(api):
    y = 1.75 + i * 1.15
    add_rect(s, .85, y, 11.55, .88)
    add_chip(s, 1.05, y + .22, method, fill=MINT if color != RED else "FCE7EA", color=color)
    add_text(s, 2.55, y + .19, 4.0, .28, path, 15, NAVY, True)
    add_text(s, 6.75, y + .19, 5.2, .28, desc, 13, GREY)
add_text(s, .85, 5.35, 11.5, .4, "Server Responsibilities", 21, NAVY, True)
add_bullets(s, .95, 5.82, 11.2, 1.0, ["Parse JSON request bodies with express.json()", "Log requests with Morgan in development mode", "Connect to MongoDB through Mongoose", "Serve the production React build when NODE_ENV is production"], 14)

# 9 Database
s = new_slide(); add_title(s, "Database and Data Model", "MongoDB stores simple, validated transaction documents", 9, TOTAL)
add_rect(s, .85, 1.7, 5.5, 3.45, fill=NAVY, line=NAVY)
add_rich_text(s, 1.1, 1.95, 5.0, 2.9, [
    {"text": "Transaction", "size": 22, "bold": True, "color": "67E8F9"},
    {"text": "text: String", "size": 17, "color": WHITE},
    {"text": "required · trimmed", "size": 12, "color": "A6B2C5"},
    {"text": "amount: Number", "size": 17, "color": WHITE},
    {"text": "required · + income / - expense", "size": 12, "color": "A6B2C5"},
    {"text": "createdAt: Date", "size": 17, "color": WHITE},
    {"text": "default: Date.now", "size": 12, "color": "A6B2C5"},
])
add_card(s, 6.75, 1.7, 5.55, 1.0, "Mongoose", "Adds schema structure, validation messages, and model methods.", TEAL)
add_card(s, 6.75, 2.95, 5.55, 1.0, "MongoDB", "Stores flexible JSON-like documents and generates _id values.", GREEN)
add_card(s, 6.75, 4.2, 5.55, 1.0, "Dotenv", "Loads MONGO_URI and environment settings securely from config.env.", ORANGE)
add_text(s, 6.75, 5.55, 5.45, .55, "Validation errors return HTTP 400; unexpected server failures return HTTP 500.", 14, GREY)

# 10 Data flow
s = new_slide(); add_title(s, "End-to-End Data Flow", "How one add operation updates the entire application", 10, TOTAL)
steps = [
    ("1", "User enters text and amount", "The form converts the amount to a number."),
    ("2", "GlobalState sends POST request", "Axios sends JSON to /api/v1/transactions."),
    ("3", "Express controller validates", "Mongoose checks text and amount."),
    ("4", "MongoDB saves document", "The database returns the saved transaction with _id."),
    ("5", "Reducer updates shared state", "The transaction is appended to the array."),
    ("6", "React refreshes dashboard", "History, balance, income, and expense update together."),
]
for i, (num, head, body) in enumerate(steps):
    y = 1.65 + i * .82
    circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(.9), Inches(y), Inches(.48), Inches(.48))
    circ.fill.solid(); circ.fill.fore_color.rgb = rgb(TEAL); circ.line.fill.background()
    add_text(s, .9, y + .08, .48, .2, num, 11, WHITE, True, align=PP_ALIGN.CENTER)
    add_text(s, 1.55, y, 4.25, .28, head, 15, NAVY, True)
    add_text(s, 5.8, y, 6.35, .38, body, 13, GREY)
add_text(s, .9, 6.65, 11.5, .35, "The same pattern is used for delete: API success first, local state removal second, UI recalculation automatically.", 14, TEAL, True)

# 11 UI/UX
s = new_slide(); add_title(s, "UI/UX Design", "The interface is designed for clarity, speed, and confidence", 11, TOTAL)
add_card(s, .85, 1.7, 3.65, 1.55, "Visual hierarchy", "Balance appears first, followed by income/expense summary, history, then form.", TEAL)
add_card(s, 4.85, 1.7, 3.65, 1.55, "Colour meaning", "Green communicates income; red communicates expense; labels and signs support accessibility.", GREEN)
add_card(s, 8.85, 1.7, 3.65, 1.55, "Direct feedback", "After adding or deleting, the dashboard changes immediately without page navigation.", ORANGE)
add_text(s, .85, 3.75, 11.5, .4, "UX Decisions", 22, NAVY, True)
add_bullets(s, .95, 4.28, 5.5, 1.7, ["Single-column layout reduces scanning effort", "Cards and borders create clear content grouping", "Signed amounts make calculations understandable", "Delete button is attached to the transaction it controls"], 14)
add_bullets(s, 6.6, 4.28, 5.5, 1.7, ["Future UX improvements: inline validation", "Deletion confirmation to prevent mistakes", "Loading and empty states for clearer feedback", "Accessible labels for icon-only controls"], 14)

# 12 Development setup
s = new_slide(); add_title(s, "Development and Deployment", "One command runs frontend and backend in development", 12, TOTAL)
add_rect(s, .85, 1.7, 5.35, 2.6, fill=NAVY, line=NAVY)
add_rich_text(s, 1.1, 1.95, 4.85, 2.05, [
    {"text": "# Install dependencies", "size": 13, "color": "A6B2C5"},
    {"text": "npm install", "size": 16, "bold": True, "color": WHITE},
    {"text": "cd client && npm install", "size": 16, "bold": True, "color": WHITE},
    {"text": "", "size": 10, "color": WHITE},
    {"text": "# Run both servers", "size": 13, "color": "A6B2C5"},
    {"text": "npm run dev", "size": 18, "bold": True, "color": "67E8F9"},
])
add_card(s, 6.6, 1.7, 5.65, 1.15, "Development Mode", "Concurrently starts Nodemon for Express and React Scripts for the client. React proxies API calls to localhost:5000.", TEAL)
add_card(s, 6.6, 3.1, 5.65, 1.15, "Production Mode", "React is built into client/build. Express serves the static files and returns index.html for client routes.", GREEN)
add_card(s, .85, 4.75, 11.4, 1.2, "Environment Variables", "The server reads PORT, NODE_ENV, and MONGO_URI from config/config.env through dotenv, keeping connection details outside source code.", ORANGE)

# 13 Demo and testing
s = new_slide(); add_title(s, "Live Demonstration Script", "A short scenario proves the complete stack", 13, TOTAL)
demo = [
    ("1", "Load dashboard", "TransactionList calls GET and renders stored data."),
    ("2", "Add salary +2,500", "Balance and income increase immediately."),
    ("3", "Add rent -650", "Expense appears as 650; balance becomes 1,850."),
    ("4", "Add groceries -75", "History and totals update without reload."),
    ("5", "Delete rent", "MongoDB removes the record; React filters state."),
]
for i, (num, head, body) in enumerate(demo):
    y = 1.65 + i * .85
    circ = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(.9), Inches(y), Inches(.48), Inches(.48))
    circ.fill.solid(); circ.fill.fore_color.rgb = rgb(ORANGE); circ.line.fill.background()
    add_text(s, .9, y + .08, .48, .2, num, 11, WHITE, True, align=PP_ALIGN.CENTER)
    add_text(s, 1.55, y, 3.7, .28, head, 15, NAVY, True)
    add_text(s, 5.25, y, 6.9, .38, body, 13, GREY)
add_rect(s, .85, 6.15, 11.55, .55, fill=MINT, line="A7E4D9")
add_text(s, 1.05, 6.28, 11.1, .25, "Presenter checkpoint: show browser UI, API request, MongoDB persistence, and instant recalculation.", 13, TEAL, True)

# 14 Conclusion
s = new_slide(); add_title(s, "Conclusion and Future Scope", "A complete full-stack foundation with room to grow", 14, TOTAL)
add_card(s, .85, 1.7, 3.65, 2.0, "Built", "React UI, Context state, Express REST API, Mongoose validation, MongoDB persistence, and production static serving.", GREEN)
add_card(s, 4.85, 1.7, 3.65, 2.0, "Demonstrated", "Create, read, delete, server-side persistence, client-side recalculation, and end-to-end request flow.", TEAL)
add_card(s, 8.85, 1.7, 3.65, 2.0, "Future Scope", "Authentication, per-user data, edit transactions, categories, charts, filters, pagination, and automated tests.", ORANGE)
add_text(s, .85, 4.35, 11.5, .65, "Key Takeaway", 26, NAVY, True)
add_text(s, .88, 5.0, 11.3, .85, "Expense Tracker shows how a user action can travel from a React component through an Express API into MongoDB—and return as an updated, meaningful dashboard.", 19, GREY)
add_text(s, .88, 6.18, 11.2, .45, "Presented at Brainware University", 17, TEAL, True)

prs.save(OUT)
print(f"Created {OUT} with {len(prs.slides)} slides")
