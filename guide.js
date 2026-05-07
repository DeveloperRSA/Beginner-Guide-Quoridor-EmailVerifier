const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageBreak
} = require('docx');
const fs = require('fs');

const BLUE  = "1E3A5F";
const LBLUE = "2E75B6";
const TEAL  = "006D77";
const GREEN = "1B6B3A";
const ORANGE= "C05621";
const GRAY  = "F2F4F7";
const DGRAY = "4A5568";
const WHITE = "FFFFFF";

const border = { style: BorderStyle.SINGLE, size: 1, color: "DDDDDD" };
const borders = { top: border, bottom: border, left: border, right: border };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, bold: true, size: 36, color: BLUE, font: "Arial" })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 100 },
    children: [new TextRun({ text, bold: true, size: 28, color: LBLUE, font: "Arial" })]
  });
}

function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, bold: true, size: 24, color: TEAL, font: "Arial" })]
  });
}

function para(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 80, after: 100 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: "222222", ...opts })]
  });
}

function note(text) {
  return new Paragraph({
    spacing: { before: 80, after: 100 },
    indent: { left: 360 },
    children: [
      new TextRun({ text: "💡 ", size: 22, font: "Arial" }),
      new TextRun({ text, size: 22, font: "Arial", color: "444444", italics: true })
    ]
  });
}

function warn(text) {
  return new Paragraph({
    spacing: { before: 80, after: 100 },
    indent: { left: 360 },
    children: [
      new TextRun({ text: "⚠️ ", size: 22, font: "Arial" }),
      new TextRun({ text, size: 22, font: "Arial", color: ORANGE, bold: true })
    ]
  });
}

function bullet(text, bold_part = null) {
  const runs = [];
  if (bold_part) {
    const idx = text.indexOf(bold_part);
    if (idx >= 0) {
      runs.push(new TextRun({ text: text.slice(0, idx), size: 22, font: "Arial", color: "222222" }));
      runs.push(new TextRun({ text: bold_part, size: 22, font: "Arial", bold: true, color: "222222" }));
      runs.push(new TextRun({ text: text.slice(idx + bold_part.length), size: 22, font: "Arial", color: "222222" }));
    } else {
      runs.push(new TextRun({ text, size: 22, font: "Arial", color: "222222" }));
    }
  } else {
    runs.push(new TextRun({ text, size: 22, font: "Arial", color: "222222" }));
  }
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children: runs
  });
}

function numbered(text) {
  return new Paragraph({
    numbering: { reference: "numbers", level: 0 },
    spacing: { before: 60, after: 60 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: "222222" })]
  });
}

function stepNumbered(num, title, desc) {
  return new Paragraph({
    spacing: { before: 100, after: 80 },
    children: [
      new TextRun({ text: `Step ${num}: `, size: 22, font: "Arial", bold: true, color: TEAL }),
      new TextRun({ text: title + " — ", size: 22, font: "Arial", bold: true, color: "111111" }),
      new TextRun({ text: desc, size: 22, font: "Arial", color: "333333" })
    ]
  });
}

function codeBlock(lines) {
  const paras = [];
  const codeLines = Array.isArray(lines) ? lines : [lines];
  codeLines.forEach(line => {
    paras.push(new Paragraph({
      spacing: { before: 0, after: 0 },
      indent: { left: 180 },
      children: [new TextRun({ text: line || " ", font: "Courier New", size: 18, color: "1A1A2E" })]
    }));
  });
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({
      children: [new TableCell({
        borders,
        width: { size: 9360, type: WidthType.DXA },
        shading: { fill: "F0F0F0", type: ShadingType.CLEAR },
        margins: { top: 120, bottom: 120, left: 240, right: 240 },
        children: paras
      })]
    })]
  });
}

function divider() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 1 } },
    children: [new TextRun({ text: "" })]
  });
}

function pageBreak() {
  return new Paragraph({
    children: [new PageBreak()]
  });
}

function sectionBanner(emoji, title, subtitle) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [new TableRow({
      children: [new TableCell({
        borders: {
          top: { style: BorderStyle.SINGLE, size: 6, color: LBLUE },
          bottom: { style: BorderStyle.SINGLE, size: 6, color: LBLUE },
          left: { style: BorderStyle.SINGLE, size: 6, color: LBLUE },
          right: { style: BorderStyle.SINGLE, size: 6, color: LBLUE }
        },
        width: { size: 9360, type: WidthType.DXA },
        shading: { fill: "EBF3FB", type: ShadingType.CLEAR },
        margins: { top: 160, bottom: 160, left: 300, right: 300 },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: `${emoji}  ${title}`, bold: true, size: 32, font: "Arial", color: BLUE })]
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text: subtitle, size: 20, font: "Arial", color: DGRAY })]
          })
        ]
      })]
    })]
  });
}

function techRow(label, value, color) {
  return new TableRow({
    children: [
      new TableCell({
        borders,
        width: { size: 2800, type: WidthType.DXA },
        shading: { fill: "EBF3FB", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 20, font: "Arial", color: BLUE })] })]
      }),
      new TableCell({
        borders,
        width: { size: 6560, type: WidthType.DXA },
        shading: { fill: WHITE, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: value, size: 20, font: "Arial", color: color || "333333" })] })]
      })
    ]
  });
}

// ─── DOCUMENT ────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 260 } } } }]
      },
      {
        reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 260 } } } }]
      }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: LBLUE },
        paragraph: { spacing: { before: 280, after: 100 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: TEAL },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [

      // ── COVER ──────────────────────────────────────────────────────────────
      new Paragraph({ spacing: { before: 1440 } , children: [new TextRun("")] }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "🚀  Build It Yourself", bold: true, size: 56, font: "Arial", color: BLUE })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 120 },
        children: [new TextRun({ text: "A Beginner's Step-by-Step Guide to Two Real Projects", size: 28, font: "Arial", color: DGRAY })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 60 },
        children: [new TextRun({ text: "Email Verifier  ·  Quoridor Game", size: 24, font: "Arial", color: TEAL, italics: true })]
      }),
      new Paragraph({ spacing: { before: 600 }, children: [new TextRun("")] }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Written for beginners who are just getting started with software development.", size: 20, font: "Arial", color: DGRAY, italics: true })]
      }),

      pageBreak(),

      // ── INTRO ──────────────────────────────────────────────────────────────
      h1("Before You Start — Important Concepts"),
      para("Before diving into either project, here are the key ideas you need to understand. Don't worry if they feel overwhelming at first — refer back to this page whenever something is unclear."),

      h2("What is a Frontend vs Backend?"),
      para("Almost every web app you use has two parts working together:"),
      bullet("Frontend (Client) — the part you see in your browser: buttons, forms, pages. This is built with HTML, CSS, and JavaScript (or a framework like Vue, Angular, or React)."),
      bullet("Backend (Server) — the invisible engine running on a computer somewhere. It stores data, runs business logic, and sends results back to the browser."),
      note("Think of a restaurant: the frontend is the dining room and menu you see. The backend is the kitchen where all the cooking happens."),

      h2("What is an API?"),
      para("An API (Application Programming Interface) is how the frontend and backend talk to each other. The frontend sends a request (e.g. 'give me all emails'), the backend processes it and sends back a response (e.g. a list of emails in JSON format)."),

      h2("What is a WebSocket?"),
      para("A normal HTTP request is like sending a letter — you send it, wait for a reply, and the connection is closed. A WebSocket is like a phone call — the connection stays open and both sides can send messages at any time. This is used for real-time features like live progress bars and multiplayer games."),

      h2("What is a Database?"),
      para("A database stores your app's data permanently. Even if the server restarts, the data is safe. In the Email Verifier, a MySQL database stores all the uploaded emails and their verification results."),

      h2("What is a Package Manager?"),
      para("A package manager lets you install open-source code that others have written, so you don't have to build everything from scratch."),
      bullet("npm — used for JavaScript/TypeScript projects (installs Node.js packages)"),
      bullet("pip — used for Python projects"),
      bullet("Gradle — used for Java projects"),

      divider(),

      // ════════════════════════════════════════════════════════════════════════
      // PROJECT 1: EMAIL VERIFIER
      // ════════════════════════════════════════════════════════════════════════
      pageBreak(),
      sectionBanner("📧", "Project 1: Email Verifier", "Go backend · Vue.js frontend · MySQL database"),
      new Paragraph({ spacing: { before: 160 }, children: [new TextRun("")] }),

      para("This app lets you upload a list of email addresses and verify whether each one actually exists. It checks syntax, DNS records, mail server responses, and more — all in real time with a live progress bar."),

      h2("Tech Stack"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 6560],
        rows: [
          techRow("Backend language", "Go (Golang)", GREEN),
          techRow("Frontend framework", "Vue 3 + TypeScript", TEAL),
          techRow("Database", "MySQL", ORANGE),
          techRow("Real-time", "WebSockets (custom Go implementation)", BLUE),
          techRow("HTTP router", "chi (Go package)", DGRAY),
        ]
      }),

      h2("Phase 1: Set Up Your Tools"),
      para("You need to install several tools before writing a single line of code. Do these steps in order."),

      h3("Install Go"),
      numbered("Go to https://go.dev/dl and download the installer for your operating system (Windows/Mac/Linux)."),
      numbered("Run the installer and follow the instructions."),
      numbered("Open a terminal (Command Prompt on Windows, Terminal on Mac/Linux) and type:"),
      codeBlock("go version"),
      numbered("You should see something like: go version go1.22.0. If you do, Go is installed correctly."),

      h3("Install Node.js and npm"),
      numbered("Go to https://nodejs.org and download the LTS version."),
      numbered("Install it and then verify in your terminal:"),
      codeBlock(["node --version", "npm --version"]),
      note("Node.js lets you run JavaScript outside the browser, and npm is its package manager."),

      h3("Install MySQL"),
      numbered("Go to https://dev.mysql.com/downloads/mysql and download MySQL Community Server."),
      numbered("During setup, set a root password — write it down, you'll need it!"),
      numbered("Also download MySQL Workbench (a visual tool for managing the database)."),

      h3("Install a Code Editor"),
      numbered("Download Visual Studio Code from https://code.visualstudio.com — it's free and beginner-friendly."),
      numbered("Install these extensions inside VS Code: Go (by Go Team at Google), Volar (for Vue), and ESLint."),

      divider(),

      h2("Phase 2: Build the Database"),
      para("The database needs to exist before the backend can connect to it. Open MySQL Workbench and follow these steps."),

      stepNumbered(1, "Create the database schema", "In MySQL Workbench, click the SQL+ icon and run:"),
      codeBlock(["CREATE DATABASE email_verifier;", "USE email_verifier;"]),

      stepNumbered(2, "Create the files table", "This stores each uploaded file of emails:"),
      codeBlock([
        "CREATE TABLE files (",
        "  file_id     INT AUTO_INCREMENT PRIMARY KEY,",
        "  file_name   VARCHAR(255) NOT NULL,",
        "  created_at  DATETIME DEFAULT NOW()",
        ");"
      ]),

      stepNumbered(3, "Create the emails table", "This stores every email address and its verification results:"),
      codeBlock([
        "CREATE TABLE emails (",
        "  email_id       INT AUTO_INCREMENT PRIMARY KEY,",
        "  file_id        INT,",
        "  email          VARCHAR(255),",
        "  is_verified    TINYINT DEFAULT 0,",
        "  is_deliverable VARCHAR(50),",
        "  reachable      VARCHAR(50),",
        "  is_disposable  TINYINT,",
        "  is_catch_all   TINYINT,",
        "  FOREIGN KEY (file_id) REFERENCES files(file_id)",
        ");"
      ]),

      stepNumbered(4, "Create auth.txt", "In the project's server folder, create a file called auth.txt with two lines:"),
      codeBlock(["your_mysql_username", "your_mysql_password"]),
      warn("Never commit auth.txt to GitHub! Add it to your .gitignore file."),

      divider(),

      h2("Phase 3: Build the Go Backend"),
      para("The backend is the brain of the app. Let's build it folder by folder."),

      h3("Step 1 — Set Up the Go Module"),
      para("A Go module is a project. In your terminal, navigate to where you want to create the server folder and run:"),
      codeBlock([
        "mkdir email-verifier && cd email-verifier",
        "mkdir server && cd server",
        "go mod init email-verifier/server"
      ]),
      note("go mod init creates a go.mod file that tracks your project's dependencies — like a shopping list for packages."),

      h3("Step 2 — Install Dependencies"),
      codeBlock([
        "go get github.com/go-chi/chi/v5",
        "go get github.com/AfterShip/email-verifier",
        "go get github.com/gorilla/websocket",
        "go get github.com/go-sql-driver/mysql"
      ]),

      h3("Step 3 — Create the Folder Structure"),
      codeBlock([
        "server/",
        "  main.go          ← Server entry point",
        "  dbconn/          ← Database connection",
        "    dbconn.go",
        "  db/              ← Database queries",
        "    db.go",
        "  schema/          ← Data structures",
        "    emails.go",
        "    files.go",
        "    proxy.go",
        "  verifier/        ← Core email checking logic",
        "    verifier.go",
        "    verifier_manager.go",
        "  socket/          ← WebSocket server",
        "    socket.go",
        "  webroutes/       ← HTTP API routes",
        "    setup.go",
        "    upload.go",
        "    verify.go",
        "  respond/         ← Standard API responses",
        "    respond.go"
      ]),

      h3("Step 4 — Build respond/respond.go (Start Here!)"),
      para("This is the simplest file and a great starting point. Every API response will use these helper functions:"),
      codeBlock([
        "package respond",
        "",
        "import (",
        "  \"encoding/json\"",
        "  \"net/http\"",
        ")",
        "",
        "type Response struct {",
        "  Err bool        `json:\"err\"`",
        "  Msg interface{} `json:\"msg\"`",
        "}",
        "",
        "func RespondErrMsg(w http.ResponseWriter, msg string, code int) {",
        "  w.Header().Set(\"Content-Type\", \"application/json\")",
        "  w.WriteHeader(code)",
        "  json.NewEncoder(w).Encode(Response{Err: true, Msg: msg})",
        "}",
        "",
        "func RespondSuccess(w http.ResponseWriter, msg interface{}) {",
        "  w.Header().Set(\"Content-Type\", \"application/json\")",
        "  json.NewEncoder(w).Encode(Response{Err: false, Msg: msg})",
        "}"
      ]),
      note("The backtick annotations like `json:\"err\"` tell Go how to convert the struct to JSON format."),

      h3("Step 5 — Build dbconn/dbconn.go"),
      para("This reads your credentials from auth.txt and creates the database connection:"),
      codeBlock([
        "package dbconn",
        "",
        "import (",
        "  \"database/sql\"",
        "  \"os\"",
        "  \"strings\"",
        "  _ \"github.com/go-sql-driver/mysql\"",
        ")",
        "",
        "func DbConn() (*sql.DB, error) {",
        "  data, _ := os.ReadFile(\"auth.txt\")",
        "  lines := strings.Split(string(data), \"\\n\")",
        "  user := strings.TrimSpace(lines[0])",
        "  pass := strings.TrimSpace(lines[1])",
        "",
        "  return sql.Open(\"mysql\", user+\":\"+pass+\"@tcp(127.0.0.1:3306)/email_verifier\")",
        "}"
      ]),

      h3("Step 6 — Build main.go"),
      para("This starts the web server and connects everything together:"),
      codeBlock([
        "package main",
        "",
        "import (",
        "  \"net/http\"",
        "  \"github.com/go-chi/chi/v5\"",
        "  \"email-verifier/server/dbconn\"",
        "  \"email-verifier/server/webroutes\"",
        ")",
        "",
        "func main() {",
        "  db, err := dbconn.DbConn()",
        "  if err != nil { panic(err) }",
        "",
        "  r := chi.NewRouter()",
        "",
        "  // Add CORS headers so the browser allows requests from Vue",
        "  r.Use(func(next http.Handler) http.Handler {",
        "    return http.HandlerFunc(func(w http.ResponseWriter, req *http.Request) {",
        "      w.Header().Set(\"Access-Control-Allow-Origin\", \"*\")",
        "      next.ServeHTTP(w, req)",
        "    })",
        "  })",
        "",
        "  webroutes.Setup(r, db)  // Register all API routes",
        "",
        "  http.ListenAndServe(\":8000\", r)",
        "}"
      ]),

      h3("Step 7 — Build the Verifier"),
      para("The verifier is the heart of the app. Here's the basic structure to build toward:"),
      codeBlock([
        "// verifier/verifier.go",
        "package verifier",
        "",
        "// States the verifier can be in",
        "const (",
        "  NOT_CREATED = iota  // 0 — hasn't started",
        "  CREATED             // 1 — ready",
        "  RUNNING             // 2 — checking emails",
        "  DONE                // 3 — finished",
        ")",
        "",
        "type Verifier struct {",
        "  FileId    int",
        "  State     int",
        "  BatchSize int",
        "}",
        "",
        "func (v *Verifier) Run() {",
        "  v.State = RUNNING",
        "  // Load emails from DB",
        "  // Split into batches",
        "  // For each batch, verify emails in parallel (goroutines)",
        "  // Save results back to DB",
        "  v.State = DONE",
        "}"
      ]),
      note("The keyword iota in Go automatically assigns sequential numbers (0, 1, 2, 3...) to constants. This is how the state machine is built."),

      divider(),

      h2("Phase 4: Build the Vue Frontend"),

      h3("Step 1 — Create the Vue Project"),
      codeBlock([
        "cd ..  # go back to the email-verifier folder",
        "npm create vue@latest client",
        "# Choose: TypeScript=Yes, Router=Yes, everything else=No",
        "cd client",
        "npm install",
        "npm run dev  # starts the dev server at http://localhost:5173"
      ]),

      h3("Step 2 — Install Extra Dependencies"),
      codeBlock("npm install axios"),
      note("Axios is a library that makes HTTP requests (calling your Go API) much simpler than using the built-in fetch."),

      h3("Step 3 — Create the Folder Structure"),
      codeBlock([
        "src/",
        "  main.ts              ← App entry point",
        "  App.vue              ← Root component",
        "  router.ts            ← Page navigation",
        "  types/               ← TypeScript type definitions",
        "    dbTypes.ts",
        "  views/               ← Full pages",
        "    Dashboard.vue",
        "  components/          ← Reusable pieces",
        "    verification/",
        "      verifier-input.vue",
        "      verifier-progress.vue",
        "      verifier-done.vue"
      ]),

      h3("Step 4 — Create Your First Component (verifier-input.vue)"),
      codeBlock([
        "<template>",
        "  <div>",
        "    <label>Batch size:</label>",
        "    <input v-model=\"batchSize\" type=\"number\" />",
        "    <button @click=\"startVerification\">Start</button>",
        "  </div>",
        "</template>",
        "",
        "<script setup lang=\"ts\">",
        "import { ref } from 'vue'",
        "",
        "const batchSize = ref(100)  // reactive variable",
        "",
        "function startVerification() {",
        "  console.log('Starting with batch size:', batchSize.value)",
        "}",
        "</script>"
      ]),
      note("v-model is Vue magic that automatically keeps the input field and the variable in sync. When the user types, the variable updates instantly."),

      h3("Step 5 — Connect to the Backend via WebSocket"),
      codeBlock([
        "// src/socket/socket.ts",
        "export class Socket {",
        "  private ws: WebSocket",
        "  private handlers: Record<string, Function[]> = {}",
        "",
        "  connect(url: string) {",
        "    this.ws = new WebSocket(url)",
        "    this.ws.onmessage = (event) => {",
        "      const data = JSON.parse(event.data)",
        "      const fns = this.handlers[data.event] || []",
        "      fns.forEach(fn => fn(data.payload))",
        "    }",
        "  }",
        "",
        "  on(event: string, callback: Function) {",
        "    this.handlers[event] = this.handlers[event] || []",
        "    this.handlers[event].push(callback)",
        "  }",
        "",
        "  emit(event: string, data: any) {",
        "    this.ws.send(JSON.stringify({ event, payload: data }))",
        "  }",
        "}"
      ]),

      divider(),

      h2("Phase 5: Run the Full App"),
      numbered("Start MySQL (it may already be running as a service)."),
      numbered("In one terminal window, start the Go server:"),
      codeBlock(["cd server", "go run main.go"]),
      numbered("In another terminal window, start the Vue dev server:"),
      codeBlock(["cd client", "npm run dev"]),
      numbered("Open your browser at http://localhost:5173 — the app should be running!"),

      divider(),
      h2("Phase 6: Things to Try Next"),
      bullet("Add user login with sessions"),
      bullet("Add a download button to export verified emails as CSV"),
      bullet("Add email charts/stats using a library like Chart.js"),
      bullet("Deploy the Go server to a VPS like DigitalOcean or Railway"),
      bullet("Deploy the Vue app to Netlify or Vercel (free!)"),

      // ════════════════════════════════════════════════════════════════════════
      // PROJECT 2: QUORIDOR
      // ════════════════════════════════════════════════════════════════════════
      pageBreak(),
      sectionBanner("🎮", "Project 2: Quoridor Game", "Java Spring Boot backend · Angular frontend · WebSockets"),
      new Paragraph({ spacing: { before: 160 }, children: [new TextRun("")] }),

      para("This is a full multiplayer version of the board game Quoridor. Players race to the other side of the board while placing walls to block each other. Supports both local play (same screen) and online play (over the internet)."),

      h2("Tech Stack"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 6560],
        rows: [
          techRow("Backend language", "Java 17+", ORANGE),
          techRow("Backend framework", "Spring Boot 3", GREEN),
          techRow("Frontend framework", "Angular 17 + TypeScript", BLUE),
          techRow("Real-time", "STOMP over WebSockets", TEAL),
          techRow("Build tool", "Gradle (backend) + npm (frontend)", DGRAY),
        ]
      }),

      h2("Phase 1: Set Up Your Tools"),

      h3("Install Java JDK"),
      numbered("Go to https://adoptium.net and download Java 17 (LTS)."),
      numbered("Run the installer, then verify:"),
      codeBlock("java --version"),
      note("The JDK (Java Development Kit) is what lets you write and run Java programs. Spring Boot requires Java 17 or newer."),

      h3("Install Node.js and npm"),
      para("Same as the Email Verifier — if you already did that, skip this."),
      codeBlock("node --version  # should show v18 or higher"),

      h3("Install Angular CLI"),
      codeBlock("npm install -g @angular/cli"),
      codeBlock("ng version  # verify it's installed"),
      note("The Angular CLI (Command Line Interface) is a tool that generates Angular projects and files for you, so you don't have to write boilerplate from scratch."),

      h3("Install IntelliJ IDEA (for Java)"),
      numbered("Download the free Community Edition from https://www.jetbrains.com/idea."),
      numbered("It has excellent built-in support for Java and Spring Boot."),
      note("You can also use VS Code with the Extension Pack for Java if you prefer."),

      divider(),

      h2("Phase 2: Understand the Board Representation"),
      para("Before writing code, understand the cleverest design decision in this project: the 17x17 grid."),
      para("A standard Quoridor board is 9x9 squares. But walls go BETWEEN squares. Instead of using a separate data structure for walls, the developer doubled the grid:"),
      codeBlock([
        "// A 9x9 board becomes 17x17 internally",
        "// Formula: (boardSize * 2) - 1",
        "// (9 * 2) - 1 = 17",
        "",
        "// Cell types:",
        "// Even row, even col  → a square where players stand (Path)",
        "// Odd row or odd col  → a wall slot (PlankPath or Plank)",
        "",
        "// Example (P = Path, W = Wall slot):",
        "// P W P W P",
        "// W W W W W",
        "// P W P W P",
        "// W W W W W",
        "// P W P W P"
      ]),
      note("This is called an implicit representation. You don't need a separate walls array — wall slots are built into the grid itself at odd indices."),

      divider(),

      h2("Phase 3: Build the Java Backend"),

      h3("Step 1 — Create the Spring Boot Project"),
      numbered("Go to https://start.spring.io"),
      numbered("Choose: Gradle, Java, Spring Boot 3, Jar packaging, Java 17."),
      numbered("Add this dependency: Spring WebSocket."),
      numbered("Click Generate, download the ZIP, and open it in IntelliJ."),

      h3("Step 2 — Create the Folder Structure"),
      codeBlock([
        "src/main/java/",
        "  game/",
        "    Board.java         ← 17x17 grid logic",
        "    GameState.java     ← Full game state + rules",
        "    Player.java        ← Player data",
        "    Coord.java         ← x,y coordinate helper",
        "    GameManager.java   ← Holds all active games",
        "    GameActions.java   ← Interface defining actions",
        "  lobby/",
        "    Lobby.java         ← A waiting room",
        "    LobbyManager.java  ← Manages all lobbies",
        "  server/",
        "    WebSocketConfig.java      ← STOMP setup",
        "    WebSocketEventListener.java ← Connect/disconnect events",
        "    controller/",
        "      GameController.java     ← Game actions via WebSocket",
        "      LobbyGameController.java ← Lobby actions",
        "  respond/",
        "    Response.java      ← Standard response wrapper"
      ]),

      h3("Step 3 — Build Coord.java (Start simple!)"),
      codeBlock([
        "package game;",
        "",
        "public class Coord {",
        "    public int x;",
        "    public int y;",
        "",
        "    public Coord(int y, int x) {",
        "        this.y = y;",
        "        this.x = x;",
        "    }",
        "}"
      ]),

      h3("Step 4 — Build Board.java"),
      codeBlock([
        "package game;",
        "",
        "public class Board {",
        "    public enum Entity { Path, PlankPath, Plank }",
        "    public enum Orient { H, V }",
        "",
        "    public Entity[][] board;",
        "    public int mid;",
        "",
        "    Board(int boardSize) {",
        "        int end = (boardSize * 2) - 1;",
        "        this.mid = boardSize - 1;",
        "        this.board = new Entity[end][end];",
        "",
        "        for (int i = 0; i < end; i++) {",
        "            for (int j = 0; j < end; j++) {",
        "                // Odd rows and odd cols are wall slots",
        "                if (i % 2 != 0 || j % 2 != 0) {",
        "                    board[i][j] = Entity.PlankPath;",
        "                } else {",
        "                    board[i][j] = Entity.Path;",
        "                }",
        "            }",
        "        }",
        "    }",
        "",
        "    boolean isYXInBounds(int y, int x) {",
        "        return (0 <= y && y < board.length) && (0 <= x && x < board[0].length);",
        "    }",
        "",
        "    boolean isYXPlank(int y, int x) {",
        "        return board[y][x] == Entity.Plank;",
        "    }",
        "}"
      ]),

      h3("Step 5 — Build the Key Game Logic in GameState.java"),
      para("The two most important methods are possibleMoves() and canPlacePlank(). Here's the concept in plain English before you code them:"),
      bullet("possibleMoves(y, x) — for each of the 4 directions, check if there's no wall in the way. If the path is clear and there's no other player, add it as a valid move. If there IS another player, try to jump over them. If you can't jump over (wall behind them), try diagonally."),
      bullet("canPlacePlank(y, x, orient) — temporarily place the wall, then use a path-finding algorithm (DFS) to check every player still has a path to their goal. If anyone is blocked, undo the wall and return false."),
      codeBlock([
        "// The DFS algorithm — finds if a path exists from (curY,curX) to end",
        "boolean dfs(int curY, int curX, Coord end, Set<String> visited) {",
        "    if (!board.isYXInBounds(curY, curX)) return false;",
        "    visited.add(curY + \"_\" + curX);  // Mark as visited to avoid loops",
        "",
        "    // Did we reach the goal row/col?",
        "    if (end.x == -1 && curY == end.y) return true;",
        "    if (end.y == -1 && curX == end.x) return true;",
        "",
        "    // Try all moves from here — recursion!",
        "    for (Coord next : possibleMoves(curY, curX)) {",
        "        if (!visited.contains(next.y + \"_\" + next.x)) {",
        "            if (dfs(next.y, next.x, end, visited)) return true;",
        "        }",
        "    }",
        "    return false;",
        "}"
      ]),
      note("Recursion means the function calls itself! DFS explores every possible path like going through a maze — it tries one path until it hits a dead end, then backtracks and tries another."),

      h3("Step 6 — Configure WebSocket (WebSocketConfig.java)"),
      codeBlock([
        "@Configuration",
        "@EnableWebSocketMessageBroker",
        "public class WebSocketConfig implements WebSocketMessageBrokerConfigurer {",
        "",
        "    @Override",
        "    public void configureMessageBroker(MessageBrokerRegistry config) {",
        "        config.setApplicationDestinationPrefixes(\"/app\");",
        "        config.enableSimpleBroker(\"/topic\", \"/game\", \"/lobby\");",
        "        config.setUserDestinationPrefix(\"/user\");",
        "    }",
        "",
        "    @Override",
        "    public void registerStompEndpoints(StompEndpointRegistry registry) {",
        "        registry.addEndpoint(\"/ws\").setAllowedOrigins(\"*\");",
        "    }",
        "}"
      ]),
      note("The @Configuration annotation tells Spring 'this class contains settings'. The @EnableWebSocketMessageBroker annotation turns on the WebSocket messaging system."),

      h3("Step 7 — Build the Game Controller"),
      para("Controllers handle messages coming from connected players. Here's the move-player handler:"),
      codeBlock([
        "@MessageMapping(\"/game/{gameId}/move-player\")",
        "public void movePlayer(@Payload Coord coord,",
        "                       @DestinationVariable String gameId,",
        "                       Principal principal) {",
        "    String sessionId = principal.getName();",
        "    GameState game = gameManager.getGameById(gameId);",
        "",
        "    // Security checks — reject invalid requests",
        "    if (game == null) { sendError(sessionId, \"Game not found\"); return; }",
        "    if (!game.isCurTurnBySessionId(sessionId)) { sendError(sessionId, \"Not your turn\"); return; }",
        "    if (!game.isMovePossible(coord.y, coord.x)) { sendError(sessionId, \"Invalid move\"); return; }",
        "",
        "    // Apply the move",
        "    game.movePlayerBySessionId(sessionId, coord.y, coord.x);",
        "    game.changeTurn();",
        "",
        "    // Broadcast the result to ALL players",
        "    for (Player p : game.players) {",
        "        messagingTemplate.convertAndSendToUser(p.sessionId, \"/game/move-player\", result);",
        "    }",
        "}"
      ]),

      h3("Step 8 — Run the Backend"),
      codeBlock(["cd server", "./gradlew bootRun"]),
      para("The server will start on port 8080. You should see 'Started Server Application' in the console."),

      divider(),

      h2("Phase 4: Build the Angular Frontend"),

      h3("Step 1 — Create the Angular Project"),
      codeBlock([
        "ng new client --style=less --routing=true",
        "cd client",
        "npm install @stomp/stompjs",
        "ng serve  # starts at http://localhost:4200"
      ]),
      note("LESS is like CSS but with extra features like variables and nesting. @stomp/stompjs is the library for connecting to the Java STOMP WebSocket server."),

      h3("Step 2 — Understand Angular's Structure"),
      para("Angular uses a component-based architecture. Each 'page' or 'widget' on the screen is a component with 3 files:"),
      bullet(".ts file — the logic (TypeScript class)"),
      bullet(".html file — the template (what you see)"),
      bullet(".less file — the styles (how it looks)"),

      h3("Step 3 — Generate Components with the CLI"),
      codeBlock([
        "ng generate component components/home",
        "ng generate component components/local/lobby",
        "ng generate component components/local/game",
        "ng generate component components/online/create-lobby",
        "ng generate component components/online/game",
        "ng generate component components/game"
      ]),

      h3("Step 4 — Build the Core Game Classes"),
      para("Create these TypeScript files in src/app/game/:"),
      codeBlock([
        "// board.ts — mirrors the Java Board class exactly",
        "export enum Entity { Path = 'Path', PlankPath = 'PlankPath', Plank = 'Plank' }",
        "export enum Orient { H = 'H', V = 'V' }",
        "",
        "export class Board {",
        "    board: Entity[][];",
        "    mid: number;",
        "",
        "    constructor(boardSize: number = 9) {",
        "        const end = (boardSize * 2) - 1;",
        "        this.mid = boardSize - 1;",
        "        this.board = [];",
        "        for (let i = 0; i < end; i++) {",
        "            const row: Entity[] = [];",
        "            for (let j = 0; j < end; j++) {",
        "                row.push((i % 2 !== 0 || j % 2 !== 0) ? Entity.PlankPath : Entity.Path);",
        "            }",
        "            this.board.push(row);",
        "        }",
        "    }",
        "}"
      ]),
      note("The frontend has its own copy of the game logic for two reasons: (1) to instantly show valid moves when a player clicks, and (2) to show feedback before the server confirms the move."),

      h3("Step 5 — Build the WebSocket Service"),
      codeBlock([
        "// websocket/websocket-service.ts",
        "@Injectable({ providedIn: 'root' })",
        "export class WebsocketService {",
        "    private client = new Client({",
        "        brokerURL: 'ws://localhost:8080/ws',",
        "        reconnectDelay: 0,",
        "    });",
        "",
        "    connected = signal(false);",
        "",
        "    connect(onConnect?: () => void) {",
        "        this.client.activate();",
        "        this.client.onConnect = () => {",
        "            this.connected.set(true);",
        "            if (onConnect) onConnect();",
        "        };",
        "    }",
        "",
        "    subscribe(topic: string, callback: (msg: string) => void) {",
        "        this.client.subscribe(topic, msg => callback(msg.body));",
        "    }",
        "",
        "    send(destination: string, body: any) {",
        "        this.client.publish({ destination, body: JSON.stringify(body) });",
        "    }",
        "}"
      ]),
      note("The @Injectable({ providedIn: 'root' }) decorator makes this a singleton — the same single instance is shared across the entire app. This is how Angular does dependency injection."),

      h3("Step 6 — Build the Game Board Template"),
      para("The game board HTML is generated dynamically by looping over the 17x17 board array:"),
      codeBlock([
        "<!-- game.html — simplified version -->",
        "<div id=\"board\">",
        "  @for (row of game.board.board; track $index; let rIdx = $index) {",
        "    <div class=\"row\">",
        "      @for (col of row; track $index; let cIdx = $index) {",
        "        <!-- Player squares (even row, even col) -->",
        "        @if (rIdx % 2 === 0 && cIdx % 2 === 0) {",
        "          <div class=\"move-cell\" [id]=\"toId(rIdx, cIdx)\">",
        "            <!-- Show player piece if someone is here -->",
        "          </div>",
        "        }",
        "        <!-- Wall slots -->",
        "        @else {",
        "          <div class=\"plank-cell\"",
        "               [ngClass]=\"{'plank-placed': col === Entity.Plank}\">",
        "          </div>",
        "        }",
        "      }",
        "    </div>",
        "  }",
        "</div>"
      ]),
      note("@for is Angular's built-in loop. [ngClass] dynamically adds/removes CSS classes based on conditions. This is how a placed wall turns visually dark on the board."),

      divider(),

      h2("Phase 5: Connect Frontend to Backend"),
      para("Now we need the two sides to talk to each other in a real online game."),

      stepNumbered(1, "Player opens online game page", "The Angular component connects to the WebSocket server."),
      codeBlock("this.wsService.connect(() => { this.joinGame(); });"),

      stepNumbered(2, "Player drags their piece", "On pointer-up, calculate the destination and send it to the server."),
      codeBlock("this.wsService.send(`/app/game/${this.gameId}/move-player`, { y: destRow, x: destCol });"),

      stepNumbered(3, "Server validates and broadcasts", "Java checks if the move is legal and sends the result to everyone."),
      codeBlock("messagingTemplate.convertAndSendToUser(p.sessionId, \"/game/move-player\", result);"),

      stepNumbered(4, "All players update their boards", "Angular receives the message and updates the board state."),
      codeBlock([
        "this.wsService.subscribe(`/user/game/move-player`, (msg) => {",
        "  const res = JSON.parse(msg);",
        "  if (!res.err) {",
        "    this.game.movePlayerById(res.msg.playerId, res.msg.coord.y, res.msg.coord.x);",
        "    this.game.updatePlayerPosHash();",
        "  }",
        "});"
      ]),

      divider(),

      h2("Phase 6: Test Your Game Logic"),
      para("The project includes unit tests for the game logic. Here's how to write your own:"),
      codeBlock([
        "// game.spec.ts — a test file",
        "describe('Board wall blocking', () => {",
        "  let game: GameState;",
        "",
        "  beforeEach(() => {",
        "    // Fresh game before every test",
        "    game = new GameState;",
        "    game.initPlayers([new Player('p1', 'Alice', '#00ff00')]);",
        "    game.curPlayerIdx.set(0);",
        "  });",
        "",
        "  it('wall blocks movement correctly', () => {",
        "    game.board.placePlank(5, 4, Orient.H);  // place a wall",
        "    const moves = game.possibleMoves(6, 4); // check moves near it",
        "    // The square above the wall should NOT be reachable",
        "    const blocked = moves.find(m => m.y === 4 && m.x === 4);",
        "    expect(blocked).toBeUndefined();",
        "  });",
        "});"
      ]),
      codeBlock("ng test  # runs all tests and shows pass/fail"),

      divider(),

      h2("Phase 7: Things to Try Next"),
      bullet("Add an AI opponent that makes random (or smart!) moves"),
      bullet("Add a timer per turn — if you run out of time, your turn is skipped"),
      bullet("Add a chat box using the same WebSocket connection"),
      bullet("Add sound effects when walls are placed"),
      bullet("Add a game history replay feature"),
      bullet("Deploy the Spring Boot server to Railway or Heroku"),

      // ── FINAL TIPS ─────────────────────────────────────────────────────────
      pageBreak(),
      sectionBanner("🌟", "Final Tips for Beginners", "How to learn and grow as a developer"),
      new Paragraph({ spacing: { before: 160 }, children: [new TextRun("")] }),

      h2("The Golden Rule: Build, Break, Fix"),
      para("The fastest way to learn is to get the code running first, then change one thing, break it, and figure out why. Don't just read code — run it, modify it, and see what happens."),

      h2("Use Git from Day 1"),
      codeBlock([
        "git init                    # Start tracking your project",
        "git add .                   # Stage all changes",
        "git commit -m 'First commit' # Save a snapshot",
        "git log                     # See your history"
      ]),
      note("Git lets you take snapshots of your code. If you break something, you can always go back to a working state. This is the safety net every developer relies on."),

      h2("How to Debug When Things Go Wrong"),
      bullet("Read the error message carefully — it usually tells you the exact file and line number."),
      bullet("Add console.log() (JavaScript) or fmt.Println() (Go) or System.out.println() (Java) to print values and see what's happening."),
      bullet("Google the error message — almost every error you'll ever see has been answered on StackOverflow."),
      bullet("Use the browser's DevTools (press F12) to see network requests and JavaScript errors."),

      h2("Learning Resources"),
      bullet("Go language tour: https://go.dev/tour — interactive and free"),
      bullet("Vue.js official docs: https://vuejs.org/guide — best beginner docs in the frontend world"),
      bullet("Angular tutorial: https://angular.dev/tutorials — official step-by-step guide"),
      bullet("Java Spring Boot: https://spring.io/guides — official guides for every use case"),
      bullet("freeCodeCamp: https://www.freecodecamp.org — free courses on everything"),

      h2("You've Got This! 💪"),
      para("Both of these are real, working projects used by real people. You don't need to understand every single line on day one. Start small: get the project running, change a button colour, add a console.log, break something and fix it. That's how every developer in the world learned."),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 240, after: 0 },
        children: [new TextRun({ text: "Happy coding! 🚀", bold: true, size: 28, font: "Arial", color: TEAL })]
      }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('./Build_It_Yourself_Guide.docx', buffer);
  console.log('Done!');
}).catch(err => { console.error(err); process.exit(1); });