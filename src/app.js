const express = require("express");
const fs = require("fs");
const https = require("https");
const path = require("path");
const send = require("send");
const cors = require("cors");

const app = express();

// Load SSL certificate (Check both file-based and env-based)
let sslOptions = {};
if (process.env.SSL_KEY_FILE && process.env.SSL_CRT_FILE) {
  sslOptions = {
    key: fs.readFileSync(process.env.SSL_KEY_FILE),
    cert: fs.readFileSync(process.env.SSL_CRT_FILE),
  };
} else if (fs.existsSync("server.key") && fs.existsSync("server.cert")) {
  sslOptions = {
    key: fs.readFileSync("server.key"),
    cert: fs.readFileSync("server.cert"),
  };
}

// Enable CORS for all routes
app.use(cors({
  origin: ['https://localhost:53000', 'https://teams.microsoft.com', 'https://*.teams.microsoft.com'],
  methods: ['GET', 'POST', 'PUT', 'DELETE'],
  credentials: true
}));

// Set Content Security Policy
app.use((req, res, next) => {
  res.setHeader(
    "Content-Security-Policy",
    "frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com; " +
    "script-src 'self' 'unsafe-inline' 'unsafe-eval' https://statics.teams.cdn.office.net; " +
    "style-src 'self' 'unsafe-inline' https://statics.teams.cdn.office.net; " +
    "connect-src 'self' https://teams.microsoft.com https://*.teams.microsoft.com;"
  );
  next();
});

// Middleware to parse JSON
app.use(express.json());
app.use("/static", express.static(path.join(__dirname, "static")));

// Add tree.json to static assets
app.get("/tree.json", (req, res) => {
  res.sendFile(path.join(__dirname, "tree.json"));
});

// Setup home page
app.get("/", (req, res) => {
  send(req, path.join(__dirname, "views", "hello.html")).pipe(res);
});

// Setup the chat tab
app.get("/tab", (req, res) => {
  send(req, path.join(__dirname, "views", "chat-tab.html")).pipe(res);
});

// API endpoint to get messages based on tree.json
app.get('/api/messages', (req, res) => {
  try {
    // Read tree.json synchronously
    const treeDataRaw = fs.readFileSync(path.join(__dirname, 'tree.json'), 'utf8');
    const treeData = JSON.parse(treeDataRaw);

    // Extract IFCSLAB and IFCCOLUMN child nodes
    const messages = [];

    if (treeData.IFCSLAB) {
      treeData.IFCSLAB.forEach(element => {
        messages.push({
          id: element, 
          sender: "System", 
          text: `IFCSLAB ${element} status update`,
          status: "Unknown", 
          element: element
        });
      });
    }

    if (treeData.IFCCOLUMN) {
      treeData.IFCCOLUMN.forEach(element => {
        messages.push({
          id: element, 
          sender: "System", 
          text: `IFCCOLUMN ${element} status update`,
          status: "Unknown", 
          element: element
        });
      });
    }

    res.json({
      messages: messages,
      treeData: treeData
    });
  } catch (error) {
    console.error('Error in /api/messages:', error);
    res.status(500).json({ error: 'Failed to retrieve messages' });
  }
});

// Create HTTP/HTTPS server
const port = process.env.PORT || 3333;

if (sslOptions.key && sslOptions.cert) {
  https.createServer(sslOptions, app).listen(port, () => {
    console.log(`✅ Secure server running at https://localhost:${port}`);
  });
} else {
  app.listen(port, () => {
    console.log(`⚠ Running on HTTP. Consider setting up HTTPS.`);
  });
}
