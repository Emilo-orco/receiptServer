const express = require("express");
const cors = require("cors");
const { createServer } = require("http");
const { Server } = require("socket.io");
const env = require("dotenv").config();
const { ImapFlow } = require("imapflow");
const {simpleParser} = require("mailparser");
const { ConfidentialClientApplication } = require("@azure/msal-node");
const axios = require("axios");
const { htmlToText } = require('html-to-text');

const msalConfig = {
  auth: {
    clientId: process.env.MS_CLIENT_ID,
    authority: `https://login.microsoftonline.com/${process.env.MS_TENANT_ID}`,
    clientSecret: process.env.MS_CLIENT_SECRET,
  },
};

const cca = new ConfidentialClientApplication(msalConfig);
let microsoftAccount = {
  accessToken: null,
  refreshToken: null,
  expiresAt: null,
};

let microsoftWatcherStarted = false;

const app = express();
const httpServer = createServer(app);
const io = new Server(httpServer, {
  cors: {
    origin: "*",
  },
});

app.use(express.json());
app.use(
  cors({
    origin: "*",
    methods: ["GET", "POST", "OPTIONS"],
    allowedHeaders: ["Content-Type"],
  }),
);

const WHITELIST = ["@","@ram.ac.uk"];

const MAIL_ACCOUNTS = [
  {
    name: "Gmail",
    host: "imap.gmail.com",
    port: 993,
    secure: true,
    auth: {
      user: process.env.GMAIL_USER,
      pass: process.env.GMAIL_APP_PASS,
    },
  },
]

const promptBuilder = (context) => {
  return `You are an email processing engine for a physical ticket printing system.

Your output is parsed by software and may trigger a real printer.

INPUT EMAIL:
From: ${context.from}
Subject: ${context.subject}
Date: ${context.date}
Body: ${context.body}

TASK:
Analyze the email and extract structured information.

IMPORTANT PRINT RULE:
Set "print" to false if category is "spam" or "promotional".
Set "print" to true for all other categories.

RULES:
- Extremely concise.
- Short sentences.
- No markdown.
- No explanations.
- No extra text.

OUTPUT MUST BE VALID JSON ONLY.

FIELDS (all required):
- summary: max 2 short sentences
- intent: 1 short phrase
- urgency: low | normal | high | critical
- requires_action: boolean
- actions: max 3 short strings
- category: promotional | personal | administrative | academic | work-related | spam
- tone: neutral | positive | negative | angry | stressed | urgent
- print: boolean
- confidence: number 0 to 1

THERMAL PRINTER RULE:
Keep text compact. Avoid long sentences.

CRITICAL OUTPUT RULE:
Return ONLY JSON.
No comments.
No markdown.
No text before or after JSON.
If output is not valid JSON, the system fails.`
}

/* Printer stuff here, printer in itializing etc etc */

const onlinePrinters = [];

io.on("connection", (socket) => {
  console.log("Printer connected : ", socket.id);

  onlinePrinters.push(socket.id);

  socket.on("disconnect", () => {
    console.log("Printer disconnected");
  });
});

io.on("disconnect", () => {
  const index = onlinePrinters.indexOf(socket.id);
  if (index !== -1) onlinePrinters.splice(index, 1);
});

function cleanHtmlIfNeeded(content) {
  if (!content) return "";

  const looksLikeHtml = /<\/?[a-z][\s\S]*>/i.test(content);

  if (looksLikeHtml) {
    return htmlToText(content, {
      wordwrap: false,
      selectors: [
        { selector: "a", options: { ignoreHref: true } },
        { selector: "img", format: "skip" }
      ]
    });
  }

  return content;
}

/* -------------------------------------------------- */

app.post("/print", (req, res) => {
  const { message } = req.body;

  sendToPrinter(message);

  res.status(200).json({ message: "Message received" });
});

const sendToPrinter = payload => {
   if (onlinePrinters.length === 0) {
    console.warn("⚠️  Aucune imprimante connectée");
    return;
  }
  io.emit("print", payload);
  console.log("🖨️  Envoi à l'imprimante:", payload);
}

/* Email stuff here */

app.get("/auth/microsoft", async (req, res) => {
  const authCodeUrlParameters = {
    scopes: ["User.Read", "Mail.Read", "offline_access"],
    redirectUri: process.env.MS_REDIRECT_URI,
  };

  const authUrl = await cca.getAuthCodeUrl(authCodeUrlParameters);
  res.redirect(authUrl);
});


app.get("/auth/microsoft/callback", async (req, res) => {
  const tokenRequest = {
    code: req.query.code,
    scopes: ["User.Read", "Mail.Read", "offline_access"],
    redirectUri: process.env.MS_REDIRECT_URI,
  };

  try {
    const response = await cca.acquireTokenByCode(tokenRequest);

    microsoftAccount.accessToken = response.accessToken;
    microsoftAccount.refreshToken = response.refreshToken;
    microsoftAccount.expiresAt = Date.now() + (response.expiresIn * 1000);

    console.log("✅ Microsoft account connected");

    startMicrosoftWatcher(); // 🔥 on démarre le watcher

    res.send("Microsoft connected successfully.");
  } catch (err) {
    console.error(err);
    res.send("Erreur auth");
  }
});

let lastMessageId = null;

async function startMicrosoftWatcher() {
  if (microsoftWatcherStarted) return;
  microsoftWatcherStarted = true;

  console.log("👀 Watching Microsoft mailbox...");

  setInterval(async () => {
    try {
      // Refresh si expiré
      if (Date.now() > microsoftAccount.expiresAt - 60000) {
        await refreshMicrosoftToken();
      }

      const response = await axios.get(
        "https://graph.microsoft.com/v1.0/me/messages?$top=1&$orderby=receivedDateTime desc",
        {
          headers: {
            Authorization: `Bearer ${microsoftAccount.accessToken}`,
          },
        }
      );

      const messages = response.data.value;
      if (!messages.length) return;

      const message = messages[0];

      if (message.id === lastMessageId) return;

      lastMessageId = message.id;

      const from = message.from?.emailAddress?.address || "";

      console.log("📬 Nouveau mail Microsoft de:", from);

      if (!isWhitelisted(from)) {
        console.log("   ↳ Ignoré (pas whitelist)");
        return;
      }

      const mailContent = {
        from,
        subject: message.subject || "(sans sujet)",
        body: cleanHtmlIfNeeded(message.body?.content || "")
  .replace(/\s+/g, " ")
  .trim()
  .slice(0, 5000),
        date: message.receivedDateTime,
      };

      const analysis = await analyzeWithLLM(mailContent);

      if (analysis) {
        sendToPrinter({ tiket_type: "mail", tiket: analysis });
      }

    } catch (err) {
      console.error("❌ Microsoft watcher error:", err.message);
    }
  }, 30000); // toutes les 30 secondes
}

async function refreshMicrosoftToken() {
  if (!microsoftAccount.refreshToken) return;

  const tokenRequest = {
    refreshToken: microsoftAccount.refreshToken,
    scopes: ["User.Read", "Mail.Read", "offline_access"],
  };

  const response = await cca.acquireTokenByRefreshToken(tokenRequest);

  microsoftAccount.accessToken = response.accessToken;
  microsoftAccount.refreshToken = response.refreshToken;
  microsoftAccount.expiresAt = Date.now() + (response.expiresIn * 1000);

  console.log("🔄 Token Microsoft rafraîchi");
}

function isWhitelisted(from) {
  if (!from) return false;
  return WHITELIST.some((addr) => from.toLowerCase().includes(addr.toLowerCase()));
}

const extractMailContent = async (rawSource) => {
  const parsed = await simpleParser(rawSource);
  return {
    from: parsed.from?.text || "",
    subject: parsed.subject || "(sans sujet)",
    // Priorité au texte brut, sinon on strip le HTML basiquement
    body: parsed.text
      ? parsed.text.slice(0, 10000)
      : (parsed.html || "").replace(/<[^>]+>/g, " ").slice(0, 10000),
    date: parsed.date || new Date(),
  };
}

async function analyzeWithLLM(mailContent) {
  console.log("   ↳ Envoi du mail au LLM pour analyse...");

  // Building the ptn de prompt de merde
  const prompt = promptBuilder(mailContent);
  console.log("   ↳ Prompt : ", prompt);

  // Envoyer en socket.io au HP Prodesk pour analyse (ou à un endpoint local qui fait l'interface avec le LLM)


  /* console.log("Contexte mdrr : ", mailContent)
  return {
    sender: mailContent.from,
    subject: mailContent.subject,
    body: mailContent.body,
    summary: "Ceci est un résumé simulé du mail.",
    urgency: "normale",
    actions: ["Répondre", "Archiver"],
  } */
  /* try {
    const res = await fetch(`${HP_PRODESK_URL}/analyze-mail`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(mailContent),
    });
    if (!res.ok) throw new Error(`HP répondu ${res.status}`);
    return await res.json();
  } catch (err) {
    console.error("❌ Erreur LLM:", err.message);
    // Fallback : on imprime quand même sans analyse
    return {
      expediteur: mailContent.from,
      sujet: mailContent.subject,
      resume: "Analyse LLM indisponible",
      urgence: "normale",
      actions: [],
    };
  } */
}

const handleNewEmail = async (accountName, client) => {
  console.log(`📬 Nouveau mail détecté sur ${accountName}`);
  const lock = await client.getMailboxLock("INBOX");

   try {
    // Fetch le dernier message (*)
    const msg = await client.fetchOne(client.mailbox.exists, { envelope: true, source: true });
    if (!msg) return;

    const from = msg.envelope?.from?.[0]?.address || "";
    console.log(`📬 [${accountName}] Nouveau mail de: ${from}`);

    if (!isWhitelisted(from)) {
      console.log(`   ↳ Ignoré (pas dans la whitelist)`);
      return;
    }

    // Extraire le contenu du mail pour envoyer au LLM
    const mailContent = await extractMailContent(msg.source);
    console.log(`   ↳ Whitelisté ✓ — Contexte pris en compte, suivi envoi au LLM...`);

    // Envoyer le mail au LLM pour analyse
    const analysis = await analyzeWithLLM(mailContent);

    if (analysis) {
      sendToPrinter({ tiket_type: "mail", tiket: analysis });
    }
  } finally {
    lock.release();
  }
}

const watchAccount = account => {
  console.log("This is the account to watch : ", account)

  const client = new ImapFlow({
    host: account.host,
    port: account.port,
    secure: account.secure,
    auth: account.auth,
    logger: false
  })

  const connect = async () => {
    try {
      await client.connect();
      console.log(`✅  Connecté à ${account.name}`);

      await client.mailboxOpen("INBOX");

      // IDLE : le serveur mail pousse les nouveaux mails, pas de polling
      client.on('exists', async () => {
        await handleNewEmail(account.name, client);
      });

      // Pour maintenir la connection j'imagine
      await client.idle();
    } catch (err) {
      console.error("❌  Erreur IMAP", err);
      console.log("Retrying dans 30 secondi...")
      setTimeout(connect, 30000);
    }
  }

  client.on('erro', err => {
    console.error("❌  Erreur client", err);
  })

  connect();
}


httpServer.listen(3003, () => {
  console.log("Server running on port 3003");

  for(const account of MAIL_ACCOUNTS) {
    if (!account.auth.user || !account.auth.pass) {
      console.warn(`⚠️  [${account.name}] Pas de credentials — compte ignoré`);
      continue;
    }
    watchAccount(account);
  }
});
