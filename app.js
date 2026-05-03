const express = require("express");
const cors = require("cors");
const { createServer } = require("http");
const { Server } = require("socket.io");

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

app.post("/print", (req, res) => {
  const { message } = req.body;

  console.log("Received message: ", message);
  console.log("Online printers: ", onlinePrinters);

  io.emit("print", message);

  res.status(200).json({ message: "Message received" });
});

httpServer.listen(3006, () => {
  console.log("Server running on port 3006");
});
