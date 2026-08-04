const express = require('express');
const { Telegraf } = require('telegraf');

const app = express();
const bot = new Telegraf(process.env.BOT_TOKEN);

app.use(express.json());

// Bot Handlers
bot.start((ctx) => ctx.reply("👋 Hello! My bot is live on Vercel 24/7!"));
bot.on("text", (ctx) => ctx.reply(`You said: ${ctx.message.text}`));

// Webhook Route
app.post('/api/index', (req, res) => {
  bot.handleUpdate(req.body, res);
});

app.get('/', (req, res) => res.send('Bot status: Active'));

module.exports = app;