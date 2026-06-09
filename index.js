const express = require('express');
const { BotFrameworkAdapter } = require('botbuilder');
const { PayWorthBot } = require('./bot');
const port = process.env.PORT || 3978;
require('dotenv').config();

const app = express();
app.use(express.json());

const adapter = new BotFrameworkAdapter({
    appId: process.env.MicrosoftAppId,
    appPassword: process.env.MicrosoftAppPassword
});

adapter.onTurnError = async (context, error) => {
    console.error('Bot error:', error);
    await context.sendActivity('Something went wrong. Please try again.');
};

const bot = new PayWorthBot();

app.post('/api/messages', async (req, res) => {
    adapter.processActivity(req, res, async (context) => {
        await bot.run(context);
    });
});

app.listen(port, () => {
    console.log(`Hey! PayWorth bot is running on port ${port}`);
});