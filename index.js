const express = require('express');
const {BotFrameworkAdapter} = require('botbuilder');
const port = process.env.PORT || 3978;
const{PayWorthBot} = require('./bot');
require('dotenv').config();

const app = express();
app.use(express.json());

const adapter = new BotFrameworkAdapter({
    appId: process.env.MicrosoftAppId,
    appPassword: process.env.MicrosoftAppPassword
});

const bot = new PayWorthBot();

app.post('/api/messages', async (req, res) => {
    adapter.processActivity(req, res, async (context) => {
        await bot.run(context);
    }
    );
}
);

app.listen(port,() => {
    console.log(`Now, PayWorth bot is running on port 3978`);

})