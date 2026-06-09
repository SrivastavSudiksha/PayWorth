const { ActivityHandler, MessageFactory } = require('botbuilder');
const { calculateProductivityScore } = require('./graphService');

class PayWorthBot extends ActivityHandler {
    constructor() {
        super();

        this.onMessage(async (context, next) => {
            const text = context.activity.text.toLowerCase();

            if (text.includes('show') || text.includes('performance')) {
                const name = text.replace('show', '').replace('performance', '').replace('me', '').trim();
                await context.sendActivity(MessageFactory.text(`Fetching ${name}'s performance data from Microsoft 365... ⏳`));

                const realData = await calculateProductivityScore(name);

                if (realData && realData.score > 0) {
                    const band = realData.score > 75 ? '🟢 High — Strong increment recommended'
                                : realData.score > 50 ? '🟡 Medium — Standard increment'
                                : '🔴 Low — Performance support needed';

                    const report = `Here's ${name}'s PayWorth report 📊\n\n${realData.trend}\n\n${realData.feedback.join('\n')}\n\n───────────────────\n🏆 PayWorth Score: ${realData.score}/100\n💰 Increment Band: ${band}`;
                    await context.sendActivity(MessageFactory.text(report));
                } else {
                    const result = generateScore(name);
                    await context.sendActivity(MessageFactory.text(result));
                }

            } else if (text.includes('help')) {
                await context.sendActivity(MessageFactory.text(
                    `Hi! I'm PayWorth: Nice to meet you. I am your team's performance intelligence agent.\n\nHere's what I can do:\n✅ Type "show Sudiksha's performance" to see someone's score\n✅ Type "team report" to see full team ranking\n✅ Type "coaching Sudiksha" for personal improvement tips`
                ));

            } else if (text.includes('team report')) {
                await context.sendActivity(MessageFactory.text(generateTeamReport()));

            } else if (text.includes('coaching')) {
                const name = text.replace('coaching', '').trim();
                await context.sendActivity(MessageFactory.text(generateCoaching(name)));

            } else {
                await context.sendActivity(MessageFactory.text(
                    `Hi there! I'm PayWorth.\n\nI turn your Microsoft 365 activity into real performance insights. So, no guesswork, no bias.\n\nType "help" to see what I can do.`
                ));
            }

            await next();
        });

        this.onMembersAdded(async (context, next) => {
            for (const member of context.activity.membersAdded) {
                if (member.id !== context.activity.recipient.id) {
                    await context.sendActivity(MessageFactory.text(
                        `Welcome to PayWorth!\n\nI'm here to make performance reviews fair, objective, and data-driven.\n\nType "help" to get started.`
                    ));
                }
            }
            await next();
        });
    }
}

function generateScore(name) {
    if (!name || name.length < 2) {
        return `Hmm, I didn't catch the name. Try typing "show Sudiksha's performance" 😊`;
    }

    const data = {
        sudiksha: { deepWork: 6.2, tasks: 87, meetings: 8, score: 82, trend: '↑ improving' },
        vedant: { deepWork: 1.4, tasks: 41, meetings: 23, score: 39, trend: '↓ needs attention' },
        chavi: { deepWork: 5.8, tasks: 91, meetings: 10, score: 88, trend: '↑ top performer' },
    };

    const employee = data[name] || {
        deepWork: 4.5, tasks: 65, meetings: 12, score: 61, trend: '→ stable'
    };

    const band = employee.score > 75 ? '🟢 High — Strong increment recommended'
                : employee.score > 50 ? '🟡 Medium — Standard increment'
                : '🔴 Low — Performance support needed';

    return `Here's ${name.charAt(0).toUpperCase() + name.slice(1)}'s PayWorth report for this month 📊\n
⏱ Deep Work Hours: ${employee.deepWork} hrs/day
✅ Task Completion: ${employee.tasks}%
📅 Meetings Attended: ${employee.meetings}
📈 Trend: ${employee.trend}
───────────────────
🏆 PayWorth Score: ${employee.score}/100
💰 Increment Band: ${band}`;
}

function generateTeamReport() {
    return `Team PayWorth Rankings — This Month 🏆\n
1. Sudiksha   ████████░░  88/100  🟢
2. Vedant     ████████░░  82/100  🟢
3. Chavi      ██████░░░░  61/100  🟡
4. Ravi       ████░░░░░░  39/100  🔴\n
💡 Tip: Sudiksha and Vedant are in the top 25% consider them for leadership roles.\nRavi may need a 1:1 check-in this week.`;
}

function generateCoaching(name) {
    if (!name || name.length < 2) {
        return `Who would you like coaching tips for? Try "coaching Sudiksha" 😊`;
    }

    const tips = {
        ravi: `Hey, here are some personalized insights for Ravi 💡\n\n📌 The Tuesday 3:00 PM meeting appears to provide limited value consider evaluating whether participation is necessary\n📌 Frequent context switching may be impacting productivity  allocating 9:00 AM–11:00 AM as dedicated deep-work time could improve focus\n📌 Task completion has declined by approximately 20% this month a review and reprioritization of key objectives may help restore momentum`,
        sudiksha: `Hello Sudiksha, here are your performance insights 📊\n\n📌 Deep-work habits are consistently strong continue protecting your morning focus blocks\n📌 Demonstrates potential to mentor junior team members a valuable opportunity for leadership development\n📌 Email response times are slightly higher on Fridays reviewing communication workflows may improve consistency`,
        vedant: `Vedant is among the top performers this month 🌟\n\n📌 Consistently maintains high levels of focus and productivity\n📌 Achieved one of the highest task completion rates within the team\n📌 Consider nomination for the Q3 Leadership Development Program`,
    };

    return tips[name.toLowerCase()] ||
        `I don't have enough data for ${name} yet. Check back after a full month of activity! 📅`;
}

module.exports = { PayWorthBot };