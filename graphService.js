const axios = require('axios');

async function getAccessToken() {
    const url = `https://login.microsoftonline.com/${process.env.GRAPH_TENANT_ID}/oauth2/v2.0/token`;

    const params = new URLSearchParams();
    params.append('client_id', process.env.GRAPH_CLIENT_ID);
    params.append('client_secret', process.env.GRAPH_CLIENT_SECRET);
    params.append('scope', 'https://graph.microsoft.com/.default');
    params.append('grant_type', 'client_credentials');

    const response = await axios.post(url, params);
    return response.data.access_token;
}

async function getUserMeetings(userId) {
    const token = await getAccessToken();
    const response = await axios.get(
        `https://graph.microsoft.com/v1.0/users/${userId}/calendar/events`,
        { headers: { Authorization: `Bearer ${token}` } }
    );
    return response.data.value;
}

async function getUserTasks(userId) {
    const token = await getAccessToken();
    const response = await axios.get(
        `https://graph.microsoft.com/v1.0/users/${userId}/todo/lists`,
        { headers: { Authorization: `Bearer ${token}` } }
    );
    return response.data.value;
}

async function getUserEmails(userId) {
    const token = await getAccessToken();
    const response = await axios.get(
        `https://graph.microsoft.com/v1.0/users/${userId}/messages?$top=50`,
        { headers: { Authorization: `Bearer ${token}` } }
    );
    return response.data.value;
}

async function calculateProductivityScore(userId) {
    try {
        const meetings = await getUserMeetings(userId);
        const tasks = await getUserTasks(userId);
        const emails = await getUserEmails(userId);

        const meetingCount = meetings.length;
        const taskCount = tasks.length;
        const emailCount = emails.length;

        const meetingScore = Math.max(0, 100 - (meetingCount * 3));
        const taskScore = Math.min(100, taskCount * 10);
        const emailScore = Math.min(100, emailCount * 2);

        const totalScore = Math.round(
            (meetingScore * 0.4) + (taskScore * 0.4) + (emailScore * 0.2)
        );

        const feedback = [
            meetingCount > 15
                ? '📌 Meeting volume is quite high and may be impacting focus time.'
                : '📌 Meeting load is reasonable and leaves room for focused work.',
            taskCount >= 8
                ? '📌 Task completion is contributing positively to overall productivity.'
                : '📌 Increasing task completion could improve overall performance.',
            emailCount > 40
                ? '📌 Email activity is relatively high and may cause context switching.'
                : '📌 Email activity is under control with minimal communication overhead.',
            totalScore >= 75
                ? '📌 Keep protecting uninterrupted focus blocks to maintain momentum.'
                : '📌 Consider dedicating more time to deep work and priority tasks.'
        ];

        return {
            score: totalScore,
            trend: totalScore > 75 ? '📈 Improving'
                 : totalScore > 50 ? '➡️ Stable'
                 : '📉 Needs Attention',
            feedback
        };

    } catch (error) {
        console.error('Graph API error:', error.message);
        return {
            score: 0,
            trend: '⚠️ Data Unavailable',
            feedback: [
                '📌 Unable to retrieve productivity insights at this time.',
                '📌 Please verify Microsoft Graph permissions and configuration.'
            ]
        };
    }
}

module.exports = { calculateProductivityScore, getUserMeetings, getUserTasks, getUserEmails };