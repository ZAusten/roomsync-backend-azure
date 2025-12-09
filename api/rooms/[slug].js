// Azure Function: /api/rooms/[slug].js

import fetch from "node-fetch";

export default async function (context, req) {
    const slug = context.params.slug;  // e.g., "boardroom-1"

    // TODO: Modify this mapping for each client
    const roomMap = {
        "boardroom-1": "boardroom1@clientdomain.com",
        "meetingroom-1": "meetingroom1@clientdomain.com"
    };

    const roomMailbox = roomMap[slug];

    if (!roomMailbox) {
        context.res = {
            status: 404,
            body: { error: "Room not found" }
        };
        return;
    }

    const accessToken = await getAccessToken();

    const now = new Date().toISOString();
    const later = new Date(Date.now() + 12 * 60 * 60 * 1000).toISOString();

    const graphUrl = `https://graph.microsoft.com/v1.0/users/${roomMailbox}/calendarView?startDateTime=${now}&endDateTime=${later}`;

    const graphResponse = await fetch(graphUrl, {
        headers: { Authorization: `Bearer ${accessToken}` }
    });

    const graphJson = await graphResponse.json();

    context.res = {
        headers: {
            "Access-Control-Allow-Origin": "*"
        },
        body: graphJson
    };
}

async function getAccessToken() {
    const tenant = process.env.TENANT_ID;
    const clientId = process.env.CLIENT_ID;
    const clientSecret = process.env.CLIENT_SECRET;

    const url = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;

    const params = new URLSearchParams();
    params.append("client_id", clientId);
    params.append("client_secret", clientSecret);
    params.append("grant_type", "client_credentials");
    params.append("scope", "https://graph.microsoft.com/.default");

    const response = await fetch(url, { method: "POST", body: params });
    const json = await response.json();
    return json.access_token;
}
