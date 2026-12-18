"""Graph JSON in the shape of Microsoft's documentation examples."""

from m365_mcp.common import Json

ACCESS = "ACCESS-TOKEN-MARK"
REFRESH = "REFRESH-TOKEN-MARK"
MARKS = ("ACCESS-TOKEN", "REFRESH-TOKEN")
CHAT_ID = "19:2da4c29f6d7041eca70b638b43d45437@thread.v2"

ME: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users/$entity",
    "id": "48d31887-5fad-4d73-a9f5-3c356e68a038",
    "displayName": "Adele Vance",
    "userPrincipalName": "AdeleV@contoso.com",
    "mail": "AdeleV@contoso.com",
}

CHATS: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#chats(members())",
    "value": [
        {
            "id": CHAT_ID,
            "topic": "Project Falcon",
            "createdDateTime": "2026-01-10T08:00:00Z",
            "lastUpdatedDateTime": "2026-02-01T10:30:00Z",
            "chatType": "group",
            "members": [
                {"id": "m1", "displayName": "Adele Vance", "userId": "u1"},
                {"id": "m2", "displayName": "Megan Bowen", "userId": "u2"},
            ],
        },
        {
            "id": "19:abc_def@unq.gbl.spaces",
            "topic": None,
            "lastUpdatedDateTime": "2026-01-30T10:30:00Z",
            "chatType": "oneOnOne",
            "members": [{"id": "m3", "displayName": "Megan Bowen"}],
        },
    ],
}

MESSAGES: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#chats('x')/messages",
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/chats/x/messages?$skiptoken=abc",
    "value": [
        {
            "id": "1616990032035",
            "messageType": "message",
            "createdDateTime": "2026-02-01T10:30:00Z",
            "replyToId": None,
            "from": {"user": {"id": "u2", "displayName": "Megan Bowen", "userIdentityType": "aadUser"}},
            "body": {
                "contentType": "html",
                "content": '<div><div><at id="0">Adele Vance</at>, please review &amp; reply.<br>'
                "Thanks!</div></div>",
            },
        },
        {
            "id": "1616990000000",
            "messageType": "systemEventMessage",
            "createdDateTime": "2026-02-01T10:00:00Z",
            "from": None,
            "body": {"contentType": "html", "content": "<systemEventMessage/>"},
        },
        {
            "id": "1616989000000",
            "messageType": "message",
            "createdDateTime": "2026-02-01T09:00:00Z",
            "replyToId": "1616988000000",
            "from": {"user": {"id": "u1", "displayName": "Adele Vance"}},
            "body": {"contentType": "text", "content": "plain <b>text</b>"},
        },
    ],
}

SENT: Json = {"id": "1616991000000", "createdDateTime": "2026-02-01T11:00:00Z", "messageType": "message"}

TEAM_ID = "6a1b7a9c-2d3e-4f50-8a61-72b3c4d5e6f7"
CHANNEL_ID = "19:561082c0f3f847a58069deb8eb300807@thread.skype"
ROOT_MESSAGE_ID = "1616990032035"

TEAMS: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#teams",
    "@odata.count": 2,
    "value": [
        {"id": TEAM_ID, "displayName": "Falcon", "description": "Project Falcon team", "isArchived": False},
        {"id": "b2c3d4e5-0000-4000-8000-000000000002", "displayName": "Ops", "description": None},
    ],
}

CHANNELS: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#teams('x')/channels",
    "@odata.count": 2,
    "value": [
        {
            "id": "19:general@thread.tacv2",
            "createdDateTime": "2026-01-10T08:00:00Z",
            "displayName": "General",
            "description": "Team-wide talk",
            "membershipType": "standard",
            "webUrl": "https://teams.microsoft.com/l/channel/x",
        },
        {
            "id": CHANNEL_ID,
            "displayName": "Secret plans",
            "description": None,
            "membershipType": "private",
        },
    ],
}

# Graph promises no order here: the older message comes first, and the fraction lengths differ.
CHANNEL_MESSAGES: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#teams('x')/channels('y')/messages",
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/teams/x/channels/y/messages?$skiptoken=abc",
    "value": [
        {
            "id": "1616989000000",
            "messageType": "message",
            "replyToId": None,
            "subject": None,
            "createdDateTime": "2026-02-01T09:00:00.5Z",
            "from": {"user": {"id": "u1", "displayName": "Adele Vance", "userIdentityType": "aadUser"}},
            "body": {"contentType": "html", "content": "<p>Kick-off at <b>9</b></p>"},
        },
        {
            "id": ROOT_MESSAGE_ID,
            "messageType": "message",
            "replyToId": None,
            "subject": "Release plan",
            "createdDateTime": "2026-02-01T10:30:00.123Z",
            "from": {"user": {"id": "u2", "displayName": "Megan Bowen"}},
            "body": {
                "contentType": "html",
                "content": '<div><at id="0">Adele Vance</at>, please review &amp; reply.</div>',
            },
        },
        {
            "id": "1616990000000",
            "messageType": "systemEventMessage",
            "createdDateTime": "2026-02-01T10:00:00Z",
            "from": None,
            "body": {"contentType": "html", "content": "<systemEventMessage/>"},
        },
        {
            "id": "1616988000000",
            "messageType": "message",
            "subject": "  ",
            "createdDateTime": "2026-02-01T08:00:00Z",
            "from": {"application": {"id": "app1", "displayName": "Build bot"}},
            "body": {"contentType": "text", "content": "build ok"},
        },
    ],
}

REPLIES: Json = {
    "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#teams('x')/channels('y')/messages('z')/replies",
    "value": [
        {
            "id": "1616990100000",
            "messageType": "message",
            "replyToId": ROOT_MESSAGE_ID,
            "subject": None,
            "createdDateTime": "2026-02-01T10:35:00Z",
            "from": {"user": {"id": "u1", "displayName": "Adele Vance"}},
            "body": {"contentType": "html", "content": "<p>Done.</p>"},
        },
        {
            "id": "1616990200000",
            "messageType": "message",
            "replyToId": ROOT_MESSAGE_ID,
            "subject": None,
            "createdDateTime": "2026-02-01T10:45:00Z",
            "from": {"user": {"id": "u2", "displayName": "Megan Bowen"}},
            "body": {"contentType": "html", "content": "<p>Thanks!</p>"},
        },
    ],
}
