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
