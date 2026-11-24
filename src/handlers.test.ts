import { test } from "node:test";
import assert from "node:assert/strict";
import { Config } from "./config.js";
import { GraphHandlers } from "./handlers.js";
import { PolicyError } from "./policy.js";
import { decodeJwtScopes } from "./scopes.js";

interface RecordedCall {
  method: string;
  path: string;
  select?: string;
  top?: number;
  orderby?: string;
  body?: any;
}

function makeFakeClient(
  responder: (call: RecordedCall) => any,
): { client: any; calls: RecordedCall[] } {
  const calls: RecordedCall[] = [];
  const client = {
    api(apiPath: string) {
      const state: RecordedCall = { method: "", path: apiPath };
      const req: any = {
        select(s: string) {
          state.select = s;
          return req;
        },
        top(n: number) {
          state.top = n;
          return req;
        },
        orderby(o: string) {
          state.orderby = o;
          return req;
        },
        header() {
          return req;
        },
        responseType() {
          return req;
        },
        async get() {
          state.method = "GET";
          calls.push({ ...state });
          return responder(state);
        },
        async update(body: any) {
          state.method = "PATCH";
          state.body = body;
          calls.push({ ...state });
          return responder(state);
        },
      };
      return req;
    },
  };
  return { client, calls };
}

function makeCfg(overrides: Partial<Config> = {}): Config {
  return {
    clientId: "x",
    tenantId: "organizations",
    profile: "corporate",
    isCorporateProfile: true,
    isConsumer: false,
    toolPrefix: "",
    enableOutbound: false,
    writeDirs: [],
    readDirs: [],
    denyPaths: [],
    allowExecutableWrites: false,
    maxTransferBytes: 16,
    timeZone: "Africa/Lagos",
    ...overrides,
  };
}

function makeFakeAuth(
  requested: string[],
  tokenScopes: string[] | null = requested,
): any {
  return {
    grantedScopes: requested,
    tokenScopes,
  };
}

function makeJwt(payload: Record<string, unknown>): string {
  const h = Buffer.from(JSON.stringify({ alg: "RS256" })).toString("base64url");
  const p = Buffer.from(JSON.stringify(payload)).toString("base64url");
  return `${h}.${p}.sig`;
}

test("decodeJwtScopes: extracts space-delimited scp claim and handles opaque tokens", () => {
  const jwt = makeJwt({ scp: "User.Read Mail.ReadWrite   Sites.Read.All" });
  assert.deepEqual(decodeJwtScopes(jwt), [
    "User.Read",
    "Mail.ReadWrite",
    "Sites.Read.All",
  ]);
  assert.equal(decodeJwtScopes("opaque-consumer-token"), null);
  assert.equal(decodeJwtScopes(makeJwt({ aud: "x" })), null);
  assert.equal(decodeJwtScopes("a.!!!.c"), null);
});

test("outlook_update_draft: refuses non-draft messages and empty updates", async () => {
  const { client, calls } = makeFakeClient((call) => {
    if (call.method === "GET") {
      return { id: "m1", isDraft: false, subject: "Sent mail" };
    }
    throw new Error("PATCH must not run on non-draft");
  });
  const h = new GraphHandlers(client, makeFakeAuth(["Mail.ReadWrite"]), makeCfg());

  await assert.rejects(
    () => h.execute("outlook_update_draft", { messageId: "m1", subject: "New" }),
    (err: any) => err instanceof PolicyError && /not a draft/i.test(err.message),
  );
  assert.equal(calls.length, 1);

  const { client: draftClient } = makeFakeClient(() => ({
    id: "d1",
    isDraft: true,
    subject: "Draft",
  }));
  const h2 = new GraphHandlers(
    draftClient,
    makeFakeAuth(["Mail.ReadWrite"]),
    makeCfg(),
  );
  await assert.rejects(
    () => h2.execute("outlook_update_draft", { messageId: "d1" }),
    (err: any) => err instanceof PolicyError && /Nothing to update/.test(err.message),
  );
});

test("outlook_update_draft: patches draft recipients, clears cc with [], and returns updated state", async () => {
  const { client, calls } = makeFakeClient((call) => {
    if (call.method === "GET") {
      return { id: "d1", isDraft: true, subject: "Old subject" };
    }
    return {
      id: "d1",
      subject: call.body.subject,
      toRecipients: call.body.toRecipients,
      ccRecipients: call.body.ccRecipients,
      bccRecipients: [],
      webLink: "https://outlook.office365.com/mail/id/d1",
    };
  });
  const h = new GraphHandlers(client, makeFakeAuth(["Mail.ReadWrite"]), makeCfg());

  const res = await h.execute("outlook_update_draft", {
    messageId: "d1",
    to: ["alice@example.org"],
    cc: [],
    subject: "Updated subject",
    body: "<p>Hello</p>",
    importance: "high",
  });

  assert.equal(res.status, "draft_updated");
  assert.equal(res.subject, "Updated subject");
  assert.deepEqual(res.to, [{ emailAddress: { address: "alice@example.org" } }]);
  assert.deepEqual(res.cc, []);
  assert.equal(calls.length, 2);
  assert.equal(calls[1].method, "PATCH");
  assert.equal(calls[1].body.body.contentType, "html");
  assert.equal(calls[1].body.importance, "high");
});

test("sharepoint_list_sites uses $select and teams_list_chat_messages trims verbose envelopes", async () => {
  const { client, calls } = makeFakeClient((call) => {
    if (call.path.startsWith("/sites")) {
      return { value: [{ id: "s1", displayName: "Ops" }] };
    }
    return {
      value: [
        {
          id: "msg1",
          etag: "noisy",
          createdDateTime: "2026-11-24T10:00:00Z",
          messageType: "message",
          importance: "normal",
          channelIdentity: null,
          eventDetail: null,
          reactions: [],
          mentions: [],
          from: {
            application: null,
            device: null,
            user: { id: "u1", displayName: "Kelvin", userIdentityType: "aadUser" },
          },
          body: { contentType: "text", content: "hi" },
          attachments: [
            {
              id: "a1",
              name: "spec.pdf",
              contentType: "reference",
              contentUrl: "https://example.org/spec.pdf",
              thumbnailUrl: "noisy",
            },
          ],
          webUrl: "https://teams.microsoft.com/l/message/1",
        },
      ],
    };
  });
  const h = new GraphHandlers(client, makeFakeAuth(["Sites.Read.All"]), makeCfg());

  await h.execute("sharepoint_list_sites", {});
  assert.ok(calls[0].select?.includes("displayName"));

  const chat = await h.execute("teams_list_chat_messages", { chatId: "c1" });
  assert.equal(chat.value.length, 1);
  assert.deepEqual(chat.value[0], {
    id: "msg1",
    createdDateTime: "2026-11-24T10:00:00Z",
    messageType: "message",
    from: { displayName: "Kelvin", id: "u1" },
    body: { contentType: "text", content: "hi" },
    attachments: [
      {
        id: "a1",
        name: "spec.pdf",
        contentType: "reference",
        contentUrl: "https://example.org/spec.pdf",
      },
    ],
    webUrl: "https://teams.microsoft.com/l/message/1",
  });
});

test("graph_health_check compares granted JWT scopes against requested scopes", async () => {
  const { client } = makeFakeClient((call) => {
    if (call.path === "/me") {
      return { displayName: "Operator", mail: "op@example.org" };
    }
    if (call.path === "/me/mailFolders/inbox") {
      return { totalItemCount: 10, unreadItemCount: 2 };
    }
    if (call.path === "/me/licenseDetails") {
      return {
        value: [
          {
            skuPartNumber: "O365_BUSINESS_PREMIUM",
            servicePlans: [
              {
                servicePlanName: "EXCHANGE_S_STANDARD",
                provisioningStatus: "Success",
              },
            ],
          },
        ],
      };
    }
    throw new Error(`Unexpected path ${call.path}`);
  });

  const h = new GraphHandlers(
    client,
    makeFakeAuth(
      ["User.Read", "Mail.ReadWrite", "Sites.Read.All"],
      ["user.read", "Mail.ReadWrite"],
    ),
    makeCfg(),
  );

  const report = await h.execute("graph_health_check", {});
  assert.deepEqual(report.grantedScopes, ["user.read", "Mail.ReadWrite"]);
  assert.deepEqual(report.missingRequestedScopes, ["Sites.Read.All"]);
  assert.match(report.verdict, /missing requested scopes: Sites\.Read\.All/);
});
