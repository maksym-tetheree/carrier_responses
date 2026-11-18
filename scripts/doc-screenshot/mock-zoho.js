/* Zoho widget SDK stub for offline doc screenshots. */
(function () {
  const DEAL_ID = "5540654000999001";
  const SEND_DEAL_ID = "5540654000888001";
  const CLAIM = "1050802";
  const SEND_CLAIM = "1046944";

  const pageLoadHandlers = [];
  const currentUser = {
    id: "600001",
    full_name: "Gustavo Garcia",
    first_name: "Gustavo",
    last_name: "Garcia",
    email: "ggarcia@condata.com",
    signature: "<p>Gustavo Garcia<br/>Carrier Relationship Manager<br/>ConData</p>",
  };

  const activeUsers = [
    { id: "600001", full_name: "Gustavo Garcia", email: "ggarcia@condata.com", role: { name: "Carrier Management Manager" } },
    { id: "600002", full_name: "Tiasha McGregor", email: "tmcgregor@condata.com", role: { name: "Carrier Management Analyst" } },
    { id: "600003", full_name: "Brianna Lugo", email: "blugo@condata.com", role: { name: "Carrier Management Analyst" } },
  ];

  const carrierId = "5540654000111001";
  const carrierContact = {
    id: "contact-doc-1",
    Full_Name: "Matt Harris",
    Email: "accounting@carrierhawk.com",
    Carrier: { id: carrierId, name: "CARRIERHAWK LLC" },
  };

  function connectionSuccess(payload) {
    const body = typeof payload === "string" ? payload : JSON.stringify(payload);
    return {
      status: "success",
      code: "SUCCESS",
      details: { code: "SUCCESS", status: "success", statusMessage: body },
    };
  }

  function dealRecord(claim, carrier, stage) {
    return {
      id: DEAL_ID,
      Deal_Name: claim,
      Claim_Stage: stage || "Sent",
      Account_Name: { name: carrier },
      Owner: { name: "Gustavo Garcia", email: "ggarcia@condata.com" },
      claim_total_open_amount_in_usd: 1200,
    };
  }

  window.ZOHO = {
    embeddedApp: {
      on(event, handler) {
        if (event === "PageLoad" || event === "HistoryPopState") pageLoadHandlers.push(handler);
      },
      async init() {
        const mode = String(window.__CARRIER_WIDGET_MODE__ || "");
        const payload =
          mode === "related_list"
            ? { Entity: "Deals", EntityId: DEAL_ID, Deal_Name: CLAIM }
            : { Entity: "WebTab", EntityId: "" };
        for (const handler of pageLoadHandlers) {
          try {
            handler(payload);
          } catch (e) {
            console.warn(e);
          }
        }
      },
    },
    CRM: {
      CONFIG: {
        getCurrentUser: async () => ({ users: [currentUser] }),
      },
      API: {
        async getOrgVariable(name) {
          const key = typeof name === "string" ? name : name?.apiKeys?.[0];
          if (key === "graph" || key === "Graph") {
            return {
              Success: {
                Content: JSON.stringify({
                  tenant_id: "mock-tenant-id",
                  client_id: "mock-client-id",
                  client_secret: "mock-client-secret",
                  scope: "https://graph.microsoft.com/.default",
                  grant_type: "client_credentials",
                }),
              },
            };
          }
          return { Success: { Content: "" } };
        },
        async getAllUsers() {
          return { users: activeUsers };
        },
        async getUser() {
          return { users: [currentUser] };
        },
        async getRecord({ Entity, RecordID }) {
          if (/deal|potential/i.test(String(Entity))) {
            const id = String(RecordID || "");
            if (id === SEND_DEAL_ID) {
              return {
                data: [
                  {
                    ...dealRecord(SEND_CLAIM, "TEST Carrier", "Sent"),
                    id: SEND_DEAL_ID,
                    Carrier: { id: carrierId, name: "TEST Carrier" },
                    Account_Name: { id: carrierId, name: "TEST Carrier" },
                  },
                ],
              };
            }
            return { data: [dealRecord(CLAIM, "CARRIERHAWK LLC")] };
          }
          if (/carrier/i.test(String(Entity)) && String(RecordID) === carrierId) {
            return { data: [{ id: carrierId, Name: "TEST Carrier" }] };
          }
          return { data: [] };
        },
        async searchRecord({ Entity, Type, Query }) {
          const entity = String(Entity || "");
          const word = String(Query || "");
          if (/carrier/i.test(entity)) {
            return { data: [{ id: carrierId, Name: "TEST Carrier", Carrier_Name: "TEST Carrier" }] };
          }
          if (/contact/i.test(entity)) {
            return { data: [carrierContact] };
          }
          if (!/deal|potential/i.test(entity)) return { data: [] };
          if (word.includes(SEND_CLAIM)) {
            return {
              data: [
                {
                  ...dealRecord(SEND_CLAIM, "TEST Carrier", "Sent"),
                  id: SEND_DEAL_ID,
                  Carrier: { id: carrierId, name: "TEST Carrier" },
                  Account_Name: { id: carrierId, name: "TEST Carrier" },
                },
              ],
            };
          }
          if (word.includes(CLAIM) || word.includes("1050802")) {
            return { data: [dealRecord(CLAIM, "CARRIERHAWK LLC")] };
          }
          return { data: [] };
        },
        async getRelatedRecords({ Entity, RecordID, RelatedList }) {
          if (/carrier/i.test(String(Entity))) {
            return { data: [carrierContact] };
          }
          return {
            data: [
              { id: "ce1", Thread_ID: "63253", Subject: "Follow-Up", Sent_Date: "2026-08-24" },
            ],
          };
        },
        async updateRecord() {
          return { data: [{ code: "SUCCESS" }] };
        },
        async insertRecord() {
          return { data: [{ code: "SUCCESS" }] };
        },
        async coql() {
          return { data: [] };
        },
      },
      CONNECTION: {
        async invoke(_conn, request) {
          const url = String(request?.url || "");
          if (url.includes("/users")) {
            return connectionSuccess({ users: activeUsers, info: { more_records: false } });
          }
          if (url.includes("/Deals/") && !url.includes("search")) {
            return connectionSuccess({ data: [dealRecord(CLAIM, "CARRIERHAWK LLC")] });
          }
          if (url.includes("/Deals/search") || url.includes("coql")) {
            return connectionSuccess({ data: [dealRecord(CLAIM, "CARRIERHAWK LLC")] });
          }
          if (url.includes("/Carriers")) {
            return connectionSuccess({ data: [{ id: carrierId, Name: "TEST Carrier" }] });
          }
          if (url.includes("/Contacts")) {
            return connectionSuccess({ data: [carrierContact] });
          }
          if (url.includes("getappconfigvariable")) {
            return connectionSuccess({
              code: "success",
              details: {
                output: JSON.stringify({
                  ZOHO_CLIENT_ID: "mock",
                  ZOHO_CLIENT_SECRET: "mock",
                  ZOHO_REFRESH_TOKEN: "mock",
                }),
              },
            });
          }
          if (url.includes("getclaimpdffiles")) {
            return connectionSuccess({
              details: {
                output: JSON.stringify([
                  {
                    name: `${SEND_CLAIM}.pdf`,
                    contentType: "application/pdf",
                    contentBytes: btoa("%PDF-1.4 mock"),
                    size: 2046000,
                    claimNumber: SEND_CLAIM,
                  },
                ]),
              },
            });
          }
          if (url.includes("graph.microsoft.com")) {
            return connectionSuccess({ value: [] });
          }
          if (url.includes("accounts.zoho.com/oauth")) {
            return connectionSuccess({ access_token: "mock-zoho-token", expires_in: 3600 });
          }
          return connectionSuccess({});
        },
      },
      FUNCTIONS: {
        async execute(name, _args) {
          if (String(name).toLowerCase().includes("getclaimpdffiles")) {
            return {
              details: {
                output: JSON.stringify([
                  {
                    name: `${SEND_CLAIM}.pdf (claim PDF)`,
                    contentType: "application/pdf",
                    contentBytes: btoa("mock-pdf"),
                    size: 2046000,
                  },
                ]),
              },
            };
          }
          return { details: { output: "{}" } };
        },
      },
      UI: {
        Resize: async () => undefined,
      },
    },
  };
})();