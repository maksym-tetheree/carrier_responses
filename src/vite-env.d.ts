/// <reference types="vite/client" />

export {};

declare global {
  const __APP_VERSION__: string;
  interface Window {
    __CARRIER_API_BASE__?: string;
    __CARRIER_PAGES_API__?: string;
    __CARRIER_API_FALLBACKS__?: string[];
    __CARRIER_GRAPH_CONNECTION__?: string;
    __CARRIER_GRAPH_FUNCTION__?: string;
    __CARRIER_GRAPH_MAILBOX__?: string;
    __CARRIER_ZOHO_CONNECTION__?: string;
    __CARRIER_ZOHO_WORKDRIVE_CONNECTION__?: string;
    __CARRIER_ZOHO_API__?: string;
    __CARRIER_ZOHO_ORG_ID__?: string;
    __CARRIER_ZOHO_CANVAS_ID__?: string;
    __CARRIER_ZOHO_CRM_UI__?: string;
    __CARRIER_WEB_TAB__?: string;
    __CARRIER_WIDGET_MODE__?: string;
    __CARRIER_SKIP_ZDBCONNECTION__?: string;
    __CARRIER_GRAPH_OAUTH__?: {
      tenant_id?: string;
      client_id?: string;
      client_secret?: string;
      scope?: string;
      grant_type?: string;
      access_token?: string;
      access_token_expires_at?: number;
      access_token_issued_at?: number;
      mailbox?: string;
    };
    __CARRIER_CRM_USERS__?: Array<{
      email?: string;
      name?: string;
      status?: string;
      role?: string;
    }>;
    __CARRIER_ZOHO_OAUTH__?: {
      client_id?: string;
      client_secret?: string;
      refresh_token?: string;
      accounts_url?: string;
      api_url?: string;
      grant_type?: string;
      access_token?: string;
      access_token_expires_at?: number;
      access_token_issued_at?: number;
    };
    ZOHO?: {
      embeddedApp?: {
        on: (event: string, handler: (data?: unknown) => void) => void;
        init: () => Promise<unknown>;
      };
      CRM?: {
        CONFIG?: { getCurrentUser?: () => Promise<unknown> };
        API?: {
          getAllUsers?: (options: { Type: string }) => Promise<unknown>;
          getUser?: (options: Record<string, string>) => Promise<unknown>;
          getOrgVariable?: (name: string | { apiKeys: string[] }) => Promise<unknown>;
          searchRecord?: (options: {
            Entity: string;
            Type: string;
            Query: string;
          }) => Promise<unknown>;
          getRecord?: (options: { Entity: string; RecordID: string }) => Promise<unknown>;
          getRelatedRecords?: (options: {
            Entity: string;
            RecordID: string;
            RelatedList: string;
            page?: number;
            per_page?: number;
          }) => Promise<unknown>;
          updateRecord?: (options: {
            Entity: string;
            RecordID?: string;
            APIData: Record<string, unknown>;
            Trigger?: string[];
          }) => Promise<unknown>;
          insertRecord?: (options: {
            Entity: string;
            APIData: Record<string, unknown> | Record<string, unknown>[];
            Trigger?: string[];
          }) => Promise<unknown>;
          attachFile?: (options: {
            Entity: string;
            RecordID: string;
            File: { Name: string; Content: Blob | File };
          }) => Promise<unknown>;
        };
        CONNECTION?: { invoke?: (name: string, payload: unknown) => Promise<unknown> };
        FUNCTIONS?: { execute?: (name: string, data?: unknown) => Promise<unknown> };
        HTTP?: { post?: (data: Record<string, unknown>) => Promise<unknown> };
        UI?: {
          Resize?: (data: { width: number; height: number }) => Promise<unknown>;
          Widget?: { open?: (data: Record<string, unknown>) => Promise<unknown> };
          Popup?: { close?: () => Promise<unknown> };
        };
      };
    };
    _zdksdk?: {
      getContext?: () => {
        Event?: { Trigger?: (name: string, data: unknown, wait?: boolean) => Promise<unknown> };
        QueryParams?: Record<string, string>;
      };
    };
  }
}
