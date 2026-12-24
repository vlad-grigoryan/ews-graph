import * as ews from "ews-javascript-api";

export * from "ews-javascript-api";

/** Settings of ewsgraph itself. Every one is optional. */
export interface GraphSettings {
  /** The mailbox to open when neither the service nor the credentials name one. */
  mailbox?: string | null;
  /** Milliseconds between two looks at a folder for a streaming subscription. 30000 by default. */
  pollInterval?: number;
  /** Milliseconds one Graph request may take. */
  timeout?: number | null;
  /** How many times a request is repeated when Graph throttles it or is unavailable. 5 by default. */
  retries?: number;
  /** Another Graph address, `https://graph.microsoft.com/v1.0` for example. */
  baseUrl?: string | null;
  /** Another `fetch`, for a proxy for example. */
  fetch?: typeof globalThis.fetch | null;
  /** Another way to wait between repeated requests. */
  wait?: (milliseconds: number) => Promise<void>;
}

export type Cloud = "global" | "usgov" | "dod" | "china";

export interface TokenAnswer {
  token?: string;
  accessToken?: string;
}

/** An application of your own in Microsoft Entra ID, with a secret or a certificate. */
export interface AppSignIn {
  tenantId: string;
  clientId: string;
  clientSecret?: string;
  certificate?: { privateKey: string; thumbprint?: string; thumbprintSha256?: string; x5c?: string };
  mailbox?: string;
  cloud?: Cloud;
}

/** Your own way to get a token for Microsoft Graph. */
export interface TokenSignIn {
  getToken: (scope: string, options: { forceRefresh?: boolean }) => string | TokenAnswer | null | Promise<string | TokenAnswer | null>;
  mailbox?: string;
  cloud?: Cloud;
}

/** How the service signs in to Microsoft Graph. */
export declare class GraphCredentials extends ews.ExchangeCredentials {
  constructor(options: AppSignIn | TokenSignIn);
  mailbox: string | null;
  cloud: Cloud | null;
}

/** An @azure/identity credential. */
export interface AzureCredential {
  getToken(scope: string | string[]): Promise<{ token: string } | null>;
}

/** The library's ExchangeService, on Microsoft Graph. */
export declare class ExchangeService extends ews.ExchangeService {
  get Credentials(): ews.ExchangeCredentials;
  set Credentials(value: ews.ExchangeCredentials | AzureCredential);
  get GraphSettings(): GraphSettings;
  set GraphSettings(value: GraphSettings);
}

/** The library's AutodiscoverService, on Microsoft Graph. */
export declare class AutodiscoverService extends ews.AutodiscoverService {
  get Credentials(): ews.ExchangeCredentials;
  set Credentials(value: ews.ExchangeCredentials | AzureCredential);
  get GraphSettings(): GraphSettings;
  set GraphSettings(value: GraphSettings);
}
