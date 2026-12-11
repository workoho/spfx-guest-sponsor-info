/**
 * Every registered HTTP endpoint except the public ones must reject a caller
 * the authorization gate does not let through.
 *
 * The endpoints come from the app.http registrations, not from a list kept
 * here, so a new endpoint is covered the moment it is registered. One that
 * does not go through registerAuthorizedEndpoint fails here.
 *
 * All identifiers are made-up test GUIDs.
 */
import type { HttpHandler, HttpRequest as HttpRequestType, HttpResponseInit } from '@azure/functions';

jest.mock('@azure/functions', () => {
  const actual = jest.requireActual('@azure/functions');
  // Registration at import time needs the Functions host; the mock records it.
  return { ...actual, app: { http: jest.fn(), timer: jest.fn() } };
});

jest.mock('@azure/identity', () => ({
  DefaultAzureCredential: jest.fn(),
  ManagedIdentityCredential: jest.fn(),
}));

jest.mock('@microsoft/microsoft-graph-client', () => {
  const actual = jest.requireActual('@microsoft/microsoft-graph-client');
  return { ...actual, Client: { initWithMiddleware: jest.fn() } };
});

/** Endpoints that answer without a caller; EasyAuth alone gates them. */
const PUBLIC_ENDPOINTS = ['ping', 'getLatestRelease'];

const TENANT_ID = '11111111-1111-4111-8111-111111111111';
const API_CLIENT_ID = '22222222-2222-4222-8222-222222222222';
const CALLER_OID = '33333333-3333-4333-8333-333333333333';
const SPONSOR_OID = '44444444-4444-4444-8444-444444444444';

/**
 * Valid parameters for every endpoint at once, so a 400 from parameter
 * validation cannot stand in for the gate's answer. A new endpoint that
 * requires another parameter adds it here.
 */
const QUERY = `?ids=${SPONSOR_OID}&userId=${SPONSOR_OID}&fields=city,country`;

const originalEnv = process.env;
process.env = {
  ...originalEnv,
  WEBSITE_SITE_NAME: 'func-guest-sponsor-test',
  TENANT_ID,
  ALLOWED_AUDIENCE: API_CLIENT_ID,
  AZURE_MAPS_CLIENT_ID: '66666666-6666-4666-8666-666666666666',
};
delete process.env.LOCAL_DEV_MODE;
delete process.env.MOCK_MODE;

const functions = jest.requireMock<typeof import('@azure/functions')>('@azure/functions');
const graph = jest.requireMock<{ Client: { initWithMiddleware: jest.Mock } }>('@microsoft/microsoft-graph-client');
const identity = jest.requireMock<{ DefaultAzureCredential: jest.Mock; ManagedIdentityCredential: jest.Mock }>(
  '@azure/identity'
);

// Imported for its side effect: the app.http registrations. Read them before
// clearMocks empties the mock ahead of the first test.
// eslint-disable-next-line @typescript-eslint/no-require-imports
require('../src/getGuestSponsors');
const registrations = (functions.app.http as jest.Mock).mock.calls as [string, { handler: HttpHandler }][];
const callerEndpoints = registrations.filter(([name]) => !PUBLIC_ENDPOINTS.includes(name));

afterAll(() => {
  process.env = originalEnv;
});

function call(name: string, headers: Record<string, string>): Promise<HttpResponseInit> {
  const [, options] = registrations.find(([registered]) => registered === name)!;
  const request = new functions.HttpRequest({
    method: 'GET',
    url: `https://function.example.test/api/${name}${QUERY}`,
    headers,
  });
  const context = new functions.InvocationContext({
    functionName: name,
    invocationId: 'test-invocation',
    logHandler: () => undefined,
  });
  return options.handler(request as HttpRequestType, context) as Promise<HttpResponseInit>;
}

function reasonCodeOf(response: HttpResponseInit): string | undefined {
  return (JSON.parse(response.body as string) as { reasonCode?: string }).reasonCode;
}

function expectGraphNotReached(): void {
  expect(graph.Client.initWithMiddleware).not.toHaveBeenCalled();
  expect(identity.ManagedIdentityCredential).not.toHaveBeenCalled();
  expect(identity.DefaultAzureCredential).not.toHaveBeenCalled();
}

it('finds the caller-facing endpoints among the registrations', () => {
  // Guards against a vacuous pass: the loop below must have something to check.
  expect(registrations.map(([name]) => name)).toEqual(expect.arrayContaining(PUBLIC_ENDPOINTS));
  expect(callerEndpoints.map(([name]) => name)).toEqual(
    expect.arrayContaining(['getGuestSponsors', 'getPresence', 'getPhoto', 'getAddressMap'])
  );
});

describe.each(callerEndpoints.map(([name]) => name))('registered endpoint %s', name => {
  it('rejects an anonymous request with 401 before reaching Graph', async () => {
    const response = await call(name, {});

    expect(response.status).toBe(401);
    expect(reasonCodeOf(response)).toBe('AUTH_CALLER_OID_MISSING');
    expectGraphNotReached();
  });

  it('rejects a caller OID without an EasyAuth principal with 401 before reaching Graph', async () => {
    const response = await call(name, { 'x-ms-client-principal-id': CALLER_OID });

    expect(response.status).toBe(401);
    expect(reasonCodeOf(response)).toBe('AUTH_PRINCIPAL_MISSING');
    expectGraphNotReached();
  });
});
