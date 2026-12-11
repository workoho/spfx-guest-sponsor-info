/**
 * Characterization tests for the authorization gate of the HTTP endpoints
 * that act on behalf of a caller: getGuestSponsors, getPresence, getPhoto and
 * getAddressMap.
 *
 * The tests drive the exported handlers end to end, so they pin observable
 * behaviour (status, reasonCode, whether Microsoft Graph is reached, which
 * credential is built) and not the shape of the helpers behind it.
 *
 * All identifiers are made-up test GUIDs, except the SharePoint Online Web
 * Client Extensibility app ID: Microsoft's public, tenant-independent value,
 * read from the file the Function and the Bicep templates share.
 */
import type { HttpResponseInit } from '@azure/functions';
import sharePointWebClient from '../infra/modules/sharepoint-web-client.json';

jest.mock('@azure/functions', () => {
  const actual = jest.requireActual('@azure/functions');
  // Registration at import time needs the Functions host; the tests call the
  // exported handlers directly instead.
  return { ...actual, app: { http: jest.fn(), timer: jest.fn() } };
});

jest.mock('@azure/identity', () => {
  const encode = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url');
  // An access token whose payload grants the roles the endpoints look for.
  const token = [
    encode({ alg: 'none' }),
    encode({ roles: ['User.ReadBasic.All', 'Presence.Read.All'] }),
    'signature',
  ].join('.');
  const credentialClass = (): jest.Mock => jest.fn().mockImplementation(() => ({
    getToken: jest.fn().mockResolvedValue({ token, expiresOnTimestamp: Date.now() + 3_600_000 }),
  }));
  return {
    DefaultAzureCredential: credentialClass(),
    ManagedIdentityCredential: credentialClass(),
  };
});

jest.mock('@microsoft/microsoft-graph-client', () => {
  const actual = jest.requireActual('@microsoft/microsoft-graph-client');
  // A request builder that accepts any chain of calls and answers with empty
  // collections. The tests only care whether Graph is reached at all.
  const graphRequest = (): unknown => {
    const request: unknown = new Proxy({}, {
      get: (_target, property) => {
        if (property === 'then') return undefined;
        if (property === 'get' || property === 'post') {
          return () => Promise.resolve({ value: [], responses: [] });
        }
        return () => request;
      },
    });
    return request;
  };
  return {
    ...actual,
    Client: { initWithMiddleware: jest.fn(() => ({ api: jest.fn(() => graphRequest()) })) },
  };
});

const TENANT_ID = '11111111-1111-4111-8111-111111111111';
const OTHER_TENANT_ID = '99999999-9999-4999-8999-999999999999';
const API_CLIENT_ID = '22222222-2222-4222-8222-222222222222';
const CALLER_OID = '33333333-3333-4333-8333-333333333333';
const SPONSOR_OID = '44444444-4444-4444-8444-444444444444';
const OTHER_APP_ID = '55555555-5555-4555-8555-555555555555';

/** Environment variables these tests control; everything else is left alone. */
const CONTROLLED_ENV = [
  'WEBSITE_SITE_NAME',
  'AZURE_CLIENT_ID',
  'LOCAL_DEV_MODE',
  'MOCK_MODE',
  'TENANT_ID',
  'ALLOWED_AUDIENCE',
  'RATE_LIMIT_ENABLED',
  'PRESENCE_TOKEN_SECRET',
  'CORS_ALLOWED_ORIGIN',
  'AZURE_MAPS_CLIENT_ID',
] as const;

type EndpointName = 'getGuestSponsors' | 'getPresence' | 'getPhoto' | 'getAddressMap';

const ENDPOINTS: { name: EndpointName; query: string }[] = [
  { name: 'getGuestSponsors', query: '' },
  { name: 'getPresence', query: `?ids=${SPONSOR_OID}` },
  { name: 'getPhoto', query: `?userId=${SPONSOR_OID}` },
  { name: 'getAddressMap', query: `?userId=${SPONSOR_OID}&fields=city,country` },
];

interface IClaim { typ: string; val: string }

const VALID_CLAIMS: IClaim[] = [
  { typ: 'tid', val: TENANT_ID },
  { typ: 'aud', val: API_CLIENT_ID },
  { typ: 'azp', val: sharePointWebClient.appId },
];

function withClaim(typ: string, val: string | undefined): IClaim[] {
  const others = VALID_CLAIMS.filter(claim => claim.typ !== typ);
  return val === undefined ? others : [...others, { typ, val }];
}

function encodePrincipal(principal: unknown): string {
  return Buffer.from(JSON.stringify(principal)).toString('base64');
}

function easyAuthHeaders(claims: IClaim[] = VALID_CLAIMS): Record<string, string> {
  return {
    'x-ms-client-principal-id': CALLER_OID,
    'x-ms-client-principal': encodePrincipal({ auth_typ: 'aad', claims }),
  };
}

interface IHarness {
  call: (endpoint: EndpointName, headers?: Record<string, string>) => Promise<HttpResponseInit>;
  graphClient: { initWithMiddleware: jest.Mock };
  identity: { DefaultAzureCredential: jest.Mock; ManagedIdentityCredential: jest.Mock };
}

/**
 * Loads a fresh copy of the function module, so module-level state (the
 * cached credential, rate-limit windows, the permission snapshot) starts
 * empty in every test.
 */
async function loadHarness(): Promise<IHarness> {
  jest.resetModules();
  const functions = jest.requireMock<typeof import('@azure/functions')>('@azure/functions');
  const graph = jest.requireMock<{ Client: IHarness['graphClient'] }>('@microsoft/microsoft-graph-client');
  const identity = jest.requireMock<IHarness['identity']>('@azure/identity');
  const handlers = await import('../src/getGuestSponsors');

  const call: IHarness['call'] = (endpoint, headers = {}) => {
    const { query } = ENDPOINTS.find(e => e.name === endpoint)!;
    const request = new functions.HttpRequest({
      method: 'GET',
      url: `https://function.example.test/api/${endpoint}${query}`,
      headers,
    });
    const context = new functions.InvocationContext({
      functionName: endpoint,
      invocationId: 'test-invocation',
      logHandler: () => undefined,
    });
    return handlers[endpoint](request, context);
  };

  return { call, graphClient: graph.Client, identity };
}

function reasonCodeOf(response: HttpResponseInit): string | undefined {
  return (JSON.parse(response.body as string) as { reasonCode?: string }).reasonCode;
}

function expectGraphNotReached(harness: IHarness): void {
  expect(harness.graphClient.initWithMiddleware).not.toHaveBeenCalled();
  expect(harness.identity.ManagedIdentityCredential).not.toHaveBeenCalled();
  expect(harness.identity.DefaultAzureCredential).not.toHaveBeenCalled();
}

const originalEnv = process.env;

beforeEach(() => {
  process.env = { ...originalEnv };
  for (const name of CONTROLLED_ENV) delete process.env[name];
  process.env.TENANT_ID = TENANT_ID;
  process.env.ALLOWED_AUDIENCE = API_CLIENT_ID;
  // Made-up Maps account ID: getAddressMap answers 404 before Graph without one.
  process.env.AZURE_MAPS_CLIENT_ID = '66666666-6666-4666-8666-666666666666';
});

afterAll(() => {
  process.env = originalEnv;
});

describe.each(ENDPOINTS.map(e => e.name))('%s authorization', endpoint => {
  describe('hosted in Azure (WEBSITE_SITE_NAME set)', () => {
    beforeEach(() => {
      process.env.WEBSITE_SITE_NAME = 'func-guest-sponsor-test';
      // Set on purpose: the platform variable must override the opt-in.
      process.env.LOCAL_DEV_MODE = 'true';
    });

    it('lets a caller with valid claims reach Graph through the managed identity', async () => {
      const harness = await loadHarness();

      await harness.call(endpoint, easyAuthHeaders());

      expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
      expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalledTimes(1);
      // No arguments: the system-assigned identity, no client ID override.
      expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalledWith();
      expect(harness.identity.DefaultAzureCredential).not.toHaveBeenCalled();
    });

    it('uses the user-assigned identity that AZURE_CLIENT_ID names', async () => {
      process.env.AZURE_CLIENT_ID = '77777777-7777-4777-8777-777777777777';
      const harness = await loadHarness();

      await harness.call(endpoint, easyAuthHeaders());

      expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalledTimes(1);
      expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalledWith({
        clientId: '77777777-7777-4777-8777-777777777777',
      });
      expect(harness.identity.DefaultAzureCredential).not.toHaveBeenCalled();
    });

    it.each([
      ['appid (v1 token)', [...withClaim('azp', undefined), { typ: 'appid', val: sharePointWebClient.appId }]],
      ['URI claim types', [
        { typ: 'http://schemas.microsoft.com/identity/claims/tenantid', val: TENANT_ID },
        { typ: 'aud', val: API_CLIENT_ID },
        { typ: 'http://schemas.microsoft.com/identity/claims/appid', val: sharePointWebClient.appId },
      ]],
    ])('accepts claims given as %s', async (_label, claims) => {
      const harness = await loadHarness();

      await harness.call(endpoint, easyAuthHeaders(claims));

      expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
    });

    it('ignores X-Dev-User-OID and answers 401', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, { 'x-dev-user-oid': CALLER_OID });

      expect(response.status).toBe(401);
      expect(reasonCodeOf(response)).toBe('AUTH_CALLER_OID_MISSING');
      expectGraphNotReached(harness);
    });

    it('ignores MOCK_MODE and still goes to Graph', async () => {
      process.env.MOCK_MODE = 'true';
      const harness = await loadHarness();

      await harness.call(endpoint, easyAuthHeaders());

      expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
      expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalled();
    });

    it('answers 401 when the caller OID is not a GUID', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, {
        ...easyAuthHeaders(),
        'x-ms-client-principal-id': 'not-a-guid',
      });

      expect(response.status).toBe(401);
      expect(reasonCodeOf(response)).toBe('AUTH_CALLER_OID_MISSING');
      expectGraphNotReached(harness);
    });

    it.each([
      ['missing', undefined],
      ['not Base64 JSON', '%%%not-a-principal%%%'],
    ])('answers 401 when the principal header is %s', async (_label, principalHeader) => {
      const harness = await loadHarness();
      const headers: Record<string, string> = { 'x-ms-client-principal-id': CALLER_OID };
      if (principalHeader !== undefined) headers['x-ms-client-principal'] = principalHeader;

      const response = await harness.call(endpoint, headers);

      expect(response.status).toBe(401);
      expect(reasonCodeOf(response)).toBe('AUTH_PRINCIPAL_MISSING');
      expectGraphNotReached(harness);
    });

    it('answers 403 when the principal carries no claims', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, {
        'x-ms-client-principal-id': CALLER_OID,
        'x-ms-client-principal': encodePrincipal({ auth_typ: 'aad' }),
      });

      expect(response.status).toBe(403);
      expect(reasonCodeOf(response)).toBe('AUTH_PRINCIPAL_MISSING');
      expectGraphNotReached(harness);
    });

    it.each([
      ['tid is missing', withClaim('tid', undefined), 'AUTH_CLAIM_MISSING_TID'],
      ['tid names another tenant', withClaim('tid', OTHER_TENANT_ID), 'AUTH_TENANT_MISMATCH'],
      ['aud is missing', withClaim('aud', undefined), 'AUTH_CLAIM_MISSING_AUD'],
      ['aud names another API', withClaim('aud', OTHER_APP_ID), 'AUTH_AUDIENCE_MISMATCH'],
      ['azp and appid are missing', withClaim('azp', undefined), 'AUTH_CLAIM_MISSING_APPID'],
      ['azp names another client app', withClaim('azp', OTHER_APP_ID), 'AUTH_APPID_MISMATCH'],
      ['appid names another client app', [...withClaim('azp', undefined), { typ: 'appid', val: OTHER_APP_ID }], 'AUTH_APPID_MISMATCH'],
    ])('answers 403 when %s', async (_label, claims, reasonCode) => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, easyAuthHeaders(claims));

      expect(response.status).toBe(403);
      expect(reasonCodeOf(response)).toBe(reasonCode);
      expectGraphNotReached(harness);
    });

    it.each([
      ['TENANT_ID', 'AUTH_CONFIG_TENANT_MISSING'],
      ['ALLOWED_AUDIENCE', 'AUTH_CONFIG_AUDIENCE_MISSING'],
    ])('answers 403 when %s is not configured', async (variable, reasonCode) => {
      delete process.env[variable];
      const harness = await loadHarness();

      const response = await harness.call(endpoint, easyAuthHeaders());

      expect(response.status).toBe(403);
      expect(reasonCodeOf(response)).toBe(reasonCode);
      expectGraphNotReached(harness);
    });

    it('rate-limits anonymous callers per endpoint after five attempts', async () => {
      const harness = await loadHarness();

      for (let attempt = 0; attempt < 5; attempt++) {
        expect((await harness.call(endpoint)).status).toBe(401);
      }
      const limited = await harness.call(endpoint);
      const otherStatuses: number[] = [];
      for (const other of ENDPOINTS.filter(e => e.name !== endpoint)) {
        otherStatuses.push((await harness.call(other.name)).status as number);
      }

      expect(limited.status).toBe(429);
      expect(reasonCodeOf(limited)).toBe('AUTH_RATE_LIMITED');
      expect(limited.headers).toEqual(expect.objectContaining({ 'Retry-After': expect.any(String) }));
      expect(otherStatuses).toEqual(Array(ENDPOINTS.length - 1).fill(401));
      expectGraphNotReached(harness);
    });
  });

  describe.each([
    ['WEBSITE_SITE_NAME set, LOCAL_DEV_MODE unset', { WEBSITE_SITE_NAME: 'func-guest-sponsor-test' }],
    ['neither variable set', {}],
    ['LOCAL_DEV_MODE=false', { LOCAL_DEV_MODE: 'false' }],
    ['LOCAL_DEV_MODE empty', { LOCAL_DEV_MODE: '' }],
  ])('not a local development host (%s)', (_label, env: Record<string, string>) => {
    beforeEach(() => {
      Object.assign(process.env, env);
    });

    it('ignores X-Dev-User-OID even with MOCK_MODE', async () => {
      process.env.MOCK_MODE = 'true';
      const harness = await loadHarness();

      const response = await harness.call(endpoint, { 'x-dev-user-oid': CALLER_OID });

      expect(response.status).toBe(401);
      expectGraphNotReached(harness);
    });

    it('enforces the claim checks', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, easyAuthHeaders(withClaim('tid', OTHER_TENANT_ID)));

      expect(response.status).toBe(403);
      expect(reasonCodeOf(response)).toBe('AUTH_TENANT_MISMATCH');
    });
  });

  describe.each(['true', '1', 'yes', 'on', ' TRUE '])('local development host (LOCAL_DEV_MODE=%p, no WEBSITE_SITE_NAME)', value => {
    beforeEach(() => {
      process.env.LOCAL_DEV_MODE = value;
    });

    it('accepts X-Dev-User-OID without EasyAuth and uses developer credentials', async () => {
      const harness = await loadHarness();

      await harness.call(endpoint, { 'x-dev-user-oid': CALLER_OID });

      expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
      expect(harness.identity.DefaultAzureCredential).toHaveBeenCalledTimes(1);
      expect(harness.identity.ManagedIdentityCredential).not.toHaveBeenCalled();
    });

    it('skips the claim checks', async () => {
      const harness = await loadHarness();

      await harness.call(endpoint, easyAuthHeaders(withClaim('tid', OTHER_TENANT_ID)));

      expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
    });

    it('answers 401 when X-Dev-User-OID is not a GUID', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, { 'x-dev-user-oid': 'not-a-guid' });

      expect(response.status).toBe(401);
      expectGraphNotReached(harness);
    });

    it('prefers the EasyAuth caller OID over X-Dev-User-OID', async () => {
      const harness = await loadHarness();

      const response = await harness.call(endpoint, {
        'x-ms-client-principal-id': 'not-a-guid',
        'x-dev-user-oid': CALLER_OID,
      });

      expect(response.status).toBe(401);
      expectGraphNotReached(harness);
    });
  });
});

describe('MOCK_MODE on the local development host', () => {
  beforeEach(() => {
    process.env.LOCAL_DEV_MODE = 'true';
    process.env.MOCK_MODE = 'true';
  });

  it('getGuestSponsors returns demo sponsors without Graph', async () => {
    const harness = await loadHarness();

    const response = await harness.call('getGuestSponsors', { 'x-dev-user-oid': CALLER_OID });

    expect(response.status).toBe(200);
    const body = JSON.parse(response.body as string) as { activeSponsors: unknown[] };
    expect(body.activeSponsors.length).toBeGreaterThan(0);
    expectGraphNotReached(harness);
  });

  it('getPresence returns demo presence without Graph', async () => {
    const harness = await loadHarness();

    const response = await harness.call('getPresence', { 'x-dev-user-oid': CALLER_OID });

    expect(response.status).toBe(200);
    const body = JSON.parse(response.body as string) as { presences: { id: string }[] };
    expect(body.presences.map(p => p.id)).toEqual([SPONSOR_OID]);
    expectGraphNotReached(harness);
  });

  it('getPhoto has no demo data and still goes to Graph', async () => {
    const harness = await loadHarness();

    await harness.call('getPhoto', { 'x-dev-user-oid': CALLER_OID });

    expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
  });

  it('getAddressMap has no demo data and still goes to Graph', async () => {
    const harness = await loadHarness();

    await harness.call('getAddressMap', { 'x-dev-user-oid': CALLER_OID });

    expect(harness.graphClient.initWithMiddleware).toHaveBeenCalled();
  });

  it('still requires a caller', async () => {
    const harness = await loadHarness();

    const response = await harness.call('getGuestSponsors');

    expect(response.status).toBe(401);
    expect(reasonCodeOf(response)).toBe('AUTH_CALLER_OID_MISSING');
  });
});

describe('Graph credential', () => {
  it('is built once per worker and reused across endpoints', async () => {
    process.env.WEBSITE_SITE_NAME = 'func-guest-sponsor-test';
    const harness = await loadHarness();

    await harness.call('getGuestSponsors', easyAuthHeaders());
    await harness.call('getPresence', easyAuthHeaders());
    await harness.call('getPhoto', easyAuthHeaders());
    await harness.call('getAddressMap', easyAuthHeaders());

    expect(harness.identity.ManagedIdentityCredential).toHaveBeenCalledTimes(1);
    expect(harness.identity.DefaultAzureCredential).not.toHaveBeenCalled();
  });
});
