/**
 * Tests for the inline address map: the helpers in addressMap.ts and the
 * getAddressMap endpoint end to end, with Microsoft Graph and Azure Maps
 * (global fetch) mocked.
 *
 * The authorization gate itself is pinned in authorization.test.ts; here the
 * caller comes from X-Dev-User-OID on the local development host.
 *
 * All identifiers and addresses are made up.
 */
import { createHmac } from 'node:crypto';
import type { HttpResponseInit } from '@azure/functions';
import {
  buildAddressQuery,
  GEOCODE_API_VERSION,
  parseAddressFields,
  pickMapPosition,
  RENDER_API_VERSION,
} from '../src/addressMap';

jest.mock('@azure/functions', () => {
  const actual = jest.requireActual('@azure/functions');
  return { ...actual, app: { http: jest.fn(), timer: jest.fn() } };
});

jest.mock('@azure/identity', () => {
  const credentialClass = (): jest.Mock => jest.fn().mockImplementation(() => ({
    getToken: jest.fn().mockImplementation((scope: string) => Promise.resolve({
      token: `token-for-${scope}`,
      expiresOnTimestamp: Date.now() + 3_600_000,
    })),
  }));
  return {
    DefaultAzureCredential: credentialClass(),
    ManagedIdentityCredential: credentialClass(),
  };
});

const CALLER_OID = '33333333-3333-4333-8333-333333333333';
const SPONSOR_OID = '44444444-4444-4444-8444-444444444444';
const STRANGER_OID = '77777777-7777-4777-8777-777777777777';
const MANAGER_OID = '88888888-8888-4888-8888-888888888888';
const TOKEN_SECRET = 'test-presence-token-secret';
const MAPS_CLIENT_ID = '66666666-6666-4666-8666-666666666666';

const SPONSOR_ADDRESS = {
  streetAddress: 'Musterstraße 1',
  postalCode: '80331',
  city: 'München',
  state: 'Bayern',
  country: 'Germany',
};

/** Graph answers: the caller's sponsor, and the sponsor's address. */
/** Graph answers for the sponsor: account state and address. */
const ACTIVE_ACCOUNT = { accountEnabled: true, isResourceAccount: false, assignedPlans: [{ capabilityStatus: 'Enabled' }] };
const graphState: { address: Record<string, unknown>; account: Record<string, unknown> } = {
  address: SPONSOR_ADDRESS, account: ACTIVE_ACCOUNT,
};

jest.mock('@microsoft/microsoft-graph-client', () => {
  const actual = jest.requireActual('@microsoft/microsoft-graph-client');
  const request = (path: string): unknown => {
    const builder: unknown = new Proxy({}, {
      get: (_target, property) => {
        if (property === 'then') return undefined;
        if (property === 'post') return () => Promise.resolve({ responses: [] });
        if (property === 'get') {
          return () => {
            if (path === `/users/${CALLER_OID}/sponsors`) {
              return Promise.resolve({ value: [{ id: SPONSOR_OID }] });
            }
            if (path === `/users/${SPONSOR_OID}` || path === `/users/${MANAGER_OID}`) {
              return Promise.resolve({ ...graphState.account, ...graphState.address });
            }
            return Promise.resolve({ value: [] });
          };
        }
        return () => builder;
      },
    });
    return builder;
  };
  return {
    ...actual,
    Client: { initWithMiddleware: jest.fn(() => ({ api: jest.fn((path: string) => request(path)) })) },
  };
});

const PNG_BYTES = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function geocodeResponse(type: string, confidence = 'High'): Response {
  return new Response(JSON.stringify({
    type: 'FeatureCollection',
    features: [{
      type: 'Feature',
      geometry: { type: 'Point', coordinates: [11.5755, 48.1374] },
      properties: { type, confidence, matchCodes: ['Good'] },
    }],
  }), { status: 200, headers: { 'Content-Type': 'application/geo+json' } });
}

function imageResponse(): Response {
  return new Response(PNG_BYTES, { status: 200, headers: { 'Content-Type': 'image/png' } });
}

const CONTROLLED_ENV = [
  'WEBSITE_SITE_NAME',
  'LOCAL_DEV_MODE',
  'MOCK_MODE',
  'RATE_LIMIT_ENABLED',
  'PRESENCE_TOKEN_SECRET',
  'AZURE_MAPS_CLIENT_ID',
] as const;

const originalEnv = process.env;
let fetchMock: jest.SpyInstance;

beforeEach(() => {
  process.env = { ...originalEnv };
  for (const name of CONTROLLED_ENV) delete process.env[name];
  process.env.LOCAL_DEV_MODE = 'true';
  process.env.AZURE_MAPS_CLIENT_ID = MAPS_CLIENT_ID;
  graphState.address = SPONSOR_ADDRESS;
  graphState.account = ACTIVE_ACCOUNT;
  fetchMock = jest.spyOn(global, 'fetch');
});

afterEach(() => {
  fetchMock.mockRestore();
});

afterAll(() => {
  process.env = originalEnv;
});

type Handler = (request: unknown, context: unknown) => Promise<HttpResponseInit>;

/** Loads a fresh function module, so the map cache starts empty. */
async function loadEndpoint(): Promise<(query: string, headers?: Record<string, string>) => Promise<HttpResponseInit>> {
  jest.resetModules();
  const functions = jest.requireMock<typeof import('@azure/functions')>('@azure/functions');
  const handlers = await import('../src/getGuestSponsors');
  return (query, headers = {}) => (handlers.getAddressMap as Handler)(
    new functions.HttpRequest({
      method: 'GET',
      url: `https://function.example.test/api/getAddressMap${query}`,
      headers: { 'x-dev-user-oid': CALLER_OID, ...headers },
    }),
    new functions.InvocationContext({ functionName: 'getAddressMap', invocationId: 'test', logHandler: () => undefined }),
  );
}

/** A presence token as getGuestSponsors signs it. */
function presenceToken(payload: Record<string, unknown>): string {
  const payloadB64 = Buffer.from(JSON.stringify({
    oid: CALLER_OID, exp: Date.now() + 60_000, ...payload,
  })).toString('base64url');
  const sig = createHmac('sha256', TOKEN_SECRET).update(payloadB64).digest('base64url');
  return `${payloadB64}.${sig}`;
}

function bodyOf(response: HttpResponseInit): { reasonCode?: string; mapUrl?: string } {
  return JSON.parse(response.body as string) as { reasonCode?: string; mapUrl?: string };
}

function requestedUrl(call: number): URL {
  return new URL(String(fetchMock.mock.calls[call][0]));
}

function requestedHeaders(call: number): Record<string, string> {
  return (fetchMock.mock.calls[call][1] as RequestInit).headers as Record<string, string>;
}

describe('parseAddressFields', () => {
  it('accepts known fields in any order', () => {
    expect(parseAddressFields('country,city')).toEqual(['country', 'city']);
    expect(parseAddressFields('street, postalCode ,city,state,country'))
      .toEqual(['street', 'postalCode', 'city', 'state', 'country']);
  });

  it.each([null, '', 'city,', 'city,city', 'city,mail', 'officeLocation'])('rejects %p', raw => {
    expect(parseAddressFields(raw)).toBeUndefined();
  });
});

describe('buildAddressQuery', () => {
  it('joins the shown fields in display order', () => {
    expect(buildAddressQuery(SPONSOR_ADDRESS, ['country', 'city', 'postalCode', 'street']))
      .toBe('Musterstraße 1, 80331 München, Germany');
  });

  it('uses only the shown fields', () => {
    expect(buildAddressQuery(SPONSOR_ADDRESS, ['city', 'country'])).toBe('München, Germany');
  });

  it('removes control characters and collapses whitespace', () => {
    expect(buildAddressQuery({ city: ' München\u0000\n\t ', country: 'Ger​many' }, ['city', 'country']))
      .toBe('München, Ger many');
  });

  it('returns undefined when no shown field has a value', () => {
    expect(buildAddressQuery({ city: '  ', country: 42 }, ['city', 'country'])).toBeUndefined();
  });

  it('returns undefined for an overlong component instead of truncating it', () => {
    expect(buildAddressQuery({ city: 'x'.repeat(201), country: 'Germany' }, ['city', 'country']))
      .toBeUndefined();
  });
});

describe('pickMapPosition', () => {
  const feature = (type: string, confidence = 'High', coordinates: unknown = [11.5, 48.1]): unknown => ({
    features: [{ geometry: { coordinates }, properties: { type, confidence } }],
  });

  it.each(['Address', 'RoadBlock', 'RoadIntersection', 'Neighborhood', 'PopulatedPlace', 'Postcode1'])(
    'shows a %s match', type => {
      expect(pickMapPosition(feature(type))).toEqual({ lon: 11.5, lat: 48.1 });
    }
  );

  it.each(['AdminDivision1', 'AdminDivision2', 'CountryRegion'])('hides a %s match', type => {
    expect(pickMapPosition(feature(type))).toBeUndefined();
  });

  it('hides a Low confidence match', () => {
    expect(pickMapPosition(feature('Address', 'Low'))).toBeUndefined();
  });

  it.each([[[200, 48]], [[11, 'x']], [[]], [null]])('rejects coordinates %p', coordinates => {
    expect(pickMapPosition(feature('Address', 'High', coordinates))).toBeUndefined();
  });

  it('handles an empty or malformed response', () => {
    expect(pickMapPosition({ features: [] })).toBeUndefined();
    expect(pickMapPosition(undefined)).toBeUndefined();
  });
});

describe('getAddressMap', () => {
  it('geocodes and renders through Azure Maps with the app credential', async () => {
    fetchMock.mockResolvedValueOnce(geocodeResponse('Address')).mockResolvedValueOnce(imageResponse());
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=street,postalCode,city,country`);

    expect(response.status).toBe(200);
    expect(bodyOf(response).mapUrl).toBe(`data:image/png;base64,${PNG_BYTES.toString('base64')}`);
    expect(response.headers).toEqual(expect.objectContaining({ 'Cache-Control': 'private, max-age=3600' }));

    const geocode = requestedUrl(0);
    expect(geocode.origin + geocode.pathname).toBe('https://atlas.microsoft.com/geocode');
    expect(geocode.searchParams.get('api-version')).toBe(GEOCODE_API_VERSION);
    expect(geocode.searchParams.get('query')).toBe('Musterstraße 1, 80331 München, Germany');
    expect(geocode.searchParams.has('subscription-key')).toBe(false);

    const map = requestedUrl(1);
    expect(map.origin + map.pathname).toBe('https://atlas.microsoft.com/map/static');
    expect(map.searchParams.get('api-version')).toBe(RENDER_API_VERSION);
    expect(map.searchParams.get('center')).toBe('11.5755,48.1374');
    expect(map.searchParams.get('pins')).toBe('default||11.5755 48.1374');

    for (const call of [0, 1]) {
      expect(requestedHeaders(call)).toEqual(expect.objectContaining({
        Authorization: 'Bearer token-for-https://atlas.microsoft.com/.default',
        'x-ms-client-id': MAPS_CLIENT_ID,
      }));
    }
  });

  it('serves a repeated address from the cache', async () => {
    fetchMock.mockResolvedValueOnce(geocodeResponse('Address')).mockResolvedValueOnce(imageResponse());
    const call = await loadEndpoint();

    await call(`?userId=${SPONSOR_OID}&fields=city,country`);
    const second = await call(`?userId=${SPONSOR_OID}&fields=country,city`);

    expect(second.status).toBe(200);
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });

  it('caches "no usable match" and skips the render call', async () => {
    fetchMock.mockResolvedValueOnce(geocodeResponse('CountryRegion'));
    const call = await loadEndpoint();

    const first = await call(`?userId=${SPONSOR_OID}&fields=country`);
    const second = await call(`?userId=${SPONSOR_OID}&fields=country`);

    expect(first.status).toBe(404);
    expect(bodyOf(first).reasonCode).toBe('MAP_NO_MATCH');
    expect(second.status).toBe(404);
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it('refuses a user outside the caller\'s sponsor set without calling Azure Maps', async () => {
    const call = await loadEndpoint();

    const response = await call(`?userId=${STRANGER_OID}&fields=city`);

    expect(response.status).toBe(403);
    expect(bodyOf(response).reasonCode).toBe('MAP_ACCESS_DENIED');
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it.each([
    ['a disabled account', { ...ACTIVE_ACCOUNT, accountEnabled: false }],
    ['a resource account', { ...ACTIVE_ACCOUNT, isResourceAccount: true }],
    ['an account without an active plan', { ...ACTIVE_ACCOUNT, assignedPlans: [{ capabilityStatus: 'Deleted' }] }],
  ])('refuses %s, whose address getGuestSponsors withholds', async (_label, account) => {
    graphState.account = account;
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=city`);

    expect(response.status).toBe(403);
    expect(bodyOf(response).reasonCode).toBe('MAP_ACCESS_DENIED');
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('applies the account check on the token path too', async () => {
    process.env.PRESENCE_TOKEN_SECRET = TOKEN_SECRET;
    graphState.account = { ...ACTIVE_ACCOUNT, isResourceAccount: true };
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=city`, {
      'x-presence-token': presenceToken({ ids: [SPONSOR_OID], addressIds: [SPONSOR_OID] }),
    });

    expect(response.status).toBe(403);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('serves only the token\'s addressIds, not its managers', async () => {
    process.env.PRESENCE_TOKEN_SECRET = TOKEN_SECRET;
    fetchMock.mockResolvedValueOnce(geocodeResponse('Address')).mockResolvedValueOnce(imageResponse());
    const call = await loadEndpoint();
    const headers = {
      'x-presence-token': presenceToken({
        ids: [SPONSOR_OID], managerIds: [MANAGER_OID], addressIds: [SPONSOR_OID],
      }),
    };

    const manager = await call(`?userId=${MANAGER_OID}&fields=city`, headers);
    const sponsor = await call(`?userId=${SPONSOR_OID}&fields=city`, headers);

    expect(manager.status).toBe(403);
    expect(bodyOf(manager).reasonCode).toBe('MAP_ACCESS_DENIED');
    expect(sponsor.status).toBe(200);
  });

  it('answers 404 when the deployment has no Azure Maps account', async () => {
    delete process.env.AZURE_MAPS_CLIENT_ID;
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=city`);

    expect(response.status).toBe(404);
    expect(bodyOf(response).reasonCode).toBe('MAPS_NOT_CONFIGURED');
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('answers 404 when the shown fields hold no address', async () => {
    graphState.address = { city: 'München' };
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=street,postalCode`);

    expect(response.status).toBe(404);
    expect(bodyOf(response).reasonCode).toBe('ADDRESS_NOT_FOUND');
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it.each([
    ['no fields', `?userId=${SPONSOR_OID}`, 'INVALID_ADDRESS_FIELDS'],
    ['an unknown field', `?userId=${SPONSOR_OID}&fields=city,mail`, 'INVALID_ADDRESS_FIELDS'],
    ['no userId', '?fields=city', 'INVALID_USER_ID'],
  ])('answers 400 for %s', async (_label, query, reasonCode) => {
    const call = await loadEndpoint();

    const response = await call(query);

    expect(response.status).toBe(400);
    expect(bodyOf(response).reasonCode).toBe(reasonCode);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it('answers 502 when Azure Maps rejects the call, and does not cache it', async () => {
    fetchMock
      .mockResolvedValueOnce(new Response('{}', { status: 401 }))
      .mockResolvedValueOnce(geocodeResponse('Address'))
      .mockResolvedValueOnce(imageResponse());
    const call = await loadEndpoint();

    const failed = await call(`?userId=${SPONSOR_OID}&fields=city`);
    const retried = await call(`?userId=${SPONSOR_OID}&fields=city`);

    expect(failed.status).toBe(502);
    expect(bodyOf(failed).reasonCode).toBe('MAPS_FETCH_FAILED');
    expect(retried.status).toBe(200);
  });

  it('answers 502 when the static image is not a PNG', async () => {
    fetchMock
      .mockResolvedValueOnce(geocodeResponse('Address'))
      .mockResolvedValueOnce(new Response('<html/>', { status: 200, headers: { 'Content-Type': 'text/html' } }));
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=city`);

    expect(response.status).toBe(502);
  });

  it('answers 504 when Azure Maps does not answer in time', async () => {
    fetchMock.mockRejectedValueOnce(new DOMException('The operation timed out.', 'TimeoutError'));
    const call = await loadEndpoint();

    const response = await call(`?userId=${SPONSOR_OID}&fields=city`);

    expect(response.status).toBe(504);
    expect(bodyOf(response).reasonCode).toBe('MAPS_TIMEOUT');
  });
});
