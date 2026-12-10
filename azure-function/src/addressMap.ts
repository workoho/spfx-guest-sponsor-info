// SPDX-FileCopyrightText: 2026 Workoho GmbH <https://workoho.com>
// SPDX-FileCopyrightText: 2026 Julian Pawlowski <https://github.com/jpawlowski>
// SPDX-License-Identifier: LicenseRef-PolyForm-Shield-1.0.0

/**
 * Azure Maps access for the inline address map in the sponsor card.
 *
 * The Function geocodes a sponsor's address and renders the static map image
 * itself, authenticated as its managed identity (Microsoft Entra token plus
 * the account's `x-ms-client-id`). The browser never sees a Maps credential.
 *
 * The caller never sends an address: getAddressMap reads it from Microsoft
 * Graph for a sponsor the caller is allowed to see, so the endpoint cannot be
 * used as a general-purpose geocoder or tile proxy on the customer's account.
 */
import type { TokenCredential } from '@azure/identity';

/** Azure Maps data-plane host for the Azure public cloud. */
const AZURE_MAPS_ENDPOINT = 'https://atlas.microsoft.com';
const AZURE_MAPS_SCOPE = 'https://atlas.microsoft.com/.default';

/**
 * Current stable REST versions (Azure Maps REST API overview, "Latest release",
 * checked on Microsoft Learn 2026-12-10): Search 2026-01-01, Render 2024-04-01.
 */
export const GEOCODE_API_VERSION = '2026-01-01';
export const RENDER_API_VERSION = '2024-04-01';

/** Image size and zoom of the inline preview; unchanged from the browser call. */
const MAP_WIDTH = 560;
const MAP_HEIGHT = 260;
const MAP_ZOOM = 14;

const MAX_IMAGE_BYTES = 1024 * 1024;

/** Address components the web part may show, in query order. */
export const ADDRESS_FIELDS = ['street', 'postalCode', 'city', 'state', 'country'] as const;
export type AddressField = (typeof ADDRESS_FIELDS)[number];

/** Graph user properties behind each address field. */
export const GRAPH_ADDRESS_PROPERTY: Record<AddressField, string> = {
  street: 'streetAddress',
  postalCode: 'postalCode',
  city: 'city',
  state: 'state',
  country: 'country',
};

const MAX_COMPONENT_LENGTH = 200;
const MAX_QUERY_LENGTH = 400;

/**
 * Parses the `fields` query parameter: a comma-separated, non-empty list of
 * known address fields without duplicates. Returns undefined for anything else.
 */
export function parseAddressFields(raw: string | null): AddressField[] | undefined {
  if (!raw) return undefined;
  const parts = raw.split(',').map(part => part.trim());
  const known = new Set<string>(ADDRESS_FIELDS);
  if (parts.some(part => !known.has(part))) return undefined;
  if (new Set(parts).size !== parts.length) return undefined;
  return parts as AddressField[];
}

/**
 * Cleans one address component read from Graph: Unicode-normalized, control
 * and format characters removed, whitespace collapsed. A component longer than
 * MAX_COMPONENT_LENGTH is not an address line and makes the address unusable.
 */
function cleanComponent(value: unknown): string | undefined | null {
  if (typeof value !== 'string') return undefined;
  const cleaned = value
    .normalize('NFC')
    .replace(/[\p{Cc}\p{Cf}]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned) return undefined;
  return cleaned.length > MAX_COMPONENT_LENGTH ? null : cleaned;
}

/**
 * Builds the free-form geocoding query from the sponsor's Graph address, using
 * only the fields the web part shows. Same order as the card's display:
 * street, "postal code city", state, country.
 *
 * Returns undefined when no shown field has a value or a value is unusable.
 */
export function buildAddressQuery(
  user: Record<string, unknown>,
  fields: AddressField[]
): string | undefined {
  const values: Partial<Record<AddressField, string>> = {};
  for (const field of fields) {
    const value = cleanComponent(user[GRAPH_ADDRESS_PROPERTY[field]]);
    if (value === null) return undefined;
    if (value) values[field] = value;
  }
  const postalCodeAndCity = [values.postalCode, values.city].filter(Boolean).join(' ');
  const query = [values.street, postalCodeAndCity, values.state, values.country]
    .filter(Boolean)
    .join(', ');
  if (!query || query.length > MAX_QUERY_LENGTH) return undefined;
  return query;
}

/**
 * Result types precise enough for a map: a street-level match, or a place at
 * city level ("Munich, Germany"). Regions and countries alone are too vague.
 * Values from Get Geocoding 2026-01-01, `properties.type`.
 */
const PRECISE_RESULT_TYPES = new Set([
  'Address',
  'RoadBlock',
  'RoadIntersection',
  'Neighborhood',
  'PopulatedPlace',
  'Postcode1',
]);

interface IGeocodeFeature {
  geometry?: { coordinates?: unknown };
  properties?: { type?: unknown; confidence?: unknown };
}

/**
 * Picks the map centre from a Get Geocoding response: the first feature, when
 * its type is precise enough and its confidence is not Low.
 */
export function pickMapPosition(payload: unknown): { lon: number; lat: number } | undefined {
  const features = (payload as { features?: IGeocodeFeature[] } | undefined)?.features;
  const feature = Array.isArray(features) ? features[0] : undefined;
  if (!feature) return undefined;
  const type = feature.properties?.type;
  if (typeof type !== 'string' || !PRECISE_RESULT_TYPES.has(type)) return undefined;
  if (feature.properties?.confidence === 'Low') return undefined;
  const coordinates = feature.geometry?.coordinates;
  if (!Array.isArray(coordinates)) return undefined;
  const [lon, lat] = coordinates;
  if (typeof lon !== 'number' || typeof lat !== 'number') return undefined;
  if (!Number.isFinite(lon) || !Number.isFinite(lat)) return undefined;
  if (lon < -180 || lon > 180 || lat < -90 || lat > 90) return undefined;
  return { lon, lat };
}

/** An Azure Maps call that failed for a reason other than "no usable match". */
export class AzureMapsError extends Error {
  constructor(message: string, readonly status?: number, readonly timedOut = false) {
    super(message);
    this.name = 'AzureMapsError';
  }
}

async function mapsHeaders(credential: TokenCredential, mapsClientId: string): Promise<Record<string, string>> {
  const token = await credential.getToken(AZURE_MAPS_SCOPE);
  if (!token) throw new AzureMapsError('No Azure Maps access token');
  return {
    Authorization: `Bearer ${token.token}`,
    'x-ms-client-id': mapsClientId,
  };
}

/** GET against Azure Maps; a non-2xx status or a timeout becomes AzureMapsError. */
async function mapsGet(url: URL, headers: Record<string, string>, accept: string, timeoutMs: number, step: string): Promise<Response> {
  let response: Response;
  try {
    response = await fetch(url, { headers: { ...headers, Accept: accept }, signal: AbortSignal.timeout(timeoutMs) });
  } catch (error) {
    if ((error as Error).name === 'TimeoutError') {
      throw new AzureMapsError(`Azure Maps ${step} timed out`, undefined, true);
    }
    throw error;
  }
  if (!response.ok) {
    throw new AzureMapsError(`Azure Maps ${step} failed: ${response.status}`, response.status);
  }
  return response;
}

/**
 * Geocodes the query and renders the static map around the match.
 *
 * Returns the PNG bytes, or null when Azure Maps has no match precise enough
 * to show. Throws AzureMapsError when Azure Maps rejects, fails or times out.
 */
export async function renderAddressMap(
  query: string,
  credential: TokenCredential,
  mapsClientId: string,
  timeoutMs: number
): Promise<Buffer | null> {
  const headers = await mapsHeaders(credential, mapsClientId);

  const geocodeUrl = new URL('/geocode', AZURE_MAPS_ENDPOINT);
  geocodeUrl.searchParams.set('api-version', GEOCODE_API_VERSION);
  geocodeUrl.searchParams.set('query', query);
  geocodeUrl.searchParams.set('top', '1');
  const geocodeResponse = await mapsGet(geocodeUrl, headers, 'application/json', timeoutMs, 'geocoding');
  const position = pickMapPosition(await geocodeResponse.json());
  if (!position) return null;

  const mapUrl = new URL('/map/static', AZURE_MAPS_ENDPOINT);
  mapUrl.searchParams.set('api-version', RENDER_API_VERSION);
  mapUrl.searchParams.set('tilesetId', 'microsoft.base.road');
  mapUrl.searchParams.set('zoom', String(MAP_ZOOM));
  mapUrl.searchParams.set('center', `${position.lon},${position.lat}`);
  mapUrl.searchParams.set('width', String(MAP_WIDTH));
  mapUrl.searchParams.set('height', String(MAP_HEIGHT));
  mapUrl.searchParams.set('pins', `default||${position.lon} ${position.lat}`);
  const imageResponse = await mapsGet(mapUrl, headers, 'image/png', timeoutMs, 'static image');
  const contentType = imageResponse.headers.get('content-type') ?? '';
  if (!contentType.startsWith('image/png')) {
    throw new AzureMapsError(`Azure Maps static image has unexpected type: ${contentType}`);
  }
  const image = Buffer.from(await imageResponse.arrayBuffer());
  if (image.length === 0 || image.length > MAX_IMAGE_BYTES) {
    throw new AzureMapsError(`Azure Maps static image has unexpected size: ${image.length}`);
  }
  return image;
}

/**
 * Per-worker cache of rendered maps, keyed by the geocoding query, so the same
 * office address costs one geocoding and one render transaction per worker
 * and day instead of one per card view. "No usable match" is cached too, for
 * a shorter time; failures are not cached. Bounded by entries and by bytes.
 */
const HIT_TTL_MS = 24 * 60 * 60 * 1000;
const MISS_TTL_MS = 60 * 60 * 1000;
const MAX_CACHE_ENTRIES = 200;
const MAX_CACHE_BYTES = 32 * 1024 * 1024;

interface ICacheEntry { image: Buffer | null; expiresAt: number }

const mapCache = new Map<string, ICacheEntry>();
const inFlight = new Map<string, Promise<Buffer | null>>();
let cachedBytes = 0;

function cacheKey(query: string): string {
  return query.toLowerCase();
}

function evict(key: string): void {
  const entry = mapCache.get(key);
  if (!entry) return;
  cachedBytes -= entry.image?.length ?? 0;
  mapCache.delete(key);
}

/**
 * Returns the cached map for the query, or renders it once even when several
 * cards ask for the same address at the same time.
 */
export async function getCachedAddressMap(
  query: string,
  render: (query: string) => Promise<Buffer | null>,
  now: () => number = Date.now
): Promise<Buffer | null> {
  const key = cacheKey(query);
  const cached = mapCache.get(key);
  if (cached && cached.expiresAt > now()) {
    // Re-insert so the Map's insertion order doubles as LRU order.
    mapCache.delete(key);
    mapCache.set(key, cached);
    return cached.image;
  }
  evict(key);

  const pending = inFlight.get(key);
  if (pending) return pending;

  const promise = render(query)
    .then(image => {
      evict(key);
      mapCache.set(key, { image, expiresAt: now() + (image ? HIT_TTL_MS : MISS_TTL_MS) });
      cachedBytes += image?.length ?? 0;
      while (mapCache.size > MAX_CACHE_ENTRIES || cachedBytes > MAX_CACHE_BYTES) {
        const oldest = mapCache.keys().next().value;
        if (oldest === undefined) break;
        evict(oldest);
      }
      return image;
    })
    .finally(() => inFlight.delete(key));
  inFlight.set(key, promise);
  return promise;
}
