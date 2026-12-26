/// The network half of a web query refresh: fetch the address through the
/// SSRF gate and hand back the capped body, or why there is none.
///
/// It is its own module so that a host without a local network (the browser
/// build) can answer the same question from its server instead.
import { fetchWithSsrfGuard } from './safe-remote-url'
import { readBodyCapped, ResponseTooLargeError } from './remote-image'

/// A table this large is already past what a spreadsheet shows; the cap keeps
/// a hostile page from turning into an allocation spike.
export const MAX_REMOTE_TABLE_BYTES = 8 * 1024 * 1024
/// A server that trickles its answer must not pin the refresh forever.
export const REMOTE_TABLE_TIMEOUT_MS = 30_000

/// Why a fetch has no body: the gate refused the address, the host takes https
/// only and the address is not, the address did not answer in time, or the
/// answer was larger than the cap.
export type RemoteFailure = 'blocked' | 'insecure' | 'unreachable' | 'tooLarge'

export type RemoteBody =
  | {
      readonly ok: true
      readonly status: number
      readonly contentType: string
      readonly bytes: Uint8Array
    }
  | { readonly ok: false; readonly reason: RemoteFailure }

export async function fetchRemoteBody(
  url: string,
  options: { readonly fetchImpl?: typeof fetch } = {},
): Promise<RemoteBody> {
  const response = await fetchWithSsrfGuard(url, {
    headers: {
      'User-Agent': 'Mozilla/5.0',
      Accept: 'text/html,application/xhtml+xml,text/csv,text/plain;q=0.9,*/*;q=0.5',
    },
    ...(options.fetchImpl ? { fetchImpl: options.fetchImpl } : {}),
    signal: AbortSignal.timeout(REMOTE_TABLE_TIMEOUT_MS),
  }).catch(() => undefined)
  if (response === undefined) return { ok: false, reason: 'unreachable' }
  if (response === null) return { ok: false, reason: 'blocked' }
  const bytes = await readBodyCapped(response, MAX_REMOTE_TABLE_BYTES).catch((err: unknown) =>
    err instanceof ResponseTooLargeError ? ('tooLarge' as const) : ('unreachable' as const),
  )
  if (typeof bytes === 'string') return { ok: false, reason: bytes }
  return {
    ok: true,
    status: response.status,
    contentType: response.headers.get('content-type') ?? '',
    bytes,
  }
}
