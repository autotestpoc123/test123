import { HttpClient, HttpErrorResponse } from '@angular/common/http';
import { Injectable, NgZone, OnDestroy } from '@angular/core';
import { DomSanitizer, SafeUrl } from '@angular/platform-browser';
import { Observable, of, ReplaySubject, Subject, TimeoutError } from 'rxjs';
import { catchError, finalize, first, map, takeUntil, timeout } from 'rxjs/operators';
import { URL_GET_USER_PHOTO } from '../data/constants';

const MAX_CACHE_SIZE = 400;
// Absolute freshness from response time. Expired entries are replaced on access;
// displayed photos keep their URL until their existing owners release it.
const PHOTO_CACHE_TTL_MS = 60 * 60_000;
const NEGATIVE_CACHE_MS = 30_000;
const REVOKE_DELAY_MS = 5_000;
const MAX_CONCURRENT_PHOTO_REQUESTS = 4;
// Thumbnails and unsized originals share this limit. A 256px request can use any free slot.
const MAX_CONCURRENT_NON_PROFILE_REQUESTS = MAX_CONCURRENT_PHOTO_REQUESTS - 1;
const PHOTO_HTTP_TIMEOUT_MS = 15_000;
const PHOTO_WATCHDOG_MS = 20_000;
const SLOW_PHOTO_WAIT_MS = 5_000;

export type PhotoWidth = 48 | 256;
// Viewport priorities apply below the fixed high tier for 256px photos.
export type PhotoRequestPriority = 'visible' | 'prefetch';
type PhotoPriorityProvider = () => PhotoRequestPriority;
const VISIBLE_PRIORITY: PhotoPriorityProvider = () => 'visible';
type PhotoWarning = 'request-timeout' | 'request-watchdog' | 'request-failed' | 'queue-wait' | 'inflight-wait';

class InvalidPhotoTypeError extends Error {
  constructor(mime: string) {
    // Never copy arbitrary proxy or server response headers into diagnostics.
    const known = ['text/html', 'application/json', 'image/svg+xml', 'image/png', 'application/octet-stream'];
    const label = known.includes(mime) ? mime : mime ? '(other)' : '(missing)';
    super(`Unexpected photo content type: ${label}`);
  }
}

interface PhotoCacheEntry {
  requestId: number;
  queuedAt: number;
  startedAt?: number;
  queueWaitChecked?: boolean;
  inflightWaitReported?: boolean;
  key: string;
  msid: string;
  size?: PhotoWidth;
  result: ReplaySubject<SafeUrl | null>;
  state: 'queued' | 'active' | 'complete';
  consumers: Map<object, PhotoPriorityProvider>;
  objectUrl?: string;
  safeUrl?: SafeUrl;
  references: number;
  evicted: boolean;
  pending: boolean;
  expiresAt?: number;
  revokeTimer?: ReturnType<typeof setTimeout>;
  negativeTimer?: ReturnType<typeof setTimeout>;
}

@Injectable({ providedIn: 'root' })
export class UserPhotoService implements OnDestroy {
  private cache = new Map<string, PhotoCacheEntry>();
  private readonly entries = new Set<PhotoCacheEntry>();
  private readonly urls = new Map<SafeUrl, PhotoCacheEntry>();
  // In-flight work remains deduplicated even if the LRU evicts its cache entry.
  private readonly inflight = new Map<string, PhotoCacheEntry>();
  private readonly queue: PhotoCacheEntry[] = [];
  private queueWaitTimer?: ReturnType<typeof setTimeout>;
  private nextThumbnailWarningAt = 0;
  private nextRequestId = 1;
  // Invalidation may detach an active entry from both key-based maps.
  private readonly active = new Map<PhotoCacheEntry, Subject<void>>();
  private activeNonProfileRequests = 0;
  private draining = false;
  private readonly destroying$ = new Subject<void>();
  private destroyed = false;

  constructor(private http: HttpClient, private sanitizer: DomSanitizer, private ngZone: NgZone) {}

  getPhoto(msid: string | undefined | null, size?: PhotoWidth,
    priority: PhotoPriorityProvider = VISIBLE_PRIORITY): Observable<SafeUrl | null> {
    if (this.destroyed || !msid || !/^[A-Za-z0-9]{2,20}$/.test(msid)) {
      return of(null);
    }
    const key = size !== undefined ? `${msid.toLowerCase()}:${size}` : msid.toLowerCase();

    // Register each subscriber separately: a queued request is unnecessary only
    // when ALL views have left. Re-subscribing resolves the current cache entry.
    return new Observable(subscriber => {
      if (this.destroyed) {
        subscriber.complete();
        return;
      }
      let entry = this.cache.get(key) ?? this.inflight.get(key);
      if (entry?.state === 'complete' && entry.expiresAt !== undefined && entry.expiresAt <= Date.now()) {
        if (this.cache.get(key) === entry) this.cache.delete(key);
        if (this.inflight.get(key) === entry) this.inflight.delete(key);
        this.retire(entry);
        entry = undefined;
      }
      if (!entry) {
        entry = {
          requestId: this.nextRequestId++, queuedAt: Date.now(),
          key, msid, size, result: new ReplaySubject<SafeUrl | null>(1),
          state: 'queued', consumers: new Map(),
          references: 0, evicted: false, pending: true,
        };
        this.entries.add(entry);
        this.inflight.set(key, entry);
        this.queue.push(entry);
      } else if (entry.state === 'active' && !entry.inflightWaitReported
        && entry.startedAt !== undefined && Date.now() - entry.startedAt >= SLOW_PHOTO_WAIT_MS) {
        entry.inflightWaitReported = true;
        this.warn(entry, 'inflight-wait');
      }
      // Refresh LRU position, including an active entry rescued from eviction.
      entry.evicted = false;
      this.cache.delete(key);
      this.cache.set(key, entry);
      const consumer = {};
      entry.consumers.set(consumer, priority);
      const subscription = entry.result.subscribe(subscriber);
      const current = entry;
      subscriber.add(() => {
        current.consumers.delete(consumer);
        if (current.consumers.size) return;
        if (current.state === 'queued') {
          this.cancelQueued(current);
        } else if (current.state === 'active' && current.expiresAt === undefined) {
          this.drainQueue();
        }
      });
      this.enforceLru();
      if (size === 256 || this.activeNonProfileRequests < MAX_CONCURRENT_NON_PROFILE_REQUESTS) {
        this.drainQueue();
      } else {
        // Adding another ordinary request cannot use the reserved slot. Still track its wait.
        this.updateQueueWaitTimer();
      }
      return subscription;
    });
  }

  private unlinkCancelled(entry: PhotoCacheEntry): void {
    if (this.cache.get(entry.key) === entry) this.cache.delete(entry.key);
    if (this.inflight.get(entry.key) === entry) this.inflight.delete(entry.key);
  }

  private cancelQueued(entry: PhotoCacheEntry): void {
    const index = this.queue.indexOf(entry);
    if (index >= 0) this.queue.splice(index, 1);
    this.unlinkCancelled(entry);
    entry.pending = false;
    entry.state = 'complete';
    entry.result.complete();
    this.retire(entry);
    this.updateQueueWaitTimer();
  }

  private nextQueueIndex(): number {
    // Both the eager profile and its modal use 256. Pick the oldest high
    // request before reading layout for any visible or prefetched thumbnails.
    const high = this.queue.findIndex(entry => entry.size === 256);
    if (high >= 0) return high;
    if (this.activeNonProfileRequests >= MAX_CONCURRENT_NON_PROFILE_REQUESTS) return -1;

    // A shared request stays visible if any remaining view is visible now.
    const visible = this.queue.findIndex(entry =>
      [...entry.consumers.values()].some(priority => priority() === 'visible'));
    return visible >= 0 ? visible : 0;
  }

  private cancelOrphanForProfile(): boolean {
    // Result handlers and HTTP teardown can re-enter before finalize releases
    // the slot. Let that request finish instead of cancelling another one.
    for (const [entry, cancel] of this.active) {
      if (entry.expiresAt !== undefined || !cancel.observed) return false;
    }

    for (const [entry, cancel] of this.active) {
      if (entry.consumers.size !== 0) continue;
      if (!this.queue.some(waiting => waiting.size === 256 && waiting.consumers.size > 0)) return false;
      // HTTP teardown can immediately subscribe to this key again.
      this.unlinkCancelled(entry);
      this.retire(entry);
      cancel.next();
      return !this.active.has(entry);
    }
    return false;
  }

  private drainQueue(): void {
    if (this.destroyed || this.draining) return;
    this.draining = true;
    try {
      while (!this.destroyed && this.queue.length) {
        if (this.active.size >= MAX_CONCURRENT_PHOTO_REQUESTS) {
          if (!this.cancelOrphanForProfile()) break;
          // Synchronous teardown may have changed the queue and its consumers.
          continue;
        }
        const index = this.nextQueueIndex();
        if (index < 0) break;
        const entry = this.queue.splice(index, 1)[0];
        this.startRequest(entry);
      }
    } finally {
      this.draining = false;
      this.updateQueueWaitTimer();
    }
  }

  private updateQueueWaitTimer(): void {
    if (this.destroyed || !this.queue.length) {
      if (this.queueWaitTimer !== undefined) clearTimeout(this.queueWaitTimer);
      this.queueWaitTimer = undefined;
      return;
    }
    if (this.queueWaitTimer !== undefined) return;

    // Removing entries for dispatch leaves the rest in arrival order. One timer
    // covers the queue, even when a whole org tree is waiting for a free slot.
    const now = Date.now();
    for (const entry of this.queue) {
      if (entry.queueWaitChecked) continue;
      const remaining = entry.queuedAt + SLOW_PHOTO_WAIT_MS - now;
      if (remaining > 0) {
        this.queueWaitTimer = this.setTimerOutsideAngular(() => {
          this.queueWaitTimer = undefined;
          this.updateQueueWaitTimer();
        }, remaining);
        return;
      }
      entry.queueWaitChecked = true;
      // Sample a thumbnail backlog once per interval, always report a profile.
      if (entry.size !== 256) {
        if (now < this.nextThumbnailWarningAt) continue;
        this.nextThumbnailWarningAt = now + SLOW_PHOTO_WAIT_MS;
      }
      this.warn(entry, 'queue-wait');
    }
  }

  private startRequest(entry: PhotoCacheEntry): void {
    const { msid, size, key } = entry;
    const isNonProfile = size !== 256;
    let cacheLifetimeMs = PHOTO_CACHE_TTL_MS;
    entry.state = 'active';
    entry.startedAt = Date.now();
    const cancel = new Subject<void>();
    this.active.set(entry, cancel);
    if (isNonProfile) this.activeNonProfileRequests++;
    const url = URL_GET_USER_PHOTO + encodeURIComponent(msid)
      + (size !== undefined ? `?size=${size}` : '');
    // The service owns this transport independently of each view's subscription.
    this.http.get(url, {
      responseType: 'blob', observe: 'response',
      timeout: PHOTO_HTTP_TIMEOUT_MS,
      // Memory misses, including a new page's first load, must validate HTTP
      // cache entries too. Unchanged photos can still use the browser's ETag/304
      // path; in-memory hits above make no HTTP request.
      headers: { 'Cache-Control': 'no-cache' },
    })
      .pipe(
        // Cancellation completes without a value. Keep it downstream of first()
        // and inside the watchdog so timeout teardown detaches the signal first.
        first(),
        takeUntil(cancel),
        timeout({ first: PHOTO_WATCHDOG_MS }),
        map((resp) => {
          if (resp.status === 204 || !resp.body || resp.body.size === 0) {
            return null;
          }
          // The photo API returns JPEG only. Proxies/authentication can return
          // HTML with status 200; reject it before creating or trusting a URL.
          const mime = (resp.headers.get('Content-Type') || resp.body.type)
            .split(';')[0].trim().toLowerCase();
          if (mime !== 'image/jpeg') {
            throw new InvalidPhotoTypeError(mime);
          }
          const objectUrl = URL.createObjectURL(resp.body);
          entry.objectUrl = objectUrl;
          entry.safeUrl = this.sanitizer.bypassSecurityTrustUrl(objectUrl);
          this.urls.set(entry.safeUrl, entry);
          return entry.safeUrl;
        }),
        catchError((err: unknown) => {
          const status = err instanceof HttpErrorResponse ? err.status : undefined;
          if (status === 404 || status === 204) {
            return of(null);
          }
          const nativeTimeout = err instanceof HttpErrorResponse && err.error?.name === 'TimeoutError';
          const event = err instanceof TimeoutError ? 'request-watchdog'
            : nativeTimeout ? 'request-timeout' : 'request-failed';
          this.warn(entry, event, status, err instanceof InvalidPhotoTypeError ? err.message : undefined);
          cacheLifetimeMs = NEGATIVE_CACHE_MS;
          if (this.cache.get(key) === entry) {
            entry.negativeTimer = this.setTimerOutsideAngular(() => {
              entry.negativeTimer = undefined;
              if (this.cache.get(key) !== entry) return;
              this.cache.delete(key);
              if (this.inflight.get(key) === entry) this.inflight.delete(key);
              this.retire(entry);
            }, NEGATIVE_CACHE_MS);
          }
          return of(null);
        }),
        // The watchdog detaches the per-request signal before HTTP teardown.
        // Service shutdown must still complete consumers during that teardown.
        takeUntil(this.destroying$),
        finalize(() => {
          entry.pending = false;
          entry.state = 'complete';
          this.active.delete(entry);
          if (isNonProfile) this.activeNonProfileRequests--;
          if (this.inflight.get(key) === entry) this.inflight.delete(key);
          if (entry.evicted) this.scheduleRevoke(entry);
          this.drainQueue();
        }),
      ).subscribe({
        next: url => {
          entry.expiresAt = Date.now() + cacheLifetimeMs;
          entry.result.next(url);
        },
        error: error => entry.result.error(error),
        complete: () => entry.result.complete(),
      });
  }

  private warn(entry: PhotoCacheEntry, event: PhotoWarning, status?: number, message?: string): void {
    const now = Date.now();
    // HttpErrorResponse.message includes the full URL and employee identifier.
    console.warn(`[user-photo] ${event}`, {
      requestId: entry.requestId,
      size: entry.size,
      status,
      message,
      queueWaitMs: (entry.startedAt ?? now) - entry.queuedAt,
      httpDurationMs: entry.startedAt === undefined ? 0 : now - entry.startedAt,
      activeRequests: this.active.size,
      queueLength: this.queue.length,
      inflightCount: this.inflight.size,
    });
  }

  private enforceLru(): void {
    while (this.cache.size > MAX_CACHE_SIZE) {
      const oldestKey = this.cache.keys().next().value;
      if (!oldestKey) {
        break;
      }
      const entry = this.cache.get(oldestKey);
      this.cache.delete(oldestKey);
      if (entry) this.retire(entry);
    }
  }
  /**
   * Drop every requested size from the cache. Existing consumers retain
   * their photo until releasePhoto(); late responses remain tracked too.
   */
  invalidate(msid: string | undefined | null, size?: PhotoWidth): void {
    if (!msid) {
      return;
    }

    const lower = msid.toLowerCase();
    const keys = new Set<string>();

    if (size !== undefined) {
      keys.add(`${lower}:${size}`);
    } else {
      for (const key of [...this.cache.keys(), ...this.inflight.keys()]) {
        if (key === lower || key.startsWith(`${lower}:`)) keys.add(key);
      }
    }

    keys.forEach((key) => {
      const entry = this.cache.get(key) ?? this.inflight.get(key);
      if (!entry || entry.state === 'queued') return;
      this.cache.delete(key);
      // A queued request will fetch after invalidation. Keep it shared until dispatch
      // or until its last consumer unsubscribes and cancels it.
      if (this.inflight.get(key) === entry) this.inflight.delete(key);
      this.retire(entry);
    });
  }

  /** Call when putting a getPhoto() result into a view; completion is not release. */
  retainPhoto(url: SafeUrl | null): void {
    if (!url) return;
    const entry = this.urls.get(url);
    if (!entry) return;
    entry.references++;
    if (entry.revokeTimer !== undefined) {
      clearTimeout(entry.revokeTimer);
      entry.revokeTimer = undefined;
    }
  }

  /** Pair each retained view with a release on replacement, close or destroy. */
  releasePhoto(url: SafeUrl | null): void {
    if (!url) return;
    const entry = this.urls.get(url);
    if (!entry || entry.references === 0) return;
    entry.references--;
    if (entry.evicted) this.scheduleRevoke(entry);
  }

  private retire(entry: PhotoCacheEntry): void {
    entry.evicted = true;
    if (entry.negativeTimer !== undefined) clearTimeout(entry.negativeTimer);
    this.scheduleRevoke(entry);
  }

  private scheduleRevoke(entry: PhotoCacheEntry): void {
    if (entry.pending || entry.references > 0 || entry.revokeTimer !== undefined) return;
    if (!entry.objectUrl || this.destroyed) {
      this.disposeEntry(entry);
      return;
    }
    // Allow Angular to replace the old src before releasing its last URL.
    entry.revokeTimer = this.setTimerOutsideAngular(() => {
      entry.revokeTimer = undefined;
      if (entry.evicted && entry.references === 0) this.disposeEntry(entry);
    }, REVOKE_DELAY_MS);
  }

  private setTimerOutsideAngular(callback: () => void, delayMs: number): ReturnType<typeof setTimeout> {
    return this.ngZone.runOutsideAngular(() => setTimeout(callback, delayMs));
  }
  
  private disposeEntry(entry: PhotoCacheEntry): void {
    if (entry.revokeTimer !== undefined) clearTimeout(entry.revokeTimer);
    if (entry.negativeTimer !== undefined) clearTimeout(entry.negativeTimer);
    if (entry.objectUrl) URL.revokeObjectURL(entry.objectUrl);
    if (entry.safeUrl) this.urls.delete(entry.safeUrl);
    entry.objectUrl = undefined;
    this.entries.delete(entry);
  }

  // A cancelled beforeunload leaves the same service and its views in use.
  ngOnDestroy(): void {
    if (this.destroyed) return;
    this.destroyed = true;
    this.updateQueueWaitTimer();
    this.destroying$.next();
    this.destroying$.complete();
    this.queue.splice(0).forEach(entry => {
      entry.pending = false;
      entry.state = 'complete';
      entry.result.complete();
    });
    this.inflight.clear();
    this.entries.forEach((entry) => this.disposeEntry(entry));
    this.cache.clear();
  }
}
