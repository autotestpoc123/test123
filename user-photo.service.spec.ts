import { fakeAsync, TestBed, tick } from '@angular/core/testing';
import { NgZone, provideZoneChangeDetection } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { DomSanitizer, SafeUrl } from '@angular/platform-browser';
import { HttpClientTestingModule, HttpTestingController } from '@angular/common/http/testing';
import { UserPhotoService } from './user-photo.service';
import { URL_GET_USER_PHOTO } from '../data/constants';

describe('UserPhotoService', () => {
  let service: UserPhotoService;
  let httpMock: HttpTestingController;
  let createdUrls: string[];
  let revokedUrls: string[];
  let originalCreate: typeof URL.createObjectURL;
  let originalRevoke: typeof URL.revokeObjectURL;

  beforeEach(() => {
    TestBed.configureTestingModule({
      imports: [HttpClientTestingModule],
      providers: [UserPhotoService, provideZoneChangeDetection()],
    });
    service = TestBed.inject(UserPhotoService);
    httpMock = TestBed.inject(HttpTestingController);

    createdUrls = [];
    revokedUrls = [];
    originalCreate = URL.createObjectURL;
    originalRevoke = URL.revokeObjectURL;
    URL.createObjectURL = (blob: any) => {
      const fake = 'blob:fake-' + createdUrls.length;
      createdUrls.push(fake);
      return fake;
    };
    URL.revokeObjectURL = (url: string) => {
      revokedUrls.push(url);
    };
  });

  afterEach(() => {
    httpMock.verify();
    service.ngOnDestroy();
    URL.createObjectURL = originalCreate;
    URL.revokeObjectURL = originalRevoke;
  });

  it('returns null for missing msid without HTTP call', (done) => {
    service.getPhoto(undefined).subscribe((url) => {
      expect(url).toBeNull();
      done();
    });
    httpMock.expectNone(() => true);
  });

  it('returns null for malformed msid without HTTP call', (done) => {
    service.getPhoto('../../etc/passwd').subscribe((url) => {
      expect(url).toBeNull();
      done();
    });
    httpMock.expectNone(() => true);
  });

  it('returns null on 204 No Content', (done) => {
    service.getPhoto('abc123').subscribe((url) => {
      expect(url).toBeNull();
      done();
    });
    const req = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123');
    req.flush(null, { status: 204, statusText: 'No Content' });
  });

  it('returns null on 404 without bubbling error', (done) => {
    service.getPhoto('abc123').subscribe({
      next: (url) => {
        expect(url).toBeNull();
        done();
      },
      error: () => fail('should not error'),
    });
    const req = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123');
    req.flush(new Blob(['not found'], { type: 'image/jpeg' }), { status: 404, statusText: 'Not Found' });
  });

  it('wraps blob into SafeUrl on success', (done) => {
    service.getPhoto('abc123').subscribe((url) => {
      expect(url).not.toBeNull();
      expect(createdUrls.length).toBe(1);
      done();
    });
    const req = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123');
    req.flush(new Blob(['x'], { type: 'image/jpeg' }), { status: 200, statusText: 'OK' });
  });

  it('emits null for a 403 and retries on the first subscription after 30 seconds', fakeAsync(() => {
    const warn = spyOn(console, 'warn');
    const photo = service.getPhoto('privateid', 256);
    const url = URL_GET_USER_PHOTO + 'privateid?size=256';
    const results: (SafeUrl | null)[] = [];
    photo.subscribe(value => results.push(value));
    httpMock.expectOne(url).flush(null, { status: 403, statusText: 'Forbidden' });
    expect(results).toEqual([null]);
    expect(warn).toHaveBeenCalledOnceWith('[user-photo] request-failed', jasmine.objectContaining({
      size: 256, status: 403,
    }));
    expect(JSON.stringify(warn.calls.allArgs())).not.toContain('privateid');

    tick(29_999);
    photo.subscribe(value => results.push(value));
    expect(results).toEqual([null, null]);
    httpMock.expectNone(url);
    tick(1);
    httpMock.expectNone(url);
    photo.subscribe(value => results.push(value));
    photo.subscribe(value => results.push(value));
    httpMock.expectOne(url).flush(new Blob(['jpeg'], { type: 'image/jpeg' }));
    expect(results.length).toBe(4);
    expect(results[2]).not.toBeNull();
    expect(results[3]).toBe(results[2]);
    expect(warn).toHaveBeenCalledTimes(1);
  }));

  it('deduplicates concurrent requests for same msid', () => {
    service.getPhoto('abc123').subscribe();
    service.getPhoto('abc123').subscribe();
    service.getPhoto('ABC123').subscribe();
    const reqs = httpMock.match(URL_GET_USER_PHOTO + 'abc123');
    expect(reqs.length).toBe(1);
    reqs[0].flush(new Blob(['x'], { type: 'image/jpeg' }), { status: 200, statusText: 'OK' });
  });

  for (const mime of ['text/html', 'application/json', 'image/svg+xml', '']) {
    it(`rejects 200 ${mime || 'missing MIME'} without creating a URL and retries after 30 seconds`, fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const received: (SafeUrl | null)[] = [];
      service.getPhoto('invalidmime', 48).subscribe(url => received.push(url));
      httpMock.expectOne(URL_GET_USER_PHOTO + 'invalidmime?size=48')
        .flush(new Blob(['unexpected'], { type: mime }));
      expect(received).toEqual([null]);
      expect(createdUrls).toEqual([]);
      expect(warn).toHaveBeenCalledWith('[user-photo] request-failed', jasmine.objectContaining({
        message: `Unexpected photo content type: ${mime || '(missing)'}`,
      }));
      tick(29_999);
      service.getPhoto('invalidmime', 48).subscribe(url => expect(url).toBeNull());
      httpMock.expectNone(URL_GET_USER_PHOTO + 'invalidmime?size=48');
      tick(2);
      service.getPhoto('invalidmime', 48).subscribe(url => expect(url).not.toBeNull());
      httpMock.expectOne(URL_GET_USER_PHOTO + 'invalidmime?size=48')
        .flush(new Blob(['jpeg'], { type: 'image/jpeg' }));
      expect(createdUrls.length).toBe(1);
    }));
  }

  it('keeps unexpected response header values out of photo diagnostics', fakeAsync(() => {
    const warn = spyOn(console, 'warn');
    service.getPhoto('privateid', 256).subscribe(photo => expect(photo).toBeNull());
    httpMock.expectOne(URL_GET_USER_PHOTO + 'privateid?size=256')
      .flush(new Blob(['unexpected']), { headers: { 'Content-Type': 'text/privateid' } });
    expect(warn).toHaveBeenCalledOnceWith('[user-photo] request-failed', jasmine.objectContaining({
      size: 256, message: 'Unexpected photo content type: (other)',
    }));
    expect(JSON.stringify(warn.calls.allArgs())).not.toContain('privateid');
    expect(createdUrls).toEqual([]);
    tick(30_000);
  }));

  it('accepts a JPEG header with case and parameters when the blob type is missing', () => {
    service.getPhoto('jpegheader', 256).subscribe(url => expect(url).not.toBeNull());
    httpMock.expectOne(URL_GET_USER_PHOTO + 'jpegheader?size=256')
      .flush(new Blob(['jpeg']), { headers: { 'Content-Type': 'IMAGE/JPEG; charset=binary' } });
    expect(createdUrls.length).toBe(1);
  });

  it('rejects an HTML response header even if the blob claims JPEG and releases the queue slot', () => {
    spyOn(console, 'warn');
    const busy = fillRequestSlots();
    service.getPhoto('afterinvalid', 48).subscribe();
    busy[0].flush(new Blob(['html'], { type: 'image/jpeg' }), {
      headers: { 'Content-Type': 'text/html' },
    });
    expect(createdUrls).toEqual([]);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'afterinvalid?size=48').flush(null);
    busy.slice(1).forEach(request => request.flush(null));
  });

  function fillRequestSlots(count = 4) {
    const sizes = [48, 48, 48, 256] as const;
    return sizes.slice(0, count).map((size, i) => {
      const id = 'busy' + i;
      service.getPhoto(id, size).subscribe();
      return httpMock.expectOne(URL_GET_USER_PHOTO + id + '?size=' + size);
    });
  }

  describe('one-hour cache freshness', () => {
    const HOUR = 60 * 60 * 1000;
    const photoUrl = URL_GET_USER_PHOTO + 'abc123?size=48';
    const jpeg = () => new Blob(['photo'], { type: 'image/jpeg' });

    it('revalidates both sizes after a page reload before the previous hour expires', fakeAsync(() => {
      const sizes = [48, 256] as const;
      const previous = new Map<number, SafeUrl | null>();
      for (const size of sizes) {
        const url = URL_GET_USER_PHOTO + `abc123?size=${size}`;
        service.getPhoto('abc123', size).subscribe(photo => previous.set(size, photo));
        httpMock.expectOne(url).flush(jpeg());
      }
      tick(5 * 60_000);
      for (const size of sizes) {
        service.getPhoto('abc123', size).subscribe(photo => expect(photo).toBe(previous.get(size)!));
      }
      httpMock.expectNone(() => true);

      // A full page reload creates a new service while the browser may still
      // have fresh HTTP responses for the exact same URLs.
      service.ngOnDestroy();
      service = new UserPhotoService(TestBed.inject(HttpClient), TestBed.inject(DomSanitizer), TestBed.inject(NgZone));
      for (const size of sizes) {
        const url = URL_GET_USER_PHOTO + `abc123?size=${size}`;
        const refreshed: (SafeUrl | null)[] = [];
        service.getPhoto('abc123', size).subscribe(photo => refreshed.push(photo));
        const request = httpMock.expectOne(url);
        expect(request.request.headers.get('Cache-Control')).toBe('no-cache');
        request.flush(jpeg());
        expect(refreshed.length).toBe(1);
        expect(refreshed[0]).not.toBe(previous.get(size)!);
        service.getPhoto('abc123', size).subscribe(photo => expect(photo).toBe(refreshed[0]));
      }
      httpMock.expectNone(() => true);
    }));

    it('revalidates a photo evicted by the LRU even before its memory TTL expires', () => {
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      overflowCache();
      service.getPhoto('abc123', 48).subscribe();
      const evicted = httpMock.expectOne(photoUrl);
      expect(evicted.request.headers.get('Cache-Control')).toBe('no-cache');
      evicted.flush(jpeg());
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectNone(() => true);
    });

    it('revalidates at one hour on subscription, without extending freshness on cache hits', fakeAsync(() => {
      let original: SafeUrl | null = null;
      service.getPhoto('abc123', 48).subscribe(url => original = url);
      const initial = httpMock.expectOne(photoUrl);
      expect(initial.request.headers.get('Cache-Control')).toBe('no-cache');
      initial.flush(jpeg());
      const deferred = service.getPhoto('abc123', 48);
      tick(HOUR / 2);
      service.getPhoto('ABC123', 48).subscribe(url => expect(url).toBe(original));
      tick(HOUR / 2 - 1);
      service.getPhoto('abc123', 48).subscribe(url => expect(url).toBe(original));
      httpMock.expectNone(() => true);
      tick(1);
      deferred.subscribe(url => expect(url).not.toBe(original));
      const refreshed = httpMock.expectOne(photoUrl);
      expect(refreshed.request.headers.get('Cache-Control')).toBe('no-cache');
      refreshed.flush(jpeg());
      tick(5_001);
      expect(revokedUrls).toEqual([createdUrls[0]]);
    }));

    it('does not poll, emit again, or revoke a displayed image merely because its TTL elapsed', fakeAsync(() => {
      const received: (SafeUrl | null)[] = [];
      const subscription = service.getPhoto('abc123', 48).subscribe(url => {
        received.push(url);
        service.retainPhoto(url);
      });
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR * 3);
      expect(subscription.closed).toBeTrue();
      expect(received.length).toBe(1);
      expect(revokedUrls).toEqual([]);
      httpMock.expectNone(() => true);
      service.releasePhoto(received[0]);
    }));

    it('shares active work just before timeout and starts the TTL when the response arrives', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const received: (SafeUrl | null)[] = [];
      service.getPhoto('abc123', 48).subscribe(url => received.push(url));
      const active = httpMock.expectOne(photoUrl);
      service.getPhoto('ABC123', 48).subscribe(url => received.push(url));
      tick(14_999);
      httpMock.expectNone(() => true);
      expect(active.cancelled).toBeFalse();
      active.flush(jpeg());
      expect(received.length).toBe(2);
      expect(received[0]).toBe(received[1]);
      tick(HOUR - 1);
      expect(warn).not.toHaveBeenCalled();
      service.getPhoto('abc123', 48).subscribe(url => expect(url).toBe(received[0]));
      httpMock.expectNone(() => true);
      tick(1);
      service.getPhoto('abc123', 48).subscribe();
      expect(httpMock.expectOne(photoUrl).request.headers.get('Cache-Control')).toBe('no-cache');
      service.ngOnDestroy();
    }));

    it('keeps freshness independent for small, large, and original photos', fakeAsync(() => {
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR / 2);
      service.getPhoto('abc123', 256).subscribe();
      httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=256').flush(jpeg());
      service.getPhoto('abc123').subscribe();
      httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123').flush(jpeg());
      tick(HOUR / 2);
      service.getPhoto('abc123', 48).subscribe();
      const small = httpMock.expectOne(photoUrl);
      expect(small.request.headers.get('Cache-Control')).toBe('no-cache');
      service.getPhoto('abc123', 256).subscribe();
      service.getPhoto('abc123').subscribe();
      httpMock.expectNone(() => true);
      small.flush(jpeg());
      tick(5_001);
    }));

    for (const status of [204, 404]) {
      it(`expires a ${status} empty result after one hour so a newly available photo can load`, fakeAsync(() => {
        service.getPhoto('abc123', 48).subscribe(url => expect(url).toBeNull());
        httpMock.expectOne(photoUrl).flush(null, { status, statusText: 'Empty photo' });
        tick(HOUR - 1);
        service.getPhoto('abc123', 48).subscribe(url => expect(url).toBeNull());
        httpMock.expectNone(() => true);
        tick(1);
        httpMock.expectNone(() => true);
        service.getPhoto('abc123', 48).subscribe(url => expect(url).not.toBeNull());
        const available = httpMock.expectOne(photoUrl);
        expect(available.request.headers.get('Cache-Control')).toBe('no-cache');
        available.flush(jpeg());
      }));
    }

    it('shares queued revalidation within the four-request limit and starts freshness after queueing', fakeAsync(() => {
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR);
      const busy = fillRequestSlots();
      let deliveries = 0;
      const leaving = service.getPhoto('abc123', 48).subscribe(() => fail('view left'));
      service.getPhoto('ABC123', 48).subscribe(() => deliveries++);
      service.getPhoto('abc123', 48).subscribe(() => deliveries++);
      leaving.unsubscribe();
      tick(4_000);
      httpMock.expectNone(() => true);
      busy[0].flush(null);
      const queued = httpMock.expectOne(photoUrl);
      expect(queued.request.headers.get('Cache-Control')).toBe('no-cache');
      service.getPhoto('ABC123', 48).subscribe(() => deliveries++);
      httpMock.expectNone(() => true);
      queued.flush(jpeg());
      expect(deliveries).toBe(3);
      busy.slice(1).forEach(request => request.flush(null));
      tick(HOUR - 1);
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectNone(() => true);
    }));

    it('keeps an expired URL alive for all existing owners while caching the replacement', fakeAsync(() => {
      let old: SafeUrl | null = null;
      let replacement: SafeUrl | null = null;
      service.getPhoto('abc123', 48).subscribe(url => {
        old = url;
        service.retainPhoto(url);
        service.retainPhoto(url);
      });
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR);
      service.getPhoto('abc123', 48).subscribe(url => replacement = url);
      httpMock.expectOne(photoUrl).flush(jpeg());
      expect(replacement).not.toBe(old);
      tick(5_001);
      expect(revokedUrls).toEqual([]);
      service.releasePhoto(old);
      tick(5_001);
      expect(revokedUrls).toEqual([]);
      service.releasePhoto(old);
      tick(5_001);
      expect(revokedUrls).toEqual([createdUrls[0]]);
      service.getPhoto('abc123', 48).subscribe(url => expect(url).toBe(replacement));
      httpMock.expectNone(() => true);
    }));

    it('retries a failed revalidation after thirty seconds instead of caching the error for an hour', fakeAsync(() => {
      spyOn(console, 'warn');
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR);
      service.getPhoto('abc123', 48).subscribe(url => expect(url).toBeNull());
      httpMock.expectOne(photoUrl).flush(null, { status: 503, statusText: 'Unavailable' });
      tick(29_999);
      service.getPhoto('abc123', 48).subscribe(url => expect(url).toBeNull());
      httpMock.expectNone(() => true);
      tick(1);
      service.getPhoto('abc123', 48).subscribe(url => expect(url).not.toBeNull());
      httpMock.expectOne(photoUrl).flush(jpeg());
    }));

    it('does not let the expiry of one MSID affect another MSID with the same prefix', fakeAsync(() => {
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      tick(HOUR / 2);
      let other: SafeUrl | null = null;
      service.getPhoto('abc1234', 48).subscribe(url => other = url);
      httpMock.expectOne(URL_GET_USER_PHOTO + 'abc1234?size=48').flush(jpeg());
      tick(HOUR / 2);
      service.getPhoto('abc123', 48).subscribe();
      httpMock.expectOne(photoUrl).flush(jpeg());
      service.getPhoto('abc1234', 48).subscribe(url => expect(url).toBe(other));
      httpMock.expectNone(() => true);
      tick(5_001);
    }));
  });

  describe('request deadlines', () => {
    it('releases all four stalled slots including abandoned work and gives the next batch its own deadline', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const busy = fillRequestSlots(3);
      const leaving = service.getPhoto('abandoned', 256).subscribe();
      busy.push(httpMock.expectOne(URL_GET_USER_PHOTO + 'abandoned?size=256'));
      leaving.unsubscribe();
      const results: (SafeUrl | null)[] = [];
      const shared = service.getPhoto('busy0', 48).subscribe(url => results.push(url));
      for (let i = 0; i < 5; i++) {
        service.getPhoto('queued' + i, 48).subscribe();
      }

      tick(19_999);
      expect(busy.every(req => !req.cancelled)).toBeTrue();
      httpMock.expectNone(() => true);
      tick(1);
      expect(busy.every(req => req.cancelled)).toBeTrue();
      expect(results).toEqual([null]);
      expect(shared.closed).toBeTrue();
      const watchdogs = warn.calls.allArgs().filter(([label]) => label === '[user-photo] request-watchdog');
      expect(watchdogs.length).toBe(4);
      const next = httpMock.match(() => true);
      expect(next.map(r => r.request.url)).toEqual([0, 1, 2].map(i =>
        URL_GET_USER_PHOTO + 'queued' + i + '?size=48'));
      tick(10_000);
      expect(next.every(req => !req.cancelled)).toBeTrue();
      next.forEach(req => req.flush(null));
      httpMock.expectOne(URL_GET_USER_PHOTO + 'queued3?size=48').flush(null);
      httpMock.expectOne(URL_GET_USER_PHOTO + 'queued4?size=48').flush(null);
      tick(20_000);
    }));

    it('times out abandoned active work, clears inflight and retries only after the 30s error TTL', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const url = URL_GET_USER_PHOTO + 'privateid?size=256';
      const leaving = service.getPhoto('privateid', 256).subscribe();
      const pending = httpMock.expectOne(url);
      expect(pending.request.timeout).toBe(15_000);
      leaving.unsubscribe();
      tick(20_000);
      expect(pending.cancelled).toBeTrue();
      expect(warn).toHaveBeenCalledOnceWith('[user-photo] request-watchdog', jasmine.objectContaining({
        requestId: jasmine.any(Number), size: 256, queueWaitMs: 0, httpDurationMs: 20_000,
        activeRequests: 1, queueLength: 0, inflightCount: 1,
      }));
      expect(JSON.stringify(warn.calls.allArgs())).not.toContain('privateid');
      tick(29_999);
      const results: (SafeUrl | null)[] = [];
      service.getPhoto('privateid', 256).subscribe(photo => results.push(photo));
      expect(results).toEqual([null]);
      httpMock.expectNone(url);
      tick(1);
      service.getPhoto('privateid', 256).subscribe(photo => results.push(photo));
      httpMock.expectOne(url).flush(new Blob(['retry'], { type: 'image/jpeg' }));
      expect(results.length).toBe(2);
      expect(results[1]).not.toBeNull();
    }));

    it('distinguishes a network failure from a timeout without exposing the request URL', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      service.getPhoto('privateid', 48).subscribe();
      httpMock.expectOne(URL_GET_USER_PHOTO + 'privateid?size=48').error(new ProgressEvent('error'));
      expect(warn).toHaveBeenCalledOnceWith('[user-photo] request-failed', jasmine.objectContaining({
        status: 0, size: 48,
      }));
      expect(JSON.stringify(warn.calls.allArgs())).not.toContain('privateid');
      tick(30_000);
    }));

    it('cancels the watchdog on destruction without logging a timeout', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const busy = fillRequestSlots();
      service.getPhoto('waiting', 256).subscribe();
      service.ngOnDestroy();
      tick(30_000);
      expect(busy.every(req => req.cancelled)).toBeTrue();
      expect(warn).not.toHaveBeenCalled();
    }));
  });

  describe('reclaiming active requests for queued profiles', () => {
    const jpeg = new Blob(['photo'], { type: 'image/jpeg' });
    const url = (id: string, size: 48 | 256 = 256) => URL_GET_USER_PHOTO + id + '?size=' + size;

    function start(id: string, size: 48 | 256 = 256) {
      const view = service.getPhoto(id, size).subscribe();
      const request = httpMock.expectOne(url(id, size));
      return { view, request };
    }

    it('dispatches Bob immediately after Alice left and allows an immediate retry of Alice', () => {
      const warn = spyOn(console, 'warn');
      start('bob', 48).request.flush(jpeg);
      const busy = fillRequestSlots(3);
      const alice = start('alice');
      alice.view.unsubscribe();
      expect(alice.request.cancelled).toBeFalse();

      const thumbnail = jasmine.createSpy('thumbnail');
      service.getPhoto('bob', 48).subscribe(thumbnail);
      expect(thumbnail).toHaveBeenCalledOnceWith(jasmine.anything());
      const bob = start('bob');
      expect(alice.request.cancelled).toBeTrue();
      expect(busy.every(r => !r.cancelled)).toBeTrue();

      const retry = jasmine.createSpy('retry');
      service.getPhoto('alice', 256).subscribe(retry);
      httpMock.expectNone(url('alice'));
      bob.request.flush(jpeg);
      httpMock.expectOne(url('alice')).flush(jpeg);
      expect(retry).toHaveBeenCalledOnceWith(jasmine.anything());
      expect(warn).not.toHaveBeenCalled();
      busy.forEach(r => r.flush(null));
    });

    it('wakes the oldest waiting profile only when the last shared consumer leaves', () => {
      const busy = fillRequestSlots(3);
      const alice = start('alice');
      const other = service.getPhoto('ALICE', 256).subscribe();
      service.getPhoto('bob', 256).subscribe();
      service.getPhoto('charlie', 256).subscribe();
      alice.view.unsubscribe();
      expect(alice.request.cancelled).toBeFalse();
      httpMock.expectNone(() => true);

      other.unsubscribe();
      expect(alice.request.cancelled).toBeTrue();
      const bob = httpMock.expectOne(url('bob'));
      httpMock.expectNone(url('charlie'));
      bob.flush(null);
      httpMock.expectOne(url('charlie')).flush(jpeg);
      busy.forEach(r => r.flush(null));
    });

    it('protects an orphan that regained a consumer before a profile queued', () => {
      const busy = fillRequestSlots(3);
      const alice = start('alice');
      alice.view.unsubscribe();
      const returned = jasmine.createSpy('returned');
      service.getPhoto('ALICE', 256).subscribe(returned);
      service.getPhoto('bob', 256).subscribe();
      httpMock.expectNone(() => true);
      expect(alice.request.cancelled).toBeFalse();

      alice.request.flush(jpeg);
      expect(returned).toHaveBeenCalledOnceWith(jasmine.anything());
      httpMock.expectOne(url('bob')).flush(jpeg);
      busy.forEach(r => r.flush(null));
    });

    it('keeps abandoned work cacheable when a free slot can start the new profile', () => {
      const busy = fillRequestSlots(2);
      const alice = start('alice');
      alice.view.unsubscribe();
      const bob = start('bob');
      expect(alice.request.cancelled).toBeFalse();
      alice.request.flush(jpeg);
      const cached = jasmine.createSpy('cached');
      service.getPhoto('alice', 256).subscribe(cached);
      expect(cached).toHaveBeenCalledOnceWith(jasmine.anything());
      bob.request.flush(null);
      busy.forEach(r => r.flush(null));
    });

    it('does not reclaim a slot for a withdrawn profile or waiting thumbnails alone', () => {
      const busy = fillRequestSlots(3);
      const alice = start('alice');
      const bob = service.getPhoto('bob', 256).subscribe();
      service.getPhoto('tree', 48).subscribe();
      bob.unsubscribe();
      alice.view.unsubscribe();
      expect(alice.request.cancelled).toBeFalse();
      httpMock.expectNone(() => true);
      alice.request.flush(jpeg);
      httpMock.expectNone(() => true);
      busy[0].flush(null);
      httpMock.expectOne(url('tree', 48)).flush(null);
      busy.slice(1).forEach(r => r.flush(null));
    });

    it('cancels just one of several orphaned thumbnails and restores its thumbnail capacity', () => {
      const busy = fillRequestSlots(1);
      const orphans = [start('one', 48), start('two', 48)];
      const alice = start('alice');
      orphans.forEach(old => old.view.unsubscribe());
      service.getPhoto('tree', 48).subscribe();
      expect(orphans.every(old => !old.request.cancelled)).toBeTrue();

      const bob = start('bob');
      expect(orphans.filter(old => old.request.cancelled).length).toBe(1);
      expect(alice.request.cancelled).toBeFalse();
      httpMock.expectNone(url('tree', 48));
      bob.request.flush(jpeg);
      const tree = httpMock.expectOne(url('tree', 48));
      service.getPhoto('more', 48).subscribe();
      alice.request.flush(null);
      httpMock.expectNone(url('more', 48));
      tree.flush(jpeg);
      httpMock.expectOne(url('more', 48)).flush(null);
      orphans.filter(old => !old.request.cancelled).forEach(old => old.request.flush(jpeg));
      busy[0].flush(null);
    });

    it('does not evict a newer cache entry when reclaiming an invalidated active request', () => {
      const old = start('alice');
      old.view.unsubscribe();
      service.invalidate('alice', 256);
      const current = jasmine.createSpy('current');
      service.getPhoto('alice', 256).subscribe(current);
      httpMock.expectOne(url('alice')).flush(jpeg);
      const busy = fillRequestSlots(3);

      const bob = start('bob');
      expect(old.request.cancelled).toBeTrue();
      service.getPhoto('alice', 256).subscribe(current);
      expect(current).toHaveBeenCalledTimes(2);
      expect(current.calls.argsFor(0)[0]).not.toBeNull();
      expect(current.calls.argsFor(1)[0]).toBe(current.calls.argsFor(0)[0]);
      bob.request.flush(null);
      busy.forEach(r => r.flush(null));
    });

    it('uses the slot already finishing when a result callback requests another profile', () => {
      const busy = fillRequestSlots(2);
      const orphan = start('old');
      orphan.view.unsubscribe();
      const alice = service.getPhoto('alice', 256);
      alice.subscribe(() => service.getPhoto('bob', 256).subscribe());
      httpMock.expectOne(url('alice')).flush(jpeg);
      expect(orphan.request.cancelled).toBeFalse();
      httpMock.expectOne(url('bob')).flush(jpeg);
      const cached = jasmine.createSpy('cached');
      alice.subscribe(cached);
      expect(cached).toHaveBeenCalledOnceWith(jasmine.anything());
      orphan.request.flush(null);
      busy.forEach(r => r.flush(null));
    });

    it('reuses all slots after cancellation, success, failure and watchdog expiry', fakeAsync(() => {
      const warn = spyOn(console, 'warn');
      const busy = fillRequestSlots(3);
      const alice = start('alice');
      alice.view.unsubscribe();
      const bob = start('bob');
      expect(alice.request.cancelled).toBeTrue();
      bob.request.flush(jpeg);
      busy[0].flush(jpeg);
      busy[1].error(new ProgressEvent('error'));
      tick(20_000);
      expect(busy[2].cancelled).toBeTrue();
      expect(warn.calls.allArgs().map(args => args[0])).toEqual([
        '[user-photo] request-failed', '[user-photo] request-watchdog',
      ]);

      const batch = [start('next1', 48), start('next2', 48), start('next3', 48), start('next4')];
      service.getPhoto('fifth', 256).subscribe();
      httpMock.expectNone(url('fifth'));
      batch[0].request.flush(null);
      httpMock.expectOne(url('fifth')).flush(jpeg);
      batch.slice(1).forEach(({ request }) => request.flush(null));
      tick(30_000);
      expect(warn).toHaveBeenCalledTimes(2);
    }));
  });

  it('shares a three-request limit across thumbnails and unsized originals', () => {
    let delivered = 0;
    for (let i = 0; i < 50; i++) {
      service.getPhoto('person' + i, i % 2 === 0 ? 48 : undefined).subscribe(() => delivered++);
    }
    let batch = httpMock.match(() => true);
    expect(batch.length).toBe(3);
    while (batch.length) {
      batch.forEach(request => request.flush(new Blob(['photo'], { type: 'image/jpeg' })));
      batch = httpMock.match(() => true);
      expect(batch.length).toBeLessThanOrEqual(3);
    }
    expect(delivered).toBe(50);
  });

  it('dispatches high, visible and prefetch in order and preserves FIFO within each tier', () => {
    const busy = fillRequestSlots();
    service.getPhoto('prefetch1', 48, () => 'prefetch').subscribe();
    service.getPhoto('visible1', 48).subscribe();
    service.getPhoto('high1', 256, () => 'visible').subscribe();
    service.getPhoto('visible2', 48).subscribe();
    service.getPhoto('prefetch2', 48, () => 'prefetch').subscribe();
    service.getPhoto('high2', 256).subscribe();
    httpMock.expectNone(() => true);

    const order: string[] = [];
    busy[0].flush(null);
    for (let i = 0; i < 6; i++) {
      const next = httpMock.expectOne(() => true);
      order.push(next.request.url.slice(URL_GET_USER_PHOTO.length).split('?')[0]);
      next.flush(null);
    }
    expect(order).toEqual(['high1', 'high2', 'visible1', 'visible2', 'prefetch1', 'prefetch2']);
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('sends one shared 256 request before small viewport work, without reading layout for it', () => {
    const busy = fillRequestSlots();
    const viewport = jasmine.createSpy('viewport').and.returnValue('visible');
    service.getPhoto('orguser', 48, viewport).subscribe();
    const results: (SafeUrl | null)[] = [];
    service.getPhoto('alice', 256, () => 'visible').subscribe(url => results.push(url));
    service.getPhoto('ALICE', 256).subscribe(url => results.push(url));

    busy[0].flush(null);
    expect(viewport).not.toHaveBeenCalled();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'alice?size=256')
      .flush(new Blob(['jpeg'], { type: 'image/jpeg' }));
    expect(results.length).toBe(2);
    expect(results[0]).not.toBeNull();
    expect(results[0]).toBe(results[1]);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'orguser?size=48').flush(null);
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('reports a slow queue and a long-running shared request once each with separate durations', fakeAsync(() => {
    const warn = spyOn(console, 'warn');
    const busy = fillRequestSlots();
    const photo = service.getPhoto('privateid', 256);
    photo.subscribe();
    tick(4_999);
    photo.subscribe();
    expect(warn).not.toHaveBeenCalled();
    tick(1);
    expect(warn).toHaveBeenCalledOnceWith('[user-photo] queue-wait', jasmine.objectContaining({
      size: 256, queueWaitMs: 5_000, httpDurationMs: 0, queueLength: 1, activeRequests: 4,
    }));
    tick(1_000);
    busy.forEach(request => request.flush(null));
    const request = httpMock.expectOne(URL_GET_USER_PHOTO + 'privateid?size=256');
    tick(4_999);
    photo.subscribe();
    expect(warn).toHaveBeenCalledTimes(1);
    tick(1);
    photo.subscribe();
    photo.subscribe();
    expect(warn).toHaveBeenCalledWith('[user-photo] inflight-wait', jasmine.objectContaining({
      requestId: warn.calls.first()?.args[1].requestId, size: 256,
      queueWaitMs: 6_000, httpDurationMs: 5_000, queueLength: 0, activeRequests: 1,
    }));
    request.flush(null);
    tick(30_000);
    photo.subscribe();
    expect(warn).toHaveBeenCalledTimes(2);
    expect(JSON.stringify(warn.calls.allArgs())).not.toContain('privateid');
  }));

  it('groups slow thumbnail queue warnings without masking a waiting profile', fakeAsync(() => {
    const warn = spyOn(console, 'warn');
    fillRequestSlots();
    const thumbnails = Array.from({ length: 50 }, (_, i) => service.getPhoto('org' + i, 48).subscribe());
    tick(200);
    service.getPhoto('profile', 256).subscribe();
    thumbnails[0].unsubscribe();
    tick(4_800);
    expect(warn).toHaveBeenCalledTimes(1);
    expect(warn).toHaveBeenCalledWith('[user-photo] queue-wait', jasmine.objectContaining({
      size: 48, queueWaitMs: 5_000, queueLength: 50,
    }));
    tick(200);
    expect(warn).toHaveBeenCalledWith('[user-photo] queue-wait', jasmine.objectContaining({
      size: 256, queueWaitMs: 5_000, queueLength: 50,
    }));
    tick(5_000);
    expect(warn).toHaveBeenCalledTimes(2);
    service.ngOnDestroy();
  }));

  it('does not warn or issue HTTP for a cancelled queued profile request', fakeAsync(() => {
    const warn = spyOn(console, 'warn');
    const busy = fillRequestSlots();
    const sub = service.getPhoto('alice', 256).subscribe();
    tick(4_999);
    sub.unsubscribe();
    tick(1_000);
    busy.forEach(request => request.flush(null));
    expect(warn).not.toHaveBeenCalled();
    httpMock.expectNone(URL_GET_USER_PHOTO + 'alice?size=256');
  }));

  it('dispatches visible photos before queued prefetch photos and keeps equal priorities FIFO', () => {
    const busy = fillRequestSlots();
    service.getPhoto('nearby1', 48, () => 'prefetch').subscribe();
    service.getPhoto('nearby2', 48, () => 'prefetch').subscribe();
    service.getPhoto('visible1', 48).subscribe();
    httpMock.expectNone(URL_GET_USER_PHOTO + 'visible1?size=48');
    busy[0].flush(null, { status: 204, statusText: 'No Content' });
    const visible = httpMock.expectOne(URL_GET_USER_PHOTO + 'visible1?size=48');
    expect(visible.request.method).toBe('GET');
    visible.flush(new Blob(['visible'], { type: 'image/jpeg' }));
    httpMock.expectOne(URL_GET_USER_PHOTO + 'nearby1?size=48').flush(new Blob(['nearby'], { type: 'image/jpeg' }));
    httpMock.expectOne(URL_GET_USER_PHOTO + 'nearby2?size=48').flush(new Blob(['nearby'], { type: 'image/jpeg' }));
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('re-evaluates viewport priority when a slot becomes available', () => {
    const busy = fillRequestSlots();
    let nowVisible = false;
    service.getPhoto('firstnearby', 48, () => 'prefetch').subscribe();
    service.getPhoto('scrolltarget', 48, () => nowVisible ? 'visible' : 'prefetch').subscribe();
    nowVisible = true;
    busy[0].flush(null);
    const target = httpMock.expectOne(URL_GET_USER_PHOTO + 'scrolltarget?size=48');
    expect(target.request.method).toBe('GET');
    target.flush(null);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'firstnearby?size=48').flush(null);
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('removes work only after the last queued consumer leaves and allows re-subscription', () => {
    const busy = fillRequestSlots();
    const photo$ = service.getPhoto('sharedqueued', 48);
    const first = photo$.subscribe();
    const second = photo$.subscribe();
    first.unsubscribe();
    expect(second.closed).toBeFalse();
    busy[0].flush(null);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'sharedqueued?size=48').flush(null);
    second.unsubscribe();
    const unwanted$ = service.getPhoto('unwanted', 48);
    // Refill the free slot so unwanted stays queued.
    service.getPhoto('replacementbusy', 48).subscribe();
    const replacement = httpMock.expectOne(URL_GET_USER_PHOTO + 'replacementbusy?size=48');
    const abandoned = unwanted$.subscribe();
    abandoned.unsubscribe();
    busy[1].flush(null);
    httpMock.expectNone(URL_GET_USER_PHOTO + 'unwanted?size=48');
    unwanted$.subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'unwanted?size=48').flush(null);
    replacement.flush(null);
    busy.slice(2).forEach(request => request.flush(null));
  });

  it('uses the remaining shared consumer priority when a visible consumer leaves', () => {
    const busy = fillRequestSlots();
    service.getPhoto('sharedpriority', 48, () => 'prefetch').subscribe();
    const visible = service.getPhoto('sharedpriority', 48).subscribe();
    service.getPhoto('stillvisible', 48).subscribe();
    visible.unsubscribe();
    busy[0].flush(null);
    const next = httpMock.expectOne(URL_GET_USER_PHOTO + 'stillvisible?size=48');
    expect(next.request.method).toBe('GET');
    next.flush(null);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'sharedpriority?size=48').flush(null);
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('replays cached photos even while every request slot is occupied', () => {
    let photo: SafeUrl | null = null;
    service.getPhoto('cached', 48).subscribe(url => photo = url);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'cached?size=48').flush(new Blob(['cached'], { type: 'image/jpeg' }));
    const busy = fillRequestSlots();
    service.getPhoto('cached', 48).subscribe(url => expect(url).toBe(photo));
    httpMock.expectNone(URL_GET_USER_PHOTO + 'cached?size=48');
    busy.forEach(request => request.flush(null));
  });

  it('keeps an active request alive and cached when its only view leaves', () => {
    const sub = service.getPhoto('started', 48).subscribe();
    const request = httpMock.expectOne(URL_GET_USER_PHOTO + 'started?size=48');
    sub.unsubscribe();
    expect(request.cancelled).toBeFalse();
    request.flush(new Blob(['completed'], { type: 'image/jpeg' }));
    service.getPhoto('started', 48).subscribe(url => expect(url).not.toBeNull());
    httpMock.expectNone(URL_GET_USER_PHOTO + 'started?size=48');
  });

  it('releases a request slot on error and dispatches the next queued photo', () => {
    const warn = spyOn(console, 'warn');
    const busy = fillRequestSlots();
    service.getPhoto('aftererror', 48).subscribe();
    busy[0].flush(null, { status: 503, statusText: 'Unavailable' });
    expect(warn).toHaveBeenCalled();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'aftererror?size=48').flush(null);
    busy.slice(1).forEach(request => request.flush(null));
  });

  it('keeps the existing avatar and loads profile and org tree photos after a cancelled navigation', () => {
    const jpeg = new Blob(['photo'], { type: 'image/jpeg' });
    service.getPhoto('abc123', 48).subscribe(url => service.retainPhoto(url));
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48').flush(jpeg);

    // Karma treats beforeunload as a full reload. Simulate staying on the page.
    const previous = window.onbeforeunload;
    try {
      window.onbeforeunload = event => event.preventDefault();
      window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
    } finally {
      window.onbeforeunload = previous;
    }

    expect(revokedUrls).toEqual([]);
    service.getPhoto('abc123', 256).subscribe(url => expect(url).not.toBeNull());
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=256').flush(jpeg);
    service.getPhoto('xyz789', 48).subscribe(url => expect(url).not.toBeNull());
    httpMock.expectOne(URL_GET_USER_PHOTO + 'xyz789?size=48').flush(jpeg);
  });

  it('completes queued consumers without starting HTTP when destroyed', () => {
    const busy = fillRequestSlots();
    let complete = false;
    service.getPhoto('neverstart', 48).subscribe({ complete: () => complete = true });
    service.ngOnDestroy();
    expect(complete).toBeTrue();
    expect(busy.every(request => request.cancelled)).toBeTrue();
    httpMock.expectNone(URL_GET_USER_PHOTO + 'neverstart?size=48');
  });

  it('invalidate removes entry and schedules revoke', fakeAsync(() => {
    service.getPhoto('abc123').subscribe();
    const req = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123');
    req.flush(new Blob(['x'], { type: 'image/jpeg' }), { status: 200, statusText: 'OK' });
    service.invalidate('abc123');
    expect(revokedUrls.length).toBe(0);
    tick(5_001);
    expect(revokedUrls.length).toBe(1);
    service.getPhoto('abc123').subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123').flush(new Blob(['y'], { type: 'image/jpeg' }));
  }));

  it('LRU: hot entry survives cache overflow', () => {
    // Fill the 400-entry cache with null results, then force actual eviction.
    for (let i = 0; i < 400; i++) {
      const id = 'u' + String(i).padStart(4, '0');
      service.getPhoto(id).subscribe();
      const r = httpMock.expectOne(URL_GET_USER_PHOTO + id);
      r.flush(null, { status: 204, statusText: 'No Content' });
    }

    // Touch the first-inserted entry to refresh its LRU position
    service.getPhoto('u0000').subscribe();
    httpMock.expectNone(URL_GET_USER_PHOTO + 'u0000');

    // Insert one more distinct entry -> triggers eviction of the actual LRU
    service.getPhoto('u9999').subscribe();
    const r9999 = httpMock.expectOne(URL_GET_USER_PHOTO + 'u9999');
    r9999.flush(null, { status: 204, statusText: 'No Content' });

    // u0000 should still be cached (was refreshed, not the oldest anymore).
    // u0001 was the true LRU after refresh and should be evicted.
    service.getPhoto('u0000').subscribe();
    httpMock.expectNone(URL_GET_USER_PHOTO + 'u0000');

    service.getPhoto('u0001').subscribe();
    const r0001 = httpMock.expectOne(URL_GET_USER_PHOTO + 'u0001');
    expect(r0001.request.method).toBe('GET');
    r0001.flush(null, { status: 204, statusText: 'No Content' });
  });

  function overflowCache(): void {
    for (let i = 0; i < 400; i++) {
      const id = 'overflow' + i;
      service.getPhoto(id, 48).subscribe();
      httpMock.expectOne(URL_GET_USER_PHOTO + id + '?size=48')
        .flush(null, { status: 204, statusText: 'No Content' });
    }
  }

  it('deduplicates an active request even after LRU eviction', () => {
    const received: (SafeUrl | null)[] = [];
    service.getPhoto('activeevicted', 48).subscribe(url => received.push(url));
    const active = httpMock.expectOne(URL_GET_USER_PHOTO + 'activeevicted?size=48');
    overflowCache();
    service.getPhoto('activeevicted', 48).subscribe(url => received.push(url));
    httpMock.expectNone(URL_GET_USER_PHOTO + 'activeevicted?size=48');
    active.flush(new Blob(['shared'], { type: 'image/jpeg' }));
    expect(received.length).toBe(2);
    expect(received[0]).toBe(received[1]);
  });

  it('invalidates active entries outside the LRU and keeps replacement work separate', fakeAsync(() => {
    service.getPhoto('activeevicted', 48).subscribe();
    const old = httpMock.expectOne(URL_GET_USER_PHOTO + 'activeevicted?size=48');
    overflowCache();
    service.invalidate('ACTIVEEVICTED');
    let replacement: SafeUrl | null = null;
    service.getPhoto('activeevicted', 48).subscribe(url => replacement = url);
    const current = httpMock.expectOne(URL_GET_USER_PHOTO + 'activeevicted?size=48');
    old.flush(new Blob(['old'], { type: 'image/jpeg' }));
    current.flush(new Blob(['replacement'], { type: 'image/jpeg' }));
    service.getPhoto('activeevicted', 48).subscribe(url => expect(url).toBe(replacement));
    httpMock.expectNone(URL_GET_USER_PHOTO + 'activeevicted?size=48');
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('keeps invalidated queued work shared until its last consumer leaves', () => {
    const busy = fillRequestSlots();
    const shared = service.getPhoto('replacequeued', 48);
    const received: (SafeUrl | null)[] = [];
    const leaving = shared.subscribe(() => fail('consumer already left'));
    shared.subscribe(url => received.push(url));
    service.invalidate('REPLACEQUEUED');
    shared.subscribe(url => received.push(url));
    leaving.unsubscribe();

    const unwanted = service.getPhoto('unwanted', 48);
    const first = unwanted.subscribe();
    service.invalidate('unwanted', 48);
    const second = unwanted.subscribe();
    first.unsubscribe();
    second.unsubscribe();

    busy.forEach(request => request.flush(null));
    httpMock.expectNone(URL_GET_USER_PHOTO + 'unwanted?size=48');
    httpMock.expectOne(URL_GET_USER_PHOTO + 'replacequeued?size=48')
      .flush(new Blob(['jpeg'], { type: 'image/jpeg' }));
    expect(received.length).toBe(2);
    expect(received[0]).not.toBeNull();
    expect(received[1]).toBe(received[0]);
  });

  it('schedules photo maintenance outside Angular and skips expiry for an invalidated active request', fakeAsync(() => {
    const zone = TestBed.inject(NgZone);
    const timers: { delay: number; inAngular: boolean }[] = [];
    const schedule = window.setTimeout.bind(window);
    spyOn(console, 'warn');
    spyOn(window, 'setTimeout').and.callFake((handler, delay, ...args) => {
      if (delay === 5_000 || delay === 30_000) {
        timers.push({ delay, inAngular: NgZone.isInAngularZone() });
      }
      return schedule(handler, delay, ...args);
    });

    zone.run(() => {
      expect(NgZone.isInAngularZone()).toBeTrue();
      const busy = fillRequestSlots();
      service.getPhoto('waiting', 48).subscribe();
      busy[0].flush(new Blob(['jpeg'], { type: 'image/jpeg' }));
      service.invalidate('busy0');
      const failure = { status: 503, statusText: 'Unavailable' };
      httpMock.expectOne(URL_GET_USER_PHOTO + 'waiting?size=48').flush(null, failure);
      service.invalidate('busy1');
      busy[1].flush(null, failure);
      busy.slice(2).forEach(request => request.flush(null));
    });
    expect(timers).toEqual([
      { delay: 5_000, inAngular: false },  // queue wait
      { delay: 5_000, inAngular: false },  // URL revocation
      { delay: 30_000, inAngular: false }, // cached failure
    ]);
    tick(30_000);
    expect(revokedUrls).toEqual(createdUrls);
  }));

  it('keeps an evicted URL alive until both avatar and modal release it', fakeAsync(() => {
    let photo!: SafeUrl;
    service.getPhoto('abc123', 256).subscribe(url => {
      photo = url!;
      service.retainPhoto(photo);
      service.retainPhoto(photo);
    });
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=256').flush(new Blob(['x'], { type: 'image/jpeg' }));
    overflowCache();
    tick(5_001);
    expect(revokedUrls).toEqual([]);
    service.releasePhoto(photo);
    tick(5_001);
    expect(revokedUrls).toEqual([]);
    service.releasePhoto(photo);
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('allows a late evicted response to be retained before revocation', fakeAsync(() => {
    let photo!: SafeUrl;
    service.getPhoto('abc123', 48).subscribe(url => {
      photo = url!;
      service.retainPhoto(photo);
    });
    const pending = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48');
    overflowCache();
    pending.flush(new Blob(['late'], { type: 'image/jpeg' }));
    tick(5_001);
    expect(revokedUrls).toEqual([]);
    service.releasePhoto(photo);
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('cancels scheduled revocation if a view retains the URL during the grace period', fakeAsync(() => {
    let photo!: SafeUrl;
    service.getPhoto('abc123', 48).subscribe(url => photo = url!);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48').flush(new Blob(['x'], { type: 'image/jpeg' }));
    overflowCache();
    tick(4_000);
    service.retainPhoto(photo);
    tick(2_000);
    expect(revokedUrls).toEqual([]);
    service.releasePhoto(photo);
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('releases a late evicted response with no remaining consumer', fakeAsync(() => {
    const subscription = service.getPhoto('abc123', 48).subscribe();
    const pending = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48');
    subscription.unsubscribe();
    overflowCache();
    pending.flush(new Blob(['late'], { type: 'image/jpeg' }));
    expect(revokedUrls).toEqual([]);
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('retains an invalidated in-flight result until its consumer releases it', fakeAsync(() => {
    let photo!: SafeUrl;
    service.getPhoto('abc123', 48).subscribe(url => {
      photo = url!;
      service.retainPhoto(photo);
    });
    const pending = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48');
    service.invalidate('abc123');
    pending.flush(new Blob(['old'], { type: 'image/jpeg' }));
    service.getPhoto('abc123', 48).subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48').flush(new Blob(['new'], { type: 'image/jpeg' }));
    tick(5_001);
    expect(revokedUrls).toEqual([]);
    service.releasePhoto(photo);
    tick(5_001);
    expect(revokedUrls).toEqual([createdUrls[0]]);
  }));

  it('cleans up retired URLs and cancels pending requests on destroy', fakeAsync(() => {
    service.getPhoto('abc123', 48).subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48').flush(new Blob(['x'], { type: 'image/jpeg' }));
    service.invalidate('abc123');
    service.getPhoto('pending1', 48).subscribe();
    const pending = httpMock.expectOne(URL_GET_USER_PHOTO + 'pending1?size=48');
    service.ngOnDestroy();
    expect(pending.cancelled).toBeTrue();
    expect(revokedUrls).toEqual([createdUrls[0]]);
    tick(5_001);
    expect(revokedUrls.length).toBe(1);
  }));

  it('does not let an old error timer evict a replacement entry', fakeAsync(() => {
    spyOn(console, 'warn');
    service.getPhoto('abc123', 48).subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48')
      .flush(null, { status: 503, statusText: 'Service Unavailable' });
    service.invalidate('abc123');
    let replacement: SafeUrl | null = null;
    service.getPhoto('abc123', 48).subscribe(url => replacement = url);
    httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123?size=48').flush(new Blob(['new'], { type: 'image/jpeg' }));
    tick(30_001);
    service.getPhoto('abc123', 48).subscribe(url => expect(url).toBe(replacement));
    httpMock.expectNone(URL_GET_USER_PHOTO + 'abc123?size=48');
  }));

  it('tracks a deferred request subscribed after its entry was evicted', fakeAsync(() => {
    const photo$ = service.getPhoto('deferred1', 48);
    overflowCache();
    photo$.subscribe();
    httpMock.expectOne(URL_GET_USER_PHOTO + 'deferred1?size=48').flush(new Blob(['late'], { type: 'image/jpeg' }));
    service.ngOnDestroy();
    expect(revokedUrls).toEqual([createdUrls[0]]);
    tick(5_001);
    expect(revokedUrls.length).toBe(1);
  }));

  it('silently downgrades 5xx and schedules negative cache eviction', (done) => {
    jasmine.clock().install();
    const warnSpy = spyOn(console, 'warn');
    service.getPhoto('abc123').subscribe((url) => {
      expect(url).toBeNull();
      expect(warnSpy).toHaveBeenCalled();
      jasmine.clock().tick(30_001);

      service.getPhoto('abc123').subscribe();
      const reqs2 = httpMock.match(URL_GET_USER_PHOTO + 'abc123');
      expect(reqs2.length).toBe(1);
      reqs2[0].flush(null, { status: 204, statusText: 'No Content' });
      jasmine.clock().uninstall();
      done();
    });
    const req = httpMock.expectOne(URL_GET_USER_PHOTO + 'abc123');
    req.flush(new Blob(['boom'], { type: 'image/jpeg' }), { status: 503, statusText: 'Service Unavailable' });
  });
});
