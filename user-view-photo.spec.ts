import { CommonModule } from '@angular/common';
import { provideHttpClient } from '@angular/common/http';
import { HttpTestingController, provideHttpClientTesting } from '@angular/common/http/testing';
import { NO_ERRORS_SCHEMA, provideZoneChangeDetection } from '@angular/core';
import { fakeAsync, TestBed, tick } from '@angular/core/testing';
import { provideRouter, Router, withRouterConfig } from '@angular/router';
import { RouterTestingHarness } from '@angular/router/testing';
import { OidcSecurityService } from 'angular-auth-oidc-client';
import { URL_GET_USER_BY_EMAIL, URL_GET_USER_PHOTO } from '../../data/constants';
import { LocalStorageService } from '../../service/local-storage.service';
import { UserPhotoService } from '../../service/user-photo.service';
import { UserService } from '../../service/user.service';
import { UserAvatarComponent } from '../common/user-avatar/user-avatar.component';
import { UserViewComponent } from './user-view.component';

describe('UserViewComponent with the photo queue', () => {
  beforeEach(() => {
    TestBed.configureTestingModule({
      imports: [CommonModule],
      declarations: [UserViewComponent, UserAvatarComponent],
      schemas: [NO_ERRORS_SCHEMA],
      providers: [
        provideHttpClient(), provideHttpClientTesting(), provideRouter([]),
        { provide: OidcSecurityService, useValue: {} },
        { provide: UserService, useValue: {} },
      ],
    });
  });

  it('leaves the loading state on timeout when switching Alice to Bob and back', fakeAsync(() => {
    spyOn(console, 'warn');
    const http = TestBed.inject(HttpTestingController);
    const fixture = TestBed.createComponent(UserViewComponent);
    const root: HTMLElement = fixture.nativeElement;
    function show(msid: string) {
      fixture.componentInstance.populateUser({ UserAccount: { MSID: msid } });
      fixture.detectChanges();
    }
    show('alice');
    const alice = http.expectOne(URL_GET_USER_PHOTO + 'alice?size=256');
    expect(root.querySelector('.avatar-placeholder')).not.toBeNull();
    tick(6_000);
    show('bob');
    http.expectOne(URL_GET_USER_PHOTO + 'bob?size=256').flush(null);
    show('alice');
    http.expectNone(URL_GET_USER_PHOTO + 'alice?size=256');
    fixture.autoDetectChanges();
    expect(root.querySelector('.avatar-placeholder')).not.toBeNull();
    tick(14_000);
    expect(alice.cancelled).toBeTrue();
    expect(root.querySelector('.avatar-placeholder')).toBeNull();
    expect(root.querySelector('.avatar-default .fa-user')).not.toBeNull();
    tick(30_000);
    http.expectNone(() => true);
    show('bob');
    show('alice');
    http.expectOne(URL_GET_USER_PHOTO + 'alice?size=256').flush(null);
    http.verify();
  }));

  it('loads the eager header while abandoned thumbnails are active and reuses its decoded JPEG for the modal', async () => {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 256;
    const jpeg = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/jpeg'));
    const http = TestBed.inject(HttpTestingController);
    const photos = TestBed.inject(UserPhotoService);
    const busy = Array.from({ length: 3 }, (_, i) => {
      const leaving = photos.getPhoto('busy' + i, 48).subscribe();
      const request = http.expectOne(URL_GET_USER_PHOTO + 'busy' + i + '?size=48');
      leaving.unsubscribe();
      expect(request.cancelled).toBeFalse();
      return request;
    });
    photos.getPhoto('orguser', 48).subscribe();
    http.expectNone(URL_GET_USER_PHOTO + 'orguser?size=48');
    const fixture = TestBed.createComponent(UserViewComponent);
    const root: HTMLElement = fixture.nativeElement;
    fixture.componentInstance.populateUser({ UserAccount: { MSID: 'alice', FullName: 'Alice' } });
    fixture.detectChanges();
    http.expectOne(URL_GET_USER_PHOTO + 'alice?size=256').flush(jpeg);
    http.expectNone(URL_GET_USER_PHOTO + 'orguser?size=48');
    busy[0].flush(null);
    http.expectOne(URL_GET_USER_PHOTO + 'orguser?size=48').flush(null);
    busy.slice(1).forEach(req => req.flush(null));
    fixture.detectChanges();
    const header = root.querySelector<HTMLImageElement>('user-avatar img')!;
    await header.decode();
    expect(header.naturalWidth).toBe(256);
    header.click();
    fixture.detectChanges();
    const modal = root.querySelector<HTMLImageElement>('[role="dialog"] img')!;
    await modal.decode();
    expect(modal.src).toBe(header.src);
    expect(modal.naturalWidth).toBe(256);
    http.verify();
  });

  it('delivers one photo result to a mounted profile and a new subscriber after queued invalidation', () => {
    const http = TestBed.inject(HttpTestingController);
    const photos = TestBed.inject(UserPhotoService);
    const busy = Array.from({ length: 4 }, (_, i) => {
      photos.getPhoto('other' + i, 256).subscribe();
      return http.expectOne(URL_GET_USER_PHOTO + 'other' + i + '?size=256');
    });
    const fixture = TestBed.createComponent(UserViewComponent);
    fixture.componentInstance.populateUser({ UserAccount: { MSID: 'alice' } });
    fixture.detectChanges();
    const avatar: HTMLElement = fixture.nativeElement.querySelector('user-avatar');
    expect(avatar.querySelector('.avatar-placeholder')).not.toBeNull();
    const url = URL_GET_USER_PHOTO + 'alice?size=256';
    http.expectNone(url);
    photos.invalidate('ALICE', 256);
    const joined = jasmine.createSpy('new consumer');
    photos.getPhoto('alice', 256).subscribe(joined);
    busy.forEach(request => request.flush(null));
    http.expectOne(url).flush(null, { status: 204, statusText: 'No Content' });
    fixture.detectChanges();
    expect(joined).toHaveBeenCalledOnceWith(null);
    expect(avatar.querySelector('.avatar-placeholder')).toBeNull();
    expect(avatar.querySelector('.avatar-default .fa-user')).not.toBeNull();
    http.verify();
  });
});

describe('Profile photo on same-URL navigation', () => {
  const photoUrl = URL_GET_USER_PHOTO + 'alice?size=256';
  let harness: RouterTestingHarness;
  let http: HttpTestingController;

  beforeEach(async () => {
    TestBed.configureTestingModule({
      imports: [CommonModule],
      declarations: [UserViewComponent, UserAvatarComponent],
      schemas: [NO_ERRORS_SCHEMA],
      providers: [
        provideZoneChangeDetection(),
        provideHttpClient(), provideHttpClientTesting(),
        provideRouter([{ path: 'user/:id', component: UserViewComponent }],
          withRouterConfig({ onSameUrlNavigation: 'reload' })),
        { provide: OidcSecurityService, useValue: {} },
        { provide: LocalStorageService, useValue: { setUserArrayObj() {} } },
      ],
    });
    http = TestBed.inject(HttpTestingController);
    harness = await RouterTestingHarness.create();
  });

  afterEach(() => http.verify());

  function visitProfile(): HTMLElement {
    TestBed.inject(Router).navigateByUrl('/user/alice');
    tick();
    harness.detectChanges();
    http.expectOne(URL_GET_USER_BY_EMAIL + 'alice').flush({ UserAccount: { MSID: 'alice' } });
    harness.detectChanges();
    return harness.routeNativeElement!.querySelector<HTMLElement>('user-avatar')!;
  }

  function validJpeg(): Blob {
    const data = document.createElement('canvas').toDataURL('image/jpeg');
    const bytes = Uint8Array.from(atob(data.split(',')[1]), c => c.charCodeAt(0));
    return new Blob([bytes], { type: 'image/jpeg' });
  }

  it('retries a failed 256px photo only on re-entry after the 403 cache expires', fakeAsync(() => {
    spyOn(console, 'warn');
    const avatar = visitProfile();
    http.expectOne(photoUrl).flush(null, { status: 403, statusText: 'Forbidden' });
    harness.detectChanges();
    expect(avatar.querySelector('.avatar-default .fa-user')).not.toBeNull();
    tick(29_999);
    expect(visitProfile()).toBe(avatar);
    http.expectNone(photoUrl);
    tick(1);
    expect(avatar.querySelector('[role="button"]')).toBeNull();
    avatar.querySelector<HTMLElement>('.avatar-default')!.click();
    http.expectNone(photoUrl);

    expect(visitProfile()).toBe(avatar);
    const retry = http.expectOne(photoUrl);
    expect(avatar.querySelector('.avatar-placeholder')).not.toBeNull();
    retry.flush(validJpeg());
    harness.detectChanges();
    const recovered = avatar.querySelector<HTMLImageElement>('[role="button"] img');
    expect(recovered).not.toBeNull();
    tick(60 * 60_000);
    expect(visitProfile()).toBe(avatar);
    expect(avatar.querySelector('img')).toBe(recovered);
    http.expectNone(photoUrl);
  }));

  it('keeps a failed decode noninteractive until re-entry gets a replacement URL', fakeAsync(() => {
    const avatar = visitProfile();
    http.expectOne(photoUrl).flush(new Blob(['invalid'], { type: 'image/jpeg' }));
    harness.detectChanges();
    avatar.querySelector('img')!.dispatchEvent(new Event('error'));
    harness.detectChanges();
    expect(avatar.querySelector('.avatar-default')).not.toBeNull();

    tick(60 * 60_000 - 1);
    expect(visitProfile()).toBe(avatar);
    http.expectNone(photoUrl);
    expect(avatar.querySelector('img')).toBeNull();
    expect(avatar.querySelector('[role="button"]')).toBeNull();
    expect(avatar.querySelector('.avatar-default')).not.toBeNull();

    tick(1);
    expect(visitProfile()).toBe(avatar);
    http.expectOne(photoUrl).flush(validJpeg());
    harness.detectChanges();
    expect(avatar.querySelector('[role="button"] img')).not.toBeNull();
  }));

  it('keeps the active subscription and respects the longer no-photo cache', fakeAsync(() => {
    const getPhoto = spyOn(TestBed.inject(UserPhotoService), 'getPhoto').and.callThrough();
    const avatar = visitProfile();
    const pending = http.expectOne(photoUrl);
    expect(visitProfile()).toBe(avatar);
    expect(pending.cancelled).toBeFalse();
    expect(getPhoto).toHaveBeenCalledTimes(1);
    pending.flush(null, { status: 404, statusText: 'Not Found' });
    tick(30_001);
    expect(visitProfile()).toBe(avatar);
    expect(avatar.querySelector('.avatar-default')).not.toBeNull();
    http.expectNone(photoUrl);
  }));
});
