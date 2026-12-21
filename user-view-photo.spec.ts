import { CommonModule } from '@angular/common';
import { provideHttpClient } from '@angular/common/http';
import { HttpTestingController, provideHttpClientTesting } from '@angular/common/http/testing';
import { NO_ERRORS_SCHEMA } from '@angular/core';
import { fakeAsync, TestBed, tick } from '@angular/core/testing';
import { provideRouter } from '@angular/router';
import { OidcSecurityService } from 'angular-auth-oidc-client';
import { URL_GET_USER_PHOTO } from '../../data/constants';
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

  it('loads the eager header on the next slot and opens a decoded JPEG without another HTTP request', async () => {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 256;
    const jpeg = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/jpeg'));
    const http = TestBed.inject(HttpTestingController);
    const photos = TestBed.inject(UserPhotoService);
    const busy = Array.from({ length: 4 }, (_, i) => {
      photos.getPhoto('busy' + i, 48).subscribe();
      return http.expectOne(URL_GET_USER_PHOTO + 'busy' + i + '?size=48');
    });
    photos.getPhoto('orguser', 48).subscribe();
    const fixture = TestBed.createComponent(UserViewComponent);
    const root: HTMLElement = fixture.nativeElement;
    fixture.componentInstance.populateUser({ UserAccount: { MSID: 'alice', FullName: 'Alice' } });
    fixture.detectChanges();
    http.expectNone(() => true);
    busy[0].flush(null);
    http.expectOne(URL_GET_USER_PHOTO + 'alice?size=256').flush(jpeg);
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
});
