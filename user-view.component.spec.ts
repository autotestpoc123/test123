import { NavigationEnd, NavigationStart, Router, RouterModule, Scroll } from '@angular/router';
import { RouterTestingHarness } from '@angular/router/testing';
import { TestBed } from '@angular/core/testing';
import { filter, firstValueFrom, of, Subject } from 'rxjs';
import { OidcSecurityService } from 'angular-auth-oidc-client';
import { UserService } from '../../service/user.service';
import { ConfigService } from '../../service/config.service';
import { UserPhotoService } from '../../service/user-photo.service';
import { SafeUrl } from '@angular/platform-browser';
import { FullUser } from '../../data/user-full';
import { UserViewComponent } from './user-view.component';

describe('Directory profile navigation', () => {
  const alice = { UserAccount: { MSID: 'alice' } };
  const bob = { UserAccount: { MSID: 'bob' }, MemberOf: [{ MailGroup: { Name: 'Bob group' } }] };
  let first: Subject<FullUser>;
  let second: Subject<FullUser>;
  let harness: RouterTestingHarness;
  let router: Router;

  beforeEach(async () => {
    first = new Subject();
    second = new Subject();
    TestBed.configureTestingModule({
      imports: [RouterModule.forRoot([
        { path: 'user/:id', component: UserViewComponent },
        { path: 'user', component: UserViewComponent },
      ])],
      declarations: [UserViewComponent],
      providers: [
        { provide: ConfigService, useValue: { activeTabSubject: new Subject<string>() } },
        { provide: UserService, useValue: {
          getUserByEmailOrId: (id: string) => id === 'alice' ? first : second,
          getLoginUserInfo: () => of(alice),
        } },
        { provide: OidcSecurityService, useValue: {
          checkAuth: () => of({ isAuthenticated: true, userData: { email: 'viewer@example.test' } }),
        } },
        { provide: UserPhotoService, useValue: {
          getPhoto: (id: string) => of('blob:' + id), retainPhoto() {}, releasePhoto() {},
        } },
      ],
    }).overrideTemplate(UserViewComponent, '{{ user?.UserAccount?.MSID }}');
    harness = await RouterTestingHarness.create();
    router = TestBed.inject(Router);
  });

  async function navigate(url: string) {
    const completed = firstValueFrom(router.events.pipe(filter(e => e instanceof NavigationEnd)));
    const component = await harness.navigateByUrl(url, UserViewComponent);
    // RouterTestingHarness does not bootstrap the browser scroller used by RouterModule.
    const events = router.events as Subject<unknown>;
    events.next(new Scroll(await completed, null, null));
    return component;
  }

  for (const outcome of ['success', 'error']) {
    it('keeps Bob and his preview after a late Alice ' + outcome, async () => {
      const component = await navigate('/user/alice');
      expect(first.observed).toBeTrue();
      expect(await navigate('/user/bob')).toBe(component);
      second.next(bob);
      component.onViewPhotoClick();
      if (outcome === 'success') first.next(alice);
      else first.error(new Error('late Alice failure'));
      harness.detectChanges();
      expect(harness.routeNativeElement?.textContent).toContain('bob');
      expect(component.myGroups).toEqual(bob.MemberOf);
      expect(component.photoModalUrl).toBe('blob:bob');
      expect(component.userFound).toBeTrue();
    });
  }

  it('loads the signed-in account on the profile route without an id', async () => {
    expect((await navigate('/user')).user).toBe(alice);
  });
});

describe('UserViewComponent photo lifecycle', () => {
  let component: UserViewComponent;
  let events: Subject<unknown>;
  let photos: Subject<SafeUrl | null>;
  let photoService: {
    getPhoto: jasmine.Spy;
    retainPhoto: jasmine.Spy;
    releasePhoto: jasmine.Spy;
  };
  const alicePhoto = 'blob:alice' as unknown as SafeUrl;
  const bobPhoto = 'blob:bob' as unknown as SafeUrl;
  const user = (msid: string) => ({ UserAccount: { MSID: msid } } as FullUser);

  beforeEach(() => {
    events = new Subject();
    photos = new Subject();
    photoService = {
      getPhoto: jasmine.createSpy('getPhoto').and.returnValue(photos),
      retainPhoto: jasmine.createSpy('retainPhoto'),
      releasePhoto: jasmine.createSpy('releasePhoto'),
    };
    component = new UserViewComponent(
      {} as any, { events } as any, {} as any, {} as any,
      {} as any, photoService as any
    );
    component.populateUser(user('alice01'));
  });

  afterEach(() => component.ngOnDestroy());

  it('cancels an old photo request when the user changes', () => {
    component.onViewPhotoClick();
    component.populateUser(user('bob02'));
    photos.next(alicePhoto);
    expect(component.photoModalOpen).toBeFalse();
    expect(component.photoModalUrl).toBeNull();
    expect(photoService.retainPhoto).not.toHaveBeenCalled();
  });

  it('closes and releases the previous user photo when the user changes', () => {
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    component.populateUser(user('bob02'));
    expect(component.photoModalOpen).toBeFalse();
    expect(component.photoModalUrl).toBeNull();
    expect(photoService.releasePhoto).toHaveBeenCalledWith(alicePhoto);
  });

  it('retains a synchronous cached result and releases it on close', () => {
    photoService.getPhoto.and.returnValue(of(alicePhoto));
    component.onViewPhotoClick();
    expect(photoService.getPhoto).toHaveBeenCalledOnceWith('alice01', 256);
    expect(photoService.retainPhoto).toHaveBeenCalledOnceWith(alicePhoto);
    component.closePhotoModal();
    expect(photoService.releasePhoto).toHaveBeenCalledWith(alicePhoto);
    expect(component.photoModalUrl).toBeNull();
  });

  it('does not retain the same modal photo twice', () => {
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    photos.next(alicePhoto);
    expect(photoService.retainPhoto).toHaveBeenCalledOnceWith(alicePhoto);
  });

  it('opens the new user photo after ignoring the old response', () => {
    component.onViewPhotoClick();
    component.populateUser(user('bob02'));
    const bobPhotos = new Subject<SafeUrl | null>();
    photoService.getPhoto.and.returnValue(bobPhotos);
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    bobPhotos.next(bobPhoto);
    expect(component.photoModalUrl).toBe(bobPhoto);
    expect(photoService.retainPhoto).not.toHaveBeenCalledWith(alicePhoto);
  });

  it('closes the modal as soon as navigation starts', () => {
    component.ngOnInit();
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    events.next(new NavigationStart(1, '/user/bob02'));
    expect(component.photoModalOpen).toBeFalse();
    expect(photoService.releasePhoto).toHaveBeenCalledWith(alicePhoto);
  });

  it('keeps the modal when refreshing the same MSID with different casing', () => {
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    component.populateUser(user('ALICE01'));
    expect(component.photoModalUrl).toBe(alicePhoto);
    expect(component.photoModalOpen).toBeTrue();
  });

  it('releases the modal photo on destruction', () => {
    component.onViewPhotoClick();
    photos.next(alicePhoto);
    component.ngOnDestroy();
    expect(photoService.releasePhoto).toHaveBeenCalledWith(alicePhoto);
    expect(component.photoModalUrl).toBeNull();
  });
});
