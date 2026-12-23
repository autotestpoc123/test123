import * as _ from 'underscore';
import { Component, HostListener, OnDestroy, OnInit } from '@angular/core';
import { ActivatedRoute, NavigationEnd, NavigationStart, Router } from '@angular/router';
import { UserService } from '../../service/user.service';
import { EMPTY, Observable, Subject, Subscription, catchError, filter, startWith, switchMap, takeUntil } from 'rxjs';
import { ConfigService } from '../../service/config.service';
import { FullUser } from '../../data/user-full';
import { EMPLYEE_TYPE } from '../../data/constants';
import { OidcSecurityService } from 'angular-auth-oidc-client';
import { MailGroupCodFull } from '../../data/mail-group-cod-full';
import { MailGroupGlobalFull } from '../../data/mail-group-global-full';
import { SafeUrl } from '@angular/platform-browser';
import { UserPhotoService } from '../../service/user-photo.service';

@Component({
    selector: 'user-view',
    templateUrl: './user-view.component.html',
    styleUrl: './user-view.component.css',
    standalone: false
})
export class UserViewComponent implements OnInit, OnDestroy {
    private readonly _destroying$ = new Subject<void>();
    emplyeeType = EMPLYEE_TYPE;
    userId?: string | null;
    user?: FullUser;
    profileVersion = 0;
    myGroups?: (MailGroupCodFull | MailGroupGlobalFull)[];
    userFound?: boolean | null = null
    expandDirects: boolean = true;
    expandCoDirects: boolean = true;
    expandContigents: boolean = true;
    isSelfProfile: boolean = false;
    photoModalOpen: boolean = false;
    photoModalUrl: SafeUrl | null = null;
    private photoSubscription = new Subscription();
    private photoRequestVersion = 0;

    constructor(private activeRouter: ActivatedRoute, private router: Router, private oidcSecurityService: OidcSecurityService,
        private userService: UserService, private configService: ConfigService,
        private photoSvc: UserPhotoService) {

    }

    ngOnInit(): void {
        this.router.events.pipe(
            filter(event => event instanceof NavigationStart),
            takeUntil(this._destroying$)
        ).subscribe(() => this.closePhotoModal());

        const navigationEnd = this.router.events.pipe(filter(event => event instanceof NavigationEnd));
        // A routed component can initialize after the navigation that created it has ended.
        const navigations = this.router.navigated && !this.router.currentNavigation()
            ? navigationEnd.pipe(startWith(null)) : navigationEnd;
        navigations.pipe(
            switchMap(() => this.loadProfile().pipe(catchError(() => {
                this.closePhotoModal();
                this.user = undefined;
                this.userFound = false;
                return EMPTY;
            }))),
            takeUntil(this._destroying$)
        ).subscribe(user => {
            if (!user) return;
            this.populateUser(user);
            this.profileVersion++;
            this.populateMyGroups(user);
        });
    }

    private loadProfile(): Observable<FullUser> {
        const route = this.activeRouter.snapshot;
        this.configService.activeTabSubject.next(route.url[0]?.path || 'home');
        const id = route.paramMap.get('id');
        if (this.userId !== id || this.userFound === false ) {
            this.user = undefined;
            this.myGroups = undefined;
            this.userFound = null;
        }
        this.userId = id;
        if (id) {
            return this.userService.getUserByEmailOrId(id, true);
        }
        return this.oidcSecurityService.checkAuth().pipe(
            filter(result => result.isAuthenticated),
            switchMap(({ userData }) => this.userService.getLoginUserInfo(userData.email || userData.preferred_username, true))
        );
    }

    populateUser(user: FullUser) {
        if (this.user?.UserAccount?.MSID?.toLowerCase() !== user.UserAccount.MSID?.toLowerCase()) {
            this.closePhotoModal();
        }
        this.user = user;
        this.userFound = true
        this.isSelfProfile = !!this.userService.loginUser
            && this.userService.loginUser.UserAccount['LoginID'] == this.user.UserAccount['LoginID'];
    }

    populateMyGroups(user: FullUser) {
        this.myGroups = [];
        if (user.MemberOf && user.MemberOf.length > 0) {
            for (let group of user.MemberOf) {
                this.myGroups.push(group)
            }
        }

        if (user.OwnerOf && user.OwnerOf.length > 0) {
            for (let group of user.OwnerOf) {
                let exsitintVal = _.filter(this.myGroups, item => item.MailGroup.Name == group.MailGroup.Name)
                if (!exsitintVal || exsitintVal.length == 0) {
                    this.myGroups.push(group);
                }
            }
        }
        if (user.ModeratorOf && user.ModeratorOf.length > 0) {
            for (let group of user.ModeratorOf) {
                let exsitintVal = _.filter(this.myGroups, item => item.MailGroup.Name == group.MailGroup.Name)
                if (!exsitintVal || exsitintVal.length == 0) {
                    this.myGroups.push(group);
                }
            }
        }

    }

    ngOnDestroy(): void {
        this._destroying$.next();
        this._destroying$.complete();
        this.closePhotoModal();
    }

    onViewPhotoClick(event?: Event): void {
        event?.preventDefault();
        const msid = this.user?.UserAccount?.MSID;
        if (!msid) {
            return;
        }
        this.photoSubscription.unsubscribe();
        const requestVersion = ++this.photoRequestVersion;
        this.photoSubscription = this.photoSvc.getPhoto(msid, 256)
            .pipe(takeUntil(this._destroying$))
            .subscribe({
                next: (url) => {
                    if (!url || requestVersion !== this.photoRequestVersion
                        || this.user?.UserAccount?.MSID?.toLowerCase() !== msid.toLowerCase()) {
                        return;
                    }
                    this.setPhotoModalUrl(url);
                    this.photoModalOpen = true;
                },
                error: () => {
                    // photo errors are already negative-cached / silenced by the service
                }
            });
    }

    closePhotoModal(): void {
        this.photoRequestVersion++;
        this.photoSubscription.unsubscribe();
        this.photoModalOpen = false;
        this.setPhotoModalUrl(null);
    }

    private setPhotoModalUrl(url: SafeUrl | null): void {
        if (this.photoModalUrl === url) return;

        this.photoSvc.retainPhoto(url);
        const previous = this.photoModalUrl;
        this.photoModalUrl = url;
        this.photoSvc.releasePhoto(previous);
    }

    @HostListener('document:keydown.escape')
    onEscapeKey(): void {
        if (this.photoModalOpen) {
            this.closePhotoModal();
        }
    }
}
