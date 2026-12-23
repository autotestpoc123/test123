import {
  booleanAttribute,
  Component,
  ChangeDetectorRef,
  ElementRef,
  EventEmitter,
  Input,
  NgZone,
  OnChanges,
  OnDestroy,
  OnInit,
  Output,
  SimpleChanges,
} from '@angular/core';
import { SafeUrl } from '@angular/platform-browser';
import { Subscription } from 'rxjs';
import { PhotoRequestPriority, PhotoWidth, UserPhotoService } from '../../../service/user-photo.service';
import { tracePhoto } from '../../../service/photo-diagnostics';

type AvatarSize = 'sm' | 'md' | 'lg' | 'xl';
type AvatarShape = 'circle' | 'square';

const AVATAR_WIDTH: Record<AvatarSize, PhotoWidth> = {
  sm: 48,
  md: 48,
  lg: 48,
  xl: 256,
};

@Component({
  selector: 'user-avatar',
  templateUrl: './user-avatar.component.html',
  styleUrl: './user-avatar.component.css',
  standalone: false,
})
export class UserAvatarComponent implements OnInit, OnChanges, OnDestroy {
  private static nextAvatarId = 0;
  private readonly avatarId = UserAvatarComponent.nextAvatarId++;

  @Input() msid?: string;
  @Input() fullName?: string;
  @Input() size: AvatarSize = 'sm';
  @Input() shape: AvatarShape = 'circle';
  @Input() variant = '';
  @Input() loading: 'lazy' | 'eager' = 'lazy';
  @Input() retryVersion = 0;
  @Input({ transform: booleanAttribute }) clickable = false;
  @Output() avatarClick = new EventEmitter<Event>();

  photoUrl: SafeUrl | null = null;
  loaded = false;

  private failedImageUrl: SafeUrl | null = null;
  private sub?: Subscription;
  private observer?: IntersectionObserver;
  private loadStarted = false;
  private destroyed = false;

  constructor(
    private host: ElementRef<HTMLElement>,
    private photoSvc: UserPhotoService,
    private zone: NgZone,
    private cdr: ChangeDetectorRef
  ) {}

  ngOnInit(): void {
    if (this.loading === 'eager' || typeof IntersectionObserver === 'undefined') {
      this.load();
      return;
    }
    this.observer = new IntersectionObserver(
      (entries) => {
        if (this.destroyed || this.loaded) return;
        const latest = entries[entries.length - 1];
        if (!latest) return;
        this.zone.run(() => {
          if (latest.isIntersecting && !this.loadStarted) {
            this.load();
          } else if (!latest.isIntersecting && this.loadStarted) {
            // Remove this view from queued work when it scrolls away. An active
            // HTTP request can finish in the service and be reused on re-entry.
            this.sub?.unsubscribe();
            this.sub = undefined;
            this.loadStarted = false;
          }
        });
      },
      { rootMargin: '100px' }
    );
    this.observer.observe(this.host.nativeElement);
  }

  ngOnChanges(changes: SimpleChanges): void {
    const userChanged = changes['msid']?.firstChange === false;
    if (userChanged) this.failedImageUrl = null;
    // Re-subscribe only for a settled fallback. The service owns cache expiry.
    const retryMissing = changes['retryVersion']?.firstChange === false
      && this.loaded && this.photoUrl === null;
    if (this.loadStarted && (userChanged || retryMissing)) {
      this.load();
    }
  }

  private load(): void {
    this.sub?.unsubscribe();
    this.loadStarted = true;
    this.loaded = false;
    this.setPhoto(null);
    this.sub = this.photoSvc.getPhoto(this.msid, AVATAR_WIDTH[this.size], () => this.photoPriority()).subscribe({
      next: (url) => {
        // A cache hit can replay the same JPEG that the browser could not decode.
        this.updatePhoto(url === this.failedImageUrl ? null : url);
      },
      error: () => {
        this.updatePhoto(null);
      },
    });
  }

  private photoPriority(): PhotoRequestPriority {
    if (this.loading === 'eager' || typeof window === 'undefined') return 'visible';
    const bounds = this.host.nativeElement.getBoundingClientRect();
    return bounds.bottom > 0 && bounds.top < window.innerHeight
      && bounds.right > 0 && bounds.left < window.innerWidth ? 'visible' : 'prefetch';
  }

  private updatePhoto(url: SafeUrl | null): void {
    this.zone.run(() => {
      this.setPhoto(url);
      this.loaded = true;
      this.observer?.disconnect();
      this.observer = undefined;
      this.cdr.markForCheck();
    });
  }

  private setPhoto(url: SafeUrl | null): void {
    if (this.photoUrl === url) return;
    this.photoSvc.retainPhoto(url);
    const previous = this.photoUrl;
    this.photoUrl = url;
    this.photoSvc.releasePhoto(previous);
  }

  onImageLoad(event: Event): void {
    const image = event.target;
    if (image instanceof HTMLImageElement) {
      tracePhoto(this.msid, 'image-loaded', {
        avatarId: this.avatarId,
        size: this.size,
        width: image.naturalWidth,
        height: image.naturalHeight,
      });
    }
  }

  onImageError(): void {
    this.failedImageUrl = this.photoUrl;
    this.updatePhoto(null);
  }

  get isInteractive(): boolean {
    return this.clickable && this.photoUrl !== null;
  }

  onClick(event: Event): void {
    if (this.isInteractive) {
      this.avatarClick.emit(event);
    }
  }

  onKeydown(event: KeyboardEvent): void {
    if (!this.isInteractive) {
      return;
    }
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      this.avatarClick.emit(event);
    }
  }
  ngOnDestroy(): void {
    this.destroyed = true;
    this.observer?.disconnect();
    this.sub?.unsubscribe();
    this.setPhoto(null);
  }
}
