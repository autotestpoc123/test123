import { Injectable } from '@angular/core';
import { HttpEvent, HttpHandler, HttpInterceptor, HttpRequest } from '@angular/common/http';
import { Observable, defer, first, last, map, of, switchMap, timer } from 'rxjs';
import { AuthService } from '../service/auth.service';

@Injectable({
  providedIn: 'root'
})
export class OidcAuthorizationInterceptor implements HttpInterceptor {

  constructor(private authService: AuthService) {
  }

  intercept(request: HttpRequest<unknown>, next: HttpHandler): Observable<HttpEvent<unknown>> {
    return defer(() => this.accessTokenFor(request)).pipe(
      switchMap(token => next.handle(token
        ? request.clone({ setHeaders: { Authorization: 'Bearer ' + token } })
        : request)),
      last() // Preserve the existing final-event contract.
    );
  }

  private accessTokenFor(request: HttpRequest<unknown>): Observable<string | undefined> {
    if (!request.url.includes('/api/') || request.url.includes('/version')) {
      return of(undefined);
    }
    const token = this.authService.getAccessToken();
    if (token) return of(token);

    // Startup authentication may still be completing. Poll up to 20 times.
    return timer(50, 50).pipe(
      map(() => this.authService.getAccessToken()),
      first((value, index) => !!value || index === 19)
    );
  }
}
