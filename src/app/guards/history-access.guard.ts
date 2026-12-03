import { inject } from '@angular/core';
import { CanActivateFn, Router } from '@angular/router';

export const HISTORY_ACCESS_STORAGE_KEY = 'history_access_granted';

export const historyAccessGuard: CanActivateFn = () => {
    if (localStorage.getItem(HISTORY_ACCESS_STORAGE_KEY) === 'true') {
        return true;
    }
    const router = inject(Router);
    return router.createUrlTree(['/rfq/captains-request']);
};
