import { Component, OnInit, DestroyRef, inject } from '@angular/core';
import { RouterModule, Router, NavigationEnd } from '@angular/router';
import { FormsModule } from '@angular/forms';
import { filter } from 'rxjs';
import { takeUntilDestroyed } from '@angular/core/rxjs-interop';
import { LoggingService } from './services/logging.service';
import { InformationModalComponent } from './components/information-modal/information-modal.component';
import { HISTORY_ACCESS_STORAGE_KEY } from './guards/history-access.guard';

@Component({
    selector: 'app-root',
    standalone: true,
    imports: [RouterModule, FormsModule, InformationModalComponent],
    templateUrl: './app.component.html',
    styleUrl: './app.component.scss'
})
export class AppComponent implements OnInit {
    private readonly router = inject(Router);
    private readonly loggingService = inject(LoggingService);
    private readonly destroyRef = inject(DestroyRef);

    title = 'Hi Marine Invoicing';
    showInfoModal = false;
    activeMainTab = '';
    showHistoryTab = false;
    passwordInput = '';
    showPassword = false;
    private readonly SECRET_WORD = 'drakemaye';

    constructor() {
        this.router.events
            .pipe(
                filter((event): event is NavigationEnd => event instanceof NavigationEnd),
                takeUntilDestroyed(this.destroyRef)
            )
            .subscribe((event) => this.updateActiveMainTab(event.urlAfterRedirects));

        this.activeMainTab = this.getMainTabFromUrl(this.router.url);
    }

    ngOnInit(): void {
        if (localStorage.getItem(HISTORY_ACCESS_STORAGE_KEY) === 'true') {
            this.showHistoryTab = true;
            this.passwordInput = '*'.repeat(this.SECRET_WORD.length);
            this.showPassword = true;
        }
    }

    updateActiveMainTab(url: string): void {
        this.activeMainTab = this.getMainTabFromUrl(url);
    }

    onMainTabClick(tab: string): void {
        if (tab === 'suppliers') {
            void this.router.navigate(['/suppliers/supplier-docs']);
        } else if (tab === 'invoicing') {
            void this.router.navigate(['/invoicing/captains-order']);
        } else if (tab === 'supplier-analysis') {
            void this.router.navigate(['/supplier-analysis/inputs']);
        } else if (tab === 'rfq') {
            void this.router.navigate(['/rfq/captains-request']);
        } else if (tab === 'history') {
            void this.router.navigate(['/history']);
        }
    }

    private getMainTabFromUrl(url: string): string {
        if (url.startsWith('/suppliers')) return 'suppliers';
        if (url.startsWith('/invoicing')) return 'invoicing';
        if (url.startsWith('/supplier-analysis')) return 'supplier-analysis';
        if (url.startsWith('/rfq')) return 'rfq';
        if (url.startsWith('/history')) return 'history';
        return '';
    }

    openInfoModal(): void {
        this.loggingService.logButtonClick('info_modal_open', 'AppComponent');
        this.showInfoModal = true;
    }

    closeInfoModal(): void {
        this.loggingService.logButtonClick('info_modal_close', 'AppComponent');
        this.showInfoModal = false;
    }

    onPasswordInput(event: Event): void {
        const input = event.target as HTMLInputElement;
        const value = input.value;

        if (this.showHistoryTab) {
            const masked = '*'.repeat(this.SECRET_WORD.length);
            this.passwordInput = masked;
            input.value = masked;
            this.showPassword = true;
            return;
        }

        if (value.toLowerCase() === this.SECRET_WORD) {
            this.showHistoryTab = true;
            localStorage.setItem(HISTORY_ACCESS_STORAGE_KEY, 'true');
            window.dispatchEvent(new Event('historyAccessChanged'));
            this.loggingService.logUserAction(
                'secret_word_entered',
                { success: true, timestamp: new Date().toISOString() },
                'AppComponent'
            );
            const masked = '*'.repeat(this.SECRET_WORD.length);
            this.showPassword = true;
            this.passwordInput = masked;
            input.value = masked;
        } else {
            this.passwordInput = value;
        }
    }

    logout(): void {
        this.showHistoryTab = false;
        localStorage.removeItem(HISTORY_ACCESS_STORAGE_KEY);
        window.dispatchEvent(new Event('historyAccessChanged'));
        this.passwordInput = '';
        this.showPassword = false;

        if (this.activeMainTab === 'history') {
            void this.router.navigate(['/rfq/captains-request']);
        }

        this.loggingService.logUserAction(
            'history_access_logout',
            { timestamp: new Date().toISOString() },
            'AppComponent'
        );
    }
}
