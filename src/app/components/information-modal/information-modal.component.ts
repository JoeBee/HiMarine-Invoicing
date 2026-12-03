import { Component, OnInit, OnDestroy, ElementRef, output, viewChild } from '@angular/core';

import { HISTORY_ACCESS_STORAGE_KEY } from '../../guards/history-access.guard';

@Component({
    selector: 'app-information-modal',
    standalone: true,
    imports: [],
    templateUrl: './information-modal.component.html',
    styleUrl: './information-modal.component.scss',
    host: {
        '(document:keydown.escape)': 'onEscapeKey()'
    }
})
export class InformationModalComponent implements OnInit, OnDestroy {
    readonly close = output<void>();
    readonly modal = viewChild<ElementRef<HTMLElement>>('modal');

    activeTab: 'rfq' | 'suppliers' | 'invoicing' | 'supplier-analysis' | 'history' = 'rfq';
    hasHistoryAccess = false;

    private readonly storageListener = (event: StorageEvent): void => {
        if (event.key === HISTORY_ACCESS_STORAGE_KEY) {
            this.checkHistoryAccess();
        }
    };

    private readonly historyAccessChangedListener = (): void => {
        this.checkHistoryAccess();
    };

    ngOnInit(): void {
        this.checkHistoryAccess();
        queueMicrotask(() => this.modal()?.nativeElement.focus());
        window.addEventListener('storage', this.storageListener);
        window.addEventListener('historyAccessChanged', this.historyAccessChangedListener);
    }

    ngOnDestroy(): void {
        window.removeEventListener('storage', this.storageListener);
        window.removeEventListener('historyAccessChanged', this.historyAccessChangedListener);
    }

    private checkHistoryAccess(): void {
        const previousAccess = this.hasHistoryAccess;
        this.hasHistoryAccess = localStorage.getItem(HISTORY_ACCESS_STORAGE_KEY) === 'true';

        if (previousAccess && !this.hasHistoryAccess && this.activeTab === 'history') {
            this.activeTab = 'rfq';
        }
    }

    closeModal(): void {
        this.close.emit();
    }

    onEscapeKey(): void {
        this.closeModal();
    }

    selectTab(tab: 'rfq' | 'suppliers' | 'invoicing' | 'supplier-analysis' | 'history'): void {
        if (tab === 'history' && !this.hasHistoryAccess) {
            return;
        }
        this.activeTab = tab;
    }
}
