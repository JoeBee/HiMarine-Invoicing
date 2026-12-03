import { Component, OnInit, OnDestroy, inject } from '@angular/core';

import { FormsModule } from '@angular/forms';
import { LoggingService, LogEntry } from '../../services/logging.service';
import { getLocalTodayIsoDate, parseLocalIsoDate } from '../../utils/date.utils';
import { downloadBlob } from '../../utils/file.utils';

@Component({
    selector: 'app-history',
    standalone: true,
    imports: [FormsModule],
    templateUrl: './history.component.html',
    styleUrl: './history.component.scss'
})
export class HistoryComponent implements OnInit, OnDestroy {
    private readonly loggingService = inject(LoggingService);

    logs: LogEntry[] = [];
    filteredLogs: LogEntry[] = [];
    isLoading = false;
    error: string | null = null;

    selectedCategory = '';
    selectedLevel = '';
    selectedComponent = '';
    selectedIpAddress = '';
    selectedTimezone = '';
    selectedLanguage = '';
    selectedAdmin = '';
    searchText = '';
    dateRange = { start: '', end: '' };

    categories: string[] = [];
    levels: string[] = ['info', 'warn', 'error', 'debug'];
    components: string[] = [];
    ipAddresses: string[] = [];
    timezones: string[] = [];
    languages: string[] = [];

    currentPage = 1;
    itemsPerPage = 50;
    totalPages = 1;

    userIpAddress = 'Loading...';
    private ipUpdateInterval: ReturnType<typeof setInterval> | null = null;

    ngOnInit(): void {
        void this.loadLogs();
        this.updateUserIpAddress();

        if (this.userIpAddress === 'Loading...') {
            this.ipUpdateInterval = setInterval(() => {
                this.updateUserIpAddress();
                if (this.userIpAddress !== 'Loading...' && this.ipUpdateInterval) {
                    clearInterval(this.ipUpdateInterval);
                    this.ipUpdateInterval = null;
                }
            }, 2000);
        }
    }

    private updateUserIpAddress(): void {
        this.userIpAddress = this.loggingService.getIpAddress();
    }

    private async loadLogs(): Promise<void> {
        this.isLoading = true;
        this.error = null;

        try {
            this.logs = await this.loggingService.getLogs(1000);
            this.updateFilterOptions();
            this.applyFilters();
            this.updatePagination();
        } catch (error) {
            this.error = 'Failed to load logs. Please try again.';
            this.loggingService.logError(
                error as Error,
                'log_loading_failure',
                'HistoryComponent',
                {
                    attempted_limit: 1000,
                    current_logs_count: this.logs.length,
                    filters: {
                        category: this.selectedCategory,
                        level: this.selectedLevel,
                        component: this.selectedComponent,
                        searchText: this.searchText,
                        dateRange: this.dateRange
                    }
                }
            );
        } finally {
            this.isLoading = false;
        }
    }

    private extractRecentUniqueValues(selector: (log: LogEntry) => string | undefined): string[] {
        const recentMap = new Map<string, Date>();
        for (const log of this.logs) {
            const val = selector(log);
            if (val && val !== 'Unknown') {
                const existing = recentMap.get(val);
                if (!existing || log.timestamp > existing) {
                    recentMap.set(val, log.timestamp);
                }
            }
        }
        return Array.from(recentMap.entries())
            .sort((a, b) => (b[1].getTime() - a[1].getTime()) || a[0].localeCompare(b[0]))
            .map(([value]) => value);
    }

    private updateFilterOptions(): void {
        this.categories = [...new Set(this.logs.map(log => log.category).filter(Boolean))].sort();
        this.components = [...new Set(this.logs.map(log => log.component).filter(Boolean))].sort();
        this.ipAddresses = this.extractRecentUniqueValues(log => log.ipAddress);
        this.timezones = this.extractRecentUniqueValues(log => log.timezone);
        this.languages = this.extractRecentUniqueValues(log => log.language);
    }

    onFilterChange(): void {
        this.applyFilters();
        this.currentPage = 1;
    }

    private serializeDetailsForSearch(details: unknown): string {
        if (details === null || details === undefined) return '';
        if (typeof details === 'string') return details.toLowerCase();
        try {
            return JSON.stringify(details).toLowerCase();
        } catch {
            return String(details).toLowerCase();
        }
    }

    applyFilters(): void {
        let filtered = [...this.logs];

        if (this.selectedCategory) {
            filtered = filtered.filter(log => log.category === this.selectedCategory);
        }
        if (this.selectedLevel) {
            filtered = filtered.filter(log => log.level === this.selectedLevel);
        }
        if (this.selectedComponent) {
            filtered = filtered.filter(log => log.component === this.selectedComponent);
        }
        if (this.selectedIpAddress) {
            filtered = filtered.filter(log => log.ipAddress === this.selectedIpAddress);
        }
        if (this.selectedTimezone) {
            filtered = filtered.filter(log => log.timezone === this.selectedTimezone);
        }
        if (this.selectedLanguage) {
            filtered = filtered.filter(log => log.language === this.selectedLanguage);
        }
        if (this.selectedAdmin) {
            const isAdminValue = this.selectedAdmin === 'true';
            filtered = filtered.filter(log => log.isAdmin === isAdminValue);
        }
        if (this.searchText.trim()) {
            const searchLower = this.searchText.trim().toLowerCase();
            filtered = filtered.filter(log =>
                (log.action ?? '').toLowerCase().includes(searchLower) ||
                (log.component ?? '').toLowerCase().includes(searchLower) ||
                this.serializeDetailsForSearch(log.details).includes(searchLower)
            );
        }
        if (this.dateRange.start) {
            const startDate = parseLocalIsoDate(this.dateRange.start);
            if (startDate) {
                filtered = filtered.filter(log => log.timestamp >= startDate);
            }
        }
        if (this.dateRange.end) {
            const endDate = parseLocalIsoDate(this.dateRange.end);
            if (endDate) {
                endDate.setHours(23, 59, 59, 999);
                filtered = filtered.filter(log => log.timestamp <= endDate);
            }
        }

        this.filteredLogs = filtered;
        this.updatePagination();
    }

    clearFilters(): void {
        this.selectedCategory = '';
        this.selectedLevel = '';
        this.selectedComponent = '';
        this.selectedIpAddress = '';
        this.selectedTimezone = '';
        this.selectedLanguage = '';
        this.selectedAdmin = '';
        this.searchText = '';
        this.dateRange = { start: '', end: '' };
        this.applyFilters();
    }

    private updatePagination(): void {
        this.totalPages = Math.max(1, Math.ceil(this.filteredLogs.length / this.itemsPerPage));
        if (this.currentPage > this.totalPages) {
            this.currentPage = 1;
        }
    }

    get paginatedLogs(): LogEntry[] {
        const startIndex = (this.currentPage - 1) * this.itemsPerPage;
        return this.filteredLogs.slice(startIndex, startIndex + this.itemsPerPage);
    }

    onPageChange(page: number): void {
        this.currentPage = page;
    }

    onPageJump(inputPage: string): void {
        const pageNumber = parseInt(inputPage, 10);
        if (!Number.isNaN(pageNumber) && pageNumber >= 1 && pageNumber <= this.totalPages) {
            this.currentPage = pageNumber;
        }
    }

    getLevelClass(level: string): string {
        switch (level) {
            case 'error': return 'log-error';
            case 'warn': return 'log-warn';
            case 'info': return 'log-info';
            case 'debug': return 'log-debug';
            default: return 'log-info';
        }
    }

    getCategoryIcon(category: string): string {
        switch (category) {
            case 'user_action': return '👤';
            case 'file_upload': return '📁';
            case 'data_processing': return '⚙️';
            case 'export': return '📤';
            case 'error': return '❌';
            case 'system': return '🔧';
            default: return '📝';
        }
    }

    formatTimestamp(timestamp: Date): string {
        return new Date(timestamp).toLocaleString();
    }

    formatTimestampDate(timestamp: Date): string {
        return new Date(timestamp).toLocaleDateString();
    }

    formatTimestampTime(timestamp: Date): string {
        return new Date(timestamp).toLocaleTimeString();
    }

    formatDetails(details: unknown): string {
        if (typeof details === 'string') {
            return details;
        }
        if (typeof details === 'object' && details !== null) {
            return Object.entries(details as Record<string, unknown>)
                .map(([key, value]) => `${key}: ${typeof value === 'object' && value !== null ? JSON.stringify(value) : value}`)
                .join('\n');
        }
        return String(details ?? '');
    }

    formatAction(action: string, category: string, details: unknown): string {
        const safeAction = action ?? '';
        const detailObj = (typeof details === 'object' && details !== null) ? details as Record<string, unknown> : null;

        switch (category) {
            case 'user_action':
                if (safeAction === 'button_click') {
                    return typeof detailObj?.['buttonName'] === 'string'
                        ? detailObj['buttonName'].replace(/_/g, ' ')
                        : '';
                }
                if (safeAction.includes('button') && safeAction !== 'button_click') {
                    return safeAction.replace('button_click_', '').replace(/_/g, ' ');
                }
                if (safeAction.includes('form')) {
                    return `Form submitted: ${safeAction.replace('form_submit_', '').replace(/_/g, ' ')}`;
                }
                return safeAction.replace(/_/g, ' ');

            case 'file_upload':
                if (typeof detailObj?.['fileName'] === 'string') {
                    return `File uploaded: ${detailObj['fileName']}`;
                }
                return `File upload: ${safeAction.replace(/_/g, ' ')}`;

            case 'data_processing':
                if (typeof detailObj?.['operation'] === 'string') {
                    return `Data processed: ${detailObj['operation']}`;
                }
                return `Data processing: ${safeAction.replace(/_/g, ' ')}`;

            case 'export':
                if (typeof detailObj?.['format'] === 'string') {
                    return `Export generated: ${detailObj['format'].toUpperCase()}`;
                }
                return `Export: ${safeAction.replace(/_/g, ' ')}`;

            case 'error':
                if (typeof detailObj?.['errorMessage'] === 'string') {
                    return `Error occurred: ${detailObj['errorMessage']}`;
                }
                if (typeof detailObj?.['error'] === 'string') {
                    return `Error occurred: ${detailObj['error']}`;
                }
                return `Error: ${safeAction.replace(/_/g, ' ')}`;

            case 'system':
                if (typeof detailObj?.['event'] === 'string') {
                    return `System event: ${detailObj['event']}`;
                }
                return `System: ${safeAction.replace(/_/g, ' ')}`;

            default:
                return safeAction.replace(/_/g, ' ');
        }
    }

    refreshLogs(): void {
        void this.loadLogs();
    }

    private escapeCsvCell(value: string): string {
        return `"${value.replace(/"/g, '""')}"`;
    }

    exportLogs(): void {
        const headers = ['Timestamp', 'Category', 'Action', 'IP Address', 'Timezone', 'Language', 'Admin', 'Details'];
        const csvContent = [
            headers.join(','),
            ...this.filteredLogs.map(log => [
                this.escapeCsvCell(this.formatTimestamp(log.timestamp)),
                this.escapeCsvCell(log.category ?? ''),
                this.escapeCsvCell(`${log.component ?? ''} - ${this.formatAction(log.action, log.category, log.details)}`),
                this.escapeCsvCell(log.ipAddress || 'Unknown'),
                this.escapeCsvCell(log.timezone || 'Unknown'),
                this.escapeCsvCell(log.language || 'Unknown'),
                log.isAdmin ? 'true' : 'false',
                this.escapeCsvCell(this.formatDetails(log.details))
            ].join(','))
        ].join('\n');

        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8' });
        downloadBlob(blob, `application_logs_${getLocalTodayIsoDate()}.csv`);
    }

    formatIpAddress(ipAddress?: string): string {
        return (!ipAddress || ipAddress === 'Unknown') ? '🌐 Unknown' : `🌐 ${ipAddress}`;
    }

    formatTimezone(timezone?: string): string {
        if (!timezone || timezone === 'Unknown') return '🕐 Unknown';
        const parts = timezone.split('/');
        return parts.length > 1 ? `🕐 ${parts[parts.length - 1].replace(/_/g, ' ')}` : `🕐 ${timezone}`;
    }

    formatLanguage(language?: string): string {
        return (!language || language === 'Unknown') ? '🌍 Unknown' : `🌍 ${language}`;
    }

    ngOnDestroy(): void {
        if (this.ipUpdateInterval) {
            clearInterval(this.ipUpdateInterval);
            this.ipUpdateInterval = null;
        }
    }
}
