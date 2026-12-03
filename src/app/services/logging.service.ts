import { Injectable, OnDestroy, inject } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { collection, addDoc, query, orderBy, limit, getDocs, Timestamp, QueryDocumentSnapshot, DocumentData } from 'firebase/firestore';
import { catchError, timeout } from 'rxjs/operators';
import { of } from 'rxjs';
import { db } from '../firebase.config';
import { HISTORY_ACCESS_STORAGE_KEY } from '../guards/history-access.guard';

export interface LogEntry {
    id?: string;
    timestamp: Date;
    level: 'info' | 'warn' | 'error' | 'debug';
    category: 'user_action' | 'file_upload' | 'data_processing' | 'export' | 'error' | 'system';
    action: string;
    details: unknown;
    userId?: string;
    sessionId: string;
    component: string;
    url: string;
    userAgent: string;
    ipAddress?: string;
    timezone?: string;
    language?: string;
    isAdmin?: boolean;
}

interface QueuedLogEntry {
    entry: LogEntry;
    attempts: number;
}

const MAX_QUEUE_SIZE = 500;
const MAX_RETRY_ATTEMPTS = 3;

@Injectable({
    providedIn: 'root'
})
export class LoggingService implements OnDestroy {
    private readonly http = inject(HttpClient);
    private readonly sessionId: string;
    private readonly logQueue: QueuedLogEntry[] = [];
    private isOnline: boolean = navigator.onLine;
    private readonly batchSize = 10;
    private readonly batchTimeout = 5000;
    private batchTimer: ReturnType<typeof setInterval> | null = null;
    private cachedIpAddress: string | null = null;
    private ipFetchInProgress = false;
    private lastIpFetchAt = 0;

    private readonly onlineHandler = (): void => {
        this.isOnline = true;
        void this.processLogQueue();
    };

    private readonly offlineHandler = (): void => {
        this.isOnline = false;
    };

    constructor() {
        this.sessionId = this.generateSessionId();
        window.addEventListener('online', this.onlineHandler);
        window.addEventListener('offline', this.offlineHandler);
        this.startBatchProcessor();
        this.fetchIpAddress();
    }

    private generateSessionId(): string {
        return 'session_' + Date.now() + '_' + Math.random().toString(36).slice(2, 11);
    }

    private startBatchProcessor(): void {
        this.batchTimer = setInterval(() => {
            if (this.logQueue.length > 0 && this.isOnline) {
                void this.processLogQueue();
            }
        }, this.batchTimeout);
    }

    private stripUndefined(value: unknown, depth = 0): unknown {
        if (depth > 6 || value === null || value === undefined) {
            return value;
        }
        if (value instanceof Date || value instanceof Timestamp) {
            return value;
        }
        if (Array.isArray(value)) {
            return value
                .map(item => this.stripUndefined(item, depth + 1))
                .filter(item => item !== undefined);
        }
        if (typeof value === 'object') {
            const result: Record<string, unknown> = {};
            for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
                if (v !== undefined) {
                    const cleaned = this.stripUndefined(v, depth + 1);
                    if (cleaned !== undefined) {
                        result[k] = cleaned;
                    }
                }
            }
            return result;
        }
        return value;
    }

    private async processLogQueue(): Promise<void> {
        if (this.logQueue.length === 0 || !this.isOnline) {
            return;
        }

        const itemsToProcess = this.logQueue.splice(0, this.batchSize);
        const logCollection = collection(db, 'application_logs');

        const results = await Promise.allSettled(
            itemsToProcess.map(({ entry }) => {
                const payload = this.stripUndefined({
                    ...entry,
                    timestamp: Timestamp.fromDate(entry.timestamp)
                }) as Record<string, unknown>;
                return addDoc(logCollection, payload);
            })
        );

        const retryable: QueuedLogEntry[] = [];
        results.forEach((result, idx) => {
            if (result.status === 'rejected') {
                const item = itemsToProcess[idx];
                if (item.attempts + 1 < MAX_RETRY_ATTEMPTS) {
                    retryable.push({ entry: item.entry, attempts: item.attempts + 1 });
                } else {
                    console.error('Dropping log entry after max retries:', result.reason);
                }
            }
        });

        if (retryable.length > 0) {
            this.logQueue.push(...retryable);
            if (this.logQueue.length > MAX_QUEUE_SIZE) {
                this.logQueue.splice(0, this.logQueue.length - MAX_QUEUE_SIZE);
            }
        }
    }

    private createLogEntry(
        level: LogEntry['level'],
        category: LogEntry['category'],
        action: string,
        details: unknown,
        component: string
    ): LogEntry {
        let timezone = 'Unknown';
        try {
            timezone = Intl.DateTimeFormat().resolvedOptions().timeZone || 'Unknown';
        } catch {
            timezone = 'Unknown';
        }

        const language = navigator.language || 'Unknown';
        const isAdmin = localStorage.getItem(HISTORY_ACCESS_STORAGE_KEY) === 'true';

        return {
            timestamp: new Date(),
            level,
            category,
            action,
            details: details ?? {},
            sessionId: this.sessionId,
            component,
            url: window.location.href,
            userAgent: navigator.userAgent,
            ipAddress: this.cachedIpAddress || 'Unknown',
            timezone,
            language,
            isAdmin
        };
    }

    private fetchIpAddress(): void {
        if (this.ipFetchInProgress) {
            return;
        }

        const now = Date.now();
        // Throttle retries to at most once every 5 minutes if previous fetch failed
        if (this.cachedIpAddress === 'Unknown' && now - this.lastIpFetchAt < 5 * 60 * 1000) {
            return;
        }
        if (this.cachedIpAddress && this.cachedIpAddress !== 'Unknown') {
            return;
        }

        this.ipFetchInProgress = true;
        this.lastIpFetchAt = now;

        this.http.get<{ ip?: string }>('https://api.ipify.org?format=json')
            .pipe(
                timeout(5000),
                catchError(() =>
                    this.http.get<{ origin?: string; ip?: string }>('https://httpbin.org/ip').pipe(
                        timeout(5000),
                        catchError(() => of({ ip: 'Unknown' }))
                    )
                )
            )
            .subscribe({
                next: (response) => {
                    const resolved = ('ip' in response && response.ip)
                        ? response.ip
                        : ('origin' in response && response.origin ? response.origin.split(',')[0].trim() : 'Unknown');
                    this.cachedIpAddress = resolved || 'Unknown';
                    this.ipFetchInProgress = false;
                },
                error: () => {
                    this.cachedIpAddress = 'Unknown';
                    this.ipFetchInProgress = false;
                }
            });
    }

    private refreshIpAddressIfNeeded(): void {
        if (!this.cachedIpAddress || this.cachedIpAddress === 'Unknown') {
            this.fetchIpAddress();
        }
    }

    getIpAddress(): string {
        return this.cachedIpAddress || 'Loading...';
    }

    logUserAction(action: string, details: unknown, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', action, details, component));
    }

    logFileUpload(fileName: string, fileSize: number, fileType: string, category: string, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'file_upload', 'file_uploaded', {
            fileName,
            fileSize,
            fileType,
            category
        }, component));
    }

    logDataProcessing(action: string, details: unknown, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'data_processing', action, details, component));
    }

    logExport(action: string, details: unknown, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'export', action, details, component));
    }

    logError(error: Error | string, context: string, component: string, additionalDetails?: unknown): void {
        this.refreshIpAddressIfNeeded();
        const isErr = error instanceof Error;
        const errorDetails: Record<string, unknown> = {
            errorMessage: isErr ? error.message : error,
            errorName: isErr ? error.name : 'StringError',
            context,
            timestamp: new Date().toISOString(),
            userAgent: navigator.userAgent,
            url: window.location.href,
            screenResolution: `${screen.width}x${screen.height}`,
            windowSize: `${window.innerWidth}x${window.innerHeight}`,
            language: navigator.language,
            cookieEnabled: navigator.cookieEnabled,
            onLine: navigator.onLine
        };

        if (isErr && error.stack) {
            errorDetails['errorStack'] = error.stack;
        }
        if (additionalDetails !== undefined) {
            errorDetails['additionalDetails'] = additionalDetails;
        }

        console.error(`[${component}] ${context}:`, {
            error: isErr ? error : new Error(error),
            additionalDetails,
            timestamp: new Date().toISOString()
        });

        this.addToQueue(this.createLogEntry('error', 'error', 'error_occurred', errorDetails, component));
    }

    logSystemEvent(action: string, details: unknown, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'system', action, details, component));
    }

    logButtonClick(buttonName: string, component: string, additionalDetails?: Record<string, unknown>): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', 'button_click', {
            buttonName,
            ...additionalDetails
        }, component));
    }

    logFormSubmission(formName: string, formData: Record<string, unknown>, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', 'form_submission', {
            formName,
            formData: this.sanitizeFormData(formData)
        }, component));
    }

    logFilterChange(filterType: string, filterValue: unknown, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', 'filter_change', {
            filterType,
            filterValue
        }, component));
    }

    logSortChange(column: string, direction: string, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', 'sort_change', {
            column,
            direction
        }, component));
    }

    logDataSelection(selectionType: string, selectedCount: number, totalCount: number, component: string): void {
        this.refreshIpAddressIfNeeded();
        this.addToQueue(this.createLogEntry('info', 'user_action', 'data_selection', {
            selectionType,
            selectedCount,
            totalCount
        }, component));
    }

    private addToQueue(logEntry: LogEntry): void {
        this.logQueue.push({ entry: logEntry, attempts: 0 });
        if (this.logQueue.length > MAX_QUEUE_SIZE) {
            this.logQueue.shift();
        }
        if (this.logQueue.length >= this.batchSize) {
            void this.processLogQueue();
        }
    }

    private sanitizeFormData(formData: Record<string, unknown>): Record<string, unknown> {
        const sanitized = { ...formData };
        const sensitiveFields = ['password', 'token', 'secret', 'key'];
        for (const field of sensitiveFields) {
            if (sanitized[field]) {
                sanitized[field] = '[REDACTED]';
            }
        }
        return sanitized;
    }

    private mapLogDocument(doc: QueryDocumentSnapshot<DocumentData>): LogEntry {
        const data = doc.data();
        const rawTs = data['timestamp'];
        const timestamp = rawTs && typeof rawTs.toDate === 'function' ? rawTs.toDate() : new Date();
        return {
            id: doc.id,
            timestamp,
            level: data['level'] ?? 'info',
            category: data['category'] ?? 'system',
            action: data['action'] ?? '',
            details: data['details'],
            userId: data['userId'],
            sessionId: data['sessionId'] ?? '',
            component: data['component'] ?? '',
            url: data['url'] ?? '',
            userAgent: data['userAgent'] ?? '',
            ipAddress: data['ipAddress'],
            timezone: data['timezone'],
            language: data['language'],
            isAdmin: data['isAdmin'] !== undefined ? Boolean(data['isAdmin']) : false
        };
    }

    async getLogs(limitCount = 100): Promise<LogEntry[]> {
        try {
            const logCollection = collection(db, 'application_logs');
            const q = query(logCollection, orderBy('timestamp', 'desc'), limit(limitCount));
            const querySnapshot = await getDocs(q);
            return querySnapshot.docs.map(doc => this.mapLogDocument(doc));
        } catch (error) {
            console.error('[LoggingService] Failed to retrieve logs from Firestore:', {
                error: error instanceof Error ? error : new Error(String(error)),
                limitCount,
                timestamp: new Date().toISOString(),
                url: window.location.href
            });
            return [];
        }
    }

    ngOnDestroy(): void {
        if (this.batchTimer) {
            clearInterval(this.batchTimer);
            this.batchTimer = null;
        }
        window.removeEventListener('online', this.onlineHandler);
        window.removeEventListener('offline', this.offlineHandler);
        if (this.logQueue.length > 0) {
            void this.processLogQueue();
        }
    }
}
