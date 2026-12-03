const { onSchedule } = require('firebase-functions/v2/scheduler');
const { logger } = require('firebase-functions');
const { initializeApp } = require('firebase-admin/app');
const { getFirestore, Timestamp } = require('firebase-admin/firestore');

initializeApp();

const RETENTION_DAYS = 5;
const BATCH_LIMIT = 450; // Stay safely under Firestore's 500-op batch limit

/**
 * Scheduled 2nd-gen Cloud Function to delete application logs older than 5 days.
 * Deletes in chunks of 450 to avoid exceeding Firestore's 500-write batch limit.
 */
exports.cleanupOldLogs = onSchedule(
    {
        schedule: '0 2 * * *',
        timeZone: 'Etc/UTC'
    },
    async () => {
        const db = getFirestore();
        const cutoffDate = new Date();
        cutoffDate.setDate(cutoffDate.getDate() - RETENTION_DAYS);
        const cutoffTimestamp = Timestamp.fromDate(cutoffDate);

        logger.info('Starting cleanup of logs older than', { cutoffDate: cutoffDate.toISOString() });

        const logsRef = db.collection('application_logs');
        let totalDeleted = 0;

        while (true) {
            const snapshot = await logsRef
                .where('timestamp', '<', cutoffTimestamp)
                .limit(BATCH_LIMIT)
                .get();

            if (snapshot.empty) {
                break;
            }

            const batch = db.batch();
            for (const doc of snapshot.docs) {
                batch.delete(doc.ref);
            }
            await batch.commit();

            totalDeleted += snapshot.size;

            if (snapshot.size < BATCH_LIMIT) {
                break;
            }
        }

        logger.info('Completed log cleanup', { deletedCount: totalDeleted });
    }
);
