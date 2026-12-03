# Deployment Guide — HiMarine Invoicing

**Firebase Project ID:** `himarine-invoicing`  
**Project Number:** `31012344989`  
**Hosting URL:** https://himarine-invoicing.web.app  
**Firebase Console:** https://console.firebase.google.com/project/himarine-invoicing/overview

---

## Prerequisites

1. **Node.js 22+** (`node -v`)
2. **Firebase CLI**: `npm install -g firebase-tools`
3. **Authenticated**: `firebase login` and `firebase use himarine-invoicing`

---

## 1. Deploy Frontend (Firebase Hosting)

```bash
npm test
npm run build
firebase deploy --only hosting
```

Or double-click `deploy.bat` on Windows. Output is written to `dist/hi-marine-invoicing/browser/`.

---

## 2. Deploy Firestore Rules & Indexes

```bash
firebase deploy --only firestore:rules,firestore:indexes
```

`firestore.rules` enforces append-only, schema-validated log writes on `application_logs` and denies all other collections by default.

> **Note:** Once Firebase Authentication is enabled for admin users, update `allow read: if true;` in `firestore.rules` to require an authenticated admin claim.

---

## 3. Deploy Cloud Functions (2nd Gen / Node.js 22)

`functions/index.js` runs a nightly 2nd-gen scheduled function (`cleanupOldLogs`) that deletes `application_logs` older than 5 days in 450-document batches.

```bash
npm --prefix functions install
firebase deploy --only functions
```
