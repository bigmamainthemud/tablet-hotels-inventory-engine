# Tablet Hotels: Global Localization & Provisioning Engine
**Transactional Ad-Tech & Automated File System Architecture**

This repository contains the backend automation for the Tablet Hotels (Michelin Guide) global creative pipeline. It transforms raw FTP data into a multi-language, multi-size localized advertising network.

## 🏗 System Architecture
1. **FTP Ingestion Layer:** Automates the retrieval of raw boutique hotel inventory from external FTP endpoints.
2. **Localization Factory:** A centralized translation matrix that manages copy, CTAs, and geographic normalization for 8 international locales.
3. **Automated Provisioning:** Programmatically generates Google Drive folder structures and injects localized JavaScript payloads (`local_csv.js`) for dynamic creative consumption.

## 🛠 Technical Stack
- **Google Apps Script:** Core engine for data transformation and Drive API orchestration.
- **DCO Integration:** Structured to support Google Studio dynamic remarketing feeds.
- **DevOps:** Automated folder cloning and asset injection.

## 🚀 Key Innovation: The "Hot-Swap" Injector
The script uses `file.setContent(new_js + json)` to programmatically overwrite the ad's data source. This allows the global campaign to pivot its entire inventory and language without requiring a single manual creative re-upload.