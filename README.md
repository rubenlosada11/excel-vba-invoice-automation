# excel-vba-invoice-automation
Automation tool developed in Excel VBA to generate documents and email drafts for financial operations.

## 📌 Business Context

In order to invoice and collect payments from certain clients, strict legal and administrative requirements must be fulfilled.

For each transport operation, it is necessary to generate and validate a supporting document ("payment attestation") that must be signed by the supplier who performed the service. This document is later attached to the corresponding invoice as proof of payment, enabling the invoicing process to be completed.

Due to the high volume of operations and documents, this process becomes repetitive, time-consuming, and prone to human error if managed manually.

## ⚙️ Solution

This VBA automation was developed to streamline and standardize the process.

The macro:

- Generates the required documents automatically based on structured operational data
- Identifies each transport operation using unique identifiers
- Retrieves relevant information (e.g. vehicle or trip data) linked to each identifier
- Uses predefined templates to create standardized documents
- Converts them into PDF format for distribution

In addition, the automation:

- Reads a separate contact database to map each business unit ("Base") to its corresponding email recipients
- Prepares Outlook email drafts with all required attachments
- Groups documents by business entity for efficient communication
- Leaves emails ready for review before sending

## 🎯 Outcome

This solution significantly reduces manual workload, improves data consistency, and minimizes operational errors.

It also ensures that all required documentation is generated and tracked properly, allowing the company to comply with client requirements and complete the invoicing cycle efficiently.

## 🚫 Disclaimer

All business names, email addresses, file paths, and operational data have been anonymized.
This project is intended for demonstration purposes only.
