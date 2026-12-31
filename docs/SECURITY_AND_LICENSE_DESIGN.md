# LXC VIET EXCEL — Distribution and licence security

## Current exposure

The repository is currently public. Anyone who can reach the public repository can download its source archive; a public GitHub Release asset is also not a private distribution channel. Hiding or renaming a download URL does not protect it.

The current in-app updater validates HTTPS hosts and SHA-256 before replacing an installer. That protects integrity in transit, but it does not authenticate the person requesting the download and it does not stop redistribution of a copied installer.

## Target design

The protection must have two independent layers:

1. **Private distribution** — keep production installer assets in a private repository or behind an authenticated download service. The client must not contain a reusable GitHub token, storage credential, or server secret. Download grants should be short-lived, user-scoped, revocable, and rate-limited.
2. **Signed licence** — the application accepts a licence document signed by an offline Owner/Developer private key. The public verification key is embedded in the application. A licence binds product, customer/factory, permitted device count, issue/expiry dates, and optional features. The private signing key is never committed or bundled.
3. **Device activation** — generate a stable, privacy-minimised device identifier locally; bind activation to the licence; allow Owner/Developer to deactivate a device and issue a replacement. Do not use a raw hardware serial number as a customer-facing identifier.
4. **Offline grace** — support a configurable offline period so factory work is not interrupted by Internet outages. After the grace period, show a clear renewal/activation prompt rather than silently corrupting or deleting user files.
5. **Update integrity** — keep SHA-256 validation and add Authenticode signing for the Windows installer and executable. Verify signatures before update/install where supported.
6. **Data separation** — licence state must be stored outside workbook folders. Licence expiry or revocation must never delete or modify customer workbooks.

## Rollout sequence

- Phase A: correct the public/private distribution boundary and protect production release assets.
- Phase B: add offline signed licence verification and a local activation UI.
- Phase C: add a small Owner/Developer licence-management service for activation, device revocation, and short-lived download grants.
- Phase D: sign installer releases and add automated tamper/expiry/offline tests.

## Security constraints

- Never embed a private key, API token, or permanent download credential in the EXE.
- Never treat an obfuscated URL or a client-side hard-coded secret as access control.
- Never rely on a machine fingerprint alone as proof of entitlement.
- Keep a recovery path for legitimate hardware replacement and preserve user data during licence failures.
- Do not claim that copying is impossible; the objective is to prevent unauthorised access and make casual redistribution ineffective.

## Release gate

A build is not considered licence-protected until the private download boundary, signed licence verification, activation/revocation flow, and offline behaviour have all been implemented and tested end-to-end. Until then, this document is a design record, not a claim that protection is active.
