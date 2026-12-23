# Third-party notices

LXC VIET EXCEL uses the following third-party components:

- Python packages listed in \`requirements.txt\`; each package retains its own license and copyright notices.
- **Optional external integration: LibreOffice Calc 26.8.4 for Windows x86-64.** LibreOffice is not bundled with or installed by LXC. If the user already has LibreOffice installed, LXC can hand off an XLSX workbook to the separate Calc application. The CI pipeline downloads the official, unmodified MSI only to run XLSX↔ODS interoperability tests on the hosted runner; it is not included in the LXC installer. Official download: https://www.libreoffice.org/download/ . The Document Foundation's published SHA-256 for the CI test MSI is \`ee44cbdb322e78eb730ccc4f6a3363443f71918b8ac7970dd3297a44da4588db\`. License information: https://www.libreoffice.org/about-us/licenses/ .

LXC VIET EXCEL is an independent project and is not affiliated with, endorsed by, or sponsored by The Document Foundation or Microsoft. Microsoft Excel and Microsoft Office are trademarks of Microsoft Corporation.
