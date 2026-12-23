# Encrypted workbooks

## SH-72 · Open and save a password-protected workbook

An application that embeds the SDK can open a workbook that Excel encrypted with a password, edit it and save an encrypted copy that Excel can open. Sheet protection is separate and stays as it is.

The host owns the secret. A caller gives a key handle, never a password. The host turns the handle into a password for one named file and one purpose, open or save, or declines. The SDK keeps the password only while it derives the keys. It never appears in the open workbook, its history, a snapshot, notes, a refusal or an exported part. When the host declines, or knows no password for the handle, the caller gets not_allowed. A wrong password gets wrong_password.

Read the two standard password formats of current Office files, agile and standard AES encryption, for XLSX, XLSM and XLSB. Check the password verifier before decrypting, and the integrity code of agile files before reading the package. The older standard format has no integrity code, so its content is only checked as an Office package. Refuse certificates, rights management, RC4 and XOR with unsupported. Refuse damaged containers, impossible sizes and excessive key derivation work before doing that work. A refused open changes neither the source bytes nor an open workbook.

Write agile encryption with AES-256 in CBC mode, SHA-512, 100,000 rounds, fresh random salts and keys for every copy, an integrity code and the data space records that Office expects. Use the platform's Web Crypto for every cipher, hash and random value. Do not write our own cipher. The engines receive it from the host, because they use no random numbers of their own. Older AES files use ECB mode, which Web Crypto lacks, so derive each block from its CBC operation.

A workbook that was opened with a password refuses ordinary copies, as [the shared provider](protected-files.md) does for documents. Saving encrypted uses the same export rules, warnings and copy choices as an ordinary Office export. A failed save leaves the workbook, its history and its revision unchanged.

## Verification

Use an independent implementation in the checks, on the cryptography of Node, to write files that the SDK opens and to open files that the SDK writes. Compare the container with files that Excel wrote. Exercise a wrong password, a declining host, a changed byte in the package and in the integrity code, truncation, a sector loop, unsupported algorithms, text beyond Latin letters in the password, an empty password, a file larger than one cipher segment and of exactly one segment, and reopening after an edit. Keep the source bytes for comparison after every refusal.

## Outside this unit

The hosted service, HTTP and MCP do not yet accept a key handle. That needs a reviewed change to the shared create and download contracts and a host option that maps handles to people. Until then the service refuses an encrypted upload as before. Opening the result in Excel, performance with large files, and Word and PowerPoint files are separate checks.

## Results

- An independent implementation on Node cryptography wrote four files with different hashes and key sizes, one in the older standard format. The SDK opened each, recalculated after an edit and left the source bytes unchanged.
- The independent reader opened the SDK's encrypted copies, checked their password verifier and integrity code and found new salts and keys in each copy.
- Fifteen bad files and passwords were refused with typed reasons before any workbook was opened. Refused saves left the content, revision and history alone.
- A local run opened six encrypted files from a public test collection, in both formats, and matched the data space records of one of them byte for byte. The files are not in the repository, so this run is not a receipt.

Opening the saved copy in Excel, the hosted service, HTTP, MCP and the editor remain open, so the row stays partial.
