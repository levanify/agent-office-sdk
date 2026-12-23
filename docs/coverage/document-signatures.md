# Digital signatures on uploaded files

This is the first part of DO-66. It says whether the signature on an uploaded
file still matches the file. It covers documents, and also workbooks and decks
because they use the same package format.

## What a person or agent is told

| When | Note in the answer |
| --- | --- |
| Create from a signed file | Who signed, when, and whether the file still matches |
| Download of the untouched file | The same note, and the bytes as they were uploaded |
| Download after the first change | The signature ended, and this copy is not signed |
| Download by somebody without the full copy | This copy is not signed |

A signature has one of five states.

| State | Meaning |
| --- | --- |
| Matches | Every signed digest and the signature itself are right, and the signature covers the whole file |
| Covers a part | It is right, but it leaves out some of the content or its links |
| Changed | The signature is genuine, but a part of the file is not the part that was signed |
| Wrong | The signature is damaged or was made with another key |
| Not checked | The method is unknown or the signature is damaged |

- The check uses the certificate inside the file. It never goes online. The
  note says that it does not prove who holds the certificate.
- A signature that uses SHA-1 gets a warning.
- Document properties and the signature parts themselves are not signed by
  Office, so they do not count as left out.
- The name comes from the file. It is shortened and shown in quotation marks.
- Content with a repeated ID, a repeated reference or an unknown transform is
  never reported as a match.

The rule before the first change stays the same. A person with the role editor
agrees, the signature ends, and the history says so.

## Not part of this

Signing here needs a signing service, an account and a certificate. The owner
has to choose them. Until then there are no signature fields, no request to
sign and no new signature. A certificate chain and its withdrawal are not
checked.
