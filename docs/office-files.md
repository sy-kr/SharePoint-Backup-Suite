# Office Files and Sensitivity Labels

A library backup stores each file exactly as SharePoint serves it when it is
downloaded. For Office files (Word, Excel, PowerPoint, and older formats such
as `.doc`, `.xls` and `.msg`) that is not quite the file that was uploaded,
and three things follow from it.

## The backed-up copy is not byte-for-byte the uploaded file

SharePoint writes library properties into an Office file as it is downloaded.
The size on disk can differ a little from the size SharePoint lists, and two
downloads of the same document can differ in a small part of the file even
though nobody edited it.

The SHA-256 in `index.jsonl` is of the bytes that were received, so `verify`
compares like with like. It cannot be compared with a hash of the original
file taken somewhere else.

## The run after a first backup downloads many Office files again

After an Office file is downloaded for the first time, SharePoint can give it
a new version tag without changing its modified date, and usually without
changing its content. Microsoft does not document this; it is what we have
seen on one tenant, across some 96,000 files. The tag moved in two steps,
hours apart and both within about a day of the first download, and then
stopped: no file was tagged again after the second step.

The backup cannot tell such a file from a real edit without downloading it,
so it downloads it again. Then it compares the two copies:

- **Identical:** the new copy replaces the old one and nothing is archived.
  The log says `Downloaded again, content unchanged`.
- **Different in any way:** the old copy goes to `archive/` like any previous
  version. That includes the few files where only the embedded metadata
  differs.

Expect the two or three runs after a seed to download a large part of the
library's Office files again, then settle down to real changes only. A run
that lands between the two steps sees each of them as a change, so a file
can be downloaded three times in all.

## Files with a sensitivity label

The backup keeps labels as they are. It does not remove a label or decrypt
anything, and it only ever reads from SharePoint.

| The label | What is in the backup | To open it |
|-----------|-----------------------|------------|
| Marks the file only (no encryption) | A normal file; the label is metadata inside it | Nothing special |
| Encrypts the file | An encrypted file: Microsoft's documentation says the encryption stays with the file wherever it is stored | An account the label allows, and Microsoft's Azure Rights Management service to check it |

So a backup of encrypted files protects against deletion, ransomware and
mistakes in SharePoint, but **it cannot be opened if the tenant itself is gone
or its identity and rights services are unavailable**. If your backup has to
survive that, plan for it separately. Microsoft documents two mechanisms, and
both have to be arranged while the tenant is healthy:

- The [super user feature](https://learn.microsoft.com/en-us/purview/encryption-super-users),
  which lets a nominated account remove encryption from files in bulk.
- [Exporting the tenant key](https://learn.microsoft.com/en-us/purview/rights-management-tenant-key),
  through a Microsoft support case.

One library setting needs particular care. If a library's default label is
set to [extend SharePoint permissions to downloaded documents](https://learn.microsoft.com/en-us/purview/sensitivity-labels-sharepoint-extend-permissions),
Microsoft says its downloaded files cannot be opened offline, or once the
original site, folder or file has been deleted. We have not tested how that
applies to files downloaded by this tool; test a restore before relying on a
backup of such a library.

Microsoft's overview:
[sensitivity labels for files in SharePoint and OneDrive](https://learn.microsoft.com/en-us/purview/sensitivity-labels-sharepoint-onedrive-files).
