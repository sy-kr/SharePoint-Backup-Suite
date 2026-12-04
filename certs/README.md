A PFX certificate placed here as `spbackup.pfx` is used automatically when
`CERT_THUMBPRINT` is not set. Certificate files in this folder are ignored by git.

This is the usual setup on Linux. On Windows, prefer a certificate in the
user's certificate store with a non-exportable key, so no private key sits on
disk; see docs/windows.md.

1. Create the certificate (see "Certificate" in docs/app-registration.md)
2. Upload its public key (.cer / .pem) to the app registration
3. Place the .pfx here as `spbackup.pfx`, readable only by the backup user
4. Set `CERT_PATH` to use a different location, and `CERT_PASSWORD` if the .pfx has a password
