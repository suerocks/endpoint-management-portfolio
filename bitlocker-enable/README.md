# Enable BitLocker (supporting sample)

`EnableBitLocker.cmd` adds a TPM protector to C: and turns BitLocker on:

```
manage-bde -protectors -add C: -tpm
manage-bde -on C:
```

It does not add a recovery-password protector. If the TPM cannot unlock the drive, there may be no recovery password from this script. Add and escrow a recovery password separately before relying on this in production.

This folder is not one of the main portfolio showcases. The script is only four lines.
