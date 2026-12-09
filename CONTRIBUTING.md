# Contributing

1. Keep preview as the default. Destructive behavior must require `-Apply`.
2. Never add credentials, mailbox content, real EntryID/StoreID values, or
   unsanitized logs to tests, issues, or commits.
3. Keep pure logic testable without Outlook.
4. Run:

   ```powershell
   Invoke-Pester .\tests
   ```

5. Live Outlook tests must use a disposable test mailbox and a small batch.
6. Document behavior changes in `CHANGELOG.md`.

