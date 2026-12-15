# FinalApproval enumeration diagnostic

The `finalapproval-diagnostic.mjs` test performs two read-only GETs using `PT_FINAL_ACCESS_TOKEN`: `/reports` and `/reports/13`. It prints only response status, count, presence of synthetic report 13, restriction flag, and detail status. It intentionally fails if FinalApproval can enumerate report records.

Run through the local authentication helper by changing its Node test-runner arguments from `['--test', resolve('security-tests/authorization.test.mjs')]` to `['--test', resolve('security-tests/authorization.test.mjs'), resolve('security-tests/finalapproval-diagnostic.mjs')]`. This is a **local helper change only**, never commit the helper. No application code, data, or Worker configuration is modified.
