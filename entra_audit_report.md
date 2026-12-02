**Finding Title & Severity**: No Administrative Units Found (Informational)

**Affected Entities**: None

**Risk & Exploitation Path**: The absence of Administrative Units (AUs) means there are no isolated scopes for privileged accounts or delegated management features in the tenant. While this avoids risks related to hidden privilege escalation paths due to AUs, it may limit organizational capability to restrict administrative privileges to specific groups or departments.

**Remediation**: No action required unless the tenant requires AUs for administrative segregation. If needed:
1. Plan the use of AUs to restrict administrative scopes appropriately.
2. Implement AUs with proper configuration and review scoped role assignments to ensure no privilege escalation paths are introduced.