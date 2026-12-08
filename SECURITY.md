# Security Policy

## Reporting a vulnerability

Report suspected vulnerabilities privately to <security@borgels.com>.

Do not include API keys, access tokens, personal data or other secrets in
public GitHub issues. Include a concise description, the affected version,
reproduction steps and the impact where possible.

## Supported versions

Security fixes are made on the `main` branch and in the latest published
release.

## Credential handling

The MCP server (stdio and HTTP transports) reads the access token only from
the server environment and never accepts credentials as tool arguments. If you
believe a token was exposed, revoke the person's sessions in Microsoft Entra ID.
That stops new tokens; a token already issued stays valid until it expires,
about an hour.

## Embedding the gateway

`./gateway` lets a host run the tools for several people in one process. The
security model there:

- **One gateway per person.** `createPowerbiGateway` takes the person's own
  delegated access token explicitly and never falls back to the environment, so
  every call runs with that person's rights in Power BI, including row-level
  security. The host signs the person in and keeps and renews the token; the
  server never sees a refresh token.
- **Redaction per instance.** Each instance redacts error texts, results and
  audit records with its own token only; nothing is kept in a process-wide
  registry.
- **Policy from the host.** With `policy`, writes are off unless `enableWrites`
  is true, tools can be disabled, and audit records go to the host's sink.
  Without `policy` an instance reads these settings from the process
  environment, like the MCP server; the limits (timeouts, retries, sizes) always
  come from the environment. A
  write tool does not run if its start record cannot be written. The DAX check
  before a model change can only be turned off by the host (`skipDaxCheck`),
  never by the caller of a tool.
- **No vendor text.** Power BI's own error messages are never passed on; the
  answer names the HTTP status, the kind of DAX error and a request id.
- **Model changes are guarded.** `powerbi_change_model` never changes security
  roles, data sources, Power Query or partitions, refuses changes that could
  widen row-level security indirectly, and reads the model again before writing
  so a change made meanwhile is not overwritten.
- **Authorization is the host's job.** Which person may use which tool, and
  on which workspace, is decided by the host before it calls the gateway.
