// Settings for the send check. Plain script (no modules), loaded before commands.js.
self.PdfAddinConfig = {
  // Email domains that count as "inside the organization". Recipients in these domains
  // (and their subdomains) never trigger the check.
  // Leave empty to use the sender's own domain. Add more if your organization uses several,
  // e.g. ["example.org", "example-verbund.de"].
  internalDomains: [],
};
