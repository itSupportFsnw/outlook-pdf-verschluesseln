// Settings for the send check. Plain script (no modules), loaded before commands.js.
self.PdfAddinConfig = {
  // Email domains that count as "inside the organization". Recipients in these domains
  // (and their subdomains) never trigger the check.
  // Leave empty to use the sender's own domain. Add more if your organization uses several,
  // e.g. ["example.org", "example-verbund.de"].
  internalDomains: [],
  // How long the send check waits for the PDF library (qpdf) to load. If it takes longer,
  // the user is asked to encrypt in the pane instead (classic Outlook's runtime may not
  // manage to load it at all).
  qpdfLoadTimeoutMs: 15000,
};
