/** Inline scripts for hosted widget.html (before Zoho SDK). */

export const SERVICE_ORIGIN_BOOTSTRAP = `<script>
(function () {
  try {
    if (window.self === window.top) return;
    var u = new URL(window.location.href);
    if (u.searchParams.get("serviceOrigin")) return;
    var ref = String(document.referrer || "");
    var origin = "";
    try {
      if (ref) {
        var r = new URL(ref);
        var h = r.hostname.toLowerCase();
        if (
          /^crm\\.zoho\\.(com|eu|in|jp|ca|sa)$/i.test(h) ||
          /^crm\\.zoho\\.com\\.au$/i.test(h)
        ) {
          origin = r.origin;
        }
      }
    } catch (e) {}
    if (!origin) origin = "https://crm.zoho.com";
    u.searchParams.set("serviceOrigin", origin);
    window.location.replace(u.toString());
  } catch (e) {}
})();
</script>`;

export const CLAIM_HASH_BOOTSTRAP = `<script>
(function () {
  function namedClaim(raw) {
    var text = String(raw || "").replace(/^[#?]/, "");
    if (!text) return;
    var claim = "";
    try {
      claim =
        new URLSearchParams(text).get("claim") ||
        new URLSearchParams(text).get("claimNumber") ||
        "";
    } catch (e) {}
    if (!/^10\\d{5,6}$/.test(claim)) return;
    try {
      sessionStorage.setItem("carrierResponses_claim", claim);
    } catch (e) {}
  }
  namedClaim(location.hash);
  namedClaim(location.search);
})();
</script>`;