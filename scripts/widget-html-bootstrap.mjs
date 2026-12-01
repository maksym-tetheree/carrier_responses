/** Inline scripts for hosted widget.html (before Zoho SDK). */

export const SERVICE_ORIGIN_BOOTSTRAP = `<script>
(function () {
  try {
    if (window.self === window.top) return;
    var u = new URL(window.location.href);
    var serviceOrigin = u.searchParams.get("serviceOrigin") || "";
    var frameorigin = u.searchParams.get("frameorigin") || "";
    if (serviceOrigin && frameorigin) return;
    var ref = String(document.referrer || "");
    var origin = serviceOrigin;
    try {
      if (!origin && ref) {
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
    var changed = false;
    if (!serviceOrigin) {
      u.searchParams.set("serviceOrigin", origin);
      changed = true;
    }
    if (!frameorigin) {
      u.searchParams.set("frameorigin", origin);
      changed = true;
    }
    if (changed) {
      var key = "carrier_frameorigin_reload";
      if (!sessionStorage.getItem(key)) {
        try {
          sessionStorage.setItem(key, "1");
        } catch (e2) {}
        window.location.replace(u.toString());
        return;
      }
      window.history.replaceState(null, "", u.toString());
    }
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