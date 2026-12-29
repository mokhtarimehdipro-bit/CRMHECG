/* Guides des process (guide.html) et nouveautés (nouveautes.js, hecg-nav.js) : traçage des lectures. */
function handleGuideLu_(p, ss) {
  var quoi = String(p.quoi || "lecture");
  var cat = quoi === "nouveautes" ? "Guides — Nouveautés lues" : "Guides — Lecture";
  logAction_(p.nomAuteur || p.emailAuteur || "?", p.roleAuteurValide || "", "Consultation", cat, String(p.cible || "").slice(0, 60), String(p.detail || "").slice(0, 400));
  return createJsonResponse_({ success: true });
}
