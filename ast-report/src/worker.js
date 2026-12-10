/**
 * IC Project Report — Cloudflare Worker
 *
 * POST /              — Submit a report (public, CORS-restricted)
 * GET  /reports       — Fetch all reports for admin viewer (requires Azure AD JWT)
 * GET  /reports/recycle-bin — Fetch recycled reports (requires SuperAdmin role)
 * GET  /reports/:id   — Fetch single report by SharePoint item ID
 * POST /reports/:id/edit-token — Generate edit token (requires Azure AD JWT)
 * PATCH /reports/:id  — Update report (requires valid edit token or SuperAdmin/ReadWrite/area VP role)
 * POST /reports/:id/recycle — Move report to recycle bin (requires ReadWrite/SuperAdmin role)
 * POST /reports/:id/restore — Restore report from recycle bin (requires SuperAdmin role)
 * DELETE /reports/:id/permanent — Permanently delete report (requires SuperAdmin role)
 * GET  /reports/:id/photos — List photos in report's folder
 * POST /translate-text — Translate narrative text with edge caching (requires Azure AD JWT)
 *
 * Required Environment Variables (wrangler secret put ...):
 *   AZURE_TENANT_ID         - Azure AD tenant ID
 *   AZURE_CLIENT_ID         - App registration client ID (backend + API scope audience)
 *   AZURE_CLIENT_SECRET     - Client secret for Key Vault/ROPC access
 *   AZURE_KEY_VAULT_URL     - Azure Key Vault URL (e.g. https://yourvault.vault.azure.net/)
 *   AZURE_KEY_VAULT_CERT_NAME - Name of certificate in Key Vault
 *   AZURE_CLIENT_CERTIFICATE_PASSWORD - Password for PFX certificate (optional for PEM)
 *   ADMIN_CLIENT_ID         - App registration client ID for the admin SPA
 *                             (can be the same as AZURE_CLIENT_ID if using one app)
 *   SHAREPOINT_SITE_URL     - e.g. https://yourorg.sharepoint.com/sites/yoursite
 *   SHAREPOINT_LIST_NAME    - Target list name, e.g. "IC Project Reports"
 *   SHAREPOINT_FOLDER_PATH  - Server-relative folder for photo uploads
 *   EMAIL_SENDER            - Licensed M365 mailbox to send from
 *   EMAIL_RECIPIENT         - Where confirmation emails go
 *   ALLOWED_ORIGIN          - Your website origin for CORS (form + admin)
 *   EDIT_TOKEN_SECRET       - Secret key for signing edit tokens (wrangler secret put)
 *   SUPER_ADMIN_GROUP_ID    - Azure AD group ID for Super Admin role
 *   READWRITE_GROUP_ID      - Azure AD group ID for Read/Write role
 *   READONLY_GROUP_ID       - Azure AD group ID for Read-only role
 *   SERVICE_ACCOUNT_USERNAME - SharePoint service account email for file uploads (via ROPC)
 *   SERVICE_ACCOUNT_PASSWORD - SharePoint service account password (via ROPC)
 *   POWER_AUTOMATE_WEBHOOK_URL - Power Automate HTTP trigger webhook URL (for file uploads)
 *   UPLOAD_METHOD          - 'powerautomate' or 'sharepoint' (default: powerautomate)
 */

export default {
  async fetch(request, env) {
    const url    = new URL(request.url);
    const path   = url.pathname.replace(/\/$/, "") || "/";
    const method = request.method;

    if (method === "OPTIONS") return corsResponse(null, 204, env);

    if (method === "POST" && path === "/")          return handleSubmit(request, env);
    if (method === "GET"  && path === "/reports")   return handleGetReports(request, env, url);
    if (method === "GET"  && path === "/reports/recycle-bin") return handleGetRecycleBin(request, env);
    if (method === "GET" && path === "/project-request-areas") return handleGetProjectRequestAreas(request, env);
    if (method === "POST" && path === "/project-requests") return handleProjectRequestSubmit(request, env);
    if (method === "GET" && path === "/project-requests") return handleGetProjectRequests(request, env);
    if (method === "GET" && path === "/area-budgets") return handleGetAreaBudgets(request, env, url);
    if (method === "POST" && path === "/area-budgets") return handleSaveAreaBudget(request, env);
    if (method === "PATCH" && path.match(/^\/project-requests\/[^/]+$/)) {
      return handleReviewProjectRequest(request, env, decodeURIComponent(path.split("/").pop()));
    }
    if (method === "POST" && path.match(/^\/reports\/[^/]+\/edit-token$/)) {
      const id = path.split("/reports/")[1].replace("/edit-token", "");
      return handleEditToken(request, env, id);
    }
    if (method === "POST" && path.match(/^\/reports\/[^/]+\/share-link$/)) {
      const id = path.split("/reports/")[1].replace("/share-link", "");
      return handleShareLink(request, env, id);
    }
    if (method === "GET"  && path.match(/^\/share\/[^/]+$/)) {
      const token = path.split("/share/")[1];
      return handleGetSharedReport(request, env, token);
    }
    if (method === "PATCH" && path.match(/^\/reports\/[^/]+$/)) {
      const id = path.split("/reports/")[1];
      return handleUpdateReport(request, env, id);
    }
    if (method === "POST" && path.match(/^\/reports\/[^/]+\/recycle$/)) {
      const id = path.split("/reports/")[1].replace("/recycle", "");
      return handleRecycleReport(request, env, id);
    }
    if (method === "POST" && path.match(/^\/reports\/[^/]+\/restore$/)) {
      const id = path.split("/reports/")[1].replace("/restore", "");
      return handleRestoreReport(request, env, id);
    }
    if (method === "DELETE" && path.match(/^\/reports\/[^/]+\/permanent$/)) {
      const id = path.split("/reports/")[1].replace("/permanent", "");
      return handlePermanentDelete(request, env, id);
    }
    if (method === "GET"  && path.match(/^\/reports\/[^/]+\/photos$/)) {
      const id = path.split("/reports/")[1].replace("/photos", "");
      return handleGetPhotos(request, env, id);
    }
    if (method === "GET"  && path.match(/^\/reports\/[^/]+\/share-links$/)) {
      const id = path.split("/reports/")[1].replace("/share-links", "");
      return handleListShareLinks(request, env, id);
    }
    if (method === "DELETE" && path.match(/^\/reports\/[^/]+\/share-links\/[^/]+$/)) {
      const parts = path.split("/reports/")[1].split("/share-links/");
      const id = parts[0];
      const tokenHash = parts[1];
      return handleDeleteShareLink(request, env, id, tokenHash);
    }
    if (method === "GET"  && path.startsWith("/proxy/photo")) {
      return handlePhotoProxy(request, env);
    }
    if (method === "GET"  && path === "/test-sharepoint") {
      return handleTestSharePoint(request, env);
    }
    if (method === "GET"  && path === "/areas") {
      return handleGetAreas(request, env);
    }
    if (method === "POST" && path === "/translate-text") {
      return handleTranslateText(request, env);
    }
    if (method === "GET"  && path.startsWith("/reports/")) {
      return handleGetReport(request, env, path.split("/reports/")[1]);
    }

    return corsResponse({ error: "Not found" }, 404, env);
  },
};


// ────────────────────────────────────────────────────────────────────────────
// OA / N2N project requests — stored separately from project reports.
// Configure PROJECT_REQUESTS_LIST_NAME (default: AST Project Requests).
// ────────────────────────────────────────────────────────────────────────────
function ensureProjectLocationInTitle(title, location) {
  const base = String(title || "").trim();
  const place = String(location || "").trim();
  if (!place || base.toLowerCase().includes(place.toLowerCase())) return base.slice(0, 255);
  const suffix = " — " + place;
  return (base.slice(0, Math.max(0, 255 - suffix.length)) + suffix).slice(0, 255);
}

function replaceProjectLocationInTitle(title, oldLocation, newLocation) {
  const base = String(title || "").trim();
  const oldSuffix = oldLocation ? " — " + String(oldLocation).trim() : "";
  const withoutOldLocation = oldSuffix && base.toLowerCase().endsWith(oldSuffix.toLowerCase())
    ? base.slice(0, -oldSuffix.length)
    : base;
  return ensureProjectLocationInTitle(withoutOldLocation, newLocation);
}

function buildProjectRequestTitle(data) {
  const base = [data.projectType, data.country, data.area]
    .map(value => String(value || "").trim())
    .filter(Boolean)
    .join(" — ");
  return ensureProjectLocationInTitle(base, data.theme);
}

function projectRequestFieldMap(data, vp) {
  return {
    Title: buildProjectRequestTitle(data),
    ProjectType: data.projectType, Country: data.country, Area: data.area,
    StartDate: data.startDate || null, EndDate: data.endDate || null, CompletedDate: data.completedDate || null,
    NationalProjectType: data.nationalProjectType, Theme: data.theme || null,
    Churches: toNum(data.churches), Hearers: toNum(data.hearers), Decisions: toNum(data.decisions),
    Discipled: toNum(data.discipled), Baptisms: toNum(data.baptisms),
    Leader1Name: data.leader1Name, Leader1Address: data.leader1Address, Leader1Phone: data.leader1Phone, Leader1Email: data.leader1Email,
    Leader2Name: data.projectType === "N2N" ? data.leader2Name : null,
    Leader2Address: data.projectType === "N2N" ? data.leader2Address : null,
    Leader2Phone: data.projectType === "N2N" ? data.leader2Phone : null,
    Leader2Email: data.projectType === "N2N" ? data.leader2Email : null,
    FirstTime: data.firstTime, SpiritualNeeds: data.spiritualNeeds, Importance: data.importance,
    Vision: data.vision, Coordinator: data.coordinator, AstVpArea: vp.area,
    AstVpName: vp.name || "", AstVpEmail: vp.email || "", Status: "Pending",
    ReviewNotes: "", ReviewedBy: "", ReviewedAt: null,
    RequestDataJson: JSON.stringify(data),
    N2NBudgetJson: data.projectType === "N2N" ? JSON.stringify(data) : "",
    OABudgetJson: data.projectType === "OA" ? JSON.stringify({
      oaAndrewAmount: data.oaAndrewAmount || 0,
      oaAndrew: data.oaAndrew || 0, oaLaunch: data.oaLaunch || 0, oaResults: data.oaResults || 0,
      total: (toNum(data.oaAndrew) || 0) + (toNum(data.oaLaunch) || 0) + (toNum(data.oaResults) || 0)
    }) : "",
    SubmittedBy: data.leader1Email || ""
  };
}
async function getProjectRequestListIds(env, token) {
  const listName = env.PROJECT_REQUESTS_LIST_NAME || "AST Project Requests";
  const headers = { Authorization: "Bearer " + token, Accept: "application/json" };
  const siteUrl = new URL(env.SHAREPOINT_SITE_URL);
  const site = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + siteUrl.hostname + ":" + siteUrl.pathname, { headers });
  const lists = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + site.id + "/lists?$select=id,displayName", { headers });
  const list = (lists.value || []).find(x => x.displayName === listName);
  if (!list) throw new Error('SharePoint list "' + listName + '" not found. Create it as described in README.md.');
  return { siteId: site.id, listId: list.id };
}
function normalizeProjectRequest(item) {
  const f = item.fields || {};
  let requestData = {}, n2nBudget = {}, oaBudget = {};
  try { requestData = f.RequestDataJson ? JSON.parse(f.RequestDataJson) : {}; } catch {}
  try { n2nBudget = f.N2NBudgetJson ? JSON.parse(f.N2NBudgetJson) : {}; } catch {}
  try { oaBudget = f.OABudgetJson ? JSON.parse(f.OABudgetJson) : {}; } catch {}
  const theme = f.Theme || requestData.theme || "";
  const requestTitle = ensureProjectLocationInTitle(f.Title || buildProjectRequestTitle({
    projectType: f.ProjectType,
    country: f.Country,
    area: f.Area,
    theme
  }), theme);
  return {
    id: item.id, createdAt: item.createdDateTime, requestTitle, projectType: f.ProjectType,
    country: f.Country, area: f.Area, startDate: f.StartDate, endDate: f.EndDate, completedDate: f.CompletedDate,
    nationalProjectType: f.NationalProjectType, theme, churches: f.Churches, hearers: f.Hearers,
    decisions: f.Decisions, discipled: f.Discipled, baptisms: f.Baptisms,
    leader1Name: f.Leader1Name, leader1Address: f.Leader1Address, leader1Phone: f.Leader1Phone, leader1Email: f.Leader1Email,
    leader2Name: f.Leader2Name, leader2Address: f.Leader2Address, leader2Phone: f.Leader2Phone, leader2Email: f.Leader2Email,
    firstTime: f.FirstTime, spiritualNeeds: f.SpiritualNeeds, importance: f.Importance, vision: f.Vision,
    coordinator: f.Coordinator, astVpArea: f.AstVpArea, astVpName: f.AstVpName, astVpEmail: f.AstVpEmail,
    status: f.Status || "Pending", reviewNotes: f.ReviewNotes || "", reviewedBy: f.ReviewedBy || "",
    reviewedAt: f.ReviewedAt || null, submittedBy: f.SubmittedBy || "", requestData, n2nBudget, oaBudget
  };
}
function projectRequestVpForArea(mapping, area) {
  const normalized = normalizeAreaForAccess(area);
  const found = Object.entries(mapping).find(([key]) => normalizeAreaForAccess(key) === normalized);
  return found ? { area: found[0], name: found[1].name, email: found[1].email } : null;
}
async function sendProjectRequestNotification(requestData, vp, env, token, requestId) {
  const recipients = parseMultiEmail(vp.email);
  if (!recipients.length) throw new Error('No AST VP email is configured for area "' + vp.area + '".');
  const safe = value => String(value || "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
  const origin = (env.ALLOWED_ORIGIN || "https://internationalcommission.org").split(",")[0].trim().replace(/\/$/, "");
  const dashboardLink = safe(origin + "/admin.html?view=requests" + (requestId ? "&request=" + encodeURIComponent(requestId) : ""));
  const body = '<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#1a3a5c">New ' + safe(requestData.projectType) + ' project request</h2><p>A project request is awaiting review for your mapped area.</p><table><tr><td><b>Project</b></td><td>' + safe(requestData.requestTitle) + '</td></tr><tr><td><b>Country</b></td><td>' + safe(requestData.country) + '</td></tr><tr><td><b>Area</b></td><td>' + safe(requestData.area) + '</td></tr><tr><td><b>Dates</b></td><td>' + safe(requestData.startDate) + ' – ' + safe(requestData.endDate) + '</td></tr><tr><td><b>Main leader</b></td><td>' + safe(requestData.leader1Name) + ' (' + safe(requestData.leader1Email) + ')</td></tr></table><p><a href="' + dashboardLink + '" style="background:#1a3a5c;color:#fff;padding:8px 16px;text-decoration:none;border-radius:4px;display:inline-block;margin-top:10px;">Review in Dashboard</a></p></body></html>';
  const intended = recipients.join(", ");
  const actual = env.TEST_MODE === "true" ? parseMultiEmail(env.EMAIL_RECIPIENT) : recipients;
  if (!env.EMAIL_SENDER) throw new Error("EMAIL_SENDER must be configured to notify AST VPs.");
  if (!actual.length) throw new Error("No email recipient is configured.");
  const mail = { message: {
    subject: "[Project Request] " + requestData.projectType + ": " + requestData.country + " — " + requestData.area,
    body: { contentType: "HTML", content: env.TEST_MODE === "true" ? "<p><b>TEST MODE — intended recipients: " + safe(intended) + "</b></p>" + body : body },
    toRecipients: actual.map(address => ({ emailAddress: { address } }))
  }, saveToSentItems: true };
  const response = await fetch("https://graph.microsoft.com/v1.0/users/" + encodeURIComponent(env.EMAIL_SENDER) + "/sendMail", {
    method: "POST", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify(mail)
  });
  if (!response.ok) throw new Error("Project request notification email failed (" + response.status + "): " + await response.text());
}
async function handleGetProjectRequestAreas(request, env) {
  const origin = request.headers.get("Origin") || "";
  const allowed = (env.ALLOWED_ORIGIN || "").split(",").map(x => x.trim()).filter(Boolean);
  allowed.push("http://localhost:8080", "http://localhost:5500");
  if (env.ALLOWED_ORIGIN && !allowed.includes(origin)) return corsResponse({ error: "Forbidden origin" }, 403, env);
  try {
    const mapping = await getAreaVpMapping(env, null);
    return corsResponse({ areas: Object.keys(mapping).sort((a, b) => a.localeCompare(b)) }, 200, env);
  } catch (err) {
    console.error("[handleGetProjectRequestAreas]", err.message);
    return corsResponse({ error: "Could not load project areas." }, 500, env);
  }
}
async function handleProjectRequestSubmit(request, env) {
  const origin = request.headers.get("Origin") || "";
  const allowed = (env.ALLOWED_ORIGIN || "").split(",").map(x => x.trim()).filter(Boolean);
  allowed.push("http://localhost:8080", "http://localhost:5500");
  if (env.ALLOWED_ORIGIN && !allowed.includes(origin)) return corsResponse({ error: "Forbidden origin" }, 403, env);
  try {
    const data = await request.json();
    if (!data || !["N2N", "OA"].includes(data.projectType)) return corsResponse({ error: "Choose N2N or OA as the project type." }, 400, env);
    const required = ["country","startDate","endDate","completedDate","nationalProjectType","area","theme","churches","hearers","decisions","discipled","baptisms","leader1Name","leader1Address","leader1Phone","leader1Email","firstTime","spiritualNeeds","importance","vision","coordinator"];
    if (data.projectType === "N2N") required.push("leader2Name","leader2Address","leader2Phone","leader2Email");
    const missing = required.filter(key => data[key] === undefined || data[key] === null || String(data[key]).trim() === "");
    if (missing.length) return corsResponse({ error: "Please complete required fields: " + missing.join(", ") + "." }, 400, env);
    if (new Date(data.endDate) < new Date(data.startDate)) return corsResponse({ error: "Finishing date must be on or after starting date." }, 400, env);
    const token = await getAccessToken(env);
    const mapping = await getAreaVpMapping(env, null);
    const vp = projectRequestVpForArea(mapping, data.area);
    if (!vp || !parseMultiEmail(vp.email).length) return corsResponse({ error: 'No AST Area VP mapping with an email was found for "' + data.area + '". Please check the project area with AST.' }, 400, env);
    data.submittedAt = new Date().toISOString();
    data.requestTitle = buildProjectRequestTitle(data);
    const ids = await getProjectRequestListIds(env, token);
    const fields = projectRequestFieldMap(data, vp);
    const created = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items", {
      method: "POST", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify({ fields })
    });
    let notificationWarning = null;
    try { await sendProjectRequestNotification({ ...data, requestTitle: data.requestTitle }, vp, env, token, created.id); }
    catch (mailError) { console.error("[project-requests] notification failed:", mailError.message); notificationWarning = "The request was saved, but the AST VP notification email failed. Please notify AST directly."; }
    return corsResponse({ success: true, id: created.id, notificationWarning }, 201, env);
  } catch (err) {
    console.error("[handleProjectRequestSubmit]", err.message);
    return corsResponse({ error: err.message || "Could not submit project request." }, 500, env);
  }
}
const DEFAULT_FINAL_APPROVAL_GROUP_ID = "d4776ceb-4ac7-4822-a4f8-e455d96b4328";

function getFinalApprovalGroupId(env) {
  return env?.FINAL_APPROVAL_GROUP_ID || DEFAULT_FINAL_APPROVAL_GROUP_ID;
}

async function sendProjectRequestEmail(recipients, subject, htmlContent, env, token, context = "project-request") {
  const parsed = Array.isArray(recipients) ? recipients : parseMultiEmail(recipients);
  const testMode = env.TEST_MODE === "true";
  const actual = testMode ? parseMultiEmail(env.EMAIL_RECIPIENT) : parsed;
  const logContext = { context, intendedRecipientCount: parsed.length, deliveryRecipientCount: actual.length, testMode };

  if (!env.EMAIL_SENDER) {
    console.error("[sendProjectRequestEmail] skipped: EMAIL_SENDER is not configured", logContext);
    return false;
  }
  if (!actual.length) {
    console.error("[sendProjectRequestEmail] skipped: no delivery recipients resolved", logContext);
    return false;
  }

  const safe = value => String(value || "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
  const intended = parsed.join(", ");
  const mail = {
    message: {
      subject,
      body: {
        contentType: "HTML",
        content: testMode ? `<p><b>TEST MODE — intended recipients: ${safe(intended)}</b></p>` + htmlContent : htmlContent
      },
      toRecipients: actual.map(address => ({ emailAddress: { address } }))
    },
    saveToSentItems: true
  };

  console.info("[sendProjectRequestEmail] submitting to Graph", logContext);
  const res = await fetch("https://graph.microsoft.com/v1.0/users/" + encodeURIComponent(env.EMAIL_SENDER) + "/sendMail", {
    method: "POST",
    headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
    body: JSON.stringify(mail)
  });
  if (!res.ok) {
    let graphErrorCode = null;
    try { graphErrorCode = (await res.json())?.error?.code || null; } catch {}
    console.error("[sendProjectRequestEmail] Graph rejected sendMail", { ...logContext, status: res.status, graphErrorCode });
    return false;
  }
  console.info("[sendProjectRequestEmail] Graph accepted sendMail", { ...logContext, status: res.status });
  return true;
}

async function getGroupMemberEmails(groupId, env, token) {
  const headers = { Authorization: "Bearer " + token, Accept: "application/json" };
  const endpoints = [
    ["transitive-users", "https://graph.microsoft.com/v1.0/groups/" + groupId + "/transitiveMembers/microsoft.graph.user?$select=mail,userPrincipalName"],
    ["transitive-all", "https://graph.microsoft.com/v1.0/groups/" + groupId + "/transitiveMembers?$select=mail,userPrincipalName"],
    ["direct-users", "https://graph.microsoft.com/v1.0/groups/" + groupId + "/members/microsoft.graph.user?$select=mail,userPrincipalName"]
  ];

  for (const [source, initialUrl] of endpoints) {
    try {
      let next = initialUrl, pageCount = 0;
      const members = [];
      while (next) {
        const page = await graphFetch(next, { headers });
        members.push(...(page.value || []));
        next = page["@odata.nextLink"] || null;
        pageCount++;
      }
      const emails = Array.from(new Set(
        members.map(m => (m.mail || m.userPrincipalName || "").trim()).filter(e => e && e.includes("@"))
      ));
      console.info("[getGroupMemberEmails] Graph lookup completed", {
        groupId, source, pageCount, memberCount: members.length, recipientCount: emails.length
      });
      if (emails.length) return emails;
    } catch (err) {
      console.warn("[getGroupMemberEmails] Graph lookup failed", { groupId, source, error: err.message });
    }
  }

  const fallback = env.FINAL_APPROVAL_EMAILS ? parseMultiEmail(env.FINAL_APPROVAL_EMAILS) : [];
  console.warn("[getGroupMemberEmails] no member email addresses resolved", {
    groupId, fallbackConfigured: Boolean(env.FINAL_APPROVAL_EMAILS), fallbackRecipientCount: fallback.length
  });
  return fallback;
}

async function sendWorkflowNotifications(current, newStatus, reviewNotes, reviewerEmail, env, token) {
  const safe = value => String(value || "").replace(/[&<>"']/g, ch => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[ch]));
  const origin = (env.ALLOWED_ORIGIN || "https://internationalcommission.org").split(",")[0].trim().replace(/\/$/, "");
  const dashboardLink = safe(origin + "/admin.html?view=requests&request=" + encodeURIComponent(current.id));
  const notesHtml = reviewNotes ? `<p><b>Notes from reviewer:</b></p><blockquote style="border-left:3px solid #c8a96e;margin:8px 0;padding:8px 12px;background:#f9f8f5;">${safe(reviewNotes)}</blockquote>` : "";

  // 1. AST VP approves -> Pending Final Approval
  if (current.status === "Pending" && newStatus === "Pending Final Approval") {
    const finalGroupId = getFinalApprovalGroupId(env);
    console.info("[workflow-notification] final approval transition matched", {
      requestId: current.id, fromStatus: current.status, toStatus: newStatus, groupId: finalGroupId
    });
    const recipients = await getGroupMemberEmails(finalGroupId, env, token);
    if (recipients.length) {
      const subject = `[Project Request: Final Approval Required] ${current.projectType}: ${current.country} — ${current.area}`;
      const body = `<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#1a3a5c">Project Request Ready for Final Approval</h2><p>AST Area VP <b>${safe(current.astVpName)}</b> has reviewed and approved the following project request. It is now awaiting final approval.</p><table><tr><td><b>Project:</b></td><td>${safe(current.requestTitle)}</td></tr><tr><td><b>Country / Area:</b></td><td>${safe(current.country)} (${safe(current.area)})</td></tr><tr><td><b>Dates:</b></td><td>${safe(current.startDate)} – ${safe(current.endDate)}</td></tr><tr><td><b>Main Leader:</b></td><td>${safe(current.leader1Name)} (${safe(current.leader1Email)})</td></tr></table>${notesHtml}<p><a href="${dashboardLink}" style="background:#1a3a5c;color:#fff;padding:8px 16px;text-decoration:none;border-radius:4px;display:inline-block;margin-top:10px;">Review in Dashboard</a></p></body></html>`;
      await sendProjectRequestEmail(recipients, subject, body, env, token, "final-approval-required");
    } else {
      console.error("[workflow-notification] final approval email skipped: recipient list is empty", {
        requestId: current.id, groupId: finalGroupId
      });
    }
  }
  // 2. AST VP denies pending changes -> notify submitter
  else if (current.status === "Pending" && newStatus === "Denied Pending Changes") {
    const recipient = current.submittedBy || current.leader1Email;
    if (recipient) {
      const subject = `[Action Required: Changes Requested] Project Request: ${current.requestTitle}`;
      const body = `<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#1a3a5c">Project Request: Changes Requested</h2><p>Your project request for <b>${safe(current.country)}</b> has been reviewed by the AST Area VP. Revisions are required before it can be approved.</p>${notesHtml}<p>Please make the required changes and resubmit your request.</p></body></html>`;
      await sendProjectRequestEmail([recipient], subject, body, env, token);
    }
  }
  // 3. Final Approval denies -> Notify AST VP
  else if (current.status === "Pending Final Approval" && newStatus === "Denied") {
    const recipients = parseMultiEmail(current.astVpEmail);
    if (recipients.length) {
      const subject = `[Project Request Denied] ${current.requestTitle}`;
      const body = `<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#cf1322">Project Request Denied at Final Approval</h2><p>The project request for <b>${safe(current.country)} — ${safe(current.area)}</b> has been denied by the Final Approval committee.</p>${notesHtml}<p><a href="${dashboardLink}">View Request in Dashboard</a></p></body></html>`;
      await sendProjectRequestEmail(recipients, subject, body, env, token);
    }
  }
  // 4. Final Approval denies pending changes -> Notify AST VP
  else if (current.status === "Pending Final Approval" && newStatus === "Denied Pending Changes") {
    const recipients = parseMultiEmail(current.astVpEmail);
    if (recipients.length) {
      const subject = `[Final Approval: Changes Requested] ${current.requestTitle}`;
      const body = `<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#1a3a5c">Final Approval: Changes Requested</h2><p>The Final Approval committee has requested revisions on the project request for <b>${safe(current.country)} — ${safe(current.area)}</b>.</p>${notesHtml}<p><a href="${dashboardLink}">View Request in Dashboard</a></p></body></html>`;
      await sendProjectRequestEmail(recipients, subject, body, env, token);
    }
  }
  // 5. Final Approval approves -> Notify AST VP & Submitter
  else if (current.status === "Pending Final Approval" && newStatus === "Approved") {
    const recipients = Array.from(new Set([...parseMultiEmail(current.astVpEmail), current.submittedBy, current.leader1Email].filter(Boolean)));
    if (recipients.length) {
      const subject = `[Project Request Approved!] ${current.requestTitle}`;
      const body = `<html><body style="font-family:Georgia,serif;color:#1a1a1a"><h2 style="color:#277c1d">Project Request Approved!</h2><p>Great news! The project request for <b>${safe(current.country)} — ${safe(current.area)}</b> has received final approval.</p>${notesHtml}<p><a href="${dashboardLink}">View Request in Dashboard</a></p></body></html>`;
      await sendProjectRequestEmail(recipients, subject, body, env, token);
    }
  }
}

async function handleGetProjectRequests(request, env) {
  const auth = await parseAndValidateAzureToken(request, env);
  if (auth.error) return corsResponse({ error: auth.error }, 401, env);
  try {
    const payload = auth.payload, roles = getUserRoles(payload, env);
    const isAdmin = roles.some(role => ["SuperAdmin", "ReadWrite", "ReadOnly"].includes(role));
    const email = getEmailFromPayload(payload);
    const vpGroupId = getVpGroupId(env);
    const finalApprovalGroupId = getFinalApprovalGroupId(env);
    const userGroups = payload.groups || [];
    const isVp = Boolean(vpGroupId && userGroups.includes(vpGroupId));
    const isFinalApprover = userGroups.includes(finalApprovalGroupId);
    const vpAreas = isVp ? await getVpAreasForEmail(env, email) : [];

    if (!isAdmin && !isFinalApprover && (!isVp || vpAreas.length === 0)) {
      return corsResponse({ error: "You are not authorized to view project requests." }, 403, env);
    }
    const token = await getAccessToken(env), ids = await getProjectRequestListIds(env, token), all = [];
    let next = "https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items?$expand=fields&$top=200&$orderby=createdDateTime%20desc";
    while (next) {
      const page = await graphFetch(next, { headers: { Authorization: "Bearer " + token, Accept: "application/json" } });
      all.push(...(page.value || [])); next = page["@odata.nextLink"] || null;
    }
    let items = all.map(normalizeProjectRequest);
    if (!isAdmin) {
      const normalizedAllowed = vpAreas.map(normalizeAreaForAccess);
      items = items.filter(item => {
        const areaMatches = isVp && normalizedAllowed.includes(normalizeAreaForAccess(item.astVpArea));
        const finalApprovalMatches = isFinalApprover && ["Pending Final Approval", "Approved", "Denied", "Denied Pending Changes"].includes(item.status);
        return areaMatches || finalApprovalMatches;
      });
    }
    return corsResponse({ items, userArea: vpAreas.join(", "), userAreas: vpAreas, roles, isAdmin, isFinalApprover, isVp }, 200, env);
  } catch (err) {
    console.error("[handleGetProjectRequests]", err.message);
    return corsResponse({ error: err.message || "Could not load project requests." }, 500, env);
  }
}

async function handleReviewProjectRequest(request, env, id) {
  const auth = await parseAndValidateAzureToken(request, env);
  if (auth.error) return corsResponse({ error: auth.error }, 401, env);
  try {
    const payload = auth.payload, roles = getUserRoles(payload, env), email = getEmailFromPayload(payload);
    const isAdmin = roles.some(role => ["SuperAdmin", "ReadWrite"].includes(role));
    const vpGroupId = getVpGroupId(env);
    const finalApprovalGroupId = getFinalApprovalGroupId(env);
    const userGroups = payload.groups || [];
    const isVp = Boolean(vpGroupId && userGroups.includes(vpGroupId));
    const isFinalApprover = userGroups.includes(finalApprovalGroupId);
    const vpAreas = isVp ? await getVpAreasForEmail(env, email) : [];

    if (!isAdmin && !isFinalApprover && (!isVp || vpAreas.length === 0)) {
      return corsResponse({ error: "You are not authorized to review or edit project requests." }, 403, env);
    }
    const token = await getAccessToken(env), ids = await getProjectRequestListIds(env, token);
    const item = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items/" + encodeURIComponent(id) + "?$expand=fields", {
      headers: { Authorization: "Bearer " + token, Accept: "application/json" }
    });
    const current = normalizeProjectRequest(item);
    const normalizedAllowed = vpAreas.map(normalizeAreaForAccess);
    const isAssignedVp = normalizedAllowed.includes(normalizeAreaForAccess(current.astVpArea));

    // Permission checks per workflow step
    if (!isAdmin) {
      if (current.status === "Pending" && !isAssignedVp) {
        return corsResponse({ error: "This request is assigned to another AST Area VP." }, 403, env);
      }
      if (current.status === "Pending Final Approval" && !isFinalApprover) {
        return corsResponse({ error: "Only members of the Final Approval group can review requests in Pending Final Approval." }, 403, env);
      }
    }

    const body = await request.json();
    const updateFields = {};

    // 1. General & budget edits
    if (body.requestTitle !== undefined) {
      const nextTheme = body.theme !== undefined ? body.theme : current.theme;
      updateFields.Title = replaceProjectLocationInTitle(body.requestTitle, current.theme, nextTheme);
    } else if (body.theme !== undefined) {
      updateFields.Title = buildProjectRequestTitle({
        projectType: current.projectType,
        country: current.country,
        area: current.area,
        theme: body.theme
      });
    }
    if (body.country !== undefined) updateFields.Country = body.country;
    if (body.area !== undefined) updateFields.Area = body.area;
    if (body.startDate !== undefined) updateFields.StartDate = body.startDate || null;
    if (body.endDate !== undefined) updateFields.EndDate = body.endDate || null;
    if (body.nationalProjectType !== undefined) updateFields.NationalProjectType = body.nationalProjectType;
    if (body.theme !== undefined) updateFields.Theme = body.theme;
    if (body.churches !== undefined) updateFields.Churches = toNum(body.churches);
    if (body.hearers !== undefined) updateFields.Hearers = toNum(body.hearers);
    if (body.decisions !== undefined) updateFields.Decisions = toNum(body.decisions);
    if (body.discipled !== undefined) updateFields.Discipled = toNum(body.discipled);
    if (body.baptisms !== undefined) updateFields.Baptisms = toNum(body.baptisms);
    if (body.leader1Name !== undefined) updateFields.Leader1Name = body.leader1Name;
    if (body.leader1Address !== undefined) updateFields.Leader1Address = body.leader1Address;
    if (body.leader1Phone !== undefined) updateFields.Leader1Phone = body.leader1Phone;
    if (body.leader1Email !== undefined) updateFields.Leader1Email = body.leader1Email;
    if (body.leader2Name !== undefined) updateFields.Leader2Name = body.leader2Name;
    if (body.leader2Address !== undefined) updateFields.Leader2Address = body.leader2Address;
    if (body.leader2Phone !== undefined) updateFields.Leader2Phone = body.leader2Phone;
    if (body.leader2Email !== undefined) updateFields.Leader2Email = body.leader2Email;
    if (body.vision !== undefined) updateFields.Vision = body.vision;
    if (body.spiritualNeeds !== undefined) updateFields.SpiritualNeeds = body.spiritualNeeds;
    if (body.importance !== undefined) updateFields.Importance = body.importance;
    if (body.OABudgetJson !== undefined) updateFields.OABudgetJson = typeof body.OABudgetJson === "string" ? body.OABudgetJson : JSON.stringify(body.OABudgetJson);
    if (body.N2NBudgetJson !== undefined) updateFields.N2NBudgetJson = typeof body.N2NBudgetJson === "string" ? body.N2NBudgetJson : JSON.stringify(body.N2NBudgetJson);

    // 2. Status change / workflow review decision
    let statusChanged = false;
    let newStatus = body.status;
    if (newStatus === "Rejected") newStatus = "Denied";

    // When an AST VP approves a Pending request, ensure it advances to "Pending Final Approval"
    if (newStatus === "Approved" && current.status === "Pending" && !isAdmin) {
      newStatus = "Pending Final Approval";
    }

    if (newStatus && newStatus !== current.status) {
      const validStatuses = ["Pending Final Approval", "Approved", "Denied", "Denied Pending Changes", "Pending"];
      if (!validStatuses.includes(newStatus)) return corsResponse({ error: "Invalid status: " + newStatus }, 400, env);
      updateFields.Status = newStatus;
      updateFields.ReviewNotes = String(body.reviewNotes || "").slice(0, 5000);
      updateFields.ReviewedBy = email || "Unknown";
      updateFields.ReviewedAt = new Date().toISOString();
      statusChanged = true;
    }

    if (Object.keys(updateFields).length === 0) {
      return corsResponse({ success: true, message: "No changes to save" }, 200, env);
    }

    // PATCH to SharePoint
    await graphFetch("https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items/" + encodeURIComponent(id) + "/fields", {
      method: "PATCH", headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" }, body: JSON.stringify(updateFields)
    });

    // Send notifications if status changed
    if (statusChanged) {
      console.info("[project-request-review] status transition saved", {
        requestId: id, fromStatus: current.status, toStatus: newStatus,
        actorIsAdmin: isAdmin, actorIsVp: isVp, actorIsFinalApprover: isFinalApprover
      });
      try {
        await sendWorkflowNotifications(current, newStatus, body.reviewNotes, email, env, token);
      } catch (mailErr) {
        console.error("[sendWorkflowNotifications] Notification failed:", mailErr.message);
      }
    }

    return corsResponse({ success: true, id, status: newStatus || current.status }, 200, env);
  } catch (err) {
    console.error("[handleReviewProjectRequest]", err.message);
    return corsResponse({ error: err.message || "Could not save review decision." }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// POST / — Submit a new report
// ────────────────────────────────────────────────────────────────────────────

const DEFAULT_VP_GROUP_ID = "2577bd66-1710-4b98-9b56-89255c743830";

function getVpGroupId(env) {
  return env?.VP_GROUP_ID || DEFAULT_VP_GROUP_ID;
}

// Cache for AST VPs list data
let _cachedVpList = null;
let _vpListFetchedAt = 0;
const VP_LIST_CACHE_TTL_MS = 5 * 60 * 1000; // 5 minutes
const TRANSLATION_CACHE_TTL_SECONDS = 7 * 24 * 60 * 60; // 7 days
const DEFAULT_SUBMISSION_MIN_INTERVAL_SECONDS = 15; // lenient anti-burst
const DEFAULT_SUBMISSION_WINDOW_SECONDS = 10 * 60; // 10 minutes
const DEFAULT_SUBMISSION_MAX_PER_WINDOW = 20; // lenient throughput
const _submissionRateLimitCache = new Map();

async function getAreaVpMapping(env, token) {
  const now = Date.now();
  if (_cachedVpList && (now - _vpListFetchedAt) < VP_LIST_CACHE_TTL_MS) {
    return _cachedVpList;
  }

  try {
    // Fetch AST VPs list
    const siteUrl = env.SHAREPOINT_SITE_URL;
    const listName = "AST VPs";

    const spoToken = await getUserToken(env, 'sharepoint');
    const headers = { Authorization: `Bearer ${spoToken}`, Accept: 'application/json;odata=verbose' };

    const res = await fetch(
      `${siteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items?$select=Title,Name,Email&$top=500`,
      { headers }
    );

    if (!res.ok) {
      console.error("[getAreaVpMapping] Failed to fetch AST VPs list:", res.status);
      return _cachedVpList || {};
    }

    const data = await res.json();
    const items = data.d?.results || [];

    const mapping = {};
    for (const item of items) {
      const area = item.Title?.trim();
      const name = item.Name || "";
      const email = item.Email || "";

      if (area) {
        if (mapping[area]) {
          const existingEmails = parseMultiEmail(mapping[area].email);
          const newEmails = parseMultiEmail(email);
          const combinedEmails = [...new Set([...existingEmails, ...newEmails])];
          mapping[area] = {
            name: mapping[area].name ? `${mapping[area].name}, ${name}` : name,
            email: combinedEmails.join(", "),
          };
        } else {
          mapping[area] = { name, email };
        }
      }
    }

    console.log("[getAreaVpMapping] Area mapping:", JSON.stringify(mapping));
    _cachedVpList = mapping;
    _vpListFetchedAt = now;

    return mapping;
  } catch (err) {
    console.error("[getAreaVpMapping] Error:", err.message);
    return _cachedVpList || {};
  }
}

function parseMultiEmail(emailStr) {
  if (!emailStr) return [];
  return emailStr.split(",").map(e => e.trim()).filter(e => e && e.includes("@"));
}

function getEmailFromPayload(payload) {
  if (!payload || typeof payload !== "object") return null;
  return payload.email || payload.preferred_username || payload.upn || null;
}

async function getVpAreasForEmail(env, email) {
  if (!email) return [];
  
  const mapping = await getAreaVpMapping(env, null);
  const normalizedEmail = email.toLowerCase().trim();
  const matchedAreas = [];
  
  // Find areas where email matches (handling multi-email VP entries and multi-area VPs)
  for (const [area, vpInfo] of Object.entries(mapping)) {
    const emails = parseMultiEmail(vpInfo.email);
    if (emails.some(e => e.toLowerCase() === normalizedEmail)) {
      matchedAreas.push(area);
    }
  }
  
  const uniqueAreas = [...new Set(matchedAreas)];
  console.log(`[getVpAreasForEmail] User ${normalizedEmail} matched areas: ${JSON.stringify(uniqueAreas)}`);
  return uniqueAreas;
}

async function getVpAreaForEmail(env, email) {
  const areas = await getVpAreasForEmail(env, email);
  return areas.length > 0 ? areas[0] : null;
}

function normalizeAreaForAccess(area) {
  return String(area || "")
    .trim()
    .replace(/\s+area$/i, "")
    .replace(/\s+/g, " ")
    .toLowerCase();
}

function getAreaAccessVariants(area) {
  const trimmedArea = String(area || "").trim().replace(/\s+/g, " ");
  if (!trimmedArea) return [];

  const variants = [trimmedArea];
  if (!/\s+area$/i.test(trimmedArea)) {
    variants.push(`${trimmedArea} area`);
  }

  return [...new Set(variants)];
}

function escapeODataString(value) {
  return String(value || "").replace(/'/g, "''");
}

async function getReportById(env, id) {
  const token = await getAccessToken(env);
  const { siteId, listId } = await resolveListIds(env, token);
  const headers = {
    Authorization: `Bearer ${token}`,
    Accept: "application/json",
    Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
  };
  const item = await graphFetch(
    `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}?expand=fields`,
    { headers }
  );
  return normalizeItem(item);
}

async function getReportAccessForPayload(env, payload, report) {
  const roles = getUserRoles(payload, env);
  const isElevatedAdmin = roles.includes("SuperAdmin") || roles.includes("ReadWrite");
  if (isElevatedAdmin) return { canView: true, canEdit: true, roles, restrictedArea: null, restrictedAreas: [] };

  const hasReadOnly = roles.includes("ReadOnly");
  const groups = payload.groups || [];
  const vpGroupId = getVpGroupId(env);
  const isVp = Boolean(vpGroupId && groups.some(group => String(group).toLowerCase() === String(vpGroupId).toLowerCase()));
  if (!isVp) return { canView: hasReadOnly, canEdit: false, roles, restrictedArea: null, restrictedAreas: [] };

  const userEmail = getEmailFromPayload(payload);
  const vpAreas = await getVpAreasForEmail(env, userEmail);
  const reportArea = normalizeAreaForAccess(report?.area);
  const normalizedAllowedAreas = vpAreas.map(normalizeAreaForAccess);
  const canAccessArea = Boolean(reportArea && normalizedAllowedAreas.includes(reportArea));
  const primaryArea = vpAreas.length > 0 ? vpAreas[0] : null;
  return {
    canView: hasReadOnly || canAccessArea,
    canEdit: canAccessArea,
    roles,
    restrictedArea: hasReadOnly ? null : primaryArea,
    restrictedAreas: hasReadOnly ? [] : vpAreas,
  };
}

async function isUserAdmin(request, env, verifiedPayload = null) {
  const payload = verifiedPayload || (await parseAndValidateAzureToken(request, env)).payload;
  if (!payload) return false;
  const roles = getUserRoles(payload, env);
  return roles.length > 0; // Any role means they have admin access
}

async function isVpFromGroup(request, env, verifiedPayload = null) {
  const vpGroupId = getVpGroupId(env);
  if (!vpGroupId) return false;

  const payload = verifiedPayload || (await parseAndValidateAzureToken(request, env)).payload;
  if (!payload) return false;
  const groups = payload.groups || [];
  return groups.some(group => String(group).toLowerCase() === String(vpGroupId).toLowerCase());
}

async function handleSubmit(request, env) {
  console.log(">>> HANDLING SUBMIT");
  const origin = request.headers.get("Origin") || "";
  const allowedOrigins = (env.ALLOWED_ORIGIN || "").split(",").map(o => o.trim());
  allowedOrigins.push("http://localhost:8080");
  if (env.ALLOWED_ORIGIN && !allowedOrigins.includes(origin)) {
    return corsResponse({ error: "Forbidden origin" }, 403, env);
  }

  const rateLimitResult = await enforceSubmissionRateLimit(request, env);
  if (!rateLimitResult.ok) {
    return corsResponse(
      {
        error: "Too many submissions. Please try again shortly.",
        retryAfterSeconds: rateLimitResult.retryAfterSeconds,
        details: rateLimitResult.reason,
      },
      429,
      env,
      { "Retry-After": String(rateLimitResult.retryAfterSeconds) }
    );
  }

  try {
    const formData = await request.formData();
    const fields   = extractFields(formData);
    const photos   = formData.getAll("photos").concat(formData.getAll("photo"));
    console.log(`[handleSubmit] Photos found: ${photos.length}`);

    const graphToken = await getAccessToken(env);

    // Run all three in parallel
    const [listItemResult, uploadResults, emailResult] = await Promise.allSettled([
      createSharePointListItem(fields, env, graphToken),
      uploadPhotos(photos, fields, env),
      sendConfirmationEmail(fields, env, graphToken),
    ]);

    // If both list item and uploads succeeded, patch the folder URL back onto
    // the list item so the admin viewer can find the photos later
    if (listItemResult.status === "fulfilled" && uploadResults.status === "fulfilled") {
      const { folderWebUrl, folderServerRelativePath, driveId, folderItemId } = uploadResults.value;
      const listItemId = listItemResult.value?.id;
      if (folderWebUrl && folderServerRelativePath && listItemId) {
        await patchPhotoFolder(listItemId, folderWebUrl, folderServerRelativePath, env, graphToken, {
          PhotoDriveId: driveId,
          PhotoFolderItemId: folderItemId,
        }).catch(e => console.warn("Could not patch photo folder URL:", e.message));
      }
    }

    const errors = [];
    if (listItemResult.status === "rejected")
      errors.push({ step: "sharepoint_list", message: listItemResult.reason?.message });
    if (uploadResults.status === "rejected")
      errors.push({ step: "file_upload", message: uploadResults.reason?.message });
    if (emailResult.status === "rejected")
      errors.push({ step: "email", message: emailResult.reason?.message });

    // Add per-file upload errors if some uploads failed but not all
    if (uploadResults.status === "fulfilled" && uploadResults.value?.errors?.length > 0) {
      uploadResults.value.errors.forEach(e => {
        errors.push({ step: "file_upload", file: e.file, message: e.error });
      });
    }

    const listItemId  = listItemResult.status  === "fulfilled" ? listItemResult.value?.id   : null;
    const uploadValue = uploadResults.status   === "fulfilled" ? uploadResults.value         : null;

  return corsResponse(
    {
      success:       errors.length === 0,
      message:       errors.length === 0 ? "Report submitted successfully." : "Report submitted with some issues.",
      listItemId:    listItemId ?? null,
      uploadedFiles: uploadValue?.uploaded ?? [],
      uploadErrors:  uploadValue?.errors ?? [],
      errors,
    },
    errors.length === 0 ? 200 : 207,
    env
  );
  } catch (err) {
    console.error("Submit error:", err);
    return corsResponse({ success: false, error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// GET /reports — Return paginated list of all report items
// ────────────────────────────────────────────────────────────────────────────

async function handleGetReports(request, env, url) {
  const tokenValidation = await parseAndValidateAzureToken(request, env);
  if (tokenValidation.error) return corsResponse({ error: tokenValidation.error }, 401, env);

  try {
    const token = await getAccessToken(env);
    const { siteId, listId } = await resolveListIds(env, token);

    const top    = url.searchParams.get("top")    || "50";
    const cursor = url.searchParams.get("cursor") || null;
    const simulateUser = url.searchParams.get("simulateUser") || null;

    // Get user email and check if they're a VP (via group membership)
    const actualUserEmail = getEmailFromPayload(tokenValidation.payload);
    const isActualAdmin = await isUserAdmin(request, env, tokenValidation.payload);

    // If simulateUser is provided and requester is SuperAdmin, use simulated user's email
    let userEmail = actualUserEmail;
    let isSimulating = false;
    let simulatedRoles = [];
    let simulatedVpGroup = false;

    if (simulateUser && isActualAdmin) {
      userEmail = simulateUser.toLowerCase();
      isSimulating = true;
      console.log(`[handleGetReports] SuperAdmin simulating user: ${userEmail}`);

      try {
        const simulatedGroupIds = await getUserGroupIdsByEmail(env, token, userEmail);
        simulatedRoles = getUserRoles({ groups: simulatedGroupIds }, env);
        simulatedVpGroup = Boolean(getVpGroupId(env) && simulatedGroupIds.includes(getVpGroupId(env)));
        console.log(`[handleGetReports] Simulated user roles: ${simulatedRoles.join(", ")}`);
      } catch (err) {
        console.warn(`[handleGetReports] Failed to load simulated user groups for ${userEmail}: ${err.message}`);
      }
    }

    const isVp = isSimulating ? simulatedVpGroup : await isVpFromGroup(request, env, tokenValidation.payload);
    const vpAreas = isVp && userEmail ? await getVpAreasForEmail(env, userEmail) : (isSimulating ? await getVpAreasForEmail(env, userEmail) : []);
    const vpArea = vpAreas.length > 0 ? vpAreas[0] : null;

    const activeRoles = isSimulating ? simulatedRoles : getUserRoles(tokenValidation.payload, env);
    // Check if user has admin role (SuperAdmin, ReadWrite, ReadOnly all have access)
    const isAdmin = activeRoles.length > 0;
    // VPs are restricted to their area unless they also belong to ReadOnly, ReadWrite, or SuperAdmin.
    const hasUnrestrictedReadAccess = activeRoles.some(role => ["SuperAdmin", "ReadWrite", "ReadOnly"].includes(role));
    const hasElevatedAdminAccess = activeRoles.some(role => ["SuperAdmin", "ReadWrite"].includes(role));

    // VP in group but not on VP list = no access (unless they have ReadOnly, ReadWrite, or SuperAdmin)
    if (!isSimulating && isVp && vpAreas.length === 0 && !hasUnrestrictedReadAccess) {
      console.log(`[handleGetReports] VP ${userEmail} not found in VP list - no access`);
      return corsResponse({ items: [], nextLink: null, restricted: true, message: "No reports available for your account." }, 200, env);
    }

    // If simulating a non-VP user without admin roles, return no access
    if (isSimulating && vpAreas.length === 0 && !isAdmin) {
      console.log(`[handleGetReports] Simulated user ${userEmail} not in VP list - no access`);
      return corsResponse({ items: [], nextLink: null, restricted: true, simulated: userEmail, message: "No reports available for this user." }, 200, env);
    }

    if (isVp && vpAreas.length === 0 && !hasUnrestrictedReadAccess) {
      console.log(`[handleGetReports] VP ${userEmail} not found in VP list - no access`);
      return corsResponse({ items: [], nextLink: null, restricted: true, message: "No reports available for your account." }, 200, env);
    }

    let area = url.searchParams.get("area") || null;
    let allowedFilterAreas = [];
    if (isVp && !hasUnrestrictedReadAccess) {
      if (area) {
        const normalizedReqArea = normalizeAreaForAccess(area);
        const matchingArea = vpAreas.find(a => normalizeAreaForAccess(a) === normalizedReqArea);
        if (matchingArea) {
          allowedFilterAreas = [matchingArea];
        } else {
          console.log(`[handleGetReports] VP ${userEmail} requested area "${area}" outside assigned areas: ${vpAreas.join(", ")}`);
          return corsResponse({ items: [], nextLink: null, restricted: true, message: "No reports available for this area." }, 200, env);
        }
      } else {
        allowedFilterAreas = vpAreas;
      }
      console.log(`[handleGetReports] VP restriction: user ${userEmail} restricted to area(s): "${allowedFilterAreas.join(", ")}"`);
    } else if (area) {
      allowedFilterAreas = [area];
    }

    // Prefer header: lets Graph query non-indexed columns without erroring.
    // Results may occasionally be inconsistent on very large lists, but is
    // fine for typical report volumes.
    const headers = {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
    };

    // Fetch all fields without $select — avoids 400s from missing columns.
    // No $orderby — SubmittedAt is not indexed; we sort client-side below.
    // Filter to exclude recycled items.
    const recycleFilter = "fields/Is_x0020_Recycled eq false or fields/Is_x0020_Recycled eq null";
    const areaVariants = allowedFilterAreas.flatMap(a => getAreaAccessVariants(a));
    const uniqueAreaVariants = [...new Set(areaVariants)];
    const areaFilter = uniqueAreaVariants.length > 0
      ? uniqueAreaVariants.map(areaVariant => `fields/Area eq '${escapeODataString(areaVariant)}'`).join(" or ")
      : null;
    const combinedFilter = areaFilter ? `(${recycleFilter}) and (${areaFilter})` : recycleFilter;
    
    const endpoint = cursor
      ? decodeURIComponent(cursor)
      : `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`
          + `?expand=fields`
          + `&$filter=${combinedFilter}`
          + `&$top=${top}`;

    let res;
    let graphFilterFailed = false;
    try {
      res = await graphFetch(endpoint, { headers });
    } catch (filterError) {
      // If filter fails (e.g., IsRecycled column not found), fetch all and filter client-side
      console.error("Filter failed, falling back to client-side filtering:", filterError.message);
      graphFilterFailed = true;
      let fallbackEndpoint = cursor
        ? decodeURIComponent(cursor)
        : `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`
            + `?expand=fields`
            + `&$top=${top}`;
      if (areaFilter && !cursor) {
        // Add area filter to fallback endpoint if not using cursor (cursor already contains full URL)
        fallbackEndpoint += `&$filter=${encodeURIComponent(`(${areaFilter})`)}`;
      }
      res = await graphFetch(fallbackEndpoint, { headers });
      // Log available fields for debugging
      if (res.value?.length > 0) {
        const firstItemFields = res.value[0].fields;
        const fieldNames = firstItemFields ? Object.keys(firstItemFields) : [];
        console.log("Available fields:", JSON.stringify(fieldNames));
        console.log("First item raw fields:", JSON.stringify(firstItemFields));
      }
    }

    // Sort descending by SubmittedAt client-side since the column isn't indexed
    let items = (res.value || [])
      .map(item => normalizeItem(item));

    if (allowedFilterAreas.length > 0) {
      const normalizedAllowed = allowedFilterAreas.map(normalizeAreaForAccess);
      items = items.filter(item => normalizedAllowed.includes(normalizeAreaForAccess(item.area)));
    }

    // If Graph filter failed, try to get Is Recycled values via SharePoint REST API
    if (graphFilterFailed && items.length > 0) {
      const rawFields = res.value[0]?.fields;
      const hasIsRecycledField = rawFields && ('Is Recycled' in rawFields || 'IsRecycled' in rawFields || 'Is_x0020_Recycled' in rawFields);
      
      if (!hasIsRecycledField) {
        // Try SharePoint REST API to get the field values
        try {
          const spoToken = await getUserToken(env, 'sharepoint');
          const spoSiteUrl = env.SHAREPOINT_SITE_URL;
          const listName = env.SHAREPOINT_LIST_NAME || 'AST Reports';
          
          // Get items with Is Recycled field via SharePoint REST API
			const spoRes = await fetch(
					`${spoSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items?$select=Id,IsRecycled,Is_x0020_Recycled&$top=5000`,
					{ headers: { Authorization: `Bearer ${spoToken}`, Accept: 'application/json;odata=verbose' } }
				);
				
				if (spoRes.ok) {
					const spoData = await spoRes.json();
					const spoItems = spoData.d?.results || [];
					console.log(`SharePoint REST API returned ${spoItems.length} items with Is Recycled field`);
					if (spoItems.length > 0) {
						console.log(`First item fields: ${JSON.stringify(spoItems[0])}`);
					}
					
					// Create a map of item ID to Is Recycled status
					const recycledMap = {};
					for (const item of spoItems) {
						const isRecycled = item.IsRecycled === true || item.Is_x0020_Recycled === true;
						recycledMap[String(item.Id)] = isRecycled;
					}
					console.log(`Recycled map: ${JSON.stringify(recycledMap)}`);
					
					// Update isRecycled from the map
					items = items.map(item => ({
						...item,
						isRecycled: recycledMap[item.id] ?? item.isRecycled
					}));
				}
        } catch (spoError) {
          console.error("SharePoint REST API fallback failed:", spoError.message);
        }
      }
      
      items = items.filter(item => !item.isRecycled);
    } else if (!graphFilterFailed) {
      items = items.filter(item => !item.isRecycled);
    }

    items.sort((a, b) => new Date(b.submittedAt || 0).getTime() - new Date(a.submittedAt || 0).getTime());

    // Convert SharePoint's nextLink into a worker-relative cursor URL so the
    // admin never calls SharePoint directly and all requests stay authenticated.
    const spNextLink = res["@odata.nextLink"] || null;
    let workerNextLink = null;
    if (spNextLink) {
      const nextUrl = new URL(`${new URL(request.url).origin}/reports`);
      nextUrl.searchParams.set("cursor", spNextLink);
      if (simulateUser) nextUrl.searchParams.set("simulateUser", simulateUser);
      workerNextLink = nextUrl.toString();
    }

    return corsResponse({ 
      items, 
      nextLink: workerNextLink,
      simulated: isSimulating ? userEmail : null,
      restrictedArea: isVp && vpAreas.length > 0 && !hasUnrestrictedReadAccess ? vpAreas.join(", ") : null,
      restrictedAreas: isVp && vpAreas.length > 0 && !hasUnrestrictedReadAccess ? vpAreas : null,
      editableAreas: hasElevatedAdminAccess ? null : (isVp ? vpAreas : []),
    }, 200, env);
  } catch (err) {
    console.error("GetReports error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// GET /reports/:id — Return a single report item
// ────────────────────────────────────────────────────────────────────────────

async function handleGetReport(request, env, id) {
  const tokenValidation = await parseAndValidateAzureToken(request, env);
  if (tokenValidation.error) return corsResponse({ error: tokenValidation.error }, 401, env);

  try {
    const token = await getAccessToken(env);
    const { siteId, listId } = await resolveListIds(env, token);

    const headers = {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
    };
    const item = await graphFetch(
      `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}?expand=fields`,
      { headers }
    );
    const report = normalizeItem(item);
    const access = await getReportAccessForPayload(env, tokenValidation.payload, report);
    if (!access.canView) return corsResponse({ error: "Access denied for this report" }, 403, env);

    return corsResponse(report, 200, env);
  } catch (err) {
    console.error("GetReport error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// POST /reports/:id/edit-token — Generate edit token for a report
// ────────────────────────────────────────────────────────────────────────────

async function handleEditToken(request, env, id) {
  const tokenValidation = await parseAndValidateAzureToken(request, env);
  if (tokenValidation.error) return corsResponse({ error: tokenValidation.error }, 401, env);

  if (!env.EDIT_TOKEN_SECRET) {
    return corsResponse({ error: "Edit token secret not configured" }, 500, env);
  }

  try {
    const report = await getReportById(env, id);
    const access = await getReportAccessForPayload(env, tokenValidation.payload, report);
    if (!access.canEdit) return corsResponse({ error: "Access denied for this report" }, 403, env);

    const expiryMs = 30 * 60 * 1000; // 30 minutes
    const expires = Date.now() + expiryMs;
    const dataToSign = `${id}:${expires}`;
    const signature = await signData(dataToSign, env.EDIT_TOKEN_SECRET);
    
    return corsResponse({
      token: signature,
      expires: expires,
      reportId: id
    }, 200, env);
  } catch (err) {
    console.error("EditToken error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// Token signing and validation utilities
// ────────────────────────────────────────────────────────────────────────────

async function signData(data, secret) {
  const encoder = new TextEncoder();
  const keyData = encoder.encode(secret);
  const messageData = encoder.encode(data);
  const key = await crypto.subtle.importKey(
    "raw", keyData,
    { name: "HMAC", hash: "SHA-256" },
    false, ["sign"]
  );
  const signature = await crypto.subtle.sign("HMAC", key, messageData);
  const hashArray = Array.from(new Uint8Array(signature));
  return hashArray.map(b => b.toString(16).padStart(2, "0")).join("");
}

async function validateEditToken(reportId, token, expires, secret) {
  if (!token || !expires || !secret) return false;
  if (Date.now() > expires) return false;
  
  const dataToSign = `${reportId}:${expires}`;
  const expectedToken = await signData(dataToSign, secret);
  
  return token === expectedToken;
}

// ────────────────────────────────────────────────────────────────────────────
// POST /reports/:id/share-link — Generate a share link for a report
// ────────────────────────────────────────────────────────────────────────────

async function handleShareLink(request, env, id) {
  const authError = await validateAzureToken(request, env);
  if (authError) return corsResponse({ error: authError }, 401, env);

  if (!env.EDIT_TOKEN_SECRET) {
    return corsResponse({ error: "Share token secret not configured" }, 500, env);
  }

  try {
    const body = await request.json().catch(() => ({}));
    const days = Math.min(Math.max(parseInt(body.days, 10) || 30, 1), 365);
    const expires = Date.now() + (days * 24 * 60 * 60 * 1000);
    
    const payload = `${id}:${expires}`;
    const signature = await signData(payload, env.EDIT_TOKEN_SECRET);
    const token = base64UrlEncode(JSON.stringify({ id, expires, sig: signature }));
    
    const tokenHash = await hashToken(token);
    const origin = env.SHARE_ORIGIN || new URL(request.url).origin;
    const shareUrl = `${origin}/share.html?token=${encodeURIComponent(token)}`;
    
    const shareLinkData = {
      tokenHash,
      reportId: id,
      expires,
      createdAt: Date.now(),
      days,
      url: shareUrl,
    };
    
    if (env.SHARE_LINKS) {
      await env.SHARE_LINKS.put(`share:${id}:${tokenHash}`, JSON.stringify(shareLinkData));
      const reportLinks = await env.SHARE_LINKS.get(`report-links:${id}`);
      const linkIds = reportLinks ? JSON.parse(reportLinks) : [];
      linkIds.push({ tokenHash, expires });
      await env.SHARE_LINKS.put(`report-links:${id}`, JSON.stringify(linkIds));
    }
    
    return corsResponse({
      token,
      shareUrl,
      expires,
      reportId: id,
      days,
      tokenHash,
    }, 200, env);
  } catch (err) {
    console.error("ShareLink error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

async function hashToken(token) {
  const encoder = new TextEncoder();
  const data = encoder.encode(token);
  const hashBuffer = await crypto.subtle.digest('SHA-256', data);
  const hashArray = Array.from(new Uint8Array(hashBuffer));
  return hashArray.map(b => b.toString(16).padStart(2, '0')).join('');
}

// ────────────────────────────────────────────────────────────────────────────
// GET /share/:token — Validate share token and return report data
// ────────────────────────────────────────────────────────────────────────────

async function handleGetSharedReport(request, env, token) {
  const corsHeaders = {
    "Access-Control-Allow-Origin": env?.SHARE_ORIGIN || "*",
    "Access-Control-Allow-Methods": "GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type",
    "Content-Type": "application/json",
  };
  
  const jsonResponse = (body, status = 200) => new Response(JSON.stringify(body), {
    status,
    headers: corsHeaders,
  });

  if (!env.EDIT_TOKEN_SECRET) {
    return jsonResponse({ error: "Share link service not configured" }, 500);
  }

  try {
    const decodedToken = decodeURIComponent(token);
    let tokenData;
    
    try {
      tokenData = JSON.parse(atob(decodedToken));
    } catch (e) {
      return jsonResponse({ error: "Invalid share link format" }, 400);
    }
    
    const { id, expires, sig } = tokenData;
    
    if (!id || !expires || !sig) {
      return jsonResponse({ error: "Invalid share link data" }, 400);
    }
    
    if (Date.now() > expires) {
      return jsonResponse({ error: "Share link has expired. Please request a new one from the report admin." }, 410);
    }
    
    const payload = `${id}:${expires}`;
    const expectedSig = await signData(payload, env.EDIT_TOKEN_SECRET);
    
    if (sig !== expectedSig) {
      return jsonResponse({ error: "Invalid share link signature" }, 401);
    }
    
    const graphToken = await getAccessToken(env);
    const { siteId, listId } = await resolveListIds(env, graphToken);
    
    const headers = {
      Authorization: `Bearer ${graphToken}`,
      Accept: "application/json",
      Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
    };
    
    let item;
    try {
      item = await graphFetch(
        `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}?expand=fields`,
        { headers }
      );
    } catch (e) {
      return jsonResponse({ error: "Report not found or access denied" }, 404);
    }
    
    if (!item.id) {
      return jsonResponse({ error: "Report not found" }, 404);
    }
    
    const report = normalizeItem(item);
    const photos = await getReportPhotos(report, env);
    
    return jsonResponse({ report, photos });
  } catch (err) {
    console.error("GetSharedReport error:", err);
    return jsonResponse({ error: "Unable to load report: " + err.message }, 500);
  }
}

async function getReportPhotos(report, env) {
  try {
    const sharePointToken = await getUserToken(env, 'sharepoint');
    const spoHeaders = { Authorization: `Bearer ${sharePointToken}`, Accept: 'application/json;odata=verbose' };
    const spoSiteUrl = env.SHAREPOINT_SITE_URL;
    
    if (!report.photoFolderServerRelativePath) {
      return [];
    }
    
    const encodedPath = report.photoFolderServerRelativePath.split('/').map(p => encodeURIComponent(p)).join('/');
    
    const filesRes = await fetch(
      `${spoSiteUrl}/_api/web/getfolderbyserverrelativeurl('${encodedPath}')/files`,
      { headers: spoHeaders }
    );
    
    if (!filesRes.ok) return [];
    
    const filesData = await filesRes.json();
    const files = filesData.d?.results || filesData.value || [];
    
    return files.map(file => {
      const origin = new URL(env.SHAREPOINT_SITE_URL).origin;
      const serverRelativeUrl = file.ServerRelativeUrl || file.name;
      const webUrl = serverRelativeUrl ? `${origin}${serverRelativeUrl}` : null;
      
      return {
        id: file.UniqueId || file.Name,
        name: file.Name,
        webUrl,
        thumbnail: webUrl,
        lastModified: file.TimeLastModified || null,
        size: file.Length || null,
      };
    });
  } catch (err) {
    console.error("getReportPhotos error:", err);
    return [];
  }
}

// ────────────────────────────────────────────────────────────────────────────
// GET /reports/:id/share-links — List all share links for a report (SuperAdmin)
// ────────────────────────────────────────────────────────────────────────────

async function handleListShareLinks(request, env, id) {
  const authError = await validateAzureToken(request, env);
  if (authError) return corsResponse({ error: authError }, 401, env);

  const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
  if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

  try {
    if (!env.SHARE_LINKS) {
      return corsResponse({ links: [], message: "Share link storage not configured" }, 200, env);
    }

    const reportLinksData = await env.SHARE_LINKS.get(`report-links:${id}`);
    if (!reportLinksData) {
      return corsResponse({ links: [] }, 200, env);
    }

    const linkEntries = JSON.parse(reportLinksData);
    const links = [];
    const now = Date.now();
    const expiredTokens = [];

    for (const entry of linkEntries) {
      const linkData = await env.SHARE_LINKS.get(`share:${id}:${entry.tokenHash}`);
      if (linkData) {
        const data = JSON.parse(linkData);
        links.push({
          tokenHash: entry.tokenHash,
          expires: data.expires,
          createdAt: data.createdAt,
          days: data.days,
          url: data.url,
          isExpired: data.expires < now,
        });
      } else {
        expiredTokens.push(entry.tokenHash);
      }
    }

    if (expiredTokens.length > 0) {
      const updatedLinks = linkEntries.filter(e => !expiredTokens.includes(e.tokenHash));
      await env.SHARE_LINKS.put(`report-links:${id}`, JSON.stringify(updatedLinks));
    }

    return corsResponse({ links }, 200, env);
  } catch (err) {
    console.error("ListShareLinks error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// DELETE /reports/:id/share-links/:tokenHash — Delete a share link (SuperAdmin)
// ────────────────────────────────────────────────────────────────────────────

async function handleDeleteShareLink(request, env, id, tokenHash) {
  const authError = await validateAzureToken(request, env);
  if (authError) return corsResponse({ error: authError }, 401, env);

  const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
  if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

  try {
    if (!env.SHARE_LINKS) {
      return corsResponse({ error: "Share link storage not configured" }, 500, env);
    }

    await env.SHARE_LINKS.delete(`share:${id}:${tokenHash}`);

    const reportLinksData = await env.SHARE_LINKS.get(`report-links:${id}`);
    if (reportLinksData) {
      const linkEntries = JSON.parse(reportLinksData);
      const updatedLinks = linkEntries.filter(e => e.tokenHash !== tokenHash);
      await env.SHARE_LINKS.put(`report-links:${id}`, JSON.stringify(updatedLinks));
    }

    return corsResponse({ success: true, message: "Share link deleted" }, 200, env);
  } catch (err) {
    console.error("DeleteShareLink error:", err);
    return corsResponse({ error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// PATCH /reports/:id — Update an existing report
// ────────────────────────────────────────────────────────────────────────────

async function handleUpdateReport(request, env, id) {
  if (!env.EDIT_TOKEN_SECRET) {
    return corsResponse({ error: "Edit token secret not configured" }, 500, env);
  }

  try {
    const formData = await request.formData();
    const token = formData.get("editToken");
    const expires = formData.get("editExpires");
    
    let authorized = false;
    if (token && expires) {
      const isValid = await validateEditToken(
        id,
        token,
        expires ? parseInt(expires, 10) : 0,
        env.EDIT_TOKEN_SECRET
      );
      if (isValid) {
        authorized = true;
      } else {
        return corsResponse({ error: "Invalid or expired edit token" }, 401, env);
      }
    }
    
    if (!authorized) {
      const tokenValidation = await parseAndValidateAzureToken(request, env);
      if (tokenValidation.error) return corsResponse({ error: tokenValidation.error }, 401, env);
      const report = await getReportById(env, id);
      const access = await getReportAccessForPayload(env, tokenValidation.payload, report);
      if (!access.canEdit) return corsResponse({ error: "Access denied for this report" }, 403, env);
    }

    const fields = extractFields(formData);
    const photos = formData.getAll("photos");

    const graphToken = await getAccessToken(env);

    const updateResult = await updateSharePointListItem(id, fields, env, graphToken);

    let photoResult = { uploaded: [], errors: [] };
    if (photos.length > 0) {
      photoResult = await uploadPhotos(photos, fields, env);
    }

    return corsResponse({
      success: true,
      message: "Report updated successfully",
      listItemId: id,
      uploadedFiles: photoResult.uploaded,
      uploadErrors: photoResult.errors,
    }, 200, env);
  } catch (err) {
    console.error("UpdateReport error:", err);
    return corsResponse({ success: false, error: err.message }, 500, env);
  }
}

// ────────────────────────────────────────────────────────────────────────────
// Azure AD JWT validation
// ────────────────────────────────────────────────────────────────────────────

// Module-level JWKS cache (lives for the duration of the Worker isolate)
const _jwksCache = { keys: null, fetchedAt: 0 };
const JWKS_TTL_MS = 60 * 60 * 1000; // 1 hour
const JWT_CLOCK_SKEW_SECONDS = 60;
const ALLOWED_JWT_ALGS = new Set(["RS256"]);

async function getJwks(tenantId) {
  const now = Date.now();
  if (_jwksCache.keys && (now - _jwksCache.fetchedAt) < JWKS_TTL_MS) {
    return _jwksCache.keys;
  }
  const res  = await fetch(`https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`);
  const data = await res.json();
  _jwksCache.keys      = data.keys;
  _jwksCache.fetchedAt = now;
  return data.keys;
}

async function parseAndValidateAzureToken(request, env) {
  const authHeader = request.headers.get("Authorization") || "";
  if (!authHeader.startsWith("Bearer ")) {
    return { error: "Missing Bearer token", payload: null, header: null, token: null };
  }

  const token = authHeader.slice(7).trim();
  const parts = token.split(".");
  if (parts.length !== 3) return { error: "Malformed JWT", payload: null, header: null, token: null };

  let header, payload;
  try {
    header = JSON.parse(b64urlDecode(parts[0]));
    payload = JSON.parse(b64urlDecode(parts[1]));
  } catch {
    return { error: "Could not decode JWT", payload: null, header: null, token: null };
  }

  if (!ALLOWED_JWT_ALGS.has(header.alg)) {
    return { error: `Unsupported JWT alg: ${header.alg || "unknown"}`, payload: null, header: null, token: null };
  }

  const now = Math.floor(Date.now() / 1000);
  const exp = Number(payload.exp);
  if (!Number.isFinite(exp) || exp <= now - JWT_CLOCK_SKEW_SECONDS) {
    return { error: "Token expired", payload: null, header: null, token: null };
  }

  if (payload.nbf !== undefined) {
    const nbf = Number(payload.nbf);
    if (!Number.isFinite(nbf) || nbf > now + JWT_CLOCK_SKEW_SECONDS) {
      return { error: "Token not yet valid", payload: null, header: null, token: null };
    }
  }

  if (payload.iat !== undefined) {
    const iat = Number(payload.iat);
    if (!Number.isFinite(iat) || iat > now + JWT_CLOCK_SKEW_SECONDS) {
      return { error: "Token issued in the future", payload: null, header: null, token: null };
    }
  }

  // Issuer — accept both Azure AD v1.0 (sts.windows.net) and v2.0 (login.microsoftonline.com)
  const validIssuers = [
    `https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/v2.0`,
    `https://sts.windows.net/${env.AZURE_TENANT_ID}/`,
  ];
  if (!validIssuers.includes(payload.iss)) {
    return { error: `Invalid issuer: ${payload.iss}`, payload: null, header: null, token: null };
  }

  // Audience — accept both bare GUID and api:// URI forms
  const adminClientId = env.ADMIN_CLIENT_ID || env.AZURE_CLIENT_ID;
  const validAudiences = [adminClientId, `api://${adminClientId}`];
  if (!validAudiences.includes(payload.aud)) {
    return { error: `Invalid audience: ${payload.aud}`, payload: null, header: null, token: null };
  }

  try {
    const keys = await getJwks(env.AZURE_TENANT_ID);
    const jwk = keys.find(k => k.kid === header.kid);
    if (!jwk) return { error: `No matching key for kid=${header.kid}`, payload: null, header: null, token: null };

    const cryptoKey = await crypto.subtle.importKey(
      "jwk", jwk,
      { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
      false, ["verify"]
    );

    const signingInput = new TextEncoder().encode(`${parts[0]}.${parts[1]}`);
    const signature = b64urlToBytes(parts[2]);
    const valid = await crypto.subtle.verify("RSASSA-PKCS1-v1_5", cryptoKey, signature, signingInput);
    if (!valid) return { error: "Invalid signature", payload: null, header: null, token: null };
  } catch (err) {
    console.error("JWT sig verification error:", err);
    return { error: "Signature verification failed", payload: null, header: null, token: null };
  }

  return { error: null, payload, header, token };
}

/**
 * Validate an Azure AD Bearer JWT.
 * Returns null on success, or an error string describing the failure.
 *
 * Checks:
 *  - Token is present and well-formed
 *  - Not expired
 *  - Issuer matches our tenant (v2.0 endpoint)
 *  - Audience matches ADMIN_CLIENT_ID or api://ADMIN_CLIENT_ID
 *  - RSA-SHA256 signature verified against Azure AD's public JWKS
 */
async function validateAzureToken(request, env) {
  const result = await parseAndValidateAzureToken(request, env);
  if (result.error) return result.error;
  return null;
}

const DEFAULT_SUPER_ADMIN_GROUP_ID = "a21edf30-1be1-4a2c-b13b-411e130d41e2";
const DEFAULT_READWRITE_GROUP_ID = "2a94d6d7-85d8-482b-92a1-7dda91f3daba";
const DEFAULT_READONLY_GROUP_ID = "ba1c0013-5cbb-4b5a-b625-19ae165953e5";

function getUserRoles(payload, env) {
  const groups = payload.groups || [];
  const roles = [];
  const hasGroup = groupId => Boolean(groupId && groups.some(group => String(group).toLowerCase() === String(groupId).toLowerCase()));
  if (hasGroup(env.SUPER_ADMIN_GROUP_ID) || hasGroup(DEFAULT_SUPER_ADMIN_GROUP_ID)) roles.push("SuperAdmin");
  if (hasGroup(env.READWRITE_GROUP_ID) || hasGroup(DEFAULT_READWRITE_GROUP_ID)) roles.push("ReadWrite");
  if (hasGroup(env.READONLY_GROUP_ID) || hasGroup(DEFAULT_READONLY_GROUP_ID)) roles.push("ReadOnly");
  return roles;
}

async function getGraphUserIdByEmail(token, email) {
  const headers = { Authorization: `Bearer ${token}` };
  try {
    const user = await graphFetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(email)}?$select=id`, { headers });
    return user.id;
  } catch (err) {
    const filter = `mail eq '${email}' or userPrincipalName eq '${email}'`;
    const result = await graphFetch(`https://graph.microsoft.com/v1.0/users?$filter=${encodeURIComponent(filter)}&$select=id`, { headers });
    return Array.isArray(result.value) && result.value.length > 0 ? result.value[0].id : null;
  }
}

async function getUserGroupIdsByEmail(env, token, email) {
  const userId = await getGraphUserIdByEmail(token, email);
  if (!userId) return [];

  const headers = { Authorization: `Bearer ${token}` };
  const groupResponse = await graphFetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(userId)}/transitiveMemberOf?$select=id`, { headers });
  const ids = Array.isArray(groupResponse.value) ? groupResponse.value.map((item) => item.id).filter(Boolean) : [];
  return ids;
}

async function requireRole(request, env, requiredRoles) {
  const tokenValidation = await parseAndValidateAzureToken(request, env);
  if (tokenValidation.error) return { error: tokenValidation.error, roles: [] };
  const payload = tokenValidation.payload;
  const roles = getUserRoles(payload, env);
  const hasRole = requiredRoles.some(role => roles.includes(role));

  if (!hasRole) {
    return { error: `Access denied. Required roles: ${requiredRoles.join(" or ")}`, roles };
  }

  return { error: null, roles };
}

function b64urlDecode(str) {
  const padded = str.replace(/-/g, "+").replace(/_/g, "/");
  const rem    = padded.length % 4;
  const padded2 = rem ? padded + "=".repeat(4 - rem) : padded;
  return atob(padded2);
}

function b64urlToBytes(str) {
  const bin = b64urlDecode(str);
  return Uint8Array.from(bin, c => c.charCodeAt(0));
}

// ────────────────────────────────────────────────────────────────────────────
// Field extraction from FormData
// ────────────────────────────────────────────────────────────────────────────

function extractFields(formData) {
  const f = (key) => formData.get(key) ?? "";

  let testimonies = [];
  const rawTestimonies = f("testimoniesJson");
  if (rawTestimonies) {
    try {
      const parsed = JSON.parse(rawTestimonies);
      if (Array.isArray(parsed)) {
        testimonies = parsed
          .filter(t => t && (t.author || t.text))
          .map((t, i) => ({
            index:  i + 1,
            author: String(t.author || "").trim(),
            text:   String(t.text   || "").trim(),
          }));
      }
    } catch (e) {
      console.warn("Could not parse testimoniesJson:", e.message);
    }
  }

  return {
    coordinatorName:  f("coordinatorName"),
    coordinatorEmail: f("coordinatorEmail"),
    projectTitle:    f("projectTitle"),
    city:            f("city"),
    country:         f("country"),
    area:            f("area"),
    projectDateFrom: f("projectDateFrom"),
    projectDateTo:   f("projectDateTo"),
    introduction:    f("introduction"),
    churchesParticipated:       f("churchesParticipated"),
    nationalParticipants:       f("nationalParticipants"),
    usaParticipants:             f("usaParticipants"),
    otherCountriesParticipants: f("otherCountriesParticipants"),
    peopleHeardGospel:          f("peopleHeardGospel"),
    professionsOfFaith:         f("professionsOfFaith"),
    rededications:              f("rededications"),
    baptisms:                   f("baptisms"),
    newChurchesPlanted:         f("newChurchesPlanted"),
    testimonies,
    testimoniesJson: JSON.stringify(testimonies),
    totalFundsSent:             f("totalFundsSent"),
    spentOnMaterials:           f("spentOnMaterials"),
    ticketsCost:                f("ticketsCost"),
    fuelCost:                   f("fuelCost"),
    accommodationCost:          f("accommodationCost"),
    foodCost:                   f("foodCost"),
    financialHelpParticipants:  f("financialHelpParticipants"),
    numParticipantsHelp:        f("numParticipantsHelp"),
    ralliesExpenses:            f("ralliesExpenses"),
    ralliesDescription:        f("ralliesDescription"),
    additionalExpenses:          f("additionalExpenses"),
    additionalNeedDescription:   f("additionalNeedDescription"),
    submittedAt: new Date().toISOString(),
  };
}

// ────────────────────────────────────────────────────────────────────────────
// SharePoint helpers
// ────────────────────────────────────────────────────────────────────────────

const sharePointFields = [
  "Title","City","Country","Area","ProjectDateFrom","ProjectDateTo","Introduction",
  "ChurchesParticipated","NationalParticipants","USAParticipants",
  "OtherCountriesParticipants","PeopleHeardGospel",
  "ProfessionsOfFaith","Rededications","Baptisms","NewChurchesPlanted",
  "Testimonies",
  "TotalFundsSent","SpentOnMaterials","TicketsCost","FuelCost",
  "AccommodationCost","FoodCost","FinancialHelpParticipants","NumParticipantsHelp",
  "RalliesExpenses","RalliesDescription","AdditionalExpenses","AdditionalNeedDescription",
  "CoordinatorName","CoordinatorEmail","SubmittedAt","PhotoFolderServerRelativePath",
];

let _cachedIds = null;
async function resolveListIds(env, token) {
  if (_cachedIds) return _cachedIds;
  const headers  = { Authorization: `Bearer ${token}`, Accept: "application/json" };
  const hostname = new URL(env.SHAREPOINT_SITE_URL).hostname;
  const sitePath = new URL(env.SHAREPOINT_SITE_URL).pathname;

  const siteRes  = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${hostname}:${sitePath}`, { headers });
  const listsRes = await graphFetch(
    `https://graph.microsoft.com/v1.0/sites/${siteRes.id}/lists?$filter=displayName eq '${encodeURIComponent(env.SHAREPOINT_LIST_NAME)}'&$select=id`,
    { headers }
  );
  if (!listsRes.value?.length) throw new Error(`List "${env.SHAREPOINT_LIST_NAME}" not found.`);
  _cachedIds = { siteId: siteRes.id, listId: listsRes.value[0].id };
  return _cachedIds;
}

function normalizeItem(item) {
  const f = item.fields || {};
  let testimonies = [];
  if (f.Testimonies) {
    try {
      const parsed = JSON.parse(f.Testimonies);
      if (Array.isArray(parsed)) testimonies = parsed;
    } catch {
      testimonies = [{ index: 1, author: "", text: f.Testimonies }];
    }
  }
  return {
    id:           item.id,
    createdAt:    item.createdDateTime,
    projectTitle:               f.Title,
    city:                      f.City,
    country:                   f.Country,
    area:                      f.Area,
    projectDateFrom:            f.ProjectDateFrom,
    projectDateTo:              f.ProjectDateTo,
    introduction:               f.Introduction,
    churchesParticipated:       f.ChurchesParticipated,
    nationalParticipants:       f.NationalParticipants,
    usaParticipants:            f.USAParticipants,
    otherCountriesParticipants: f.OtherCountriesParticipants,
    peopleHeardGospel:          f.PeopleHeardGospel,
    professionsOfFaith:         f.ProfessionsOfFaith,
    rededications:              f.Rededications,
    baptisms:                   f.Baptisms,
    newChurchesPlanted:         f.NewChurchesPlanted,
    testimonies,
    totalFundsSent:             f.TotalFundsSent,
    spentOnMaterials:           f.SpentOnMaterials,
    ticketsCost:                f.TicketsCost,
    fuelCost:                   f.FuelCost,
    accommodationCost:          f.AccommodationCost,
    foodCost:                   f.FoodCost,
    financialHelpParticipants:  f.FinancialHelpParticipants,
    numParticipantsHelp:        f.NumParticipantsHelp,
    ralliesExpenses:            f.RalliesExpenses,
    ralliesDescription:         f.RalliesDescription,
    additionalExpenses:         f.AdditionalExpenses,
    additionalNeedDescription:  f.AdditionalNeedDescription,
    coordinatorName:            f.CoordinatorName,
    coordinatorEmail:           f.CoordinatorEmail,
    submittedAt:                f.SubmittedAt,
    // Photo folder info — populated after upload
    photoFolderUrl:                  f.PhotoFolderUrl || null,
    photoFolderServerRelativePath:   f.PhotoFolderServerRelativePath || null,
    photoDriveId:                    f.PhotoDriveId || null,
    photoFolderItemId:               f.PhotoFolderItemId || null,
    // Recycle bin status (column is "Is Recycled" with space, internal name may vary)
    isRecycled:                 f['Is Recycled'] ?? f.IsRecycled ?? f['Is_x0020_Recycled'] ?? false,
  };
}

// ── Patch photo folder info back onto the list item after upload ──────────────
async function patchPhotoFolder(itemId, folderWebUrl, folderServerRelativePath, env, token, extraFields = {}) {
	const headers = { Authorization: `Bearer ${token}`, "Content-Type": "application/json", Accept: "application/json" };
	const { siteId, listId } = await resolveListIds(env, token);
	await graphFetch(
		`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${itemId}/fields`,
		{
			method: "PATCH",
			headers,
			body: JSON.stringify({
				PhotoFolderUrl: folderWebUrl,
				PhotoFolderServerRelativePath: folderServerRelativePath,
				...extraFields,
			}),
		}
	);
}

// ── GET /reports/:id/photos — list photos in a report's folder ────────────────
async function handleGetPhotos(request, env, id) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	try {
		const graphToken = await getAccessToken(env);
		const { siteId, listId } = await resolveListIds(env, graphToken);
		const headers = { Authorization: `Bearer ${graphToken}`, Accept: "application/json" };

		const item = await graphFetch(
			`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}?expand=fields($select=PhotoFolderUrl,PhotoFolderServerRelativePath)`,
			{ headers }
		);

		const folderUrl = item.fields?.PhotoFolderUrl || null;
		const folderServerRelativePath = item.fields?.PhotoFolderServerRelativePath || null;

		if (!folderServerRelativePath) {
			return corsResponse({ photos: [], folderUrl }, 200, env);
		}

		const sharePointToken = await getUserToken(env, 'sharepoint');
		const spoHeaders = { Authorization: `Bearer ${sharePointToken}`, Accept: 'application/json;odata=verbose' };
		const spoSiteUrl = env.SHAREPOINT_SITE_URL;
		const encodedPath = folderServerRelativePath.split('/').map(p => encodeURIComponent(p)).join('/');
		
		const filesRes = await fetch(
			`${spoSiteUrl}/_api/web/getfolderbyserverrelativeurl('${encodedPath}')/files`,
			{ headers: spoHeaders }
		);
		
		let files = [];
		if (filesRes.ok) {
			const filesData = await filesRes.json();
			files = filesData.d?.results || filesData.value || [];
		}
		
			const photos = await Promise.all(files.map(async (file) => {
				const origin = new URL(env.SHAREPOINT_SITE_URL).origin;
				const serverRelativeUrl = file.ServerRelativeUrl || file.name;
				const webUrl = serverRelativeUrl ? `${origin}${serverRelativeUrl}` : null;
				// Use signed proxy URLs for thumbnails so <img> requests work without Authorization headers.
				const proxyUrl = webUrl ? await buildSignedPhotoProxyUrl(request, env, webUrl) : null;
				
				return {
					id: file.UniqueId || file.Name,
					name: file.Name,
					webUrl,
					thumbnail: proxyUrl,
					lastModified: file.TimeLastModified || null,
					size: file.Length || null,
				};
			}));

		return corsResponse({ photos, folderUrl }, 200, env);
	} catch (err) {
		console.error("GetPhotos error:", err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// GET /proxy/photo?url=... — Proxy SharePoint photos with service account auth
// ────────────────────────────────────────────────────────────────────────────

async function handlePhotoProxy(request, env) {
	try {
		const url = new URL(request.url);
		const photoUrl = url.searchParams.get("url");
		const expires = parseInt(url.searchParams.get("expires") || "0", 10);
		const sig = url.searchParams.get("sig") || "";
		
		if (!photoUrl) {
			return corsResponse({ error: "Missing url parameter" }, 400, env);
		}

		if (!env.EDIT_TOKEN_SECRET) {
			return corsResponse({ error: "Photo proxy not configured" }, 500, env);
		}

		if (!expires || Date.now() > expires) {
			return corsResponse({ error: "Photo link expired" }, 401, env);
		}

		const isValidSignature = await validateEditToken(photoUrl, sig, expires, env.EDIT_TOKEN_SECRET);
		if (!isValidSignature) {
			return corsResponse({ error: "Invalid photo signature" }, 401, env);
		}
		
		let photoUrlObj;
		try {
			photoUrlObj = new URL(photoUrl);
		} catch {
			return corsResponse({ error: "Invalid URL" }, 400, env);
		}

		const siteUrl = new URL(env.SHAREPOINT_SITE_URL);
		const allowedHost = siteUrl.hostname;
		const sitePath = normalizePath(siteUrl.pathname);
		const configuredFolder = env.SHAREPOINT_FOLDER_PATH || `${sitePath}/Documents/Report Photos`;
		const allowedFolderPrefix = configuredFolder.startsWith(sitePath)
			? normalizePath(configuredFolder)
			: normalizePath(`${sitePath}/${configuredFolder}`);

		// Validate exact tenant host + site/folder prefix, with decoded paths for encoded URLs.
		const decodedPhotoPath = safeDecodePath(photoUrlObj.pathname);
		const normalizedPath = normalizePath(decodedPhotoPath);
		const normalizedAllowedFolderPrefix = normalizePath(safeDecodePath(allowedFolderPrefix));
		const inAllowedFolder = normalizedPath === allowedFolderPrefix || normalizedPath.startsWith(`${allowedFolderPrefix}/`);
		const inAllowedDecodedFolder = normalizedPath === normalizedAllowedFolderPrefix || normalizedPath.startsWith(`${normalizedAllowedFolderPrefix}/`);
		if (photoUrlObj.protocol !== "https:" || photoUrlObj.hostname !== allowedHost || (!inAllowedFolder && !inAllowedDecodedFolder)) {
			return corsResponse({ error: "Invalid URL" }, 400, env);
		}
		
		console.log(`[PhotoProxy] Fetching: ${photoUrl}`);
		
		// Fetch the image using SharePoint service account token via REST API
		const sharePointToken = await getUserToken(env, 'sharepoint');
		console.log(`[PhotoProxy] Token obtained, length: ${sharePointToken.length}`);
		
		// Extract server-relative path from the URL
		const serverRelativePath = decodedPhotoPath; // e.g., /sites/ASTReports/Documents/Report Photos/...
		console.log(`[PhotoProxy] Server-relative path: ${serverRelativePath}`);
		
		// Build SharePoint REST API URL to get file content
		const escapedPath = serverRelativePath.replace(/'/g, "''");
		const apiUrl = `${env.SHAREPOINT_SITE_URL}/_api/web/GetFileByServerRelativeUrl('${escapedPath}')/$value`;
		console.log(`[PhotoProxy] API URL: ${apiUrl}`);
		
		const imageRes = await fetch(apiUrl, {
			headers: { 
				Authorization: `Bearer ${sharePointToken}`,
				Accept: 'application/json, image/*, */*'
			},
			redirect: 'follow',
		});
		
		console.log(`[PhotoProxy] Response status: ${imageRes.status}, Content-Type: ${imageRes.headers.get("Content-Type")}`);
		
		if (!imageRes.ok) {
			try {
				await imageRes.text();
				console.error(`[PhotoProxy] Failed to fetch photo (${imageRes.status})`);
			} catch (e) {
				console.error(`[PhotoProxy] Failed to fetch photo (${imageRes.status}), could not read body`);
			}
				// Return a sanitized error response (avoid leaking upstream response details)
				return new Response(JSON.stringify({
					error: 'Failed to fetch photo',
					status: imageRes.status
				}), {
					status: imageRes.status,
					headers: {
						'Content-Type': 'application/json',
						'Access-Control-Allow-Origin': env?.ALLOWED_ORIGIN || '*'
					}
				});
			}
		
		// Read the entire body into a buffer to ensure it's fully downloaded
		const imageBuffer = await imageRes.arrayBuffer();
		console.log(`[PhotoProxy] Image size: ${imageBuffer.byteLength} bytes`);
		
		// Return the image with appropriate headers
		const contentType = imageRes.headers.get("Content-Type") || "image/jpeg";
		
			return new Response(imageBuffer, {
				headers: {
					"Content-Type": contentType,
					"Content-Length": imageBuffer.byteLength.toString(),
					"Cache-Control": "public, max-age=86400",
					"Access-Control-Allow-Origin": env?.ALLOWED_ORIGIN || "*",
				},
			});
	} catch (err) {
		console.error("[PhotoProxy] error:", err);
		return new Response(null, { status: 500 });
	}
}

// ────────────────────────────────────────────────────────────────────────────
// GET /test-sharepoint — Test SharePoint REST API access with service account
// ────────────────────────────────────────────────────────────────────────────
async function handleTestSharePoint(request, env) {
	if (env.ENABLE_TEST_ENDPOINTS !== 'true') {
		return corsResponse({ error: "Not found" }, 404, env);
	}

	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
	if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

	try {
		console.log('[TestSharePoint] Testing SharePoint REST API access');
		const token = await getUserToken(env, 'sharepoint');
		console.log('[TestSharePoint] Token obtained');
		
		// Test 1: Get site properties
		const siteUrl = `${env.SHAREPOINT_SITE_URL}/_api/web`;
		const siteRes = await fetch(siteUrl, {
			headers: {
				Authorization: `Bearer ${token}`,
				Accept: 'application/json;odata=verbose'
			}
		});
		const siteStatus = siteRes.status;
		let siteBody = '';
		try {
			siteBody = await siteRes.text();
		} catch (e) {}
		console.log(`[TestSharePoint] Site API response: ${siteStatus}`);
		
		// Test 2: Get root folder of "Report Photos" library
		const photosUrl = `${env.SHAREPOINT_SITE_URL}/_api/web/GetFolderByServerRelativeUrl('/sites/ASTReports/Documents/Report Photos')`;
		const photosRes = await fetch(photosUrl, {
			headers: {
				Authorization: `Bearer ${token}`,
				Accept: 'application/json;odata=verbose'
			}
		});
		const photosStatus = photosRes.status;
		let photosBody = '';
		try {
			photosBody = await photosRes.text();
		} catch (e) {}
		console.log(`[TestSharePoint] Photos folder API response: ${photosStatus}`);
		
		return corsResponse({
			tokenLength: token.length,
			siteApi: { status: siteStatus, body: siteBody.substring(0, 500) },
			photosFolderApi: { status: photosStatus, body: photosBody.substring(0, 500) }
		}, 200, env);
	} catch (err) {
		console.error('[TestSharePoint] error:', err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// GET /areas — Return list of areas from AST VPs list
// ────────────────────────────────────────────────────────────────────────────

async function handleGetAreas(request, env) {
	try {
		const mapping = await getAreaVpMapping(env, null);
		const areas = Object.keys(mapping).sort();
		return corsResponse({ areas }, 200, env);
	} catch (err) {
		console.error('[handleGetAreas] error:', err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// POST /translate-text — Translate text and cache by content hash
// ────────────────────────────────────────────────────────────────────────────

async function handleTranslateText(request, env) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	let body;
	try {
		body = await request.json();
	} catch {
		return corsResponse({ error: "Invalid JSON body" }, 400, env);
	}

	const text = typeof body?.text === "string" ? body.text : "";
	const sourceLang = typeof body?.sourceLang === "string" ? body.sourceLang : "auto";
	const targetLang = typeof body?.targetLang === "string" ? body.targetLang : "en";

	if (!text.trim()) {
		return corsResponse({ translation: text, cached: false }, 200, env);
	}
	if (text.length > 20000) {
		return corsResponse({ error: "Text too long (max 20000 chars)" }, 400, env);
	}

	try {
		const cacheKeyHash = await hashToken(`${sourceLang}:${targetLang}:${text}`);
		const cacheUrl = new URL(request.url);
		cacheUrl.pathname = `/__translation-cache/${cacheKeyHash}`;
		cacheUrl.search = "";
		const cacheRequest = new Request(cacheUrl.toString(), { method: "GET" });

		const cached = await caches.default.match(cacheRequest);
		if (cached) {
			const cachedData = await cached.json();
			return corsResponse({ ...cachedData, cached: true }, 200, env);
		}

		const translation = await translateWithGoogle(text, sourceLang, targetLang);
		const cacheBody = { translation, sourceLang, targetLang };
		const cacheResponse = new Response(JSON.stringify(cacheBody), {
			headers: {
				"Content-Type": "application/json",
				"Cache-Control": `public, max-age=${TRANSLATION_CACHE_TTL_SECONDS}`,
			},
		});
		await caches.default.put(cacheRequest, cacheResponse);

		return corsResponse({ translation, cached: false }, 200, env);
	} catch (err) {
		console.error("[handleTranslateText] error:", err);
		return corsResponse({ error: "Translation failed" }, 500, env);
	}
}

function splitForTranslation(text, maxLen = 3500) {
	if (!text || text.length <= maxLen) return [text];
	const chunks = [];
	let cursor = 0;
	while (cursor < text.length) {
		let end = Math.min(cursor + maxLen, text.length);
		if (end < text.length) {
			const breakOn = Math.max(text.lastIndexOf(". ", end), text.lastIndexOf("\n", end), text.lastIndexOf(" ", end));
			if (breakOn > cursor + 400) end = breakOn + 1;
		}
		chunks.push(text.slice(cursor, end).trim());
		cursor = end;
	}
	return chunks.filter(Boolean);
}

async function translateWithGoogle(text, sourceLang = "auto", targetLang = "en") {
	const chunks = splitForTranslation(text);
	const translatedChunks = [];

	for (const chunk of chunks) {
		const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=${encodeURIComponent(sourceLang)}&tl=${encodeURIComponent(targetLang)}&dt=t&q=${encodeURIComponent(chunk)}`;
		const res = await fetch(url);
		if (!res.ok) {
			throw new Error(`Google Translate HTTP ${res.status}`);
		}
		const data = await res.json();
		if (!Array.isArray(data) || !Array.isArray(data[0])) {
			throw new Error("Unexpected Google Translate response shape");
		}
		const translated = data[0]
			.map(entry => (Array.isArray(entry) ? entry[0] : ""))
			.join("")
			.trim();
		translatedChunks.push(translated || chunk);
	}

	return translatedChunks.join(" ").trim();
}

// ────────────────────────────────────────────────────────────────────────────
// GET /reports/recycle-bin — Return all recycled reports (SuperAdmin only)
// ────────────────────────────────────────────────────────────────────────────

async function handleGetRecycleBin(request, env) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
	if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

	try {
		const token = await getAccessToken(env);
		const { siteId, listId } = await resolveListIds(env, token);

		const headers = {
			Authorization: `Bearer ${token}`,
			Accept: "application/json",
			Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
		};

		const endpoint = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`
			+ `?expand=fields`
			+ `&$filter=fields/Is_x0020_Recycled eq true`;

		let res;
		let graphFilterFailed = false;
		try {
			res = await graphFetch(endpoint, { headers });
		} catch (filterError) {
			console.error("Recycle bin filter failed, falling back to client-side filtering:", filterError.message);
			graphFilterFailed = true;
			const fallbackEndpoint = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`
				+ `?expand=fields`
				+ `&$top=5000`;
			res = await graphFetch(fallbackEndpoint, { headers });
			if (res.value?.length > 0) {
				const firstItemFields = res.value[0].fields;
				const fieldNames = firstItemFields ? Object.keys(firstItemFields) : [];
				console.log("Available fields:", JSON.stringify(fieldNames));
			}
		}

		let items = (res.value || [])
			.map(item => normalizeItem(item));

		if (graphFilterFailed && items.length > 0) {
			// Always fetch current IsRecycled values from SharePoint REST API when Graph filter fails
			try {
				const spoToken = await getUserToken(env, 'sharepoint');
				const spoSiteUrl = env.SHAREPOINT_SITE_URL;
				const listName = env.SHAREPOINT_LIST_NAME || 'AST Reports';
				
				const spoRes = await fetch(
					`${spoSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items?$select=Id,IsRecycled,Is_x0020_Recycled&$top=5000`,
					{ headers: { Authorization: `Bearer ${spoToken}`, Accept: 'application/json;odata=verbose' } }
				);
				
				if (spoRes.ok) {
					const spoData = await spoRes.json();
					const spoItems = spoData.d?.results || [];
					console.log(`SharePoint REST API returned ${spoItems.length} items for recycle bin`);
					if (spoItems.length > 0) {
						console.log(`Recycle bin first item fields: ${JSON.stringify(spoItems[0])}`);
					}
					
					const recycledMap = {};
					for (const item of spoItems) {
						const isRecycled = item.IsRecycled === true || item.Is_x0020_Recycled === true;
						recycledMap[String(item.Id)] = isRecycled;
					}
					console.log(`Recycled map: ${JSON.stringify(recycledMap)}`);
					
					items = items.map(item => ({
						...item,
						isRecycled: recycledMap[item.id] ?? item.isRecycled
					}));
				}
			} catch (spoError) {
				console.error("SharePoint REST API fallback failed:", spoError.message);
			}
			
			items = items.filter(item => item.isRecycled);
		} else if (!graphFilterFailed) {
			items = items.filter(item => item.isRecycled);
		}

		items.sort((a, b) => new Date(b.submittedAt || 0).getTime() - new Date(a.submittedAt || 0).getTime());

		return corsResponse({ items, roles: roleCheck.roles }, 200, env);
	} catch (err) {
		console.error("GetRecycleBin error:", err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// POST /reports/:id/recycle — Move report to recycle bin (ReadWrite+)
// ────────────────────────────────────────────────────────────────────────────

async function handleRecycleReport(request, env, id) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	const roleCheck = await requireRole(request, env, ["SuperAdmin", "ReadWrite"]);
	if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

	try {
		// Use SharePoint REST API since Graph API doesn't recognize "Is Recycled" field
		const spoToken = await getUserToken(env, 'sharepoint');
		const spoSiteUrl = env.SHAREPOINT_SITE_URL;
		const listName = env.SHAREPOINT_LIST_NAME || 'AST Reports';

		// Get request digest for POST
		const digestRes = await fetch(`${spoSiteUrl}/_api/contextinfo`, {
			method: 'POST',
			headers: {
				Authorization: `Bearer ${spoToken}`,
				Accept: 'application/json;odata=verbose',
			},
		});
		const digestData = await digestRes.json();
		const requestDigest = digestData.d?.GetContextWebInformation?.FormDigestValue;

		const patchRes = await fetch(
			`${spoSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items(${id})`,
			{
				method: 'POST',
				headers: {
					Authorization: `Bearer ${spoToken}`,
					'Content-Type': 'application/json;odata=verbose',
					Accept: 'application/json;odata=verbose',
					'X-RequestDigest': requestDigest,
					'X-HTTP-Method': 'MERGE',
					'IF-MATCH': '*',
				},
				body: JSON.stringify({
					'__metadata': { 'type': 'SP.Data.ReportsListItem' },
					IsRecycled: true
				}),
			}
		);

		console.log(`[handleRecycleReport] PATCH response status: ${patchRes.status}`);
		if (!patchRes.ok) {
			const patchError = await patchRes.text();
			console.error(`[handleRecycleReport] PATCH error: ${patchError}`);
		}

		return corsResponse({ success: true, message: "Report moved to recycle bin" }, 200, env);
	} catch (err) {
		console.error("RecycleReport error:", err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// POST /reports/:id/restore — Restore report from recycle bin (SuperAdmin only)
// ────────────────────────────────────────────────────────────────────────────

async function handleRestoreReport(request, env, id) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
	if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

	try {
		// Use SharePoint REST API since Graph API doesn't recognize "Is Recycled" field
		const spoToken = await getUserToken(env, 'sharepoint');
		const spoSiteUrl = env.SHAREPOINT_SITE_URL;
		const listName = env.SHAREPOINT_LIST_NAME || 'AST Reports';

		// Get request digest for POST
		const digestRes = await fetch(`${spoSiteUrl}/_api/contextinfo`, {
			method: 'POST',
			headers: {
				Authorization: `Bearer ${spoToken}`,
				Accept: 'application/json;odata=verbose',
			},
		});
		const digestData = await digestRes.json();
		const requestDigest = digestData.d?.GetContextWebInformation?.FormDigestValue;

		const patchRes = await fetch(
			`${spoSiteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items(${id})`,
			{
				method: 'POST',
				headers: {
					Authorization: `Bearer ${spoToken}`,
					'Content-Type': 'application/json;odata=verbose',
					Accept: 'application/json;odata=verbose',
					'X-RequestDigest': requestDigest,
					'X-HTTP-Method': 'MERGE',
					'IF-MATCH': '*',
				},
				body: JSON.stringify({
					'__metadata': { 'type': 'SP.Data.ReportsListItem' },
					IsRecycled: false
				}),
			}
		);

		console.log(`[handleRestoreReport] PATCH response status: ${patchRes.status}`);
		if (!patchRes.ok) {
			const patchError = await patchRes.text();
			console.error(`[handleRestoreReport] PATCH error: ${patchError}`);
		}

		return corsResponse({ success: true, message: "Report restored from recycle bin" }, 200, env);
	} catch (err) {
		console.error("RestoreReport error:", err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

// ────────────────────────────────────────────────────────────────────────────
// DELETE /reports/:id/permanent — Permanently delete report (SuperAdmin only)
// ────────────────────────────────────────────────────────────────────────────

async function handlePermanentDelete(request, env, id) {
	const authError = await validateAzureToken(request, env);
	if (authError) return corsResponse({ error: authError }, 401, env);

	const roleCheck = await requireRole(request, env, ["SuperAdmin"]);
	if (roleCheck.error) return corsResponse({ error: roleCheck.error }, 403, env);

	try {
		const token = await getAccessToken(env);
		const { siteId, listId } = await resolveListIds(env, token);

		const headers = {
			Authorization: `Bearer ${token}`,
			Accept: "application/json",
		};

		await graphFetch(
			`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}`,
			{
				method: "DELETE",
				headers,
			}
		);

		return corsResponse({ success: true, message: "Report permanently deleted" }, 200, env);
	} catch (err) {
		console.error("PermanentDelete error:", err);
		return corsResponse({ error: err.message }, 500, env);
	}
}

async function createSharePointListItem(fields, env, token) {
	const headers = { Authorization: `Bearer ${token}`, "Content-Type": "application/json", Accept: "application/json" };
	const { siteId, listId } = await resolveListIds(env, token);

	const createRes = await graphFetch(
		`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items`,
		{
			method: "POST",
			headers,
			body: JSON.stringify({
				fields: {
					Title:                       fields.projectTitle || "IC Project Report",
					City:                        fields.city,
					Country:                     fields.country,
					Area:                        fields.area,
					ProjectDateFrom:             fields.projectDateFrom || null,
					ProjectDateTo:               fields.projectDateTo   || null,
					Introduction:                fields.introduction,
					ChurchesParticipated:        toNum(fields.churchesParticipated),
					NationalParticipants:        toNum(fields.nationalParticipants),
					USAParticipants:             toNum(fields.usaParticipants),
					OtherCountriesParticipants:  toNum(fields.otherCountriesParticipants),
					PeopleHeardGospel:           toNum(fields.peopleHeardGospel),
					ProfessionsOfFaith:          toNum(fields.professionsOfFaith),
					Rededications:               toNum(fields.rededications),
					Baptisms:                    toNum(fields.baptisms),
					NewChurchesPlanted:          toNum(fields.newChurchesPlanted),
					Testimonies:                 fields.testimoniesJson,
					TotalFundsSent:              toNum(fields.totalFundsSent),
					SpentOnMaterials:            toNum(fields.spentOnMaterials),
					TicketsCost:                 toNum(fields.ticketsCost),
					FuelCost:                    toNum(fields.fuelCost),
					AccommodationCost:           toNum(fields.accommodationCost),
					FoodCost:                    toNum(fields.foodCost),
					FinancialHelpParticipants:   toNum(fields.financialHelpParticipants),
					NumParticipantsHelp:         toNum(fields.numParticipantsHelp),
					RalliesExpenses:             toNum(fields.ralliesExpenses),
					RalliesDescription:          fields.ralliesDescription,
					AdditionalExpenses:          toNum(fields.additionalExpenses),
					AdditionalNeedDescription:   fields.additionalNeedDescription,
					CoordinatorName:             fields.coordinatorName,
					CoordinatorEmail:            fields.coordinatorEmail,
					SubmittedAt:                 fields.submittedAt,
				},
			}),
		}
	);
	return { id: createRes.id };
}

async function updateSharePointListItem(itemId, fields, env, token) {
	const headers = { Authorization: `Bearer ${token}`, "Content-Type": "application/json", Accept: "application/json" };
	const { siteId, listId } = await resolveListIds(env, token);

	const updateRes = await graphFetch(
		`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${itemId}/fields`,
		{
			method: "PATCH",
			headers,
			body: JSON.stringify({
				Title:                       fields.projectTitle || "IC Project Report",
				City:                        fields.city,
				Country:                     fields.country,
				Area:                        fields.area,
				ProjectDateFrom:             fields.projectDateFrom || null,
				ProjectDateTo:               fields.projectDateTo   || null,
				Introduction:                fields.introduction,
				ChurchesParticipated:        toNum(fields.churchesParticipated),
				NationalParticipants:        toNum(fields.nationalParticipants),
				USAParticipants:             toNum(fields.usaParticipants),
				OtherCountriesParticipants:  toNum(fields.otherCountriesParticipants),
				PeopleHeardGospel:           toNum(fields.peopleHeardGospel),
				ProfessionsOfFaith:          toNum(fields.professionsOfFaith),
				Rededications:               toNum(fields.rededications),
				Baptisms:                    toNum(fields.baptisms),
				NewChurchesPlanted:          toNum(fields.newChurchesPlanted),
				Testimonies:                 fields.testimoniesJson,
				TotalFundsSent:              toNum(fields.totalFundsSent),
				SpentOnMaterials:            toNum(fields.spentOnMaterials),
				TicketsCost:                 toNum(fields.ticketsCost),
				FuelCost:                    toNum(fields.fuelCost),
				AccommodationCost:           toNum(fields.accommodationCost),
				FoodCost:                    toNum(fields.foodCost),
				FinancialHelpParticipants:   toNum(fields.financialHelpParticipants),
				NumParticipantsHelp:         toNum(fields.numParticipantsHelp),
				RalliesExpenses:             toNum(fields.ralliesExpenses),
				RalliesDescription:          fields.ralliesDescription,
				AdditionalExpenses:          toNum(fields.additionalExpenses),
				AdditionalNeedDescription:   fields.additionalNeedDescription,
				CoordinatorName:             fields.coordinatorName,
				CoordinatorEmail:            fields.coordinatorEmail,
			}),
		}
	);
	return { id: itemId };
}

// ────────────────────────────────────────────────────────────────────────────
// Photo upload (to SharePoint via Power Automate or direct REST API)
// ────────────────────────────────────────────────────────────────────────────

async function uploadPhotos(photoFiles, fields, env) {
	console.log(`[uploadPhotos] Received ${photoFiles.length} file(s) in photoFiles`);
	const validFiles = photoFiles.filter(file => file?.size > 0 && file?.name);
	console.log(`[uploadPhotos] Valid files after filter: ${validFiles.length}`);
	if (!validFiles.length) return { uploaded: [], errors: [], folderWebUrl: null, folderServerRelativePath: null };

	const usePowerAutomate = env.UPLOAD_METHOD !== 'sharepoint' && env.POWER_AUTOMATE_WEBHOOK_URL;
	console.log(`[uploadPhotos] Using Power Automate: ${usePowerAutomate}`);
	console.log(`[uploadPhotos] Starting upload of ${validFiles.length} file(s)`);

	const sitePath = new URL(env.SHAREPOINT_SITE_URL).pathname;
	const parentFolderPath = env.SHAREPOINT_FOLDER_PATH || '';
	
	let baseFolderPath;
	if (parentFolderPath.startsWith(sitePath)) {
		baseFolderPath = parentFolderPath;
	} else {
		baseFolderPath = normalizePath(`${sitePath}/${parentFolderPath}`);
	}
	
	console.log(`[uploadPhotos] Base folder path: ${baseFolderPath}`);

	const folderName = buildFolderName(fields.projectTitle, fields.submittedAt);
	console.log(`[uploadPhotos] Folder name: ${folderName}`);

	const folderServerRelativePath = normalizePath(`${baseFolderPath}/${folderName}`);
	
	console.log(`[uploadPhotos] Full folder path: ${folderServerRelativePath}`);

	const uploaded = [];
	const errors = [];

	for (let i = 0; i < validFiles.length; i++) {
		const file = validFiles[i];
		const fileName = sanitizeFileName(file.name);
		console.log(`[uploadPhotos] Uploading file ${i + 1}/${validFiles.length}: ${fileName} (${file.size} bytes)`);

		try {
			const arrayBuffer = await file.arrayBuffer();
			const buffer = new Uint8Array(arrayBuffer);

			let fileInfo;
			if (usePowerAutomate) {
				fileInfo = await uploadPhotoPowerAutomate({
					webhookUrl: env.POWER_AUTOMATE_WEBHOOK_URL,
					siteUrl: env.SHAREPOINT_SITE_URL,
					folderPath: folderServerRelativePath,
					fileName: fileName,
					contentType: file.type || 'application/octet-stream',
					buffer,
					projectTitle: folderName,
				});
			} else {
				const sharePointToken = await getUserToken(env, 'sharepoint');
				fileInfo = await uploadPhotoSPO({
					siteUrl: env.SHAREPOINT_SITE_URL,
					sharePointToken,
					folderServerRelativePath,
					fileName: fileName,
					contentType: file.type || 'application/octet-stream',
					buffer,
				});
			}

			console.log(`[uploadPhotos] File uploaded successfully: ${fileName}`);
			uploaded.push({
				name: fileName,
				webUrl: fileInfo.webUrl,
			});
		} catch (error) {
			console.error(`[uploadPhotos] Upload failed for ${fileName}:`, error.message);
			errors.push({ file: fileName, error: error.message });
		}
	}

	console.log(`[uploadPhotos] Complete: ${uploaded.length} uploaded, ${errors.length} errors`);

	const folderWebUrl = `${new URL(env.SHAREPOINT_SITE_URL).origin}${folderServerRelativePath}`;

	return {
		uploaded,
		errors,
		folderWebUrl,
		folderServerRelativePath,
	};
}

async function uploadPhotoPowerAutomate({ webhookUrl, siteUrl, folderPath, fileName, contentType, buffer, projectTitle }) {
	console.log(`[uploadPhotoPowerAutomate] ${fileName}: ${buffer.length} bytes via Power Automate`);
	
	// Convert buffer to base64 in chunks to avoid massive intermediate strings for large images.
	const base64Content = uint8ToBase64(buffer);
	
	// Strip site path from folderPath - SharePoint only needs relative path
	const sitePath = new URL(siteUrl).pathname;
	let relativeFolderPath = folderPath;
	if (folderPath.startsWith(sitePath)) {
		relativeFolderPath = folderPath.substring(sitePath.length);
	}
	
	console.log(`[uploadPhotoPowerAutomate] Original folderPath: ${folderPath}`);
	console.log(`[uploadPhotoPowerAutomate] Relative folderPath: ${relativeFolderPath}`);
	
	const payload = {
		fileName: fileName,
		content: base64Content,
		contentType: contentType,
		folderPath: relativeFolderPath,
		siteUrl: siteUrl,
		projectTitle: projectTitle,
	};
	
	console.log('[uploadPhotoPowerAutomate] Sending payload to configured webhook endpoint');
	
	const response = await fetch(webhookUrl, {
		method: 'POST',
		headers: {
			'Content-Type': 'application/json',
		},
		body: JSON.stringify(payload),
	});
	
	console.log(`[uploadPhotoPowerAutomate] Response status: ${response.status}`);
	
	if (!response.ok) {
		const error = await response.text();
		console.error('[uploadPhotoPowerAutomate] Power Automate upload failed:', error);
		throw new Error(`Power Automate upload failed (${response.status}): ${error}`);
	}
	
	const result = await response.json().catch(() => ({}));
	console.log(`[uploadPhotoPowerAutomate] Upload successful:`, result);
	
	return {
		webUrl: result.webUrl || `${new URL(siteUrl).origin}${folderPath}/${fileName}`,
	};
}

async function ensureSharePointFolder({ siteUrl, sharePointToken, folderPath }) {
	console.log(`[ensureSharePointFolder] Checking if folder exists: ${folderPath}`);
	
	// Strip site path prefix since SharePoint REST API is already at that site
	const sitePath = new URL(siteUrl).pathname;
	let relativePath = folderPath;
	if (relativePath.startsWith(sitePath)) {
		relativePath = relativePath.slice(sitePath.length);
		if (!relativePath.startsWith('/')) relativePath = '/' + relativePath;
	}
	
	// Encode spaces but preserve slashes
	const encodedPath = relativePath.split('/').map(p => encodeURIComponent(p)).join('/');
	console.log(`[ensureSharePointFolder] Original path: ${folderPath}`);
	console.log(`[ensureSharePointFolder] Relative path: ${relativePath}`);
	console.log(`[ensureSharePointFolder] Encoded path: ${encodedPath}`);
	
	const checkResponse = await fetch(
		`${siteUrl}/_api/web/getfolderbyserverrelativeurl('${encodedPath}')`,
		{
			headers: {
				Authorization: `Bearer ${sharePointToken}`,
				Accept: 'application/json;odata=verbose',
			},
		}
	);

	if (checkResponse.ok) {
		console.log(`[ensureSharePointFolder] Folder exists: ${relativePath}`);
		return folderPath;
	}

	console.log(`[ensureSharePointFolder] Creating folder: ${relativePath}`);
	const requestDigest = await getSharePointRequestDigest(siteUrl, sharePointToken);

	// Use relative path for folder creation
	const createUrl = `${siteUrl}/_api/web/folders/addUsingPath(decodedUrl='${relativePath}')`;
	console.log(`[ensureSharePointFolder] Using URL: ${createUrl}`);

	const createResponse = await fetch(createUrl, {
		method: 'POST',
		headers: {
			Authorization: `Bearer ${sharePointToken}`,
			Accept: 'application/json;odata=verbose',
			'X-RequestDigest': requestDigest,
		},
	});

	if (!createResponse.ok && createResponse.status !== 409) {
		const errorText = await createResponse.text();
		console.error('[ensureSharePointFolder] Create failed:', errorText);
		throw new Error(`Folder create failed (${createResponse.status}): ${errorText}`);
	}

	console.log(`[ensureSharePointFolder] Folder created/exists: ${folderPath}`);
	return folderPath;
}

async function getSharePointRequestDigest(siteUrl, token) {
	console.log('[getSharePointRequestDigest] Requesting context info...');
	const response = await fetch(`${siteUrl}/_api/contextinfo`, {
		method: 'POST',
		headers: {
			Authorization: `Bearer ${token}`,
			Accept: 'application/json;odata=verbose',
		},
	});

	if (!response.ok) {
		const errorText = await response.text();
		console.error('[getSharePointRequestDigest] Failed:', errorText);
		throw new Error(`Context info failed (${response.status}): ${errorText}`);
	}

	const payload = await response.json();
	const digest = payload?.d?.GetContextWebInformation?.FormDigestValue;
	if (!digest) throw new Error('SharePoint request digest missing');
	return digest;
}

async function uploadPhotoSPO({ siteUrl, sharePointToken, folderServerRelativePath, fileName, contentType, buffer }) {
	console.log(`[uploadPhotoSPO] ${fileName}: ${buffer.length} bytes via SharePoint REST API`);
	console.log(`[uploadPhotoSPO] folderServerRelativePath: ${folderServerRelativePath}`);
	console.log(`[uploadPhotoSPO] siteUrl: ${siteUrl}`);
	console.log(`[uploadPhotoSPO] contentType: ${contentType}`);

	const fullFolderPath = folderServerRelativePath.endsWith('/') 
		? folderServerRelativePath.slice(0, -1)
		: folderServerRelativePath;
	
	const requestDigest = await getSharePointRequestDigest(siteUrl, sharePointToken);
	console.log('[uploadPhotoSPO] Got SharePoint request digest');
	
	// Strip site path prefix since SharePoint REST API is already at that site
	const sitePath = new URL(siteUrl).pathname;
	let relativePath = fullFolderPath;
	if (relativePath.startsWith(sitePath)) {
		relativePath = relativePath.slice(sitePath.length);
		if (!relativePath.startsWith('/')) relativePath = '/' + relativePath;
	}
	
	// Encode spaces but preserve slashes
	const encodedFolderPath = relativePath.split('/').map(p => encodeURIComponent(p)).join('/');
	console.log(`[uploadPhotoSPO] Original path: ${fullFolderPath}`);
	console.log(`[uploadPhotoSPO] Relative path: ${relativePath}`);
	console.log(`[uploadPhotoSPO] encodedFolderPath: ${encodedFolderPath}`);
	
	const fileUrl = `${siteUrl}/_api/web/getfolderbyserverrelativeurl('${encodedFolderPath}')/files/addUsingPath(decodedurl='${fileName}',overwrite=true)`;
	console.log(`[uploadPhotoSPO] Upload URL: ${fileUrl}`);
	
	console.log(`[uploadPhotoSPO] Token preview: ${sharePointToken.substring(0, 50)}...`);

	const response = await fetch(fileUrl, {
		method: 'POST',
		body: buffer,
		headers: {
			Authorization: `Bearer ${sharePointToken}`,
			'Content-Type': contentType,
			'Content-Length': buffer.length,
			'X-RequestDigest': requestDigest,
		},
	});

	console.log(`[uploadPhotoSPO] Response status: ${response.status}`);
	console.log(`[uploadPhotoSPO] Response headers:`, Object.fromEntries(response.headers.entries()));

	if (!response.ok && response.status !== 200 && response.status !== 201) {
		const error = await response.text();
		console.error('[uploadPhotoSPO] SharePoint REST API upload failed:', error);
		throw new Error(`SharePoint REST API upload failed (${response.status}): ${error}`);
	}

	const resultText = await response.text();
	const origin = new URL(siteUrl).origin;
	let webUrl = `${origin}${fullFolderPath}/${fileName}`;
	
	try {
		const parser = new DOMParser();
		const xmlDoc = parser.parseFromString(resultText, "text/xml");
		const uriNode = xmlDoc.querySelector("id");
		if (uriNode) {
			const uri = uriNode.textContent;
			const nameMatch = uri.match(/decodedurl='([^']+)'/);
			if (nameMatch) {
				webUrl = `${siteUrl}${fullFolderPath}/${nameMatch[1]}`;
			}
		}
	} catch (e) {
		console.log('[uploadPhotoSPO] Could not parse response, using default webUrl');
	}
	
	console.log(`[uploadPhotoSPO] Upload successful: ${webUrl}`);

	return {
		ServerRelativeUrl: `${fullFolderPath}/${fileName}`,
		webUrl: webUrl,
	};
}

async function getSharePointToken(env) {
	const scope = 'https://graph.microsoft.com/.default';

	if (env.AZURE_KEY_VAULT_URL && env.AZURE_KEY_VAULT_CERT_NAME) {
		console.log('[getSharePointToken] Using Azure Key Vault certificate');
		return getSharePointTokenWithKeyVault(env, scope);
	}

	if (env.AZURE_CLIENT_CERTIFICATE) {
		console.log('[getSharePointToken] Using inline certificate authentication');
		return getSharePointTokenWithCert(env, scope);
	}

	if (env.AZURE_CLIENT_SECRET) {
		console.log('[getSharePointToken] Using client secret authentication');
		return getSharePointTokenWithSecret(env, scope);
	}

	throw new Error('AZURE_KEY_VAULT_URL, AZURE_CLIENT_CERTIFICATE, or AZURE_CLIENT_SECRET is required');
}

async function getUserToken(env, scope) {
	const scopeLabel = scope === 'graph' ? 'Graph' : 'SharePoint';
	console.log(`[getUserToken] Getting ${scopeLabel} user token`);
	
	if (!env.SERVICE_ACCOUNT_USERNAME || !env.SERVICE_ACCOUNT_PASSWORD) {
		throw new Error('SERVICE_ACCOUNT_USERNAME and SERVICE_ACCOUNT_PASSWORD are required for user authentication');
	}

	let tokenScope;
	if (scope === 'graph') {
		tokenScope = 'https://graph.microsoft.com/.default';
	} else {
		const hostname = new URL(env.SHAREPOINT_SITE_URL).hostname;
		tokenScope = `https://${hostname}/.default`;
	}
	
	const body = new URLSearchParams({
		client_id: env.AZURE_CLIENT_ID,
		client_secret: env.AZURE_CLIENT_SECRET || '',
		scope: `${tokenScope} offline_access`,
		username: env.SERVICE_ACCOUNT_USERNAME,
		password: env.SERVICE_ACCOUNT_PASSWORD,
		grant_type: 'password'
	});

	const res = await fetch(`https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/oauth2/v2.0/token`, {
		method: 'POST',
		headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
		body
	});

	const data = await res.json();

	if (!res.ok) {
		console.error('[getUserToken] Token failed:', data);
		throw new Error(`User token failed: ${data.error_description || data.error}`);
	}
	
	console.log(`[getUserToken] ${scopeLabel} user token obtained successfully`);
	return data.access_token;
}

async function getSharePointTokenWithKeyVault(env, scope) {
	console.log('[getSharePointToken] Fetching certificate from Key Vault...');

	const keyVaultToken = await getKeyVaultAccessToken(env);
	const certUrl = `${env.AZURE_KEY_VAULT_URL}/certificates/${env.AZURE_KEY_VAULT_CERT_NAME}/?api-version=7.0`;

	const certResponse = await fetch(certUrl, {
		headers: {
			Authorization: `Bearer ${keyVaultToken}`,
			'Content-Type': 'application/json',
		},
	});

	if (!certResponse.ok) {
		const error = await certResponse.text();
		console.error('[getSharePointToken] Key Vault certificate fetch failed:', error);
		throw new Error(`Key Vault certificate fetch failed (${certResponse.status}): ${error}`);
	}

	const certData = await certResponse.json();
	const certX5t = certData.x5t;

	if (!certX5t) {
		throw new Error('Certificate thumbprint (x5t) not found in Key Vault certificate');
	}

	console.log('[getSharePointToken] Got certificate metadata from Key Vault');

	const now = Math.floor(Date.now() / 1000);
	const header = {
		alg: 'RS256',
		typ: 'JWT',
		x5t: certX5t,
	};

	const jti = generateUUID();
	const payload = {
		aud: `https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/v2.0`,
		exp: now + 3600,
		iss: env.AZURE_CLIENT_ID,
		jti,
		nbf: now,
		sub: env.AZURE_CLIENT_ID,
	};

	const signingInput = base64UrlEncode(JSON.stringify(header)) + '.' + base64UrlEncode(JSON.stringify(payload));
	console.log('[getSharePointToken] Signing JWT with Key Vault...');

	const signature = await signWithKeyVault(env, keyVaultToken, signingInput);
	const assertion = signingInput + '.' + signature;

	console.log('[getSharePointToken] Requesting SharePoint token with Key Vault certificate assertion');

	const response = await fetch(`https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/oauth2/v2.0/token`, {
		method: 'POST',
		headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
		body: new URLSearchParams({
			grant_type: 'client_credentials',
			client_id: env.AZURE_CLIENT_ID,
			client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
			client_assertion: assertion,
			scope,
		}),
	});

	if (!response.ok) {
		const error = await response.text();
		console.error('[getSharePointToken] SharePoint token request failed:', error);
		throw new Error(`SharePoint token fetch failed (${response.status}): ${error}`);
	}

	const result = await response.json();
	console.log('[getSharePointToken] Successfully obtained SharePoint token via Key Vault');
	return result.access_token;
}

async function getKeyVaultAccessToken(env) {
	const scope = 'https://vault.azure.net/.default';

	if (env.AZURE_CLIENT_SECRET) {
		console.log('[getKeyVaultAccessToken] Using client secret for Key Vault');
		const response = await fetch(`https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/oauth2/v2.0/token`, {
			method: 'POST',
			headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
			body: new URLSearchParams({
				grant_type: 'client_credentials',
				client_id: env.AZURE_CLIENT_ID,
				client_secret: env.AZURE_CLIENT_SECRET,
				scope,
			}),
		});

		if (!response.ok) {
			const error = await response.text();
			throw new Error(`Key Vault token failed (${response.status}): ${error}`);
		}

		const result = await response.json();
		return result.access_token;
	}

	throw new Error('AZURE_CLIENT_SECRET is required for Key Vault access');
}

async function signWithKeyVault(env, accessToken, dataToSign) {
	const signUrl = `${env.AZURE_KEY_VAULT_URL}/keys/${env.AZURE_KEY_VAULT_CERT_NAME}/sign?api-version=7.0`;

	const dataBytes = new TextEncoder().encode(dataToSign);
	const hashBuffer = await crypto.subtle.digest('SHA-256', dataBytes);
	const hashArray = new Uint8Array(hashBuffer);
	const hashBase64Url = btoa(String.fromCharCode(...hashArray))
		.replace(/\+/g, '-')
		.replace(/\//g, '_')
		.replace(/=+$/, '');

	const requestBody = {
		alg: 'RS256',
		value: hashBase64Url,
	};

	const response = await fetch(signUrl, {
		method: 'POST',
		headers: {
			Authorization: `Bearer ${accessToken}`,
			'Content-Type': 'application/json',
		},
		body: JSON.stringify(requestBody),
	});

	if (!response.ok) {
		const error = await response.text();
		console.error('[signWithKeyVault] Key Vault sign operation failed:', error);
		throw new Error(`Key Vault sign failed (${response.status}): ${error}`);
	}

	const result = await response.json();
	return result.value;
}

function base64UrlDecode(str) {
	const base64 = str.replace(/-/g, '+').replace(/_/g, '/');
	const padded = base64 + '=='.slice(0, (4 - base64.length % 4) % 4);
	return Uint8Array.from(atob(padded), c => c.charCodeAt(0));
}

async function getSharePointTokenWithSecret(env, scope) {
	const response = await fetch(`https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/oauth2/v2.0/token`, {
		method: 'POST',
		headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
		body: new URLSearchParams({
			grant_type: 'client_credentials',
			client_id: env.AZURE_CLIENT_ID,
			client_secret: env.AZURE_CLIENT_SECRET,
			scope,
		}),
	});

	if (!response.ok) {
		const error = await response.text();
		console.error('[getSharePointToken] Secret auth failed:', error);
		throw new Error(`Token fetch failed (${response.status}): ${error}`);
	}

	const payload = await response.json();
	return payload.access_token;
}

async function getSharePointTokenWithCert(env, scope) {
	try {
		const now = Math.floor(Date.now() / 1000);

		const thumbprint = await getCertThumbprint(env.AZURE_CLIENT_CERTIFICATE);
		console.log('[getSharePointToken] Certificate loaded');

		const header = {
			alg: 'RS256',
			typ: 'JWT',
			x5t: thumbprint,
		};

		const jti = generateUUID();
		console.log('[getSharePointToken] Generated JWT assertion ID');

		const payload = {
			aud: `https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/v2.0`,
			exp: now + 3600,
			iss: env.AZURE_CLIENT_ID,
			jti,
			nbf: now,
			sub: env.AZURE_CLIENT_ID,
		};

		const signingInput = base64UrlEncode(JSON.stringify(header)) + '.' + base64UrlEncode(JSON.stringify(payload));
		console.log('[getSharePointToken] Signing JWT...');

		const signature = await signJwt(signingInput, env.AZURE_CLIENT_CERTIFICATE, env.AZURE_CLIENT_CERTIFICATE_PASSWORD);
		const assertion = signingInput + '.' + signature;

		console.log('[getSharePointToken] Requesting token with certificate assertion');

		const response = await fetch(`https://login.microsoftonline.com/${env.AZURE_TENANT_ID}/oauth2/v2.0/token`, {
			method: 'POST',
			headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
			body: new URLSearchParams({
				grant_type: 'client_credentials',
				client_id: env.AZURE_CLIENT_ID,
				client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
				client_assertion: assertion,
				scope,
			}),
		});

		if (!response.ok) {
			const error = await response.text();
			console.error('[getSharePointToken] Certificate auth failed:', error);
			throw new Error(`Certificate token fetch failed (${response.status}): ${error}`);
		}

		const result = await response.json();
		console.log('[getSharePointToken] Certificate auth successful, token received');
		return result.access_token;
	} catch (error) {
		console.error('[getSharePointToken] Certificate auth error:', error.message, error.stack);
		throw error;
	}
}

async function getCertThumbprint(pemCert) {
	const certBase64 = pemCert
		.replace(/-----BEGIN CERTIFICATE-----/, '')
		.replace(/-----END CERTIFICATE-----/, '')
		.replace(/\s/g, '');

	const certDer = Uint8Array.from(atob(certBase64), c => c.charCodeAt(0));

	const hashBuffer = await crypto.subtle.digest('SHA-1', certDer);
	const thumbprintBytes = new Uint8Array(hashBuffer);
	return btoa(String.fromCharCode(...thumbprintBytes));
}

function generateUUID() {
	const bytes = new Uint8Array(16);
	crypto.getRandomValues(bytes);
	bytes[6] = (bytes[6] & 0x0f) | 0x40;
	bytes[8] = (bytes[8] & 0x3f) | 0x80;
	const hex = Array.from(bytes).map(b => b.toString(16).padStart(2, '0')).join('');
	return `${hex.slice(0,8)}-${hex.slice(8,12)}-${hex.slice(12,16)}-${hex.slice(16,20)}-${hex.slice(20)}`;
}

async function signJwt(input, privateKeyPem, password) {
	let keyData;
	let keyType = 'unknown';

	if (privateKeyPem.includes('-----BEGIN')) {
		if (privateKeyPem.includes('ENCRYPTED PRIVATE KEY')) {
			console.log('[signJwt] Processing ENCRYPTED PEM private key');
			if (!password) {
				throw new Error('AZURE_CLIENT_CERTIFICATE_PASSWORD is required for encrypted private key');
			}
			keyData = await decryptPemPrivateKey(privateKeyPem, password);
			keyType = 'encrypted-pem';
		} else if (privateKeyPem.includes('PRIVATE KEY')) {
			console.log('[signJwt] Processing unencrypted PEM private key');
			keyData = decodePemPrivateKey(privateKeyPem);
			keyType = 'pem';
		} else {
			throw new Error('Unknown PEM format in private key');
		}
	} else {
		console.log('[signJwt] Processing base64-encoded PFX/PKCS12');
		if (!password) {
			throw new Error('AZURE_CLIENT_CERTIFICATE_PASSWORD is required for PFX file');
		}
		keyData = await extractKeyFromPfx(privateKeyPem, password);
		keyType = 'pfx';
	}

	console.log(`[signJwt] Key type: ${keyType}, length: ${keyData.length}`);

	try {
		const key = await crypto.subtle.importKey(
			'pkcs8',
			keyData,
			{ name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
			false,
			['sign']
		);

		const encoder = new TextEncoder();
		const signature = await crypto.subtle.sign(
			'RSASSA-PKCS1-v1_5',
			key,
			encoder.encode(input)
		);

		return base64UrlEncode(new Uint8Array(signature));
	} catch (importError) {
		console.error('[signJwt] Key import failed:', importError.message);
		console.error('[signJwt] First 20 bytes (hex):', Array.from(keyData.slice(0, 20)).map(b => b.toString(16).padStart(2, '0')).join(' '));
		throw importError;
	}
}

function decodePemPrivateKey(pem) {
	let pemContents = pem
		.replace(/-----BEGIN PRIVATE KEY-----/, '')
		.replace(/-----END PRIVATE KEY-----/, '')
		.replace(/-----BEGIN RSA PRIVATE KEY-----/, '')
		.replace(/-----END RSA PRIVATE KEY-----/, '')
		.replace(/\s/g, '');

	return Uint8Array.from(atob(pemContents), c => c.charCodeAt(0));
}

async function decryptPemPrivateKey(pem, password) {
	const pemContents = pem
		.replace(/-----BEGIN ENCRYPTED PRIVATE KEY-----/, '')
		.replace(/-----END ENCRYPTED PRIVATE KEY-----/, '')
		.replace(/\s/g, '');

	const encryptedDer = Uint8Array.from(atob(pemContents), c => c.charCodeAt(0));
	const pwdBytes = new TextEncoder().encode(password);

	const key = await crypto.subtle.importKey(
		'raw',
		await crypto.subtle.digest('SHA-256', pwdBytes),
		{ name: 'AES-CBC' },
		false,
		['decrypt']
	);

	const iv = encryptedDer.slice(0, 16);
	const ciphertext = encryptedDer.slice(16);

	const decrypted = await crypto.subtle.decrypt(
		{ name: 'AES-CBC', iv },
		key,
		ciphertext
	);

	return new Uint8Array(decrypted);
}

async function extractKeyFromPfx(pfxBase64, password) {
	console.log('[extractKeyFromPfx] Decoding PFX...');
	const pfxDer = Uint8Array.from(atob(pfxBase64), c => c.charCodeAt(0));
	console.log('[extractKeyFromPfx] PFX length:', pfxDer.length, 'bytes');

	const pwdBytes = new TextEncoder().encode(password);

	const pkcs12Info = parsePkcs12(pfxDer);
	console.log('[extractKeyFromPfx] Parsed PFX, keybags found:', pkcs12Info.keyBags.length);

	for (const bag of pkcs12Info.keyBags) {
		if (bag.encrypted) {
			try {
				const decrypted = await pkcs12Decrypt(bag.data, pwdBytes);
				if (decrypted) {
					console.log('[extractKeyFromPfx] Successfully decrypted key bag');
					return decrypted;
				}
			} catch (e) {
				console.log('[extractKeyFromPfx] Decryption failed:', e.message);
			}
		} else {
			console.log('[extractKeyFromPfx] Found unencrypted key bag');
			return bag.data;
		}
	}

	for (const bag of pkcs12Info.keyBags) {
		try {
			const decrypted = await pkcs12Decrypt(bag.data, new Uint8Array(0));
			if (decrypted) {
				console.log('[extractKeyFromPfx] Successfully decrypted with empty password');
				return decrypted;
			}
		} catch (e) {
		}
	}

	throw new Error('Failed to extract private key from PFX. Check your password.');
}

function parsePkcs12(der) {
	const result = { keyBags: [] };
	let offset = 0;

	if (der[offset] !== 0x30 || der[offset + 1] !== 0x82) {
		throw new Error('Invalid PFX structure');
	}
	offset += 4;

	const parseLength = (data, pos) => {
		let len = data[pos];
		if (len & 0x80) {
			const numBytes = len & 0x7f;
			len = 0;
			for (let i = 0; i < numBytes; i++) {
				len = (len << 8) | data[pos + 1 + i];
			}
			return { length: len, next: pos + 1 + numBytes, headerLen: 1 + numBytes };
		}
		return { length: len, next: pos + 1, headerLen: 1 };
	};

	const pfxSeqLen = parseLength(der, offset);
	const pfxEnd = offset + pfxSeqLen.headerLen + pfxSeqLen.length;
	offset = pfxSeqLen.next;

	while (offset < pfxEnd) {
		if (der[offset] !== 0x30) break;
		const seqLen = parseLength(der, offset);
		const seqEnd = offset + seqLen.headerLen + seqLen.length;
		offset = seqLen.next;

		if (offset >= seqEnd) break;

		const numSetItems = der[offset++];
		for (let i = 0; i < numSetItems && offset < seqEnd; i++) {
			if (der[offset] !== 0x30) break;
			const setSeqLen = parseLength(der, offset);
			const setEnd = offset + setSeqLen.headerLen + setSeqLen.length;
			offset = setSeqLen.next;

			while (offset < setEnd) {
				if (der[offset] !== 0x30) break;
				const itemLen = parseLength(der, offset);
				const itemEnd = offset + itemLen.headerLen + itemLen.length;
				offset = itemLen.next;

				if (offset >= itemEnd) break;

				const oidLen = der[offset++];
				const oid = der.slice(offset, offset + oidLen);
				offset += oidLen;

				const isKeyBag = oid.length >= 7 && 
					oid[oid.length - 5] === 0x2a && oid[oid.length - 4] === 0x86 && 
					oid[oid.length - 3] === 0x48 && oid[oid.length - 2] === 0x0f && oid[oid.length - 1] === 0x01;

				if (der[offset++] !== 0x04) continue;
				const octetLen = parseLength(der, offset);
				const octetEnd = offset + octetLen.headerLen + octetLen.length;
				offset = octetLen.next;

				const bagContents = der.slice(offset, octetEnd);
				offset = octetEnd;

				const isEncrypted = bagContents[0] !== 0x30;
				result.keyBags.push({ data: new Uint8Array(bagContents), encrypted: isEncrypted });
			}
			offset = setEnd;
		}
		offset = seqEnd;
	}

	return result;
}

async function pkcs12Decrypt(encryptedData, password) {
	const SALT = new Uint8Array([0x30, 0xa5, 0x83, 0x02, 0xa2, 0x01, 0x34]);
	const ITERATIONS = 100;

	const deriveKey = async (password, salt, keyLen) => {
		let key = new Uint8Array(keyLen);
		let block = new Uint8Array(salt.length + 2);
		block.set(salt);

		for (let i = 0; i < Math.ceil(keyLen / 20); i++) {
			block[salt.length] = ((i + 1) >> 8) & 0xff;
			block[salt.length + 1] = (i + 1) & 0xff;

			const combined = new Uint8Array([...block, ...password]);
			let hash = await crypto.subtle.digest('SHA-1', combined);

			for (let j = 1; j < ITERATIONS; j++) {
				hash = await crypto.subtle.digest('SHA-1', hash);
			}

			const result = new Uint8Array(hash);
			const offset = i * 20;
			const copyLen = Math.min(20, keyLen - offset);
			key.set(result.slice(0, copyLen), offset);
		}

		return key;
	};

	const key = await deriveKey(password, SALT, 32);
	const iv = await deriveKey(password, SALT, 16);

	const aesKey = await crypto.subtle.importKey(
		'raw',
		key,
		'AES-CBC',
		false,
		['decrypt']
	);

	const decrypted = await crypto.subtle.decrypt(
		{ name: 'AES-CBC', iv },
		aesKey,
		encryptedData
	);

	const result = new Uint8Array(decrypted);
	const paddingLen = result[result.length - 1];
	return result.slice(0, result.length - paddingLen);
}

function base64UrlEncode(data) {
	const bytes = typeof data === 'string' ? new TextEncoder().encode(data) : data;
	let binary = '';
	for (let i = 0; i < bytes.length; i++) {
		binary += String.fromCharCode(bytes[i]);
	}
	return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=/g, '');
}



function buildFolderName(projectTitle, submittedAt) {
	const safeTitle = String(projectTitle || 'IC Report').replace(/[^a-zA-Z0-9 _-]/g, '').trim() || 'IC Report';
	const safeDate = new Date(submittedAt);
	const datePart = Number.isNaN(safeDate.getTime()) ? new Date().toISOString().slice(0, 10) : safeDate.toISOString().slice(0, 10);
	return `${safeTitle} - ${datePart}`;
}

function sanitizeFileName(fileName) {
	return String(fileName || 'upload.bin').replace(/[^a-zA-Z0-9._-]/g, '_');
}

function uint8ToBase64(bytes, chunkSize = 0x8000) {
	let binary = '';
	for (let i = 0; i < bytes.length; i += chunkSize) {
		const chunk = bytes.subarray(i, i + chunkSize);
		binary += String.fromCharCode(...chunk);
	}
	return btoa(binary);
}

function normalizePath(pathValue) {
	const normalized = String(pathValue || '').trim().replace(/\\/g, '/').replace(/\/+/g, '/');
	if (!normalized) return '';
	return normalized.startsWith('/') ? normalized : `/${normalized}`;
}

function safeDecodePath(pathValue) {
	try {
		return decodeURIComponent(pathValue);
	} catch {
		return pathValue;
	}
}

async function buildSignedPhotoProxyUrl(request, env, webUrl) {
	if (!env.EDIT_TOKEN_SECRET) {
		return `${new URL(request.url).origin}/proxy/photo?url=${encodeURIComponent(webUrl)}`;
	}

	const expires = Date.now() + (60 * 60 * 1000); // 1 hour
	const sig = await signData(`${webUrl}:${expires}`, env.EDIT_TOKEN_SECRET);
	return `${new URL(request.url).origin}/proxy/photo?url=${encodeURIComponent(webUrl)}&expires=${expires}&sig=${sig}`;
}

// ────────────────────────────────────────────────────────────────────────────
// Confirmation email
// ────────────────────────────────────────────────────────────────────────────

async function sendConfirmationEmail(fields, env, token) {
  const isTestMode = env.TEST_MODE === "true";

  // Get VP emails based on area
  const vpMapping = await getAreaVpMapping(env, token);
  const area = fields.area;
  const normalizedReportArea = normalizeAreaForAccess(area);
  const vpInfo = Object.entries(vpMapping).find(([vpArea]) => normalizeAreaForAccess(vpArea) === normalizedReportArea)?.[1];
  const vpEmails = vpInfo ? parseMultiEmail(vpInfo.email) : [];

  console.log(`[sendConfirmationEmail] Area: ${area}, VP recipients resolved: ${vpEmails.length}`);

  const totalCoordTrip =
    (toNum(fields.ticketsCost)       || 0) +
    (toNum(fields.fuelCost)          || 0) +
    (toNum(fields.accommodationCost) || 0) +
    (toNum(fields.foodCost)          || 0);

  const dateRange = fields.projectDateFrom && fields.projectDateTo
    ? `${fields.projectDateFrom} – ${fields.projectDateTo}`
    : fields.projectDateFrom || "";

  const testimoniesHtml = (fields.testimonies || [])
    .map(t => `
      <div style="border-left:3px solid #c8a96e;padding-left:16px;margin-bottom:18px;">
        ${t.author ? `<p style="font-weight:600;color:#1a3a5c;margin-bottom:6px;">${t.author}</p>` : ""}
        <p style="white-space:pre-wrap;color:#333;">${t.text}</p>
      </div>`)
    .join("");

  // ── Test mode banner (injected at top of email body) ──────────────────────
  const testBanner = isTestMode ? `
  <div style="background:#f5a623;padding:14px 40px;border-bottom:3px solid #c8820a;">
    <p style="margin:0;font-family:Georgia,serif;font-size:14px;font-weight:bold;color:#1a1a1a;">
      ⚠ TEST MODE — This email would normally go to: ${env.EMAIL_RECIPIENT}
    </p>
  </div>` : "";

  const emailBody = `
<html><body style="font-family:Georgia,serif;color:#1a1a1a;max-width:680px;margin:0 auto;">
  ${testBanner}
  <div style="background:#1a3a5c;padding:32px 40px;">
    <h1 style="color:#fff;margin:0;font-size:22px;letter-spacing:1px;">IC PROJECT REPORT RECEIVED</h1>
    <p style="color:#a8c4e0;margin:8px 0 0;">Submitted ${new Date(fields.submittedAt).toLocaleString("en-US",{dateStyle:"long",timeStyle:"short"})}</p>
  </div>
  <div style="padding:32px 40px;background:#f9f7f4;">
    <h2 style="color:#1a3a5c;border-bottom:2px solid #c8a96e;padding-bottom:8px;">${fields.projectTitle || "IC Project Report"}</h2>
    <p style="color:#555;margin-top:-8px;margin-bottom:20px;">${fields.city || ""}${fields.country ? `, ${fields.country}` : ""}${fields.area ? ` &nbsp;·&nbsp; ${fields.area}` : ""}${dateRange ? ` &nbsp;·&nbsp; ${dateRange}` : ""}</p>
    <h3 style="color:#1a3a5c;margin-top:24px;">Introduction</h3>
    <p style="white-space:pre-wrap;">${fields.introduction}</p>
    <h3 style="color:#1a3a5c;margin-top:28px;border-bottom:1px solid #ddd;padding-bottom:6px;">Statistics</h3>
    <table style="width:100%;border-collapse:collapse;font-size:14px;">
      ${statRow("# of Churches Who Participated",         fields.churchesParticipated)}
      ${statRow("# of National Project Participants",     fields.nationalParticipants)}
      ${statRow("# of USA Participants",                  fields.usaParticipants)}
      ${statRow("# of Participants From Other Countries", fields.otherCountriesParticipants)}
      ${statRow("# of People Who Heard the Gospel",       fields.peopleHeardGospel)}
      ${statRow("# of Professions of Faith",              fields.professionsOfFaith)}
      ${statRow("# of Rededications to Christ",           fields.rededications)}
      ${statRow("# of Baptisms",                          fields.baptisms)}
      ${statRow("# of New Churches Planted",              fields.newChurchesPlanted)}
    </table>
    ${testimoniesHtml ? `<h3 style="color:#1a3a5c;margin-top:28px;">Testimonies (${fields.testimonies.length})</h3>${testimoniesHtml}` : ""}
    <h3 style="color:#1a3a5c;margin-top:28px;border-bottom:1px solid #ddd;padding-bottom:6px;">Financial Report</h3>
    <table style="width:100%;border-collapse:collapse;font-size:14px;">
      ${moneyRow("Total Funds Sent by IC",                fields.totalFundsSent, true)}
      ${moneyRow("Spent on Materials",                    fields.spentOnMaterials)}
      ${moneyRow("Coordinator Trips — Tickets",           fields.ticketsCost)}
      ${moneyRow("Coordinator Trips — Fuel",              fields.fuelCost)}
      ${moneyRow("Coordinator Trips — Accommodation",     fields.accommodationCost)}
      ${moneyRow("Coordinator Trips — Food",              fields.foodCost)}
      ${moneyRow("Coordinator Trips — Total",             totalCoordTrip.toFixed(2))}
      ${moneyRow("Financial Help to Participants",        fields.financialHelpParticipants)}
      ${statRow("# of Participants Receiving Help",       fields.numParticipantsHelp)}
      ${moneyRow("Rallies Expenses",                      fields.ralliesExpenses)}
      ${fields.ralliesDescription ? statRow("Rallies Description", fields.ralliesDescription) : ""}
      ${moneyRow("Additional Expenses",                   fields.additionalExpenses)}
      ${fields.additionalNeedDescription ? statRow("Additional Need", fields.additionalNeedDescription) : ""}
    </table>
  </div>
  <div style="padding:20px 40px;background:#1a3a5c;color:#a8c4e0;font-size:12px;">
    <p style="margin:0;">Submitted by ${fields.coordinatorName || "coordinator"} · IC Project Report System${isTestMode ? " · TEST MODE" : ""}</p>
  </div>
</body></html>`;

  // ── Routing: test mode sends only to TEST_EMAIL_RECIPIENT, no CC
  // ── In production: send to EMAIL_RECIPIENT + VP emails based on area
  const recipient = isTestMode ? env.TEST_EMAIL_RECIPIENT : env.EMAIL_RECIPIENT;
  const subject   = isTestMode
    ? `[TEST] IC Project Report: ${fields.projectTitle || "New Submission"} — ${new Date().toLocaleDateString("en-US")}`
    : `IC Project Report: ${fields.projectTitle || "New Submission"} — ${new Date().toLocaleDateString("en-US")}`;

  // Build recipient list: always include primary recipient
  const toRecipients = [{ emailAddress: { address: recipient } }];
  
  // In production mode, add VP emails based on area
  if (!isTestMode && vpEmails.length > 0) {
    for (const email of vpEmails) {
      toRecipients.push({ emailAddress: { address: email } });
    }
  }

  // Build CC list: coordinator in production mode
  const ccRecipients = [];
  if (!isTestMode && fields.coordinatorEmail) {
    ccRecipients.push({ emailAddress: { address: fields.coordinatorEmail, name: fields.coordinatorName || undefined } });
  }

  const res = await fetch(
    `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(env.EMAIL_SENDER)}/sendMail`,
    {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({
        message: {
          subject,
          body:         { contentType: "HTML", content: emailBody },
          toRecipients: toRecipients,
          ...(ccRecipients.length > 0 && { ccRecipients }),
        },
        saveToSentItems: true,
      }),
    }
  );
  if (!res.ok) throw new Error(`sendMail failed (${res.status}): ${await res.text()}`);
  return { sent: true, testMode: isTestMode, recipient, vpEmails: vpEmails.length > 0 ? vpEmails : undefined };
}

// ────────────────────────────────────────────────────────────────────────────
// Utilities
// ────────────────────────────────────────────────────────────────────────────

async function getAccessToken(env) {
  console.log('>>> GET ACCESS TOKEN: graph');
  const tenantId = env.AZURE_TENANT_ID;
  const clientId = env.AZURE_CLIENT_ID;
  const clientSecret = env.AZURE_CLIENT_SECRET;
  const graphScope = 'https://graph.microsoft.com/.default';

  console.log('>>> Token scope configured');
  return fetchTokenV2(tenantId, clientId, clientSecret, graphScope);
}

async function fetchTokenV2(tenantId, clientId, clientSecret, scope) {
  const res = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "client_credentials",
        client_id: clientId,
        client_secret: clientSecret,
        scope,
      }),
    }
  );
  if (!res.ok) throw new Error(`Token fetch failed (${res.status}): ${await res.text()}`);
  return (await res.json()).access_token;
}

async function graphFetch(url, options = {}) {
  const res = await fetch(url, options);
  if (!res.ok) throw new Error(`Graph ${res.status} at ${url}: ${await res.text().catch(() => "")}`);
  return res.json();
}

function toNum(val) {
  if (val === null || val === undefined || val === "") return null;
  const n = parseFloat(val);
  return isNaN(n) ? null : n;
}

function corsResponse(body, status, env, extraHeaders = {}) {
  return new Response(body ? JSON.stringify(body) : null, {
    status,
    headers: {
      "Access-Control-Allow-Origin":  env?.ALLOWED_ORIGIN || "*",
      "Access-Control-Allow-Methods": "GET, POST, PATCH, DELETE, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type, Authorization",
      "Content-Type": "application/json",
      ...extraHeaders,
    },
  });
}

function getClientIdentifier(request) {
	const cfIp = request.headers.get("CF-Connecting-IP");
	if (cfIp) return cfIp.trim();
	const xff = request.headers.get("X-Forwarded-For");
	if (xff) return xff.split(",")[0].trim();
	return "unknown-client";
}

async function enforceSubmissionRateLimit(request, env) {
	const clientId = getClientIdentifier(request);
	const now = Date.now();
	const minIntervalMs = Math.max(0, (parseInt(env.RATE_LIMIT_MIN_INTERVAL_SECONDS, 10) || DEFAULT_SUBMISSION_MIN_INTERVAL_SECONDS) * 1000);
	const windowMs = Math.max(60_000, (parseInt(env.RATE_LIMIT_WINDOW_SECONDS, 10) || DEFAULT_SUBMISSION_WINDOW_SECONDS) * 1000);
	const maxPerWindow = Math.max(1, parseInt(env.RATE_LIMIT_MAX_SUBMISSIONS, 10) || DEFAULT_SUBMISSION_MAX_PER_WINDOW);
	const key = `ratelimit:submit:${clientId}`;

	let state = null;

	// Prefer KV if present for cross-isolate consistency. Fall back to in-memory cache.
	if (env.SHARE_LINKS) {
		try {
			const raw = await env.SHARE_LINKS.get(key);
			state = raw ? JSON.parse(raw) : null;
		} catch (err) {
			console.warn("[rateLimit] Failed to read KV state, falling back to memory cache");
			state = _submissionRateLimitCache.get(key) || null;
		}
	} else {
		state = _submissionRateLimitCache.get(key) || null;
	}

	if (!state || typeof state !== "object") state = { lastSubmissionAt: 0, timestamps: [] };
	if (!Array.isArray(state.timestamps)) state.timestamps = [];

	state.timestamps = state.timestamps.filter(ts => (now - ts) <= windowMs);

	if (state.lastSubmissionAt && (now - state.lastSubmissionAt) < minIntervalMs) {
		const retryAfterSeconds = Math.ceil((minIntervalMs - (now - state.lastSubmissionAt)) / 1000);
		return { ok: false, retryAfterSeconds, reason: "min_interval" };
	}

	if (state.timestamps.length >= maxPerWindow) {
		const oldestTs = state.timestamps[0];
		const retryAfterSeconds = Math.ceil(((oldestTs + windowMs) - now) / 1000);
		return { ok: false, retryAfterSeconds: Math.max(retryAfterSeconds, 1), reason: "window_quota" };
	}

	state.lastSubmissionAt = now;
	state.timestamps.push(now);
	state.timestamps.sort((a, b) => a - b);

	if (env.SHARE_LINKS) {
		try {
			await env.SHARE_LINKS.put(key, JSON.stringify(state), { expirationTtl: Math.ceil(windowMs / 1000) + 3600 });
		} catch (err) {
			console.warn("[rateLimit] Failed to persist KV state, using memory cache fallback");
			_submissionRateLimitCache.set(key, state);
		}
	} else {
		_submissionRateLimitCache.set(key, state);
	}

	return { ok: true, retryAfterSeconds: 0, reason: null };
}

function statRow(label, value) {
  return `<tr style="border-bottom:1px solid #eee;">
    <td style="padding:7px 4px;color:#555;">${label}</td>
    <td style="padding:7px 4px;font-weight:600;text-align:right;">${value || "—"}</td>
  </tr>`;
}

function moneyRow(label, value, bold = false) {
  const n = parseFloat(value);
  const display = isNaN(n) ? "—" : `USD $${n.toLocaleString("en-US", { minimumFractionDigits: 2 })}`;
  return `<tr style="border-bottom:1px solid #eee;${bold ? "background:#f0ebe2;" : ""}">
    <td style="padding:7px 4px;color:#555;${bold ? "font-weight:700;" : ""}">${label}</td>
    <td style="padding:7px 4px;font-weight:${bold ? "700" : "600"};text-align:right;">${display}</td>
  </tr>`;
}

async function getAreaBudgetListIds(env, token) {
  const listName = env.AREA_BUDGETS_LIST_NAME || "AST Area Budgets";
  const headers = { Authorization: "Bearer " + token, Accept: "application/json" };
  const siteUrl = new URL(env.SHAREPOINT_SITE_URL);
  const site = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + siteUrl.hostname + ":" + siteUrl.pathname, { headers });
  const lists = await graphFetch("https://graph.microsoft.com/v1.0/sites/" + site.id + "/lists?$select=id,displayName", { headers });
  const list = (lists.value || []).find(x => x.displayName === listName);
  if (!list) throw new Error('SharePoint list "' + listName + '" not found. Create it as described in README.md.');
  return { siteId: site.id, listId: list.id };
}
async function loadAllProjectRequestItems(token, ids) {
  const all = [];
  let next = "https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items?$expand=fields&$top=200&$orderby=createdDateTime%20desc";
  while (next) {
    const page = await graphFetch(next, { headers: { Authorization: "Bearer " + token, Accept: "application/json" } });
    all.push(...(page.value || [])); next = page["@odata.nextLink"] || null;
  }
  return all.map(normalizeProjectRequest);
}
async function loadAreaBudgetItems(token, ids) {
  const all = [];
  let next = "https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items?$expand=fields&$top=200";
  while (next) {
    const page = await graphFetch(next, { headers: { Authorization: "Bearer " + token, Accept: "application/json" } });
    all.push(...(page.value || [])); next = page["@odata.nextLink"] || null;
  }
  return all;
}
function budgetNumber(value) {
  if (typeof value === "number") return Number.isFinite(value) && value >= 0 ? value : 0;
  const parsed = Number(String(value ?? "").replace(/[,$\s]/g, ""));
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : 0;
}
function projectRequestIcAmount(item) {
  const n2n = item.n2nBudget && typeof item.n2nBudget === "object" ? item.n2nBudget : {};
  const oa = item.oaBudget && typeof item.oaBudget === "object" ? item.oaBudget : {};
  const request = item.requestData && typeof item.requestData === "object" ? item.requestData : {};
  const projectType = String(item.projectType || request.projectType || "").trim().toUpperCase();
  if (projectType === "N2N" || Object.keys(n2n).length) {
    let source = Object.keys(n2n).length ? n2n : request;
    if (!(source.materials || source.materials_operationAndrew_amount !== undefined || source.retreatRow0Category !== undefined)) {
      source = source.requestData || source.n2nBudget || source.data || request || source;
    }
    if (typeof source === "string") {
      try { source = JSON.parse(source); } catch { source = {}; }
    }

    const materialRows = Array.isArray(source.materials)
      ? source.materials
      : (source.materials && typeof source.materials === "object" ? Object.values(source.materials) : []);
    const rowKeys = ["retreatRows", "visitationRows", "discipleshipRows"];
    const hasItemizedData = materialRows.length > 0 || rowKeys.some(key => Array.isArray(source[key]) && source[key].length > 0)
      || Object.keys(source).some(key => /^materials_.+_ic$/i.test(key) || /^(retreat|visitation|discipleship)Row\d+IC$/i.test(key));
    if (hasItemizedData) {
      const rows = [
        ...materialRows,
        ...(Array.isArray(source.retreatRows) ? source.retreatRows : []),
        ...(Array.isArray(source.visitationRows) ? source.visitationRows : []),
        ...(Array.isArray(source.discipleshipRows) ? source.discipleshipRows : [])
      ];
      let totalIc = rows.reduce((sum, row) => sum + budgetNumber(row?.ic), 0);
      for (const [key, value] of Object.entries(source)) {
        if (/^materials_.+_ic$/i.test(key)) totalIc += budgetNumber(value);
        const rowMatch = key.match(/^(retreat|visitation|discipleship)Row\d+IC$/i);
        if (rowMatch) totalIc += budgetNumber(value);
      }
      return totalIc;
    }

    for (const key of ["n2nICTotal", "n2nIcFunding", "totalIc", "icTotal"]) {
      if (source[key] !== undefined && source[key] !== "") return budgetNumber(source[key]);
    }
    // Legacy N2N requests stored these amounts as IC-funded costs only.
    return ["n2nTravel", "n2nMaterials", "n2nVenue", "n2nFood"]
      .reduce((sum, key) => sum + budgetNumber(source[key]), 0);
  }
  const oaSource = Object.keys(oa).length ? oa : request;
  if (["oaAndrew", "oaLaunch", "oaResults"].some(key => oaSource[key] !== undefined)) {
    return budgetNumber(oaSource.oaAndrew) + budgetNumber(oaSource.oaLaunch) + budgetNumber(oaSource.oaResults);
  }
  for (const key of ["oaTotal", "total"]) {
    if (oaSource[key] !== undefined && oaSource[key] !== "") return budgetNumber(oaSource[key]);
  }
  return 0;
}

function projectRequestBudgetYear(item) {
	for (const value of [item.startDate, item.endDate, item.createdAt]) {
		if (!value) continue;
		const date = new Date(value);
		if (!Number.isNaN(date.getTime())) return date.getUTCFullYear();
	}
	return null;
}

async function handleGetAreaBudgets(request, env, url) {
  const auth = await parseAndValidateAzureToken(request, env);
  if (auth.error) {
    // TEMPORARY: Diagnose Area Budgets access failures without logging credentials.
    console.warn("[area-budgets diagnostic] authentication rejected", { reason: auth.error });
    return corsResponse({ error: auth.error }, 401, env);
  }
  try {
    const payload = auth.payload, roles = getUserRoles(payload, env), email = getEmailFromPayload(payload);
    const hasElevatedAccess = roles.some(role => ["SuperAdmin", "ReadWrite"].includes(role));
    const hasReadOnlyAccess = roles.includes("ReadOnly");
    const groups = payload.groups || [];
    const hasGroup = groupId => Boolean(groupId && groups.some(group => String(group).toLowerCase() === String(groupId).toLowerCase()));
    const isFinalApprover = hasGroup(getFinalApprovalGroupId(env));
    const configuredReadWriteGroupMatched = hasGroup(env.READWRITE_GROUP_ID);
    const defaultReadWriteGroupMatched = hasGroup(DEFAULT_READWRITE_GROUP_ID);
    const approvalRequestId = String(url.searchParams.get("approvalRequestId") || "");
    const vpGroupId = getVpGroupId(env), isVp = hasGroup(vpGroupId);
    const vpAreas = isVp ? await getVpAreasForEmail(env, email) : [];
    // ReadOnly, ReadWrite, and SuperAdmin access takes precedence over VP scoping
    // when a user belongs to both groups. VP-only users remain limited to their mapped area.
    const canViewAllAreas = hasElevatedAccess || hasReadOnlyAccess;
    const canViewVpAreas = isVp && vpAreas.length > 0;
    // TEMPORARY: This is enough to distinguish missing/overage group claims,
    // Worker configuration drift, and an authorization-rule mismatch.
    console.info("[area-budgets diagnostic] role evaluation", {
      roles,
      groupClaimsPresent: Array.isArray(payload.groups),
      groupClaimCount: groups.length,
      groupClaimsOverage: Boolean(payload._claim_names?.groups),
      readWriteGroupConfigured: Boolean(env.READWRITE_GROUP_ID),
      configuredReadWriteGroupMatched,
      defaultReadWriteGroupMatched,
      readWriteGroupMatched: roles.includes("ReadWrite"),
      finalApprovalGroupMatched: isFinalApprover,
      vpGroupMatched: isVp,
      mappedVpAreaCount: vpAreas.length,
      approvalRequestIdProvided: Boolean(approvalRequestId),
      canViewAllAreas,
      canViewVpAreas
    });
    if (!canViewAllAreas && !canViewVpAreas && !(isFinalApprover && approvalRequestId)) {
      return corsResponse({ error: "You are not authorized to view area budgets." }, 403, env);
    }
    const year = Number(url.searchParams.get("year")) || new Date().getUTCFullYear();
    if (!Number.isInteger(year) || year < 2000 || year > 2200) return corsResponse({ error: "Choose a valid budget year." }, 400, env);
    const token = await getAccessToken(env);
    const requestIds = await getProjectRequestListIds(env, token);
    const budgetIds = await getAreaBudgetListIds(env, token);
    const [requests, budgetItems] = await Promise.all([loadAllProjectRequestItems(token, requestIds), loadAreaBudgetItems(token, budgetIds)]);
    const approvalCheckRequest = isFinalApprover && approvalRequestId
      ? requests.find(item => String(item.id) === approvalRequestId && ["Pending Final Approval", "Approved"].includes(item.status))
      : null;
    if (!canViewAllAreas && !canViewVpAreas && !approvalCheckRequest) {
      console.warn("[area-budgets diagnostic] request-scoped authorization rejected", {
        finalApprovalGroupMatched: isFinalApprover,
        approvalRequestIdProvided: Boolean(approvalRequestId),
        approvalRequestMatched: Boolean(approvalCheckRequest),
        canViewAllAreas,
        canViewVpAreas
      });
      return corsResponse({ error: "You are not authorized to view this request's area budget." }, 403, env);
    }
    const areas = canViewAllAreas
      ? Object.keys(await getAreaVpMapping(env, null))
      : (approvalCheckRequest ? [approvalCheckRequest.area] : vpAreas);
    console.info("[area-budgets diagnostic] authorized", { areaCount: areas.length, vpScoped: !canViewAllAreas && isVp });
    const allowed = new Set(areas.map(normalizeAreaForAccess));
    const budgets = {};
    for (const entry of budgetItems) {
      const f = entry.fields || {};
      if (Number(f.AnnualYear) === year && allowed.has(normalizeAreaForAccess(f.Area))) budgets[f.Area] = Number(f.BudgetAmount) || 0;
    }
    const approved = requests.filter(item => item.status === "Approved" && allowed.has(normalizeAreaForAccess(item.area)) && projectRequestBudgetYear(item) === year);
    // The selected year selects the annual area budget. Include every currently
    // approved request because the report compares today's approvals to that budget.
    const results = approved.map(item => ({ ...item, approvedAmount: projectRequestIcAmount(item) }));
    const pendingStatuses = new Set(["Pending", "Pending Final Approval"]);
    const pendingRequests = url.searchParams.get("includePending") === "true"
      ? requests
        .filter(item => pendingStatuses.has(item.status) && allowed.has(normalizeAreaForAccess(item.area)) && projectRequestBudgetYear(item) === year)
        .map(item => ({ ...item, requestedAmount: projectRequestIcAmount(item) }))
      : [];
    return corsResponse({ year, areas, budgets, requests: results, pendingRequests, isVp: !canViewAllAreas && isVp, userArea: !canViewAllAreas && isVp ? areas[0] : null, roles }, 200, env);
  } catch (err) {
    console.error("[handleGetAreaBudgets]", err.message);
    return corsResponse({ error: err.message || "Could not load area budgets." }, 500, env);
  }
}
async function handleSaveAreaBudget(request, env) {
  const auth = await parseAndValidateAzureToken(request, env);
  if (auth.error) return corsResponse({ error: auth.error }, 401, env);
  const roles = getUserRoles(auth.payload, env);
  if (!roles.some(role => ["SuperAdmin", "ReadWrite"].includes(role))) return corsResponse({ error: "Only ReadWrite users can change area budgets." }, 403, env);
  try {
    const body = await request.json(), area = String(body.area || "").trim(), year = Number(body.year), amount = Number(body.amount);
    if (!area || area.length > 200 || !Number.isInteger(year) || year < 2000 || year > 2200 || !Number.isFinite(amount) || amount < 0 || amount > 1000000000000) {
      return corsResponse({ error: "Provide a project area, valid year, and non-negative budget amount." }, 400, env);
    }
    const token = await getAccessToken(env), ids = await getAreaBudgetListIds(env, token);
    const items = await loadAreaBudgetItems(token, ids);
    const existing = items.find(x => Number(x.fields?.AnnualYear) === year && normalizeAreaForAccess(x.fields?.Area) === normalizeAreaForAccess(area));
    const fields = { Title: year + " - " + area, AnnualYear: year, Area: area, BudgetAmount: amount };
    const base = "https://graph.microsoft.com/v1.0/sites/" + ids.siteId + "/lists/" + ids.listId + "/items";
    if (existing) {
      await graphFetch(base + "/" + encodeURIComponent(existing.id) + "/fields", { method: "PATCH", headers: { Authorization: "Bearer " + token, Accept: "application/json", "Content-Type": "application/json" }, body: JSON.stringify(fields) });
    } else {
      await graphFetch(base, { method: "POST", headers: { Authorization: "Bearer " + token, Accept: "application/json", "Content-Type": "application/json" }, body: JSON.stringify({ fields }) });
    }
    return corsResponse({ ok: true, area, year, amount }, 200, env);
  } catch (err) {
    console.error("[handleSaveAreaBudget]", err.message);
    return corsResponse({ error: err.message || "Could not save area budget." }, 500, env);
  }
}
