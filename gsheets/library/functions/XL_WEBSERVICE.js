// @requires: core
// @excel: WEBSERVICE
// @source: microsoft-docs

/**
 * Excel WEBSERVICE(url): the body of an HTTP(S) GET, as text.
 *
 * Errors follow Microsoft's documentation: #VALUE! when no data comes back (a failed
 * request or a non-2xx status), for a URL over 2048 characters, for protocols other than
 * http/https, and for a result over 32767 characters. A URL without a scheme is fetched
 * over http, as desktop Excel does (webservice_oracle.py). The request runs on Google's
 * servers through UrlFetchApp, under the Sheet owner's URL Fetch quota.
 *
 * XL_WEBSERVICE, not WEBSERVICE: Sheets reserves that name ("not fully supported in
 * Sheets", #NAME?) and a built-in always wins, so the translator renames the calls.
 *
 * @param {string} url
 * @return The response body
 * @customfunction
 */
function XL_WEBSERVICE(url) {
  var u = text_(url).trim();
  if (u === "") xlErr_("#VALUE!", "empty URL");
  if (!/^[a-z][a-z0-9+.-]*:\/\//i.test(u)) u = "http://" + u; // Excel fetches "example.com" too
  if (!/^https?:\/\//i.test(u)) xlErr_("#VALUE!", "only http and https URLs are supported");
  if (u.length > 2048) xlErr_("#VALUE!", "URL longer than 2048 characters");
  var res;
  try {
    res = UrlFetchApp.fetch(u, { muteHttpExceptions: true, followRedirects: true });
  } catch (e) {
    xlErr_("#VALUE!", String(e && e.message || e));
  }
  var status = res.getResponseCode();
  if (status < 200 || status > 299) xlErr_("#VALUE!", "HTTP " + status);
  var body = res.getContentText();
  if (body.length > 32767) xlErr_("#VALUE!", "response longer than 32767 characters");
  return body;
}
