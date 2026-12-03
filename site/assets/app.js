/* Volopay Wine & Dine: shared site code. */

// Paste the web app URL from Apps Script (Deploy > Manage deployments) here.
var API_URL = 'https://script.google.com/macros/s/AKfycbwKf9d_PaZwP-f9ellfDKHeIluQ2YO3__Ij-aFx2s-0BxJQhQjP2jRb-KcN8DMQzIEe/exec';

var WD = (function () {
  var ERRORS = {
    closed: 'Registrations are now closed. Thank you for your interest.',
    duplicate: 'This email address is already registered. Check your inbox for our confirmation email.',
    bad_email: 'Please enter a valid email address.',
    missing: 'Please fill in all required fields.',
    privacy: 'Please accept the privacy notice to continue.',
    consent: 'Please confirm that we may use your name in the invite.',
    bad_choice: 'Please choose your food and drink preference.',
    no_invites_left: 'You have used all your invites.',
    cannot_invite: 'We cannot send an invite to this address.',
    no_links: 'Please remove links or web addresses from the name and note.',
    busy: 'We are receiving a lot of requests right now. Please try again in a few minutes.',
    not_found: 'We could not find this link. Please use the link from your email.',
    network: 'We could not reach the server. Please check your connection and try again.',
    server: 'Something went wrong on our side. Please try again in a minute.'
  };

  function param(k) { return new URLSearchParams(location.search).get(k); }

  function message(res) {
    if (res && res.error && ERRORS[res.error]) return ERRORS[res.error];
    return ERRORS.server;
  }

  async function get(action, params) {
    try {
      var u = new URL(API_URL);
      u.searchParams.set('action', action);
      Object.keys(params || {}).forEach(function (k) { u.searchParams.set(k, params[k]); });
      var r = await fetch(u.toString(), { method: 'GET' });
      return await r.json();
    } catch (e) { return { ok: false, error: 'network' }; }
  }

  async function post(body) {
    try {
      // text/plain keeps this a simple request, which Apps Script accepts without a preflight.
      var r = await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) });
      return await r.json();
    } catch (e) { return { ok: false, error: 'network' }; }
  }

  function source() {
    try {
      var s = param('src');
      if (s) sessionStorage.setItem('wd_src', s.slice(0, 40));
      return sessionStorage.getItem('wd_src') || '';
    } catch (e) { return param('src') || ''; }
  }

  function initials(name) {
    return String(name || '').trim().split(/\s+/).slice(0, 2).map(function (p) { return p.charAt(0).toUpperCase(); }).join('');
  }

  function first(name) { return String(name || '').trim().split(/\s+/)[0] || ''; }

  function show(el, text, kind) {
    el.textContent = text;
    el.className = 'alert ' + (kind || 'err');
    el.hidden = false;
  }

  source();
  return { param: param, get: get, post: post, source: source, message: message, initials: initials, first: first, show: show };
})();
