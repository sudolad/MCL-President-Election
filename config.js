// Paste your Google Apps Script web app URL (ends in /exec)
const API_URL = "https://script.google.com/macros/s/AKfycbxi_HCDCNwI26SvKM_wtSrztYRMAQYNl5RMUXws8AAcxjouqzLwQFxvmbsS0hCgaMhD/exec";

async function api(action, data = {}) {
  const r = await fetch(API_URL, { method: "POST", body: JSON.stringify({ action, ...data }) });
  const j = await r.json();
  if (j.error) throw new Error(j.error);
  return j;
}
const $ = id => document.getElementById(id);
function el(tag, props = {}, ...kids) {
  const e = Object.assign(document.createElement(tag), props);
  e.append(...kids);
  return e;
}
const say = t => $("msg").textContent = t;
