// Backend. Paste into Extensions > Apps Script of a new Google Sheet.
const HEAD = { Candidates: ["id","name","post"], Voters: ["code","name","voted"], Votes: ["choices"] };
const props = () => PropertiesService.getScriptProperties();

function sheet(n) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(n);
  if (!s) { s = ss.insertSheet(n); s.appendRow(HEAD[n]); }
  return s;
}
const read = n => sheet(n).getDataRange().getValues().slice(1);
function write(n, rows) {
  const s = sheet(n); s.clearContents();
  const all = [HEAD[n], ...rows];
  s.getRange(1, 1, all.length, HEAD[n].length).setValues(all);
}
const settings = () => Object.assign({ title: "Panel election", end: 0, open: false },
  JSON.parse(props().getProperty("settings") || "{}"));
const isOpen = s => s.open && (!s.end || Date.now() < s.end);
const clean = t => String(t || "").trim().replace(/^[=+\-@]+/, "").slice(0, 80);
const newId = p => p + Utilities.getUuid().slice(0, 8).toUpperCase();
const fail = m => { throw new Error(m); };

function doPost(e) {
  const lock = LockService.getScriptLock();
  let out;
  try { lock.waitLock(30000); out = handle(JSON.parse(e.postData.contents)); SpreadsheetApp.flush(); }
  catch (err) { out = { error: err.message }; }
  finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(q) {
  const s = settings();
  if (q.action === "status") return { title: s.title, end: s.end, open: isOpen(s) };
  if (q.action === "ballot" || q.action === "vote") {
    if (!isOpen(s)) fail("Voting is closed.");
    const voters = read("Voters"), v = voters.find(r => r[0] === q.code);
    if (!v) fail("That code isn't recognised. Check it and try again.");
    if (v[2]) fail("This code has already been used.");
    const cands = read("Candidates");
    if (q.action === "ballot") return { name: v[1], candidates: cands.map(r => ({ id: r[0], name: r[1], post: r[2] })) };
    const c = [...new Set(q.choices)];
    if (!c.length || !c.every(id => cands.some(r => r[0] === id)) ||
        new Set(c.map(id => cands.find(r => r[0] === id)[2])).size !== c.length) fail("Invalid ballot. Reload and try again.");
    const votes = read("Votes");
    votes.splice(Math.floor(Math.random() * (votes.length + 1)), 0, [c.join(",")]); // random order keeps ballots anonymous
    v[2] = "yes";
    write("Votes", votes); write("Voters", voters);
    return { ok: true };
  }
  const key = props().getProperty("ADMIN_KEY");
  if (!key || q.key !== key) { Utilities.sleep(1500); fail("Wrong admin password."); }
  if (q.action === "settings") {
    Object.assign(s, { title: clean(q.title) || s.title, end: Number(q.end) || 0 });
  }
  if (q.action === "toggle") {
    if (q.open && s.end && s.end < Date.now()) fail("The closing time has passed. Change it and save first.");
    s.open = !!q.open;
  }
  props().setProperty("settings", JSON.stringify(s));
  if (q.action === "addCandidate" && clean(q.name) && clean(q.post)) sheet("Candidates").appendRow([newId("C-"), clean(q.name), clean(q.post)]);
  if (q.action === "addVoter" && clean(q.name)) sheet("Voters").appendRow([newId("V-"), clean(q.name), ""]);
  if (q.action === "removeCandidate") write("Candidates", read("Candidates").filter(r => r[0] !== q.id));
  if (q.action === "removeVoter") write("Voters", read("Voters").filter(r => r[0] !== q.id || r[2]));
  if (q.action === "reset") { write("Votes", []); write("Voters", read("Voters").map(r => [r[0], r[1], ""])); }
  const all = read("Votes").flatMap(r => String(r[0]).split(","));
  return {
    settings: Object.assign(s, { open: isOpen(s) }),
    candidates: read("Candidates").map(r => ({ id: r[0], name: r[1], post: String(r[2]), votes: all.filter(x => x === r[0]).length })),
    voters: read("Voters").map(r => ({ code: r[0], name: r[1], voted: !!r[2] }))
  };
}
