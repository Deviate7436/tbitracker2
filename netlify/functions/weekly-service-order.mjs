// Weekly service-order email: Tuesdays 10:00 AM America/New_York.
// Netlify cron runs in UTC, so it fires at 14:00 and 15:00 UTC and skips the
// slot that is not 10 AM in New York (handles EST/EDT). A manual "Run now"
// from the Netlify dashboard at any other hour still sends.
import { buildServiceOrderDocument, fetchTorahReaders, Packer, longServiceDate } from "../../src/serviceOrder.js";

export const config = { schedule: "0 14,15 * * 2" };

const SUPA_URL = "https://ldhhghraxtmkwhuwidiq.supabase.co";
const SUPA_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImxkaGhnaHJheHRta3dodXdpZGlxIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzgxMTI2OTgsImV4cCI6MjA5MzY4ODY5OH0.Pm7Rv7_Q9Vm6Pscwb5Yffr0swBlmttzt4V59WfL1KUQ"; // same public anon key as the app
const TO = "cantorchilds@tbiport.org";
const FROM = "TBI Progress Tracker <assignments@tbiprogresstracker.org>";

async function sb(path){
  const res = await fetch(`${SUPA_URL}/rest/v1/${path}`, { headers: { apikey: SUPA_KEY, Authorization: `Bearer ${SUPA_KEY}` } });
  if (!res.ok) throw new Error(`Supabase ${path}: ${res.status} ${await res.text()}`);
  return res.json();
}
function nyParts(d = new Date()){
  const f = new Intl.DateTimeFormat("en-US", { timeZone: "America/New_York", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", hourCycle: "h23", weekday: "short" });
  const p = Object.fromEntries(f.formatToParts(d).map(x => [x.type, x.value]));
  return { iso: `${p.year}-${p.month}-${p.day}`, hour: Number(p.hour), weekday: p.weekday };
}
function comingSaturday(iso){
  const [y, m, d] = iso.split("-").map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() + ((6 - dt.getUTCDay() + 7) % 7));
  return dt.toISOString().slice(0, 10);
}

export default async () => {
  const now = new Date();
  const ny = nyParts(now);
  const utcH = now.getUTCHours();
  if ((utcH === 14 && ny.hour === 9) || (utcH === 15 && ny.hour === 11)) {
    return new Response("Skipped: other DST slot");
  }
  const sat = comingSaturday(ny.iso);
  const learners = (await sb(`learners?select=*&archived=is.false&date_of_service=eq.${sat}`))
    .filter(l => (l.category || "bnei_mitzvah") !== "rs_learner");
  if (!learners.length) return new Response(`No B'nei Mitzvah on ${sat}`);

  const readers = await fetchTorahReaders(sat);
  const results = [];
  for (const learner of learners) {
    try {
      const prayers = await sb(`prayers?learner_id=eq.${encodeURIComponent(learner.id)}&select=*`);
      const { doc, fileName } = buildServiceOrderDocument(learner, prayers, readers);
      const buf = await Packer.toBuffer(doc);
      const res = await fetch("https://api.resend.com/emails", {
        method: "POST",
        headers: { Authorization: "Bearer " + process.env.RESEND_API_KEY, "Content-Type": "application/json" },
        body: JSON.stringify({
          from: FROM,
          to: [TO],
          subject: `${learner.name} ${longServiceDate(sat)}`,
          text: " ",
          attachments: [{ filename: fileName, content: Buffer.from(buf).toString("base64") }],
        }),
      });
      results.push(`${learner.name}: ${res.ok ? "sent" : "failed " + res.status + " " + (await res.text())}`);
    } catch (e) {
      results.push(`${learner.name}: error ${e.message}`);
    }
  }
  console.log(results.join("\n"));
  return new Response(results.join("\n"));
};
