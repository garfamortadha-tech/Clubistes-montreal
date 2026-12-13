/**
 * Clubistes Montréal: automatic updates with your approval.
 * Standings, next match and news are fetched every morning into "review" tabs.
 * You get one email, you check, you click "Approve", and only then the website changes.
 *
 * SETUP: 1) fill the SETTINGS  2) run setup()  3) run findIds(), paste the ids  4) run installDaily()
 */

// ===== SETTINGS =====
const API_KEY   = 'PASTE_YOUR_API_FOOTBALL_KEY_HERE';  // from api-football.com (keep this script private)
const EMAIL     = '';                                    // who gets the review email. Empty = the Google account that owns this script
const SEASON    = 2026;                                  // season start year, as the data service names it
const LEAGUE_ID = 0;   // Tunisian Ligue 1   (run findIds)
const CAF_ID    = 0;   // CAF Champions League (run findIds)
const TEAM_ID   = 0;   // Club Africain        (run findIds)
const TEAM_NAME = 'Club Africain';
const NEWS_QUERY = '"Club Africain"';                    // what to look for in the news
// =====================

const TZ = 'America/Toronto';
const API = 'https://v3.football.api-sports.io/';
const HAS_KEY = () => API_KEY && API_KEY.indexOf('PASTE_') !== 0;   // without a key the data-service steps are skipped
const TO_ = () => (EMAIL && EMAIL.indexOf('@') > 0 && EMAIL.indexOf('example.com') < 0) ? EMAIL : Session.getEffectiveUser().getEmail();
const H_STAND = ['Table','Rank','Team','Played','Points','Date','Note FR','Note EN'];
const H_MATCH = ['Date','Time','Opponent','Competition','Where FR','Where EN'];
const H_NEWS  = ['Date','Title FR','Title EN','Text FR','Text EN','Link'];
const TABS = {
  standings: ['Standings', 'Review standings', H_STAND],
  match:     ['NextMatch', 'Review match',     H_MATCH],
  news:      ['News',      'Review news',      H_NEWS]
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(k => {
    const [live, review, head] = TABS[k];
    [live, review].forEach(name => {
      const sh = ss.getSheetByName(name) || ss.insertSheet(name);
      if (sh.getLastRow() === 0) sh.appendRow(head);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
      sh.getRange(1, 1, 500, head.length).setNumberFormat('@'); // plain text, so dates and times stay as typed
    });
  });
  const old = ss.getSheetByName('To review');
  if (old) old.setName('Review standings');
}

// ---------- data service ----------
let apiErrors_ = [];
function api_(path) {
  const r = UrlFetchApp.fetch(API + path, {headers: {'x-apisports-key': API_KEY}, muteHttpExceptions: true});
  const j = JSON.parse(r.getContentText());
  const e = j.errors;
  if (e && (Array.isArray(e) ? e.length : Object.keys(e).length)) apiErrors_.push(path + ' -> ' + JSON.stringify(e));
  return j;
}

// Run once. Read the answer in the "Execution log". Paste the ids in SETTINGS.
function findIds() {
  Logger.log(JSON.stringify(api_('leagues?search=Ligue 1&country=Tunisia').response.map(x => [x.league.id, x.league.name])));
  Logger.log(JSON.stringify(api_('leagues?search=Champions League&country=World').response.map(x => [x.league.id, x.league.name])));
  Logger.log(JSON.stringify(api_('teams?search=Club Africain').response.map(x => [x.team.id, x.team.name, x.team.country])));
  Logger.log(apiErrors_.join('\n') || 'No errors from the data service.');
}

function getRows_(name, width) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  return sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues().map(r => r.map(c => c instanceof Date ? Utilities.formatDate(c, TZ, 'yyyy-MM-dd') : String(c))) : [];
}
function putRows_(name, head, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  sh.clearContents();
  sh.getRange(1, 1, 500, head.length).setNumberFormat('@');
  sh.appendRow(head);
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
}

// ---------- standings ----------
function standingsRows_(leagueId, key) {
  if (!leagueId || !HAS_KEY()) return [];
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const res = api_('standings?league=' + leagueId + '&season=' + SEASON).response;
  if (!res || !res.length) return [];
  const groups = res[0].league.standings;
  const table = groups.filter(g => g.some(t => t.team.name.indexOf(TEAM_NAME) > -1))[0] || groups[0];
  return table.map(t => [key, t.rank, t.team.name, t.all.played, t.points, today, 'Classement à jour', 'Latest standings'].map(String));
}

// ---------- next match ----------
function nextMatchRow_() {
  if (!TEAM_ID || !HAS_KEY()) return null;
  const res = api_('fixtures?team=' + TEAM_ID + '&next=5').response;
  if (!res || !res.length) return null;
  res.sort((a, b) => new Date(a.fixture.date) - new Date(b.fixture.date));
  const f = res[0], when = new Date(f.fixture.date);
  const home = f.teams.home.name.indexOf(TEAM_NAME) > -1;
  const live = getRows_(TABS.match[0], H_MATCH.length)[0] || ['', '', '', '', '', ''];
  return [
    Utilities.formatDate(when, TZ, 'yyyy-MM-dd'),
    Utilities.formatDate(when, TZ, 'HH:mm'),            // already converted to Montréal time
    home ? f.teams.away.name : f.teams.home.name,
    f.league.name,
    live[4], live[5]                                    // "where to watch" stays whatever you typed
  ];
}

// ---------- news (headlines and links only) ----------
function newsRows_() {
  const url = 'https://news.google.com/rss/search?q=' + encodeURIComponent(NEWS_QUERY) + '&hl=fr&gl=CA&ceid=CA:fr';
  const xml = XmlService.parse(UrlFetchApp.fetch(url, {muteHttpExceptions: true}).getContentText());
  const channel = xml.getRootElement().getChild('channel');
  if (!channel) return [];
  const items = channel.getChildren('item').slice(0, 8);
  const known = {};
  getRows_(TABS.news[0], H_NEWS.length).forEach(r => known[r[5]] = 1);
  getRows_(TABS.news[1], H_NEWS.length).forEach(r => known[r[5]] = 1);   // already waiting for review
  const out = [];
  items.forEach(it => {
    const link = it.getChildText('link');
    if (known[link]) return;
    let title = it.getChildText('title') || '', source = it.getChild('source') ? it.getChildText('source') : '';
    if (source && title.endsWith(' - ' + source)) title = title.slice(0, -(source.length + 3));
    const d = new Date(it.getChildText('pubDate'));
    out.push([Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), title, title, source, source, link]);
  });
  return out.slice(0, 5);
}

// ---------- daily job ----------
function fetchForReview() {
  apiErrors_ = [];
  const changes = [];
  const sig = rows => rows.map(r => r.join('|')).join(';');

  let st = standingsRows_(LEAGUE_ID, 'league').concat(standingsRows_(CAF_ID, 'caf'));
  if (st.length) {
    const strip = rows => rows.map(r => r.slice(0, 5));
    if (sig(strip(st)) !== sig(strip(getRows_(TABS.standings[0], 8)))) {
      putRows_(TABS.standings[1], H_STAND, st); changes.push('Standings');
    }
  }
  const m = nextMatchRow_();
  if (m) {
    const cur = getRows_(TABS.match[0], 6)[0];
    if (!cur || sig([m.slice(0, 4)]) !== sig([cur.slice(0, 4)])) {
      putRows_(TABS.match[1], H_MATCH, [m]); changes.push('Next match');
    }
  }
  try {
    const n = newsRows_();
    if (n.length) {
      const waiting = getRows_(TABS.news[1], H_NEWS.length);          // keep rows you already edited
      putRows_(TABS.news[1], H_NEWS, n.concat(waiting).slice(0, 15)); changes.push('News');
    }
  } catch (e) { apiErrors_.push('news: ' + e); }

  if (changes.length || apiErrors_.length) {
    MailApp.sendEmail(TO_(), 'Clubistes Montréal: ' + (changes.length ? 'new items to review' : 'a problem to check'),
      (changes.length ? 'New: ' + changes.join(', ') + '.\n\nOpen the sheet, look at the "Review ..." tabs, fix anything you want '
        + '(for example translate a news title), then use the menu Clubistes > Approve.\nNothing is on the website until you do.\n\n' : '')
      + (apiErrors_.length ? 'Problems:\n' + apiErrors_.join('\n') + '\n\n' : '')
      + SpreadsheetApp.getActive().getUrl());
  }
}

// ---------- approval ----------
function approve_(k) {
  const [live, review, head] = TABS[k];
  const rows = getRows_(review, head.length);
  if (!rows.length) return false;
  if (k === 'news') {                       // news adds to the top of what is already live
    const seen = {}, merged = rows.concat(getRows_(live, head.length)).filter(r => r[5] && !seen[r[5]] ? (seen[r[5]] = 1) : !r[5]);
    putRows_(live, head, merged.slice(0, 30));
  } else putRows_(live, head, rows);
  putRows_(review, head, []);               // empty the review tab so it is not approved twice
  return true;
}
function approveStandings() { alert_(approve_('standings')); }
function approveMatch()     { alert_(approve_('match')); }
function approveNews()      { alert_(approve_('news')); }
function approveAll()       { alert_(['standings', 'match', 'news'].map(approve_).some(Boolean)); }
function alert_(ok) {
  SpreadsheetApp.getUi().alert(ok ? 'Published. The website shows it within a few minutes.' : 'Nothing waiting for approval.');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Clubistes')
    .addItem('Approve all', 'approveAll').addSeparator()
    .addItem('Approve standings', 'approveStandings')
    .addItem('Approve next match', 'approveMatch')
    .addItem('Approve news', 'approveNews').addToUi();
}

function installDaily() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('fetchForReview').timeBased().everyDays(1).atHour(9).create();
}
