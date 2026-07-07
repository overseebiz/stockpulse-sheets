/**
 * StockPulse for Google Sheets — Social.gs
 * ---------------------------------------------------------------
 * Collects social posts per ticker into the Social_Data tab.
 *   StockTwits : public JSON endpoint, no key needed; its own
 *                bull/bear tags are used as sentiment when present
 *   Reddit     : uses free Reddit "script app" credentials from
 *                API_Config when present (reliable); otherwise tries
 *                the public search.json endpoint, which Reddit may
 *                throttle for Google server IPs — hence the keys
 *   Twitter/X  : optional; requires a PAID bearer token; off by
 *                default in Settings
 */

/** Menu entry: pulls social mentions for every active ticker. */
function refreshSocialData() {
  const s = getSettings_();
  const keys = getApiKeys_();
  const watch = getWatchlist_(true);
  const seen = existingKeys_(SHEETS.SOCIAL, 9);   // Dedup Key column
  const todayStr = today_();
  const newRows = [];
  var collected = 0;

  // One Reddit token for the whole run (client-credentials OAuth)
  const redditToken = (isOn_(s['Source: Reddit']) &&
    keys['Reddit Client ID'] && keys['Reddit Client Secret'])
    ? redditToken_(keys) : null;

  watch.forEach(function (w) {
    var items = [];
    if (isOn_(s['Source: StockTwits']))
      items = items.concat(stocktwits_(w.ticker));
    if (isOn_(s['Source: Reddit']))
      items = items.concat(reddit_(w.ticker, keys, redditToken));
    if (isOn_(s['Source: Twitter/X']) && keys['Twitter Bearer Token'])
      items = items.concat(twitter_(w.ticker, keys['Twitter Bearer Token']));

    items.forEach(function (it) {
      if (seen[it.key]) return;
      seen[it.key] = 1;
      newRows.push([todayStr, w.ticker, it.source, it.text, it.author,
        it.posted, it.link, it.sentiment, it.key]);
    });
    collected += items.length;
  });

  appendRows_(SHEETS.SOCIAL, newRows);
  toast_('Social: ' + collected + ' posts checked, ' + newRows.length + ' new.');
}

/** StockTwits symbol stream, filtered to the last 24 hours. */
function stocktwits_(ticker) {
  const data = fetchJson_('https://api.stocktwits.com/api/2/streams/symbol/' +
    encodeURIComponent(ticker) + '.json');
  if (!data || !data.messages) return [];
  const cutoff = Date.now() - 86400000;
  const out = [];
  data.messages.forEach(function (m) {
    const ts = m.created_at ? new Date(m.created_at).getTime() : Date.now();
    if (ts < cutoff) return;
    // Prefer the user's own bullish/bearish tag over lexicon scoring
    var sent;
    const tag = (((m.entities || {}).sentiment || {}).basic || '')
      .toLowerCase();
    if (tag === 'bullish') sent = 0.6;
    else if (tag === 'bearish') sent = -0.6;
    else sent = sentimentScore_(m.body);
    out.push({
      source: 'StockTwits',
      text: String(m.body || '').slice(0, 250),
      author: (m.user || {}).username || '',
      posted: m.created_at || '',
      link: 'https://stocktwits.com/symbol/' + ticker,
      sentiment: sent,
      key: 'stocktwits|' + m.id,
    });
  });
  return out;
}

/** OAuth token via Reddit client-credentials (free script app). */
function redditToken_(keys) {
  try {
    const res = UrlFetchApp.fetch('https://www.reddit.com/api/v1/access_token', {
      method: 'post',
      payload: { grant_type: 'client_credentials' },
      headers: {
        Authorization: 'Basic ' + Utilities.base64Encode(
          keys['Reddit Client ID'] + ':' + keys['Reddit Client Secret']),
        'User-Agent': keys['Reddit User Agent'] || UA,
      },
      muteHttpExceptions: true,
    });
    const data = JSON.parse(res.getContentText());
    return data.access_token || null;
  } catch (e) {
    Logger.log('Reddit token failed: ' + e);
    return null;
  }
}

/** Reddit search across the configured subreddits, last day. */
function reddit_(ticker, keys, token) {
  const subs = (keys['Reddit Subreddits'] ||
    'wallstreetbets,stocks,investing,StockMarket,options')
    .split(',').map(function (x) { return x.trim(); })
    .filter(String).join('+');
  const q = encodeURIComponent('"' + ticker + '" OR "$' + ticker + '"');
  const path = '/r/' + subs + '/search.json?q=' + q +
    '&restrict_sr=1&sort=new&t=day&limit=100&raw_json=1';

  var data = null;
  if (token) {
    data = fetchJson_('https://oauth.reddit.com' + path.replace('.json', ''), {
      headers: { Authorization: 'Bearer ' + token,
        'User-Agent': keys['Reddit User Agent'] || UA },
    });
  }
  if (!data) data = fetchJson_('https://www.reddit.com' + path); // fallback

  if (!data || !data.data || !data.data.children) return [];
  return data.data.children.map(function (c) {
    const p = c.data || {};
    const text = (p.title || '') + ' ' +
      String(p.selftext || '').slice(0, 200);
    return {
      source: 'Reddit r/' + (p.subreddit || ''),
      text: String(p.title || '').slice(0, 250),
      author: p.author || '',
      posted: p.created_utc
        ? new Date(p.created_utc * 1000).toUTCString() : '',
      link: 'https://www.reddit.com' + (p.permalink || ''),
      sentiment: sentimentScore_(text),
      key: 'reddit|' + (p.id || hash_(p.permalink || p.title || ticker)),
    };
  });
}

/** Optional: X API v2 recent search (paid tier required). */
function twitter_(ticker, bearer) {
  const data = fetchJson_(
    'https://api.twitter.com/2/tweets/search/recent?max_results=100' +
    '&tweet.fields=created_at' +
    '&query=' + encodeURIComponent('($' + ticker + ' OR #' + ticker +
      ') -is:retweet lang:en'),
    { headers: { Authorization: 'Bearer ' + bearer } });
  if (!data || !data.data) return [];
  return data.data.map(function (tw) {
    return {
      source: 'X/Twitter',
      text: String(tw.text || '').slice(0, 250),
      author: tw.author_id || '',
      posted: tw.created_at || '',
      link: 'https://x.com/i/web/status/' + tw.id,
      sentiment: sentimentScore_(tw.text),
      key: 'twitter|' + tw.id,
    };
  });
}
