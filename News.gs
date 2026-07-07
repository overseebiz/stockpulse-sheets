/**
 * StockPulse for Google Sheets — News.gs
 * ---------------------------------------------------------------
 * Collects recent headlines per ticker and appends NEW ones to the
 * News_Data tab. Duplicates are dropped two ways:
 *   1. by source URL ("Dedup Key" column) — the same article seen by
 *      a later scan is skipped
 *   2. by normalized title within the same run — the same story
 *      syndicated to five outlets counts once
 *
 * CNBC, MarketWatch, Bloomberg, Seeking Alpha etc. arrive through
 * Google News aggregation rather than site scraping (their terms of
 * service generally prohibit direct scraping).
 */

/** Menu entry: pulls news for every active ticker. */
function refreshNewsData() {
  const s = getSettings_();
  const keys = getApiKeys_();
  const watch = getWatchlist_(true);
  const seen = existingKeys_(SHEETS.NEWS, 8);   // Dedup Key column
  const todayStr = today_();
  const newRows = [];
  var collected = 0;

  watch.forEach(function (w) {
    var items = [];
    if (isOn_(s['Source: Google News']))
      items = items.concat(googleNewsRss_(w.ticker, w.name));
    if (isOn_(s['Source: Yahoo Finance RSS']))
      items = items.concat(yahooRss_(w.ticker));
    if (isOn_(s['Source: Finnhub News']) && keys['Finnhub API Key'])
      items = items.concat(finnhubNews_(w.ticker, keys['Finnhub API Key']));
    if (isOn_(s['Source: YouTube']) && keys['YouTube API Key'])
      items = items.concat(youtubeNews_(w.ticker, w.name,
        keys['YouTube API Key']));

    // In-run title dedupe across sources
    const titleSeen = {};
    items.forEach(function (it) {
      const tk = normKey_(it.title);
      if (!it.title || titleSeen[tk] || seen[it.key]) return;
      titleSeen[tk] = 1;
      seen[it.key] = 1;
      newRows.push([todayStr, w.ticker, it.title, it.source, it.published,
        it.link, sentimentScore_(it.title), it.key]);
    });
    collected += items.length;
  });

  appendRows_(SHEETS.NEWS, newRows);
  toast_('News: ' + collected + ' items checked, ' + newRows.length + ' new.');
}

/** Google News RSS search (keyless): last 24h, up to 40 items. */
function googleNewsRss_(ticker, company) {
  const q = encodeURIComponent('"' + ticker + '" stock ' + (company || ''));
  const xml = fetchText_('https://news.google.com/rss/search?q=' + q +
    '+when:1d&hl=en-US&gl=US&ceid=US:en');
  return parseRss_(xml, 'Google News', 40, ticker);
}

/** Yahoo Finance per-ticker headline RSS (keyless). */
function yahooRss_(ticker) {
  const xml = fetchText_(
    'https://feeds.finance.yahoo.com/rss/2.0/headline?s=' +
    encodeURIComponent(ticker) + '&region=US&lang=en-US');
  return parseRss_(xml, 'Yahoo Finance', 25, ticker);
}

/** Shared RSS parser -> [{title, link, source, published, key}]. */
function parseRss_(xml, defaultSource, limit, ticker) {
  if (!xml) return [];
  try {
    const root = XmlService.parse(xml).getRootElement();
    const channel = root.getChild('channel');
    if (!channel) return [];
    return channel.getChildren('item').slice(0, limit).map(function (it) {
      const link = it.getChildText('link') || '';
      const src = it.getChild('source');
      return {
        title: (it.getChildText('title') || '').slice(0, 300),
        link: link,
        source: src ? src.getText() : defaultSource,
        published: it.getChildText('pubDate') || '',
        key: 'news|' + (link ? hash_(link) : hash_(ticker +
          (it.getChildText('title') || ''))),
      };
    });
  } catch (e) {
    Logger.log('RSS parse failed (' + defaultSource + '): ' + e);
    return [];
  }
}

/** Finnhub curated company news for the last day (free key). */
function finnhubNews_(ticker, key) {
  const from = Utilities.formatDate(new Date(Date.now() - 86400000),
    'UTC', 'yyyy-MM-dd');
  const to = Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd');
  const data = fetchJson_('https://finnhub.io/api/v1/company-news?symbol=' +
    encodeURIComponent(ticker) + '&from=' + from + '&to=' + to +
    '&token=' + key);
  if (!data || !data.length) return [];
  return data.slice(0, 40).map(function (a) {
    return {
      title: String(a.headline || '').slice(0, 300),
      link: a.url || '',
      source: a.source || 'Finnhub',
      published: a.datetime
        ? new Date(a.datetime * 1000).toUTCString() : '',
      key: 'finnhub|' + (a.id || hash_(a.url || a.headline || ticker)),
    };
  });
}

/** Optional: YouTube finance-channel coverage (Data API v3 key). */
function youtubeNews_(ticker, company, key) {
  const after = Utilities.formatDate(new Date(Date.now() - 86400000),
    'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
  const data = fetchJson_(
    'https://www.googleapis.com/youtube/v3/search?part=snippet&type=video' +
    '&maxResults=20&relevanceLanguage=en&publishedAfter=' + after +
    '&q=' + encodeURIComponent(ticker + ' stock ' + (company || '')) +
    '&key=' + key);
  if (!data || !data.items) return [];
  return data.items.map(function (it) {
    const id = (it.id || {}).videoId || '';
    const sn = it.snippet || {};
    return {
      title: String(sn.title || '').slice(0, 300),
      link: id ? 'https://www.youtube.com/watch?v=' + id : '',
      source: 'YouTube: ' + (sn.channelTitle || ''),
      published: sn.publishedAt || '',
      key: 'youtube|' + (id || hash_(sn.title || ticker)),
    };
  });
}

/** Short stable hash for URLs/titles (dedup keys). */
function hash_(s) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_1, String(s));
  var out = '';
  for (var i = 0; i < 10; i++) {
    out += ('0' + ((bytes[i] + 256) % 256).toString(16)).slice(-2);
  }
  return out;
}
