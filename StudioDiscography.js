const STUDIO_DISCOGRAPHY_SHEET = 'Discografía de estudio';
const STUDIO_DISCOGRAPHY_HEADERS = ['Artista', 'Título', 'Año Lanzamiento', 'Alias en Vinilos', 'Fuente'];
const NON_STUDIO_FORMATS = new Set(['single', 'maxi single', 'ep', 'compilation', 'compilacion', 'compilado', 'live', 'en vivo']);
const STUDIO_EDITION_LABEL = /^(?:remaster(?:ed)?(?: \d{4})?|\d{4} (?:remaster(?:ed)?|remix)|(?:deluxe|expanded|limited|special|\d+(?:st|nd|rd|th) anniversary) edition)$/;

const STUDIO_DISCOGRAPHY_SEED = [
  {
    artist: 'ABBA',
    source: 'https://abbasite.com/discography/',
    albums: [
      ['Ring Ring', 1973], ['Waterloo', 1974], ['ABBA', 1975], ['Arrival', 1976],
      ['ABBA - The Album', 1977, 'The Album'], ['Voulez-Vous', 1979],
      ['Super Trouper', 1980], ['The Visitors', 1981], ['Voyage', 2021],
    ],
  },
  {
    artist: 'Dire Straits',
    source: 'https://www.direstraits.com/discography/',
    albums: [
      ['Dire Straits', 1978], ['Communiqué', 1979], ['Making Movies', 1980],
      ['Love over Gold', 1982], ['Brothers in Arms', 1985], ['On Every Street', 1991],
    ],
  },
  {
    artist: 'Soda Stereo',
    source: 'https://www.fundacionkonex.org/b294-soda-stereo',
    albums: [
      ['Soda Stereo', 1984], ['Nada personal', 1985], ['Signos', 1986], ['Doble vida', 1988],
      ['Canción animal', 1990], ['Dynamo', 1992], ['Sueño Stereo', 1995],
    ],
  },
];

function studioDiscographySeedRows_() {
  return STUDIO_DISCOGRAPHY_SEED.flatMap(({ artist, source, albums }) =>
    albums.map(([title, year, aliases = '']) => [artist, title, year, aliases, source])
  );
}

function setupStudioDiscography() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    ensureStudioDiscographySheet_(ss);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function ensureStudioDiscographySheet_(ss) {
  const sheet = ss.getSheetByName(STUDIO_DISCOGRAPHY_SHEET) || ss.insertSheet(STUDIO_DISCOGRAPHY_SHEET);
  if (!sheet.getLastRow()) {
    const rows = [STUDIO_DISCOGRAPHY_HEADERS, ...studioDiscographySeedRows_()];
    sheet.getRange(1, 1, rows.length, STUDIO_DISCOGRAPHY_HEADERS.length).setValues(rows);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getStudioDiscographies_(ss) {
  const sheet = ss.getSheetByName(STUDIO_DISCOGRAPHY_SHEET);
  if (!sheet) return indexStudioDiscographies_(studioDiscographySeedRows_());

  const [firstRow, ...rows] = sheet.getDataRange().getValues();
  const headers = (firstRow || []).map(value => String(value).trim());
  const columns = STUDIO_DISCOGRAPHY_HEADERS.map(header => headers.indexOf(header));
  if (columns[0] === -1 || columns[1] === -1) return new Map();

  return indexStudioDiscographies_(rows.map(row => columns.map(index => row[index])));
}

function indexStudioDiscographies_(rows) {
  const discographies = new Map();
  for (const [artist, rawTitle, rawYear, rawAliases, rawSource] of rows) {
    const artistKey = normalizeArtistKey_(String(artist || ''));
    const title = String(rawTitle || '').trim();
    const baseTitleKey = studioTitleKey_(withoutStudioEdition_(title));
    if (!artistKey || !baseTitleKey) continue;

    const year = Number(rawYear) || null;
    const id = JSON.stringify([baseTitleKey, year]);
    const albums = discographies.get(artistKey) || new Map();
    const album = albums.get(id) || { title, year, titles: new Set(), titleVariants: new Set(), sources: new Set() };
    if (studioTitleKey_(title) === baseTitleKey && studioTitleKey_(album.title) !== baseTitleKey) {
      album.title = title;
    }
    for (const name of [title, ...String(rawAliases || '').split('|')]) {
      const titleKey = studioTitleKey_(name);
      if (!titleKey) continue;
      album.titles.add(titleKey);
      const variant = studioTitleVariantKey_(name);
      if (variant) album.titleVariants.add(variant);
    }
    const source = String(rawSource || '').trim();
    if (/^https?:\/\/\S+$/i.test(source)) album.sources.add(source);
    albums.set(id, album);
    discographies.set(artistKey, albums);
  }

  return new Map([...discographies].map(([artist, albums]) => [artist, [...albums.values()]]));
}

function studioTitleKey_(title) {
  return String(title ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
}

function withoutStudioEdition_(title) {
  const name = title.trim();
  const suffix = name.match(/\s+(?:\(([^()]+)\)|\[([^\[\]]+)\])$/);
  return suffix && STUDIO_EDITION_LABEL.test(studioTitleKey_(suffix[1] || suffix[2]))
    ? name.slice(0, suffix.index)
    : name;
}

function studioTitleVariantKey_(title) {
  return studioTitleKey_(withoutStudioEdition_(title)).replace(/^the /, '');
}

function studioAlbumByYear_(matches, year) {
  if (!year) return null;
  const sameYear = matches.filter(studio => studio.year === year);
  return sameYear.length === 1 ? sameYear[0] : null;
}

function matchStudioAlbum_(album, studioAlbums) {
  const primaryFormat = String(album.features || '').split(';', 1)[0];
  const formats = primaryFormat.split(/[·,]/).map(studioTitleKey_);
  if (formats.some(format => NON_STUDIO_FORMATS.has(format))) return null;

  const title = String(album.title || '');
  const titleKey = studioTitleKey_(title);
  const exactMatches = studioAlbums.filter(studio => studio.titles.has(titleKey));
  if (exactMatches.length === 1) return exactMatches[0];
  if (exactMatches.length > 1) return studioAlbumByYear_(exactMatches, album.releaseYear);

  const variant = studioTitleVariantKey_(title);
  if (!variant) return null;
  const matches = studioAlbums.filter(studio =>
    studio.titleVariants.has(variant) && (!album.releaseYear || !studio.year || album.releaseYear === studio.year)
  );
  return matches.length === 1 ? matches[0] : studioAlbumByYear_(matches, album.releaseYear);
}

function summarizeStudioDiscography_(albums, owned) {
  return {
    owned: owned.size,
    total: albums.length,
    missing: albums.filter(album => !owned.has(album)).map(({ title, year, sources }) => ({
      title, year, sources: [...sources],
    })),
  };
}
