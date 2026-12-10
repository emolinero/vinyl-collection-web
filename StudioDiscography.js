const STUDIO_DISCOGRAPHY_SHEET = 'Discografía de estudio';
const STUDIO_DISCOGRAPHY_HEADERS = ['Artista', 'Título', 'Año Lanzamiento', 'Alias en Vinilos', 'Fuente'];
const STUDIO_EDITION_SHEET = 'Álbumes por edición';
const STUDIO_EDITION_HEADERS = ['Release de Discogs', 'Artista', 'Álbum de estudio', 'Año original'];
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
    const editions = ss.getSheetByName(STUDIO_EDITION_SHEET) || ss.insertSheet(STUDIO_EDITION_SHEET);
    if (!editions.getLastRow()) {
      editions.getRange(1, 1, 1, STUDIO_EDITION_HEADERS.length).setValues([STUDIO_EDITION_HEADERS]).setFontWeight('bold');
      editions.setFrozenRows(1);
      editions.autoResizeColumns(1, STUDIO_EDITION_HEADERS.length);
    }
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

function getStudioEditions_(ss, discographies) {
  const editions = new Map();
  const sheet = ss.getSheetByName(STUDIO_EDITION_SHEET);
  if (!sheet) return editions;

  const [header = [], ...rows] = sheet.getDataRange().getValues();
  const headers = header.map(value => String(value).trim());
  const columns = STUDIO_EDITION_HEADERS.map(name => headers.indexOf(name));
  if (columns.includes(-1)) return editions;

  for (const row of rows) {
    const [rawRelease, artist, rawTitle, rawYear] = columns.map(index => row[index]);
    const release = String(rawRelease || '').trim();
    const releaseId = /^\d+$/.test(release) ? release : discogsReleaseId_(release);
    const artistKey = normalizeArtistKey_(String(artist || ''));
    const title = String(rawTitle || '').trim();
    const year = Number(rawYear);
    if (!releaseId || !artistKey || !title || !Number.isInteger(year) || year <= 0) continue;

    if (!editions.has(releaseId)) editions.set(releaseId, new Map());
    const byArtist = editions.get(releaseId);
    const candidates = (discographies.get(artistKey) || []).filter(album => album.year === year);
    const album = matchStudioTitle_(title, year, candidates);
    if (!album) continue;
    if (!byArtist.has(artistKey)) byArtist.set(artistKey, new Set());
    byArtist.get(artistKey).add(album);
  }
  return editions;
}

function sugerirAlbumesPorEdicion() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const discographies = getStudioDiscographies_(ss);
  const confirmed = getStudioEditions_(ss, discographies);
  const pending = new Map();
  const reported = new Set();
  for (const copy of getCollection_(null, ss)) {
    const releaseId = discogsReleaseId_(copy.discogsUrl);
    if (!releaseId) continue;
    const registered = confirmed.get(releaseId);
    if (registered?.size) {
      if (!reported.has(releaseId)) {
        const titles = [...registered.values()].flatMap(albums => [...albums].map(album => album.title));
        Logger.log(`Edición ${releaseId} · ${copy.title} · Ya registrada en «${STUDIO_EDITION_SHEET}»: ${titles.join(' · ')}`);
        reported.add(releaseId);
      }
      continue;
    }
    if (!/\b(?:box set|caja|cofre)\b/.test(studioTitleKey_(copy.features))) continue;
    const artists = copy.displayArtists.filter(artist => discographies.has(normalizeArtistKey_(artist)));
    if (!artists.length) continue;
    if (!pending.has(releaseId)) pending.set(releaseId, new Set());
    artists.forEach(artist => pending.get(releaseId).add(artist));
  }

  const proposals = [];
  if (!pending.size) {
    Logger.log('No hay cajas pendientes con enlace a Discogs y discografía de referencia.');
    return proposals;
  }
  const token = getDiscogsToken_();
  if (!token) throw new Error('No está configurado DISCOGS_TOKEN');

  for (const [releaseId, artists] of pending) {
    try {
      const release = fetchDiscogsRelease_(releaseId, token);
      if (!release) {
        Logger.log(`Discogs no está disponible temporalmente. Quedaron cajas pendientes desde la edición ${releaseId}.`);
        break;
      }
      const sections = discogsAlbumSections_(release.tracklist || []);
      const previousCount = proposals.length;
      for (const artist of artists) {
        const albums = discographies.get(normalizeArtistKey_(artist));
        const seen = new Set();
        for (const { heading, trackCount } of sections) {
          const title = heading.replace(/\s*\(original album(?: remastered)?\)\s*$/i, '');
          const album = matchStudioTitle_(title, null, albums);
          if (!album?.year || seen.has(album)) continue;
          seen.add(album);
          proposals.push({ releaseId, artist, title: album.title, year: album.year, heading, trackCount });
          Logger.log(`Revisar ${releaseId} · ${artist} · ${album.title} · ${album.year} · Discogs: «${heading}» (${trackCount} pistas)`);
        }
      }
      if (proposals.length === previousCount) Logger.log(`Edición ${releaseId}: sin coincidencias por sección del listado de pistas.`);
    } catch (error) {
      Logger.log(`Edición ${releaseId}: ${error}`);
    }
  }
  return proposals;
}

function discogsAlbumSections_(tracklist) {
  const sections = [];
  let section;
  for (const entry of tracklist) {
    if (entry.type_ === 'heading' || entry.type_ === 'index') {
      section = { heading: String(entry.title || '').trim(), trackCount: 0 };
      sections.push(section);
    }
    if (section) {
      section.trackCount += entry.sub_tracks?.length || (entry.type_ === 'track' ? 1 : 0);
    }
  }
  return sections.filter(({ heading, trackCount }) => heading && trackCount > 0);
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

function isNonStudioFormat_(features) {
  const primaryFormat = String(features || '').split(';', 1)[0];
  const formats = primaryFormat.split(/[·,]/).map(studioTitleKey_);
  return formats.some(format => NON_STUDIO_FORMATS.has(format));
}

function matchStudioAlbum_(album, studioAlbums, resolveStudioMaster) {
  if (isNonStudioFormat_(album.features)) return null;

  const localMatch = matchStudioTitle_(String(album.title || ''), album.releaseYear, studioAlbums);
  if (localMatch || !resolveStudioMaster) return localMatch;

  const master = resolveStudioMaster(album);
  if (!master?.title) return null;
  const candidates = studioAlbums.filter(studio => !master.year || !studio.year || studio.year === master.year);
  return matchStudioTitle_(master.title, master.year, candidates);
}

function matchStudioTitle_(title, year, studioAlbums) {
  const titleKey = studioTitleKey_(title);
  const exactMatches = studioAlbums.filter(studio => studio.titles.has(titleKey));
  if (exactMatches.length === 1) return exactMatches[0];
  if (exactMatches.length > 1) return studioAlbumByYear_(exactMatches, year);

  const variant = studioTitleVariantKey_(title);
  if (!variant) return null;
  const matches = studioAlbums.filter(studio =>
    studio.titleVariants.has(variant) && (!year || !studio.year || year === studio.year)
  );
  return matches.length === 1 ? matches[0] : studioAlbumByYear_(matches, year);
}

function summarizeStudioDiscography_(albums, owned) {
  const ordered = albums.slice().sort((a, b) =>
    (a.year ?? Infinity) - (b.year ?? Infinity) || a.title.localeCompare(b.title, 'es')
  );
  return {
    owned: owned.size,
    total: albums.length,
    albums: ordered.map(album => {
      const inCollection = owned.has(album);
      return {
        title: album.title,
        year: album.year,
        inCollection,
        copyId: owned.get(album) || '',
        sources: inCollection ? [] : [...album.sources],
      };
    }),
  };
}
