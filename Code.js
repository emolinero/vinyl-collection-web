const CONFIG = {
  SPREADSHEET_ID: '1aVTYW8cXcXxFGIatcpSpBlpods2pV_mrRnYo-CEV2m8',
  VINYL_SHEET: 'Vinilos',
  RECOMMENDATIONS_SHEET: 'Recomendaciones Web',
  RECENT_RECOMMENDATION_DAYS: 30,
  CACHE_SECONDS: 300,
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Colección de Vinilos')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getBootstrapData(collectionName) {
  const startedAt = Date.now();
  const tiemposMs = {};
  const discogs = {
    aciertosCache: 0,
    fallosCache: 0,
    consultasHttp: 0,
    httpMs: 0,
    leerTokenMs: 0,
    leerCacheMs: 0,
    esperaBloqueoMs: 0,
    omitidasPorBloqueo: 0,
    omitidasPorPausa: 0,
    respuestas429: 0,
    errores: 0,
  };
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const openedAt = Date.now();
  const allAlbums = getCollection_(tiemposMs, ss);
  const collectionReadAt = Date.now();

  const availableCollections =
    getAvailableCollections_(allAlbums);

  const selectedCollection =
    normalizeCollectionSelection_(
      collectionName,
      availableCollections
    );

  const selectedAlbums = filterByCollection_(allAlbums, selectedCollection);
  const filteredAt = Date.now();
  const albums = selectedAlbums.map(album => ({
    ...album,
    coverUrl: resolveCoverUrl_(album, discogs),
  }));
  const coversResolvedAt = Date.now();
  const studioDiscographies = getStudioDiscographies_(ss);
  const studioEditions = getStudioEditions_(ss, studioDiscographies);
  const discographiesReadAt = Date.now();
  const discogsMastersByRelease = new Map();
  const stats = computeStats_(albums, studioDiscographies, album => {
    const releaseId = discogsReleaseId_(album.discogsUrl);
    if (!releaseId) return null;
    if (!discogsMastersByRelease.has(releaseId)) {
      discogsMastersByRelease.set(releaseId, resolveDiscogsStudioMaster_(album, discogs));
    }
    return discogsMastersByRelease.get(releaseId);
  }, studioEditions);
  const statsReadyAt = Date.now();
  const recommendations = getOrCreateTodaysRecommendations_(albums, selectedCollection);
  const finishedAt = Date.now();

  Object.assign(tiemposMs, {
    abrirPlanilla: openedAt - startedAt,
    prepararColeccion: collectionReadAt - openedAt - tiemposMs.leerVinilos - (tiemposMs.leerArtistas || 0),
    filtrarColeccion: filteredAt - collectionReadAt,
    resolverPortadas: coversResolvedAt - filteredAt,
    leerDiscografias: discographiesReadAt - coversResolvedAt,
    calcularEstadisticas: statsReadyAt - discographiesReadAt,
    obtenerRecomendaciones: finishedAt - statsReadyAt,
    totalServidor: finishedAt - startedAt,
  });
  const diagnostico = {
    id: Utilities.getUuid(),
    coleccion: selectedCollection,
    discosActivos: allAlbums.length,
    discosSeleccionados: albums.length,
    portadasDisponibles: albums.filter(album => album.coverUrl).length,
    tiemposMs,
    discogs,
  };
  console.info(`Rendimiento de carga ${JSON.stringify(diagnostico)}`);

  return {
    generatedAt: new Date().toISOString(),
    selectedCollection,
    availableCollections,
    collection: albums,
    stats,
    recommendations,
    diagnostico,
  };
}

function refreshBootstrapData(collectionName) {
  return getBootstrapData(collectionName);
}

function markRecommendationListened(albumId) {
  const sheet = ensureRecommendationsSheet_();
  const rows = sheet.getDataRange().getValues();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][0]) === today && String(rows[r][1]) === String(albumId)) {
      sheet.getRange(r + 1, 5).setValue('Escuchado');
      sheet.getRange(r + 1, 6).setValue(new Date());
      break;
    }
  }
  return { ok: true };
}

function replaceRecommendation(albumId) {
  const albums = getCollection_();
  const sheet = ensureRecommendationsSheet_();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const rows = sheet.getDataRange().getValues();
  const excluded = new Set([String(albumId)]);

  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][0]) === today) excluded.add(String(rows[r][1]));
  }

  const history = getRecommendationHistory_();
  const candidate = weightedPick_(albums, history, excluded);
  if (!candidate) return null;

  for (let r = rows.length - 1; r >= 1; r--) {
    if (String(rows[r][0]) === today && String(rows[r][1]) === String(albumId)) {
      sheet.getRange(r + 1, 5).setValue('Reemplazado');
      sheet.getRange(r + 1, 6).setValue(new Date());
      break;
    }
  }

  appendRecommendation_(candidate, 'Alternativa');
  CacheService.getScriptCache().remove('bootstrap-v1');
  return { ...candidate, coverUrl: resolveCoverUrl_(candidate) };
}

function getCollection_(tiemposMs, spreadsheet) {
  const startedAt = Date.now();
  const ss = spreadsheet || SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.VINYL_SHEET);
  if (!sheet) throw new Error(`No existe la hoja ${CONFIG.VINYL_SHEET}`);

  const values = sheet.getDataRange().getValues();
  if (tiemposMs) tiemposMs.leerVinilos = Date.now() - startedAt;
  if (values.length < 2) return [];

  const artistReadStartedAt = Date.now();
  const artistCatalog = getArtistCatalog_(ss.getSheetByName('Artistas'));
  if (tiemposMs) tiemposMs.leerArtistas = Date.now() - artistReadStartedAt;

  const headers = values[0].map(h => String(h).trim());
  const col = {};
  headers.forEach((h, i) => col[h] = i);

  const field = (row, name) => col[name] === undefined ? '' : row[col[name]];
  const num = value => {
    if (value === '' || value === null || value === undefined) return null;
    const n = Number(value);
    return Number.isFinite(n) ? n : null;
  };

  return values.slice(1)
    .filter(row => field(row, 'Título') && field(row, 'Artista'))
    .filter(row => String(field(row, 'Estado') || '').trim().toLowerCase() !== 'canjeado')
    .map(row => {
      const purchaseDate = field(row, 'Fecha Compra');
      return {
        id: String(field(row, 'Id') || ''),
        purchaseDate: normalizeDate_(purchaseDate),
        status: String(field(row, 'Estado') || ''),
        title: String(field(row, 'Título') || '').trim(),
        artist: String(field(row, 'Artista') || '').trim(),
        collection: String(field(row, 'Colección') || field(row, 'Coleccion') || '').trim(),
        origin: String(field(row, 'Origen') || '').trim(),
        purchasedAt: String(field(row, 'CompradoEn') || '').trim(),
        releaseYear: num(field(row, 'Año Lanzamiento')),
        editionYear: num(field(row, 'Año Edición')),
        features: String(field(row, 'Características') || '').trim(),
        coverUrl: String(field(row, 'URL portada') || '').trim(),
        discogsUrl: String(field(row, 'DiscoGS') || '').trim(),
        condition: String(field(row, 'Condicion') || '').trim(),
        personalMemory: num(field(row, 'Memoria personal')),
        sharedEnjoyment: num(field(row, 'Disfrute compartido')),
        curatorialValue: num(field(row, 'Valor curatorial')),
        editionInterest: num(field(row, 'Interés de edición')),
        copyQuality: num(field(row, 'Calidad de copia')),
        listeningProbability: num(field(row, 'Probabilidad de escucha')),
        note: String(field(row, 'Nota curatorial') || '').trim(),
        editionCountry: String(field(row, 'País Edición') || '').trim(),

      };
    })
    .map(album => enrichAlbum_(album, artistCatalog));
}

function enrichAlbum_(album, artistCatalog) {
  const artists = album.artists || parseArtists_(album.artist, artistCatalog);
  const entries = artists.map(name => findArtist_(name, artistCatalog));
  const displayArtists = album.displayArtists || artists.map((name, index) =>
    entries[index]?.name || normalizeLegacyArtistDisplay_(name)
  );
  const artistSortNames = album.artistSortNames || artists.map((name, index) =>
    entries[index]?.sortName || name
  );
  return Object.assign({}, album, {
    artists,
    displayArtists,
    displayArtist: displayArtists.join(' & '),
    artistSortNames,
  });
}

function resolveCoverUrl_(album, discogs) {
  if (/^https?:\/\/\S+$/i.test(album.coverUrl || '')) {
    return album.coverUrl;
  }

  if (!album.discogsUrl) {
    return '';
  }

  const token = getDiscogsToken_(discogs);
  if (!token) {
    return '';
  }

  try {
    const metadata =
      getDiscogsReleaseMetadata_(
        album.discogsUrl,
        token,
        discogs
      );

    return metadata
      ? metadata.coverUrl || ''
      : '';

  } catch (error) {
    if (discogs) discogs.errores++;
    console.error(
      `Portada Discogs: ${album.artist} — ${album.title}: ${error}`
    );

    return '';
  }
}

function computeStats_(albums, studioDiscographies = new Map(), resolveStudioMaster, studioEditions = new Map()) {
  const byArtist = new Map();
  const studioSourcesByAlbum = new Map();
  const studioContentsByAlbum = new Map();
  const uniqueAlbums = new Set();
  const byDecade = {};
  const byOrigin = {};
  const byStore = {};
  const purchasesByYear = {};
  let releaseYearTotal = 0;
  let datedCopies = 0;

  albums.forEach(a => {
    const { displayArtists, artistSortNames } = a.artistSortNames ? a : enrichAlbum_(a);
    const artistKeys = new Set();
    const edition = studioEditions.get(discogsReleaseId_(a.discogsUrl));
    const studioContents = [];
    displayArtists.forEach((artist, index) => {
      const key = normalizeArtistKey_(artist);
      if (artistKeys.has(key)) return;
      artistKeys.add(key);
      if (!byArtist.has(key)) {
        byArtist.set(key, {
          artist,
          sortName: artistSortNames[index],
          copies: 0,
          titles: new Set(),
          studioAlbums: studioDiscographies.get(key),
          studioOwned: new Map(),
        });
      }
      const rec = byArtist.get(key);
      rec.copies += 1;
      rec.titles.add(normalizeTitleKey_(a.title));
      if (rec.studioAlbums) {
        const matched = edition ? null : matchStudioAlbum_(a, rec.studioAlbums, resolveStudioMaster);
        const studioAlbums = edition ? edition.get(key) || [] : matched ? [matched] : [];
        for (const studio of studioAlbums) {
          rec.studioOwned.set(studio, rec.studioOwned.get(studio) || a.id || '');
          if (edition) {
            studioContents.push({ title: studio.title, year: studio.year, artist, sources: [...studio.sources] });
          }
          if (a.id && studio.sources.size) {
            const sources = studioSourcesByAlbum.get(a.id) || new Set();
            studio.sources.forEach(url => sources.add(url));
            studioSourcesByAlbum.set(a.id, sources);
          }
        }
      }
    });
    if (a.id && studioContents.length) studioContentsByAlbum.set(a.id, studioContents);
    uniqueAlbums.add(JSON.stringify([[...artistKeys].sort(), normalizeTitleKey_(a.title)]));

    if (Number.isInteger(a.releaseYear) && a.releaseYear > 0) {
      releaseYearTotal += a.releaseYear;
      datedCopies++;
      const decade = `${Math.floor(a.releaseYear / 10) * 10}s`;
      byDecade[decade] = (byDecade[decade] || 0) + 1;
    }

    const origin = a.origin || 'Sin dato';
    byOrigin[origin] = (byOrigin[origin] || 0) + 1;

    const store = a.purchasedAt || 'Sin dato';
    byStore[store] = (byStore[store] || 0) + 1;

    if (a.purchaseDate) {
      const year = a.purchaseDate.slice(0, 4);
      purchasesByYear[year] = (purchasesByYear[year] || 0) + 1;
    }
  });

  const artists = [...byArtist.values()].map(x => ({
    artist: x.artist,
    sortName: x.sortName,
    copies: x.copies,
    uniqueAlbums: x.titles.size,
    studioDiscography: x.studioAlbums ? summarizeStudioDiscography_(x.studioAlbums, x.studioOwned) : null,
  })).sort((a, b) => b.copies - a.copies || a.artist.localeCompare(b.artist));

  const uniqueAlbumCount = uniqueAlbums.size;
  const artistCount = byArtist.size;

  return {
    totalCopies: albums.length,
    uniqueAlbums: uniqueAlbumCount,
    artistCount,
    avgReleaseYear: datedCopies ? round_(releaseYearTotal / datedCopies, 1) : null,
    avgCopiesPerArtist: artistCount ? round_(albums.length / artistCount, 2) : 0,
    avgUniqueAlbumsPerArtist: artistCount ? round_(uniqueAlbumCount / artistCount, 2) : 0,
    artists,
    studioSourcesByAlbum: Object.fromEntries([...studioSourcesByAlbum].map(([id, sources]) => [id, [...sources]])),
    studioContentsByAlbum: Object.fromEntries(studioContentsByAlbum),
    byDecade: objectToSeries_(byDecade),
    byOrigin: objectToSeries_(byOrigin),
    byStore: objectToSeries_(byStore).sort((a, b) => b.value - a.value),
    purchasesByYear: objectToSeries_(purchasesByYear).sort((a, b) => a.label.localeCompare(b.label)),
  };
}

function getOrCreateTodaysRecommendations_(albums, collectionName) {
  const today = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );

  const existing = getRecommendationsForDate_(today, collectionName);

  if (existing.length) {
    return hydrateRecommendations_(existing, albums);
  }

  const recommendations = chooseRecommendations_(albums, collectionName);

  saveRecommendations_(
    today,
    collectionName,
    recommendations
  );

  return recommendations;
}

function getRecommendationHistory_() {
  const sheet = ensureRecommendationsSheet_();
  const rows = sheet.getDataRange().getValues();

  return rows.slice(1)
    .filter(r => r[0] && r[2])
    .map(r => ({
      date: normalizeHistoryDate_(r[0]),
      collection: String(r[1] || '').trim(),
      albumId: String(r[2] || ''),
      type: String(r[4] || ''),
      status: String(r[5] || '')
    }));
}

function ensureRecommendationsSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.RECOMMENDATIONS_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.RECOMMENDATIONS_SHEET);
  }

  const expectedHeaders = [
    'Fecha',
    'Coleccion',
    'Id Vinilo',
    'Título / Artista',
    'Tipo',
    'Estado',
    'Actualizado'
  ];

  const currentHeaders = sheet.getLastColumn()
    ? sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 7))
      .getValues()[0]
      .slice(0, 7)
    : [];

  const needsHeaders = expectedHeaders.some(
    (header, index) => currentHeaders[index] !== header
  );

  if (needsHeaders) {
    sheet.getRange(1, 1, 1, expectedHeaders.length)
      .setValues([expectedHeaders]);
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function appendRecommendation_(album, type, collectionName) {
  const sheet = ensureRecommendationsSheet_();

  const today = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd'
  );

  sheet.appendRow([
    today,
    collectionName,
    album.id,
    `${album.title} — ${album.displayArtist}`,
    type,
    'Pendiente',
    new Date()
  ]);
}

function weightedPick_(albums, history, excluded) {
  const now = new Date();
  const recentCutoff = new Date(now.getTime() - CONFIG.RECENT_RECOMMENDATION_DAYS * 86400000);
  const recentIds = new Set(history
    .filter(h => parseHistoryDate_(h.date) >= recentCutoff)
    .map(h => String(h.albumId)));

  let candidates = albums.filter(a => a.id && !excluded.has(String(a.id)) && !recentIds.has(String(a.id)));
  if (!candidates.length) candidates = albums.filter(a => a.id && !excluded.has(String(a.id)));
  if (!candidates.length) return null;

  const weighted = candidates.map(a => {
    const memory = a.personalMemory || 2.5;
    const curatorial = a.curatorialValue || 3;
    const listen = a.listeningProbability || 3;
    const edition = a.editionInterest || 2;
    const copyQuality = a.copyQuality || 3;
    const noteBonus = a.note ? 0.4 : 0;
    const ageBonus = recommendationAgeBonus_(a.id, history);
    const qualityPenalty = copyQuality <= 1 ? 0.5 : 1;
    const score = Math.max(0.2, (memory * 0.28 + curatorial * 0.32 + listen * 0.28 + edition * 0.12 + noteBonus + ageBonus) * qualityPenalty);
    return { album: a, weight: score * score };
  });

  const total = weighted.reduce((s, x) => s + x.weight, 0);
  let target = Math.random() * total;
  for (const item of weighted) {
    target -= item.weight;
    if (target <= 0) return item.album;
  }
  return weighted[weighted.length - 1].album;
}

function recommendationAgeBonus_(albumId, history) {
  const dates = history
    .filter(h => String(h.albumId) === String(albumId))
    .map(h => parseHistoryDate_(h.date))
    .filter(Boolean)
    .sort((a, b) => b - a);
  if (!dates.length) return 1.2;
  const days = Math.floor((new Date() - dates[0]) / 86400000);
  return Math.min(1.5, days / 120);
}

function daysSinceLastRecommendation_(history) {
  const dates = history.map(h => parseHistoryDate_(h.date)).filter(Boolean).sort((a, b) => b - a);
  if (!dates.length) return 999;
  return Math.max(0, Math.floor((new Date() - dates[0]) / 86400000));
}

function extraRecommendationCount_(days) {
  if (days <= 2) return 0;
  if (days <= 6) return 1;
  if (days <= 13) return 2;
  return 3;
}

function normalizeDate_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const raw = String(value).trim();
  const m = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return raw;
}

function parseHistoryDate_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]') return value;
  const s = String(value);
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

function normalizeLegacyArtistDisplay_(artist) {
  const s = String(artist || '').trim();
  if (!s) return '';
  if (s.endsWith(' - The')) return `The ${s.slice(0, -6)}`;
  const person = s.match(/^(.+?)\s-\s(.+)$/);
  if (person && !s.includes(',')) return `${person[2]} ${person[1]}`;
  return s;
}

function normalizeArtistKey_(artist) {
  return artist.toLowerCase().replace(/[^a-z0-9áéíóúüñ]+/gi, ' ').trim();
}

function normalizeTitleKey_(title) {
  return String(title || '').toLowerCase().replace(/\([^)]*\)/g, '').replace(/[^a-z0-9áéíóúüñ]+/gi, ' ').trim();
}

function objectToSeries_(obj) {
  return Object.entries(obj).map(([label, value]) => ({ label, value }));
}

function round_(n, digits) {
  const p = Math.pow(10, digits);
  return Math.round(n * p) / p;
}

function getAvailableCollections_(albums) {
  return [...new Set(
    albums
      .map(album => String(album.collection || '').trim())
      .filter(Boolean)
  )].sort((a, b) => a.localeCompare(b, 'es'));
}

function saveRecommendations_(date, collectionName, recommendations) {
  const sheet = ensureRecommendationsSheet_();

  recommendations.forEach((album, index) => {
    sheet.appendRow([
      date,
      collectionName,
      album.id,
      `${album.title} — ${album.displayArtist}`,
      index === 0 ? 'Principal' : 'Adicional',
      'Pendiente',
      new Date()
    ]);
  });
}

function getRecommendationsForDate_(date, collectionName) {
  const sheet = ensureRecommendationsSheet_();
  const values = sheet.getDataRange().getValues();

  if (values.length <= 1) {
    return [];
  }

  return values
    .slice(1)
    .filter(row =>
      normalizeHistoryDate_(row[0]) === date &&
      String(row[1] || '').trim() === collectionName
    )
    .map(row => ({
      id: String(row[2] || ''),
      type: String(row[4] || ''),
      status: String(row[5] || '')
    }));
}

function testCollectionFilter() {
  const allAlbums = getCollection_();
  const collections = getAvailableCollections_(allAlbums);

  Logger.log('Colecciones detectadas: ' + JSON.stringify(collections));
  Logger.log('Total: ' + allAlbums.length);

  ['Checho', 'Maly', 'Tahiel', 'Teki', '__ALL__'].forEach(name => {
    const selected = normalizeCollectionSelection_(name, collections);
    const filtered = filterByCollection_(allAlbums, selected);

    const foreign = selected === '__ALL__'
      ? 0
      : filtered.filter(a => a.collection !== selected).length;

    Logger.log(JSON.stringify({
      requested: name,
      selected,
      albums: filtered.length,
      foreign
    }));
  });
}

function normalizeCollectionSelection_(collectionName, collections) {
  const requested = String(collectionName || '').trim();

  if (requested === '__ALL__' || requested === 'Todos') {
    return '__ALL__';
  }

  if (requested && collections.includes(requested)) {
    return requested;
  }

  if (collections.includes('Checho')) {
    return 'Checho';
  }

  return collections[0] || '__ALL__';
}

function filterByCollection_(albums, selectedCollection) {
  if (selectedCollection === '__ALL__') {
    return albums;
  }

  return albums.filter(
    album =>
      String(album.collection || '').trim() === selectedCollection
  );
}

function testRawCollections() {
  const albums = getCollection_();

  const counts = {};

  albums.forEach(album => {
    const collection = String(album.collection || '').trim() || '(vacío)';
    counts[collection] = (counts[collection] || 0) + 1;
  });

  Logger.log(JSON.stringify(counts));
}

function testHeaders() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.VINYL_SHEET);

  const headers = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  headers.forEach((header, index) => {
    Logger.log(`${index}: "${header}"`);
  });
}

function testBootstrapSummary() {
  ['Checho', 'Maly', 'Tahiel', 'Teki', '__ALL__'].forEach(name => {
    const data = getBootstrapData(name);

    Logger.log(JSON.stringify({
      requested: name,
      selectedCollection: data.selectedCollection,
      availableCollections: data.availableCollections,
      albums: data.collection.length,
      recommendations: data.recommendations.length
    }));
  });
}

function normalizeHistoryDate_(value) {
  if (!value) return '';

  if (
    Object.prototype.toString.call(value) === '[object Date]' &&
    !isNaN(value)
  ) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd'
    );
  }

  return String(value).trim();
}

function chooseRecommendations_(albums) {
  if (!albums || !albums.length) {
    return [];
  }

  const history = getRecommendationHistory_();
  const excluded = new Set();

  const daysSinceLast =
    daysSinceLastRecommendation_(history);

  // Siempre una recomendación principal.
  const totalRecommendations =
    1 + extraRecommendationCount_(daysSinceLast);

  const recommendations = [];

  for (let i = 0; i < totalRecommendations; i++) {
    const candidate =
      weightedPick_(albums, history, excluded);

    if (!candidate) {
      break;
    }

    recommendations.push(candidate);
    excluded.add(String(candidate.id));
  }

  return recommendations;
}

function hydrateRecommendations_(storedRecommendations, albums) {
  const albumsById = new Map(
    albums.map(album => [String(album.id), album])
  );

  return storedRecommendations
    .map(rec => {
      const album = albumsById.get(String(rec.id));

      if (!album) {
        return null;
      }

      return Object.assign({}, album, {
        recommendationType: rec.type || '',
        recommendationStatus: rec.status || ''
      });
    })
    .filter(Boolean);
}

function chooseRecommendations_(albums, collectionName) {
  if (!albums || !albums.length) {
    return [];
  }

  const history = getRecommendationHistory_()
    .filter(h => h.collection === collectionName);

  const excluded = new Set();

  const daysSinceLast =
    daysSinceLastRecommendation_(history);

  const totalRecommendations =
    1 + extraRecommendationCount_(daysSinceLast);

  const recommendations = [];

  for (let i = 0; i < totalRecommendations; i++) {
    const candidate =
      weightedPick_(albums, history, excluded);

    if (!candidate) {
      break;
    }

    recommendations.push(candidate);
    excluded.add(String(candidate.id));
  }

  return recommendations;
}

/**
 * Ejecutar UNA SOLA VEZ.
 *
 * Agrega, si no existen:
 * - "País Edición" en Vinilos
 * - "País Artista" en Artistas
 *
 * No modifica columnas existentes ni datos ya cargados.
 */
function setupDiscogsMetadataColumns() {
  const ss = SpreadsheetApp.openById(
    CONFIG.SPREADSHEET_ID
  );

  const vinylSheet =
    ss.getSheetByName(CONFIG.VINYL_SHEET);

  const artistSheet =
    ss.getSheetByName('Artistas');

  if (!vinylSheet) {
    throw new Error(
      `No existe la hoja ${CONFIG.VINYL_SHEET}`
    );
  }

  if (!artistSheet) {
    throw new Error(
      'No existe la hoja Artistas'
    );
  }

  ensureColumn_(
    vinylSheet,
    'País Edición'
  );

  ensureArtistCountryColumn_(
    artistSheet
  );

  Logger.log(
    'Configuración terminada.'
  );

  return {
    ok: true
  };
}


/**
 * Agrega una columna al final solamente si no existe.
 */
function ensureColumn_(sheet, columnName) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);

  const headers = sheet
    .getRange(1, 1, 1, lastColumn)
    .getValues()[0]
    .map(h => String(h || '').trim());

  if (headers.includes(columnName)) {
    return;
  }

  sheet
    .getRange(1, lastColumn + 1)
    .setValue(columnName);
}


/**
 * Sincronización incremental.
 *
 * Para cada disco:
 *
 * 1. Si falta País Edición, Año Edición o Características y existe
 *    URL de Discogs, consulta la release y completa los campos vacíos.
 *
 * 2. Busca el País Artista en la hoja Artistas.
 *
 * 3. Con ambos datos recalcula Origen.
 *
 * No consulta Discogs si los tres campos ya tienen valor.
 */
function syncDiscogsMetadata() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  const vinylSheet = ss.getSheetByName(CONFIG.VINYL_SHEET);
  const artistSheet = ss.getSheetByName('Artistas');

  if (!vinylSheet) {
    throw new Error(`No existe la hoja ${CONFIG.VINYL_SHEET}`);
  }

  if (!artistSheet) {
    throw new Error('No existe la hoja Artistas');
  }

  const token = PropertiesService
    .getScriptProperties()
    .getProperty('DISCOGS_TOKEN');

  if (!token) {
    throw new Error(
      'No está configurada la propiedad DISCOGS_TOKEN'
    );
  }

  const values = vinylSheet
    .getDataRange()
    .getValues();

  if (values.length < 2) {
    return {
      rows: 0,
      discogsQueries: 0,
      countriesAdded: 0,
      editionYearsAdded: 0,
      featuresAdded: 0,
      originsUpdated: 0,
      missingDiscogs: 0,
      missingArtistCountry: 0,
      discogsErrors: 0
    };
  }

  const headers = values[0]
    .map(h => String(h || '').trim());

  const col = {};

  headers.forEach((header, index) => {
    col[header] = index;
  });

  const requiredColumns = [
    'Título',
    'Artista',
    'Origen',
    'DiscoGS',
    'País Edición',
    'Año Edición',
    'Características'
  ];

  requiredColumns.forEach(name => {
    if (col[name] === undefined) {
      throw new Error(
        `Falta la columna "${name}" en ${CONFIG.VINYL_SHEET}`
      );
    }
  });

  const artistCatalog = getArtistCatalog_(artistSheet, true);

  const editionCountryValues = values
    .slice(1)
    .map(row => [row[col['País Edición']]]);

  const editionYearValues = values
    .slice(1)
    .map(row => [row[col['Año Edición']]]);

  const originValues = values
    .slice(1)
    .map(row => [row[col['Origen']]]);

  const featureValues = values
    .slice(1)
    .map(row => [row[col['Características']]]);

  const stats = {
    rows: 0,
    discogsQueries: 0,
    countriesAdded: 0,
    editionYearsAdded: 0,
    featuresAdded: 0,
    originsUpdated: 0,
    missingDiscogs: 0,
    missingArtistCountry: 0,
    discogsErrors: 0
  };

  for (let r = 1; r < values.length; r++) {
    const row = values[r];

    const title =
      String(row[col['Título']] || '').trim();

    const artist =
      String(row[col['Artista']] || '').trim();

    if (!title || !artist) {
      continue;
    }

    stats.rows++;

    const discogsUrl =
      String(row[col['DiscoGS']] || '').trim();

    let editionCountry =
      String(row[col['País Edición']] || '').trim();

    let editionYear =
      row[col['Año Edición']] || '';

    let features =
      String(row[col['Características']] || '').trim();

    /*
     * Consultamos Discogs sólo si:
     * - hay URL de release
     * - y falta País Edición, Año Edición o Características
     */
    if (
      discogsUrl &&
      (!editionCountry || !editionYear || !features)
    ) {
      stats.discogsQueries++;

      try {
        const metadata =
          getDiscogsReleaseMetadata_(
            discogsUrl,
            token
          );

        if (metadata) {
          const album = enrichAlbum_({ artist }, artistCatalog);
          for (const difference of compareDiscogsFileUnder_(album, metadata.artistCredits)) {
            Logger.log(`File Under · ${title} · ${discogsUrl} · ${JSON.stringify(difference)}`);
          }

          /*
           * País Edición:
           * sólo completar si está vacío.
           */
          if (
            !editionCountry &&
            metadata.country
          ) {
            editionCountry =
              metadata.country;

            editionCountryValues[r - 1][0] =
              metadata.country;

            stats.countriesAdded++;
          }

          /*
           * Año Edición:
           * sólo completar si está vacío.
           */
          if (
            !editionYear &&
            metadata.year
          ) {
            editionYear =
              metadata.year;

            editionYearValues[r - 1][0] =
              metadata.year;

            stats.editionYearsAdded++;
          }

          if (!features && metadata.features) {
            features = metadata.features;
            featureValues[r - 1][0] = features;
            stats.featuresAdded++;
          }

          Utilities.sleep(250);
        }
      } catch (error) {
        stats.discogsErrors++;

        console.error(
          `Discogs: ${artist} — ${title}: ${error}`
        );
      }
    }

    /*
     * Si no hay URL Discogs y falta información
     * derivable de Discogs, lo registramos.
     */
    if (
      !discogsUrl &&
      (!editionCountry || !editionYear || !features)
    ) {
      stats.missingDiscogs++;
    }

    /*
     * Origen necesita País Edición.
     */
    if (!editionCountry) {
      continue;
    }

    const countries = parseArtists_(artist, artistCatalog)
      .map(name => findArtist_(name, artistCatalog)?.country);

    if (!countries.length || countries.some(country => !country)) {
      stats.missingArtistCountry++;
      continue;
    }

    // Una colaboración con participación argentina se clasifica como argentina.
    const artistCountry = countries.some(country => normalizeCountry_(country) === 'argentina')
      ? 'Argentina'
      : countries[0];

    const newOrigin =
      classifyOrigin_(
        editionCountry,
        artistCountry
      );

    const oldOrigin =
      String(row[col['Origen']] || '').trim();

    if (
      newOrigin &&
      newOrigin !== oldOrigin
    ) {
      originValues[r - 1][0] =
        newOrigin;

      stats.originsUpdated++;
    }
  }

  /*
   * Escrituras por bloque.
   */
  vinylSheet
    .getRange(
      2,
      col['País Edición'] + 1,
      editionCountryValues.length,
      1
    )
    .setValues(editionCountryValues);

  vinylSheet
    .getRange(
      2,
      col['Año Edición'] + 1,
      editionYearValues.length,
      1
    )
    .setValues(editionYearValues);

  vinylSheet
    .getRange(
      2,
      col['Origen'] + 1,
      originValues.length,
      1
    )
    .setValues(originValues);

  vinylSheet
    .getRange(2, col['Características'] + 1, featureValues.length, 1)
    .setValues(featureValues);

  const message = [
    `Filas analizadas: ${stats.rows}`,
    `Consultas a Discogs: ${stats.discogsQueries}`,
    `Países agregados: ${stats.countriesAdded}`,
    `Años de edición agregados: ${stats.editionYearsAdded}`,
    `Características agregadas: ${stats.featuresAdded}`,
    `Origen actualizado: ${stats.originsUpdated}`,
    `Sin URL Discogs: ${stats.missingDiscogs}`,
    `Sin país del artista: ${stats.missingArtistCountry}`,
    `Errores Discogs: ${stats.discogsErrors}`
  ].join('\n');

  Logger.log(message);

  return stats;
}


function getArtistCatalog_(sheet, requireCountry = false) {
  const catalog = new Map();
  if (!sheet) return catalog;

  const values = sheet.getDataRange().getValues();
  const headerRow = values.slice(0, 20).findIndex(row =>
    row.some(cell => String(cell || '').trim() === 'Artista (Clave)')
  );
  if (headerRow === -1) {
    if (requireCountry) throw new Error('No encontré "Artista (Clave)" en la hoja Artistas');
    return catalog;
  }

  const headers = values[headerRow].map(cell => String(cell || '').trim());
  const nameColumn = headers.indexOf('Artista (Clave)');
  const viewColumn = headers.indexOf('Artista (Vista) - No Ordenado');
  const countryColumn = headers.indexOf('País Artista');
  if (requireCountry && countryColumn === -1) {
    throw new Error('Falta la columna País Artista. Ejecutá setupDiscogsMetadataColumns() primero.');
  }

  for (const row of values.slice(headerRow + 1)) {
    const name = String(row[nameColumn] || '').trim();
    if (!name) continue;

    const view = String(row[viewColumn] || '').trim();
    const artist = { name, sortName: view || name, country: String(row[countryColumn] || '').trim() };
    catalog.set(artistAliasKey_(name), artist);
    if (view) catalog.set(artistAliasKey_(view), artist);
  }

  return catalog;
}



function formatDiscogsFeatures_(formats) {
  return (formats || []).map(format => {
    const name = String(format.name || '').trim();
    const quantity = Number(format.qty) || 1;
    const label = name && quantity > 1 ? `${quantity} × ${name}` : name;
    return [label]
      .concat(format.descriptions || [], [format.text || ''])
      .map(value => String(value).trim())
      .filter(Boolean)
      .join(' · ');
  }).filter(Boolean).join('; ');
}

function fetchDiscogs_(url, token, discogs) {
  const cache = CacheService.getScriptCache();
  const pauseKey = 'discogs-rate-limit';
  if (cache.get(pauseKey)) {
    if (discogs) discogs.omitidasPorPausa++;
    return null;
  }

  const lock = LockService.getScriptLock();
  const lockStartedAt = Date.now();
  const locked = lock.tryLock(1000);
  if (discogs) discogs.esperaBloqueoMs += Date.now() - lockStartedAt;
  if (!locked) {
    if (discogs) discogs.omitidasPorBloqueo++;
    return null;
  }

  try {
    if (cache.get(pauseKey)) {
      if (discogs) discogs.omitidasPorPausa++;
      return null;
    }

    const httpStartedAt = Date.now();
    let response;
    if (discogs) discogs.consultasHttp++;
    try {
      response = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        headers: {
          Authorization: `Discogs token=${token}`,
          'User-Agent': 'ColeccionVinilosSites/1.0'
        }
      });
    } finally {
      if (discogs) discogs.httpMs += Date.now() - httpStartedAt;
    }
    if (response.getResponseCode() !== 429) return response;

    if (discogs) discogs.respuestas429++;
    const headers = response.getAllHeaders();
    const retryHeader = Object.keys(headers).find(name => name.toLowerCase() === 'retry-after');
    const retryAfter = retryHeader ? String(headers[retryHeader]).trim() : '';
    const delay = /^\d+$/.test(retryAfter)
      ? Number(retryAfter)
      : (Date.parse(retryAfter) - Date.now()) / 1000;
    const seconds = Number.isFinite(delay) ? Math.min(21600, Math.max(1, Math.ceil(delay))) : 60;

    cache.put(pauseKey, '1', seconds);
    console.warn(`Discogs devolvió HTTP 429. Consultas en pausa durante ${seconds} s.`);
    return null;
  } finally {
    lock.releaseLock();
  }
}

function getDiscogsToken_(discogs) {
  const startedAt = Date.now();
  const token = PropertiesService.getScriptProperties().getProperty('DISCOGS_TOKEN');
  if (discogs) discogs.leerTokenMs += Date.now() - startedAt;
  return token;
}

function resolveDiscogsStudioMaster_(album, discogs) {
  try {
    const token = getDiscogsToken_(discogs);
    if (!token) return null;
    const release = getDiscogsReleaseMetadata_(album.discogsUrl, token, discogs, { requireMasterId: true });
    if (!release?.masterId || isNonStudioFormat_(release.features)) return null;
    return getDiscogsMasterMetadata_(release.masterId, token, discogs);
  } catch (error) {
    if (discogs) discogs.errores++;
    console.error(`Máster Discogs: ${album.artist} — ${album.title}: ${error}`);
    return null;
  }
}

function getDiscogsMasterMetadata_(masterId, token, discogs) {
  const cacheStartedAt = Date.now();
  const cache = CacheService.getScriptCache();
  const cacheKey = `discogs-master-${masterId}`;
  const cached = cache.get(cacheKey);
  if (discogs) discogs.leerCacheMs += Date.now() - cacheStartedAt;
  if (cached) {
    if (discogs) discogs.aciertosCache++;
    return JSON.parse(cached);
  }

  if (discogs) discogs.fallosCache++;
  const response = fetchDiscogs_(`https://api.discogs.com/masters/${masterId}`, token, discogs);
  if (!response) return null;
  const status = response.getResponseCode();
  if (status !== 200) throw new Error(`HTTP ${status} para máster ${masterId}`);

  const master = JSON.parse(response.getContentText());
  const metadata = { title: String(master.title || '').trim(), year: Number(master.year) || null };
  cache.put(cacheKey, JSON.stringify(metadata), 21600);
  return metadata;
}

function getDiscogsReleaseMetadata_(discogsUrl, token, discogs, { requireMasterId = false } = {}) {
  const releaseId = discogsReleaseId_(discogsUrl);
  if (!releaseId) return null;

  const cacheStartedAt = Date.now();
  const cache =
    CacheService.getScriptCache();

  const cacheKey =
    `discogs-release-${releaseId}`;

  const cached =
    cache.get(cacheKey);
  if (discogs) discogs.leerCacheMs += Date.now() - cacheStartedAt;

  if (cached) {
    const metadata = JSON.parse(cached);
    // Una edición sin máster guarda masterId: null. Las entradas anteriores no tienen el campo.
    if (typeof metadata.features === 'string' && (!requireMasterId || metadata.masterId !== undefined)) {
      if (discogs) discogs.aciertosCache++;
      return metadata;
    }
  }

  if (discogs) discogs.fallosCache++;
  const release = fetchDiscogsRelease_(releaseId, token, discogs);
  if (!release) return null;

  const image =
    (release.images || [])
      .find(img => img.type === 'primary') ||
    (release.images || [])[0];

  const metadata = {
    releaseId,
    masterId: Number(release.master_id) || null,
    artistCredits: (release.artists || []).map(artist => ({
      name: String(artist.name || '').trim(),
      variation: String(artist.anv || '').trim(),
    })).filter(artist => artist.name || artist.variation),

    country:
      String(release.country || '').trim(),

    year:
      Number(release.year) || null,

    features:
      formatDiscogsFeatures_(release.formats),

    coverUrl:
      image
        ? image.uri500 || image.uri || ''
        : ''
  };

  /*
   * Cache durante 6 horas.
   */
  cache.put(
    cacheKey,
    JSON.stringify(metadata),
    21600
  );

  return metadata;
}

function fetchDiscogsRelease_(releaseId, token, discogs) {
  const response = fetchDiscogs_(`https://api.discogs.com/releases/${releaseId}`, token, discogs);
  if (!response) return null;
  const status = response.getResponseCode();
  if (status !== 200) throw new Error(`HTTP ${status} para release ${releaseId}`);
  return JSON.parse(response.getContentText());
}

function discogsReleaseId_(url) {
  return String(url || '').match(/\/release\/(\d+)/i)?.[1] || '';
}

function discogsArtistCreditKey_(name) {
  return name.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
}

function compareDiscogsFileUnder_(album, credits) {
  if (!credits?.length) return [];

  const creditVariants = credits.map(credit => [credit.name.replace(/\s+\(\d+\)$/, ''), credit.variation].filter(Boolean));
  const differences = [];

  album.displayArtists.forEach((artist, index) => {
    const fileUnder = album.artistSortNames[index] || artist;
    const artistKey = discogsArtistCreditKey_(artist);
    const matches = creditVariants.filter(names => names.some(name => discogsArtistCreditKey_(name) === artistKey)).flat();
    if (!matches.length) {
      differences.push({ artist, fileUnder, creditosDiscogs: [...new Set(creditVariants.flat())], motivo: 'Artista sin coincidencia en los créditos' });
      return;
    }

    const matchKeys = matches.map(discogsArtistCreditKey_);
    const sortNames = [fileUnder, fileUnder.replace(/^(.+?),\s*(.+)$/, '$2 $1'), normalizeLegacyArtistDisplay_(fileUnder)];
    if (!sortNames.some(name => matchKeys.includes(discogsArtistCreditKey_(name)))) {
      differences.push({ artist, fileUnder, creditosDiscogs: [...new Set(matches)], motivo: 'La clave de orden no coincide con el crédito' });
    }
  });

  return differences;
}

function revisarFileUnderDiscogs() {
  const albums = getCollection_().map(album => ({ album, releaseId: discogsReleaseId_(album.discogsUrl) }))
    .filter(item => item.releaseId);
  const keys = [...new Set(albums.map(item => `discogs-release-${item.releaseId}`))];
  const cached = keys.length ? CacheService.getScriptCache().getAll(keys) : {};
  const creditsByKey = new Map(Object.entries(cached).map(([key, value]) => [key, JSON.parse(value).artistCredits]));
  const review = { discosConEnlace: albums.length, discosContrastados: 0, discosSinCreditosEnCache: 0, diferencias: [] };

  for (const { album, releaseId } of albums) {
    const credits = creditsByKey.get(`discogs-release-${releaseId}`);
    if (!credits?.length) {
      review.discosSinCreditosEnCache++;
      continue;
    }

    review.discosContrastados++;
    for (const difference of compareDiscogsFileUnder_(album, credits)) {
      review.diferencias.push({ titulo: album.title, urlDiscogs: album.discogsUrl, ...difference });
    }
  }

  for (const difference of review.diferencias) Logger.log(`File Under · ${JSON.stringify(difference)}`);
  Logger.log(`File Under · Discos con enlace: ${review.discosConEnlace}, contrastados: ${review.discosContrastados}, sin créditos en caché: ${review.discosSinCreditosEnCache}, diferencias: ${review.diferencias.length}.`);
  return review;
}


/**
 * Traduce la combinación:
 *
 * país de la edición
 * +
 * país del artista
 *
 * en el valor curatorial de Origen.
 */
function classifyOrigin_(
  editionCountry,
  artistCountry
) {
  const edition =
    normalizeCountry_(editionCountry);

  const artist =
    normalizeCountry_(artistCountry);

  if (!edition || !artist) {
    return '';
  }

  const editionIsArgentina =
    edition === 'argentina';

  const artistIsArgentina =
    artist === 'argentina';

  if (
    editionIsArgentina &&
    artistIsArgentina
  ) {
    return 'Argentina · artista argentino';
  }

  if (
    editionIsArgentina &&
    !artistIsArgentina
  ) {
    return 'Argentina · artista internacional';
  }

  if (
    !editionIsArgentina &&
    artistIsArgentina
  ) {
    return `${editionCountry} · artista argentino`;
  }

  return `${editionCountry} · artista internacional`;
}


/**
 * Normalización mínima para comparar países.
 */
function normalizeCountry_(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function ensureArtistCountryColumn_(sheet) {
  const values = sheet.getDataRange().getValues();

  let headerRow = -1;

  for (let r = 0; r < Math.min(values.length, 20); r++) {
    const row = values[r]
      .map(v => String(v || '').trim());

    if (row.includes('Artista (Clave)')) {
      headerRow = r;
      break;
    }
  }

  if (headerRow === -1) {
    throw new Error(
      'No encontré la fila de encabezados de Artistas'
    );
  }

  const headers = values[headerRow]
    .map(v => String(v || '').trim());

  if (headers.includes('País Artista')) {
    return;
  }

  /*
   * Lo ubicamos después de las columnas existentes.
   * Importante: en la MISMA fila de encabezados.
   */
  const targetColumn = sheet.getLastColumn() + 1;

  sheet
    .getRange(headerRow + 1, targetColumn)
    .setValue('País Artista');
}

function findMissingDiscogsReleases(limit) {
  limit = Number(limit) || 25;

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const vinylSheet = ss.getSheetByName(CONFIG.VINYL_SHEET);

  if (!vinylSheet) {
    throw new Error(`No existe la hoja ${CONFIG.VINYL_SHEET}`);
  }

  const token = PropertiesService
    .getScriptProperties()
    .getProperty('DISCOGS_TOKEN');

  if (!token) {
    throw new Error('No está configurado DISCOGS_TOKEN');
  }

  const values = vinylSheet.getDataRange().getValues();

  if (values.length < 2) {
    return;
  }

  const headers = values[0].map(h => String(h || '').trim());
  const col = {};

  headers.forEach((h, i) => {
    col[h] = i;
  });

  [
    'Id',
    'Título',
    'Artista',
    'Origen',
    'Año Lanzamiento',
    'Año Edición',
    'Características',
    'DiscoGS'
  ].forEach(name => {
    if (col[name] === undefined) {
      throw new Error(`Falta la columna "${name}"`);
    }
  });

  const pendingSheet = ensureDiscogsPendingSheet_(ss);
  const existingIds = getPendingDiscogsIds_(pendingSheet);
  const artistCatalog = getArtistCatalog_(ss.getSheetByName('Artistas'));

  let processed = 0;

  for (let r = 1; r < values.length && processed < limit; r++) {
    const row = values[r];

    const id = String(row[col['Id']] || '').trim();
    const title = String(row[col['Título']] || '').trim();
    const artist = String(row[col['Artista']] || '').trim();
    const discogsUrl = String(row[col['DiscoGS']] || '').trim();

    if (!id || !title || !artist) {
      continue;
    }

    if (discogsUrl) {
      continue;
    }

    /*
     * Si ya está en Discogs Pendientes, no lo volvemos
     * a procesar en cada ejecución.
     */
    if (existingIds.has(id)) {
      continue;
    }

    const releaseYear =
      row[col['Año Lanzamiento']] || '';

    const editionYear =
      row[col['Año Edición']] || '';

    const features =
      String(row[col['Características']] || '').trim();

    const oldOrigin =
      String(row[col['Origen']] || '').trim();

    const candidates =
      searchDiscogsReleaseCandidates_(
        {
          artist: enrichAlbum_({ artist }, artistCatalog).displayArtist,
          title,
          releaseYear,
          editionYear,
          features,
          oldOrigin
        },
        token
      );

    if (candidates === null) break;

    if (!candidates.length) {
      pendingSheet.appendRow([
        id,
        artist,
        title,
        editionYear,
        '',
        '',
        '',
        '',
        '',
        'Sin candidatos'
      ]);
    } else {
      /*
       * Guardamos hasta 3 candidatos por disco.
       */
      candidates.slice(0, 3).forEach((candidate, index) => {
        pendingSheet.appendRow([
          id,
          artist,
          title,
          editionYear,
          candidate.url,
          candidate.country,
          candidate.year,
          candidate.score,
          index + 1,
          candidate.score >= 90
            ? 'Alta confianza'
            : candidate.score >= 75
              ? 'Revisar'
              : 'Ambiguo'
        ]);
      });
    }

    processed++;

    /*
     * Evitamos saturar la API.
     */
    Utilities.sleep(1100);
  }

  Logger.log(
    `Discos procesados: ${processed}`
  );

  return {
    processed
  };
}

function ensureDiscogsPendingSheet_(ss) {
  const name = 'Discogs Pendientes';

  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);

    sheet.getRange(1, 1, 1, 10).setValues([[
      'Id Vinilo',
      'Artista',
      'Título',
      'Año Edición',
      'Discogs candidato',
      'País',
      'Año',
      'Score',
      'Ranking',
      'Estado'
    ]]);

    sheet.setFrozenRows(1);
  }

  return sheet;
}

function getPendingDiscogsIds_(sheet) {
  if (sheet.getLastRow() < 2) {
    return new Set();
  }

  const values = sheet
    .getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      1
    )
    .getValues();

  return new Set(
    values
      .flat()
      .map(v => String(v || '').trim())
      .filter(Boolean)
  );
}

function searchDiscogsReleaseCandidates_(album, token) {
  const params = {
    type: 'release',
    format: 'Vinyl',
    artist: album.artist,
    release_title: album.title,
    per_page: 20
  };

  /*
   * Año Edición es mucho más útil que Año Lanzamiento
   * para identificar una release concreta.
   */
  if (album.editionYear) {
    params.year = album.editionYear;
  }

  const query = Object.entries(params)
    .filter(([, value]) => value !== '' && value != null)
    .map(([key, value]) =>
      `${encodeURIComponent(key)}=${encodeURIComponent(value)}`
    )
    .join('&');

  const response = fetchDiscogs_(`https://api.discogs.com/database/search?${query}`, token);
  if (!response) return null;

  if (response.getResponseCode() !== 200) {
    Logger.log(
      `Discogs search HTTP ${response.getResponseCode()} ` +
      `${album.artist} — ${album.title}`
    );

    return [];
  }

  const json = JSON.parse(response.getContentText());

  return (json.results || [])
    .filter(result => result.type === 'release')
    .map(result => {
      const score =
        scoreDiscogsCandidate_(album, result);

      return {
        id: result.id,
        url: `https://www.discogs.com/release/${result.id}`,
        country: result.country || '',
        year: result.year || '',
        format: (result.format || []).join(', '),
        label: (result.label || []).join(', '),
        catno: result.catno || '',
        score
      };
    })
    .sort((a, b) => b.score - a.score);
}

function scoreDiscogsCandidate_(album, result) {
  let score = 0;

  const wantedArtist =
    normalizeDiscogsText_(album.artist);

  const wantedTitle =
    normalizeDiscogsText_(album.title);

  const resultTitle =
    normalizeDiscogsText_(result.title);

  /*
   * Discogs devuelve normalmente:
   * "Artista - Título"
   */
  const resultArtistMatch =
    resultTitle.includes(wantedArtist);

  const resultAlbumMatch =
    resultTitle.includes(wantedTitle);

  if (resultArtistMatch) {
    score += 35;
  }

  if (resultAlbumMatch) {
    score += 35;
  }

  if (
    album.editionYear &&
    Number(result.year) === Number(album.editionYear)
  ) {
    score += 20;
  }

  const formats =
    (result.format || [])
      .map(normalizeDiscogsText_);

  if (
    formats.some(format =>
      format.includes('vinyl')
    )
  ) {
    score += 5;
  }

  /*
   * Usamos el Origen viejo solamente como señal.
   * No es una prueba.
   */
  const oldOrigin =
    normalizeDiscogsText_(album.oldOrigin);

  const country =
    normalizeDiscogsText_(result.country);

  if (
    oldOrigin === 'nacional' &&
    country === 'argentina'
  ) {
    score += 5;
  }

  return Math.min(score, 100);
}

function normalizeDiscogsText_(value) {
  return String(value || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\bthe\b/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function testFindMissingDiscogsReleases() {
  findMissingDiscogsReleases(20);
}

function artistAliasKey_(value) {
  return String(value || '').trim().replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').toLowerCase();
}

function findArtist_(name, artistCatalog) {
  if (!artistCatalog) return undefined;
  return artistCatalog.get(artistAliasKey_(name)) ||
    artistCatalog.get(artistAliasKey_(normalizeLegacyArtistDisplay_(name)));
}

function parseArtists_(value, artistCatalog) {
  const text = String(value || '').trim();
  if (!text) return [];
  if (artistCatalog?.has(artistAliasKey_(text))) return [text];

  // Sheets pone entre comillas las opciones del desplegable que contienen comas.
  const fields = (',' + text).matchAll(/,\s*(?:"((?:[^"]|"")*)"\s*(?=,|$)|([^,]*))/g);
  return Array.from(fields, ([, quoted, plain]) =>
    (quoted === undefined ? plain : quoted.replace(/""/g, '"')).trim()
  ).filter(Boolean);
}

function testMultipleArtists() {
  const artistRows = [
    ['Artista (Clave)', 'Artista (Vista) - No Ordenado', 'País Artista'],
    ['Pedro Aznar', 'Aznar, Pedro', 'Argentina'],
    ['Charly Garcia', 'Garcia, Charly', 'Argentina'],
    ['The Beatles', 'Beatles, The', 'UK'],
    ['Los Piojos', 'Piojos, Los', 'Argentina'],
    ['Paul McCartney', 'McCartney, Paul', 'UK'],
    ['Linda McCartney', 'McCartney, Linda', 'USA'],
    ['Emerson, Lake & Palmer', 'Emerson, Lake & Palmer', 'UK'],
  ];
  const catalog = getArtistCatalog_({ getDataRange: () => ({ getValues: () => artistRows }) });
  const cases = [
    ['', [], []],
    [null, [], []],
    ['Aznar - Pedro', ['Aznar - Pedro'], ['Pedro Aznar']],
    ['Aznar - Pedro, Garcia - Charly',
      ['Aznar - Pedro', 'Garcia - Charly'], ['Pedro Aznar', 'Charly Garcia']],
    ['McCartney - Paul, McCartney - Linda',
      ['McCartney - Paul', 'McCartney - Linda'], ['Paul McCartney', 'Linda McCartney']],
    ['McCartney - Paul, Wings',
      ['McCartney - Paul', 'Wings'], ['Paul McCartney', 'Wings']],
    [' , Beatles - The,  Wings, ',
      ['Beatles - The', 'Wings'], ['The Beatles', 'Wings']],
    ['Aznar, Pedro', ['Aznar, Pedro'], ['Pedro Aznar']],
    ['"Beatles, The"', ['Beatles, The'], ['The Beatles']],
    ['"Piojos, Los"', ['Piojos, Los'], ['Los Piojos']],
    ['"Aznar, Pedro", Garcia - Charly',
      ['Aznar, Pedro', 'Garcia - Charly'], ['Pedro Aznar', 'Charly Garcia']],
    ['"McCartney, Linda", "McCartney, Paul"',
      ['McCartney, Linda', 'McCartney, Paul'], ['Linda McCartney', 'Paul McCartney']],
    ['"Emerson, Lake & Palmer"', ['Emerson, Lake & Palmer'], ['Emerson, Lake & Palmer']],
    ['"The ""Band""", Wings', ['The "Band"', 'Wings'], ['The "Band"', 'Wings']],
  ];

  cases.forEach(([artist, artists, displayArtists]) => {
    const album = enrichAlbum_({ artist }, catalog);
    const actual = [parseArtists_(artist, catalog), album.artist, album.artists,
      album.displayArtists, album.displayArtist];
    const expected = [artists, artist, artists, displayArtists, displayArtists.join(' & ')];
    if (JSON.stringify(actual) !== JSON.stringify(expected)) {
      throw new Error(`Artistas incorrectos para ${JSON.stringify(artist)}: ${JSON.stringify(actual)}`);
    }
  });

  const album = enrichAlbum_({ artist: 'Wings', artists: ['Wings'] });
  if (enrichAlbum_(album).displayArtist !== 'Wings') {
    throw new Error('enrichAlbum_ debe poder ejecutarse más de una vez');
  }

  return { ok: true, cases: cases.length + 1 };
}
