const MUSICBRAINZ_REGISTER_SHEET = 'Registro MusicBrainz';
const MUSICBRAINZ_LEGACY_SHEET = 'MusicBrainz Propuestas';
const MUSICBRAINZ_REGISTER_COLUMNS = [
  'Artista', 'Título', 'Año Lanzamiento', 'Alias en Vinilos', 'Fuente',
  'MBID artista', 'MBID álbum', 'Tipos secundarios', 'Incluir', 'Lote',
  'Tipo de fila', 'Sugerencias MusicBrainz', 'Importación MusicBrainz', 'Aprobar MusicBrainz',
];
const MUSICBRAINZ_NON_STUDIO_TYPES = new Set(['Live', 'Compilation', 'Remix', 'Demo', 'DJ-mix', 'Mixtape/Street']);
const MUSICBRAINZ_BATCH_SIZE = 12;
const MUSICBRAINZ_MBID = /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i;
const MUSICBRAINZ_RETRY_DELAYS_MS = [2000, 5000, 15000];
const MUSICBRAINZ_RETRYABLE_STATUS = new Set([429, 500, 502, 503, 504]);
const MUSICBRAINZ_MAX_WAIT_MS = 15000;

class MusicBrainzPause_ extends Error {
  constructor(resumeAt, status = null) {
    super(status ? `MusicBrainz devolvió HTTP ${status}.` : 'MusicBrainz sigue en pausa.');
    this.status = status;
    this.resumeAt = resumeAt;
  }
}

function sugerirArtistasMusicBrainz() {
  return withMusicBrainzImport_(({ artists }) => {
    const pending = artists.rows.filter(row => !row['MBID artista'] && !row['Sugerencias MusicBrainz']);
    const { completed, pause } = processMusicBrainzBatch_(pending, row => {
      const name = row.Artista;
      const query = `artist:"${name.replace(/["\\]/g, '\\$&')}"`;
      const { artists: candidates } = requestMusicBrainz_('artist', { query, limit: 10 });
      const exact = candidates.filter(artist => [artist.name, ...(artist.aliases || []).map(alias => alias.name)]
        .some(alias => studioTitleKey_(alias) === studioTitleKey_(name)));
      const suggestions = (exact.length ? exact : candidates).slice(0, 5).map(artist =>
        [artist.name, artist.disambiguation, artist.country, `https://musicbrainz.org/artist/${artist.id}`].filter(Boolean).join(' · ')
      );
      setMusicBrainzCell_(artists, row, 'Sugerencias MusicBrainz', suggestions.join('\n') || 'Sin coincidencias');
    });
    return { artistasBuscados: completed, pendientes: pending.length - completed, pausa: pause };
  });
}

function importarDiscografiasMusicBrainz() {
  return withMusicBrainzImport_(({ artists, proposals }) => {
    const { pending, ...status } = musicBrainzImportQueue_(artists.rows);
    if (!pending.length) {
      Logger.log(status.sinMbid || status.mbidInvalidos.length
        ? 'No hay artistas listos para importar. Revisá Sugerencias MusicBrainz y completá MBID artista en Registro MusicBrainz.'
        : 'Todos los artistas con MBID confirmado ya se importaron.');
    }
    let albumsProposed = 0;
    const { completed, pause } = processMusicBrainzBatch_(pending, artist => {
      const mbid = musicBrainzArtistId_(artist['MBID artista']);
      const name = artist.Artista;
      const candidates = musicBrainzProposalRows_(name, mbid, browseMusicBrainzAlbums_(mbid));
      const stamp = musicBrainzImportStamp_(mbid, candidates);
      const existing = proposals.rows.filter(row => row.Lote === stamp);
      const previous = new Map(proposals.rows.filter(row => row['MBID artista'] === mbid && row.Artista === name)
        .map(row => [row['MBID álbum'], row]));
      const importedIds = new Set(existing.map(row => row['MBID álbum']));
      const added = candidates.filter(row => !importedIds.has(row['MBID álbum'])).map(row => {
        const old = previous.get(row['MBID álbum']);
        return { ...row, Lote: stamp, 'Tipo de fila': 'Álbum', ...(old && {
          'Alias en Vinilos': old['Alias en Vinilos'],
          Incluir: old['Tipos secundarios'] === row['Tipos secundarios'] ? old.Incluir : row.Incluir,
        }) };
      });

      appendMusicBrainzRows_(proposals, added);
      SpreadsheetApp.flush();
      setMusicBrainzCell_(artists, artist, 'Aprobar MusicBrainz', '');
      setMusicBrainzCell_(artists, artist, 'Importación MusicBrainz', stamp);
      albumsProposed += added.length;
    });
    return { artistasImportados: completed, nuevasPropuestas: albumsProposed, pendientes: pending.length - completed, ...status, pausa: pause };
  });
}

function musicBrainzImportQueue_(rows) {
  const status = { pending: [], yaImportados: 0, sinMbid: 0, conSugerenciaPorConfirmar: 0, mbidInvalidos: [] };
  for (const row of rows) {
    const name = row.Artista;
    if (!name) continue;

    const rawMbid = String(row['MBID artista'] || '').trim();
    const mbid = musicBrainzArtistId_(rawMbid);
    if (!rawMbid) {
      status.sinMbid++;
      if (/https:\/\/musicbrainz\.org\/artist\//i.test(String(row['Sugerencias MusicBrainz']))) {
        status.conSugerenciaPorConfirmar++;
      }
    } else if (!mbid) {
      status.mbidInvalidos.push(name);
    } else if (String(row['Importación MusicBrainz']).startsWith(`${mbid}|`)) {
      status.yaImportados++;
    } else {
      status.pending.push(row);
    }
  }
  return status;
}

function processMusicBrainzBatch_(pending, processArtist) {
  let completed = 0;
  for (const artist of pending.slice(0, MUSICBRAINZ_BATCH_SIZE)) {
    try {
      processArtist(artist);
      completed++;
    } catch (error) {
      if (!(error instanceof MusicBrainzPause_)) throw error;
      return {
        completed,
        pause: {
          artista: artist.Artista,
          http: error.status,
          reintentarEnSegundos: Math.max(0, Math.ceil((error.resumeAt - Date.now()) / 1000)),
        },
      };
    }
  }
  return { completed, pause: null };
}

function aplicarDiscografiasMusicBrainz() {
  return withMusicBrainzImport_(({ ss, artists, proposals }) => {
    setupStudioDiscography();
    const canon = musicBrainzTable_(ss.getSheetByName(STUDIO_DISCOGRAPHY_SHEET), 'Artista', [...STUDIO_DISCOGRAPHY_HEADERS, 'MBID álbum']);

    const result = { artistasAplicados: 0, albumesAgregados: 0, pendientesDeRevision: [] };
    const approved = artists.rows.filter(row => musicBrainzDecision_(row['Aprobar MusicBrainz']) === 'si');
    if (!approved.length) Logger.log('No hay artistas marcados con Sí en Aprobar MusicBrainz.');
    for (const artist of approved) {
      const name = artist.Artista;
      const mbid = musicBrainzArtistId_(artist['MBID artista']);
      const stamp = String(artist['Importación MusicBrainz']);
      const rows = proposals.rows.filter(row => row.Artista === name && row['MBID artista'] === mbid && row.Lote === stamp);
      if (!mbid || !stamp.startsWith(`${mbid}|`) || !rows.length || rows.some(row => !['si', 'no'].includes(musicBrainzDecision_(row.Incluir)))) {
        result.pendientesDeRevision.push(name);
        continue;
      }

      const existing = canon.rows.filter(row => normalizeArtistKey_(String(row.Artista || '')) === normalizeArtistKey_(name));
      const added = [];
      for (const row of rows.filter(row => musicBrainzDecision_(row.Incluir) === 'si')) {
        if (existing.some(album => sameMusicBrainzAlbum_(album, row))) continue;
        const approvedAlbum = { ...row, Artista: name };
        existing.push(approvedAlbum);
        added.push(approvedAlbum);
      }
      appendMusicBrainzRows_(canon, added);
      SpreadsheetApp.flush();
      setMusicBrainzCell_(artists, artist, 'Aprobar MusicBrainz', 'Aplicado');
      result.artistasAplicados++;
      result.albumesAgregados += added.length;
    }
    return result;
  });
}

function prepararRegistroMusicBrainz() {
  return withMusicBrainzImport_(({ artists, proposals }) => ({
    artistasRegistrados: artists.rows.length,
    propuestasConservadas: proposals.rows.length,
  }));
}

function withMusicBrainzImport_(action) {
  const lock = LockService.getUserLock();
  lock.waitLock(5000);
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const catalog = musicBrainzTable_(ss.getSheetByName('Artistas'), 'Artista (Clave)', []);
    const sheet = ss.getSheetByName(MUSICBRAINZ_REGISTER_SHEET) ||
      ss.getSheetByName(MUSICBRAINZ_LEGACY_SHEET)?.setName(MUSICBRAINZ_REGISTER_SHEET) ||
      ss.insertSheet(MUSICBRAINZ_REGISTER_SHEET);
    if (!sheet.getLastRow()) {
      sheet.getRange(1, 1, 1, MUSICBRAINZ_REGISTER_COLUMNS.length).setValues([MUSICBRAINZ_REGISTER_COLUMNS]);
      sheet.setFrozenRows(1);
    }
    const register = musicBrainzTable_(sheet, 'Artista', MUSICBRAINZ_REGISTER_COLUMNS);
    const artists = { ...register, rows: register.rows.filter(row => row.Artista && row['Tipo de fila'] === 'Artista') };
    const proposals = { ...register, rows: register.rows.filter(row => row.Artista && row.Título && row['Tipo de fila'] !== 'Artista') };
    if (proposals.rows.some(row => !row['Tipo de fila'])) {
      const types = register.rows.map(row => [row['Tipo de fila'] || (row.Artista && row.Título ? 'Álbum' : '')]);
      sheet.getRange(register.rows[0].rowNumber, register.headers.indexOf('Tipo de fila') + 1, types.length, 1).setValues(types);
    }
    registerMusicBrainzArtists_(artists, catalog.rows);
    const result = action({ ss, artists, proposals });
    Logger.log(JSON.stringify(result));
    return result;
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function registerMusicBrainzArtists_(artists, catalogRows) {
  const registered = new Set(artists.rows.map(row => row.Artista));
  const added = [];
  for (const row of catalogRows) {
    const name = String(row['Artista (Clave)'] || '').trim();
    if (!name || registered.has(name)) continue;
    registered.add(name);
    added.push({
      Artista: name,
      'Tipo de fila': 'Artista',
      'MBID artista': row['MBID MusicBrainz'] ?? '',
      'Sugerencias MusicBrainz': row['Sugerencias MusicBrainz'] ?? '',
      'Importación MusicBrainz': row['Importación MusicBrainz'] ?? '',
      'Aprobar MusicBrainz': row['Aprobar MusicBrainz'] ?? '',
    });
  }
  appendMusicBrainzRows_(artists, added);
}

function musicBrainzTable_(sheet, marker, expected) {
  if (!sheet) throw new Error(`No encontré una hoja con el encabezado ${marker}.`);
  const values = sheet.getDataRange().getValues();
  const headerIndex = values.slice(0, 20).findIndex(row => row.some(cell => String(cell).trim() === marker));
  if (headerIndex === -1) throw new Error(`Falta el encabezado ${marker} en ${sheet.getName()}.`);

  const headers = values[headerIndex].map(cell => String(cell).trim());
  const missing = expected.filter(header => !headers.includes(header));
  if (missing.length) {
    const width = headers.length + missing.length;
    if (width > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
    sheet.getRange(headerIndex + 1, headers.length + 1, 1, missing.length).setValues([missing]);
    headers.push(...missing);
  }
  const rows = values.slice(headerIndex + 1).map((row, index) => ({
    ...Object.fromEntries(headers.map((header, column) => [header, row[column] ?? ''])),
    rowNumber: headerIndex + index + 2,
  }));
  return { sheet, headers, rows };
}

function setMusicBrainzCell_(table, row, header, value) {
  table.sheet.getRange(row.rowNumber, table.headers.indexOf(header) + 1).setValue(musicBrainzCellValue_(value));
}

function musicBrainzCellValue_(value) {
  return typeof value === 'string' && value.startsWith('=') ? `'${value}` : value;
}

function appendMusicBrainzRows_(table, rows) {
  if (!rows.length) return;
  const start = table.sheet.getLastRow() + 1;
  const end = start + rows.length - 1;
  const maxRows = table.sheet.getMaxRows();
  if (table.sheet.getName() === MUSICBRAINZ_REGISTER_SHEET && start <= maxRows && end >= maxRows) {
    // Las vistas de filtro incluyen la última fila. Insertar antes mantiene las filas nuevas dentro de las vistas.
    table.sheet.insertRowsBefore(maxRows, end - maxRows + 1);
  } else if (end > maxRows) {
    table.sheet.insertRowsAfter(maxRows, end - maxRows);
  }
  const values = rows.map(row => table.headers.map(header => musicBrainzCellValue_(row[header] ?? '')));
  table.sheet.getRange(start, 1, values.length, table.headers.length).setValues(values);
  table.rows.push(...rows.map((row, index) => ({ ...row, rowNumber: start + index })));
}

function musicBrainzArtistId_(value) {
  const raw = String(value || '').trim();
  const id = raw.match(/^https?:\/\/musicbrainz\.org\/artist\/([^/?#]+)\/?(?:[?#].*)?$/i)?.[1] || raw;
  return MUSICBRAINZ_MBID.test(id) ? id.toLowerCase() : '';
}

function musicBrainzDecision_(value) {
  return value === true ? 'si' : value === false ? 'no' : studioTitleKey_(String(value || ''));
}

function sameMusicBrainzAlbum_(existing, proposed) {
  if (existing['MBID álbum'] && existing['MBID álbum'] === proposed['MBID álbum']) return true;
  if (existing['Año Lanzamiento'] && proposed['Año Lanzamiento'] &&
      Number(existing['Año Lanzamiento']) !== Number(proposed['Año Lanzamiento'])) return false;
  const titles = String(existing['Alias en Vinilos'] ?? '').split('|').concat(existing.Título ?? '').map(studioTitleKey_).filter(Boolean);
  return String(proposed['Alias en Vinilos'] ?? '').split('|').concat(proposed.Título ?? '')
    .some(title => titles.includes(studioTitleKey_(title)));
}

function musicBrainzProposalRows_(name, mbid, groups) {
  const rows = new Map();
  for (const group of groups) {
    const types = (group['secondary-types'] || []).slice().sort();
    if (group['primary-type'] !== 'Album' || types.some(type => MUSICBRAINZ_NON_STUDIO_TYPES.has(type)) ||
        !MUSICBRAINZ_MBID.test(group.id) || !group.title) continue;

    const collaboration = (group['artist-credit'] || []).length > 1;
    rows.set(group.id, {
      Artista: name,
      Título: group.title,
      'Año Lanzamiento': Number((group['first-release-date'] || '').slice(0, 4)) || '',
      Fuente: `https://musicbrainz.org/release-group/${group.id}`,
      'MBID artista': mbid,
      'MBID álbum': group.id,
      'Tipos secundarios': types.concat(collaboration ? ['Colaboración'] : []).join(', '),
      Incluir: types.length || collaboration ? 'Revisar' : 'Sí',
    });
  }
  return [...rows.values()].sort((a, b) => (a['Año Lanzamiento'] || Infinity) - (b['Año Lanzamiento'] || Infinity) ||
    a.Título.localeCompare(b.Título, 'es') || a['MBID álbum'].localeCompare(b['MBID álbum']));
}

function musicBrainzImportStamp_(mbid, rows) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(rows), Utilities.Charset.UTF_8);
  return `${mbid}|${Utilities.base64EncodeWebSafe(digest).replace(/=+$/, '')}`;
}

function browseMusicBrainzAlbums_(mbid) {
  const all = [];
  let offset = 0;
  while (true) {
    const page = requestMusicBrainz_('release-group', {
      artist: mbid, type: 'album', 'release-group-status': 'website-default', inc: 'artist-credits', limit: 50, offset,
    });
    const groups = page['release-groups'];
    const count = page['release-group-count'];
    if (!Array.isArray(groups) || !Number.isInteger(count)) throw new Error('Respuesta de discografía incompleta de MusicBrainz.');
    all.push(...groups);
    offset += groups.length;
    if (offset >= count) return all;
    if (!groups.length) throw new Error('MusicBrainz dejó de devolver álbumes antes de completar la discografía.');
  }
}

function scheduleMusicBrainzRequest_(cooldownMs = 0) {
  // La reserva es compartida entre ejecuciones. Se libera el bloqueo antes de esperar o consultar.
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const props = PropertiesService.getScriptProperties();
    const key = 'musicbrainz-next-request';
    const now = Date.now();
    const slot = Math.max(now + cooldownMs, Number(props.getProperty(key)) || 0);
    if (!cooldownMs && slot - now > MUSICBRAINZ_MAX_WAIT_MS) throw new MusicBrainzPause_(slot);
    props.setProperty(key, String(slot + (cooldownMs ? 0 : 1100)));
    return slot;
  } finally {
    lock.releaseLock();
  }
}

function musicBrainzRetryDelay_(response, fallbackMs) {
  const retryAfter = Object.entries(response.getAllHeaders())
    .find(([name]) => name.toLowerCase() === 'retry-after')?.[1];
  const value = String(retryAfter ?? '').trim();
  const delay = /^\d+$/.test(value) ? Number(value) * 1000 : Date.parse(value) - Date.now();
  return Number.isFinite(delay) ? Math.max(fallbackMs, delay) : fallbackMs;
}

function requestMusicBrainz_(entity, params) {
  const query = Object.entries({ ...params, fmt: 'json' }).map(([key, value]) =>
    `${encodeURIComponent(key)}=${encodeURIComponent(value)}`
  ).join('&');

  for (const [attempt, fallbackMs] of MUSICBRAINZ_RETRY_DELAYS_MS.entries()) {
    const delay = scheduleMusicBrainzRequest_() - Date.now();
    if (delay > 0) Utilities.sleep(delay);

    const response = UrlFetchApp.fetch(`https://musicbrainz.org/ws/2/${entity}?${query}`, {
      muteHttpExceptions: true,
      headers: {
        Accept: 'application/json',
        'User-Agent': 'VinylCollectionWeb/1.0 (https://github.com/emolinero/vinyl-collection-web)',
      },
    });
    const status = response.getResponseCode();
    if (status === 200) return JSON.parse(response.getContentText());
    if (!MUSICBRAINZ_RETRYABLE_STATUS.has(status)) throw new Error(`MusicBrainz devolvió HTTP ${status}.`);

    const retryDelay = musicBrainzRetryDelay_(response, fallbackMs);
    const resumeAt = scheduleMusicBrainzRequest_(retryDelay);
    if (attempt === MUSICBRAINZ_RETRY_DELAYS_MS.length - 1 || retryDelay > MUSICBRAINZ_MAX_WAIT_MS) {
      throw new MusicBrainzPause_(resumeAt, status);
    }
  }
}
