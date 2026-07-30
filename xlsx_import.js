/* ============================================================================
   XLSX IMPORT — Reservations Operations workbook -> console database
   ============================================================================

   Reads either workbook shipped with the project:

     Reservations_Operations_Bible_2026.xlsx   (preferred; title rows, header row 3)
     test.xlsx                                (raw working book; header row 1)

   and produces a database in the shape data.json uses, merged onto the
   current one. It MERGES rather than replaces because validateData enforces
   referential integrity in two directions:

     - every hotels[].hotelId and stopSales[].hotelId must exist in directory
     - every byOp key, exclusivities[].operatorId and flights[].operatorId
       must exist in operators

   The 520-entry `directory` does not come from these workbooks (the Bible's
   Hotels sheet holds ~45 rows), so it is preserved and only extended with
   fallback entries for hotel names the sheets mention but the directory
   lacks — the same approach migrate_data.js took.

   Sheet -> target mapping
   ----------------------------------------------------------------------------
   Allotment Rooms / rooms        -> hotels[]            (+ directory fallbacks)
   Stop Sales & Mapping           -> stopSales[], peakOpened[]
   exclusivities / Hotels         -> exclusivities[]
   Flights / flight dates         -> flights[]
   Arrival Calendar               -> arrivals{days,HER,CHQ}
   Contacts                       -> contacts[]
   hotel info                     -> tax[]
   Operators (Quick-Ref)          -> operators[] (merged; relations preserved)

   Room type encoding: the "Rooms Types" cell packs type and occupancy as
   "<type> <x-run>", e.g. "DBL xxx" -> type "DBL", pax 3; "Apt 1bdr xxxxx"
   -> type "Apt 1bdr", pax 5.
   ========================================================================== */

(function (root) {
  'use strict';

  /* ------------------------------------------------------------------------
     Site-specific lookup tables are read from the database at
     meta.importMappings rather than hard-coded here:

       operatorCodes           sheet column header -> operator id
       nameCorrections         normalised sheet name -> directory id, for the
                               few properties spelled differently in the
                               workbook than in the directory
       hotelNamesInRoomColumn  hotels whose name was typed into the room
                               column of the stop-sales sheet

     Keeping them out of the source means this module names no real property or
     trading partner, so a build compiled from anonymised data discloses
     nothing about the real roster.
     ------------------------------------------------------------------------ */
  var OPERATOR_ID_MAP = {};
  var NAME_CORRECTIONS = {};
  var MISPLACED_HOTEL_NAMES = [];

  function loadMappings(current) {
    var m = (current && current.meta && current.meta.importMappings) || {};
    OPERATOR_ID_MAP = m.operatorCodes || {};
    NAME_CORRECTIONS = m.nameCorrections || {};
    MISPLACED_HOTEL_NAMES = m.hotelNamesInRoomColumn || [];
  }

  var MONTH_ABBR = { JANUARY: 'Jan', FEBRUARY: 'Feb', MARCH: 'Mar', APRIL: 'Apr', MAY: 'May', JUNE: 'Jun', JULY: 'Jul', AUGUST: 'Aug', SEPTEMBER: 'Sep', OCTOBER: 'Oct', NOVEMBER: 'Nov', DECEMBER: 'Dec' };

  // ---------------------------------------------------------------- helpers

  function txt(v) { return v == null ? '' : String(v).trim(); }

  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var m = txt(v).match(/-?\d+(\.\d+)?/);
    return m ? parseFloat(m[0]) : 0;
  }

  /* Name normaliser from migrate_data.js — accent- and punctuation-insensitive. */
  function dnorm(s) {
    return txt(s)
      .toLowerCase()
      .normalize('NFD')
      .replace(/[̀-ͯ]/g, '')
      .replace(/[`'’\-\.\?\!\(\)\,\+]/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function slugify(s) {
    return dnorm(s).replace(/[^a-z0-9 ]/g, '').replace(/\s+/g, '-');
  }

  function opIdFromCode(code) {
    var k = txt(code).toUpperCase().replace(/[^A-Z]/g, '');
    return OPERATOR_ID_MAP[k] || (slugify(code) || null);
  }

  /* "DBL xxx" -> { type: 'DBL', pax: 3 } */
  function parseRoomType(cell) {
    var raw = txt(cell);
    if (!raw) return { type: '', pax: 0 };
    var m = raw.match(/^(.*?)[\s]+(x+)$/i);
    if (m && m[1].trim()) return { type: m[1].trim(), pax: m[2].length };
    // No occupancy run — treat the whole cell as the type
    return { type: raw, pax: 0 };
  }

  function rowsOf(XLSX, wb, name) {
    var ws = wb.Sheets[name];
    if (!ws) return null;
    return XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false, defval: '' });
  }

  /* Sheets are matched loosely so a renamed tab still resolves. */
  function findSheet(wb, candidates) {
    var names = wb.SheetNames || [];
    for (var i = 0; i < candidates.length; i++) {
      var want = candidates[i].toLowerCase();
      for (var j = 0; j < names.length; j++) {
        if (names[j].toLowerCase() === want) return names[j];
      }
    }
    for (var k = 0; k < candidates.length; k++) {
      var frag = candidates[k].toLowerCase();
      for (var n = 0; n < names.length; n++) {
        if (names[n].toLowerCase().indexOf(frag) !== -1) return names[n];
      }
    }
    return null;
  }

  /* Locate the header row by looking for a required label in the first cells.
     The Bible prefixes each sheet with a title and a subtitle row; test.xlsx
     starts at the header. */
  function headerIndex(rows, mustContain) {
    var limit = Math.min(rows.length, 8);
    for (var i = 0; i < limit; i++) {
      var joined = rows[i].map(function (c) { return txt(c).toLowerCase(); });
      var ok = mustContain.every(function (need) {
        return joined.some(function (c) { return c === need || c.indexOf(need) === 0; });
      });
      if (ok) return i;
    }
    return -1;
  }

  function colOf(headerRow, candidates) {
    for (var c = 0; c < candidates.length; c++) {
      var want = candidates[c].toLowerCase();
      for (var i = 0; i < headerRow.length; i++) {
        if (txt(headerRow[i]).toLowerCase() === want) return i;
      }
    }
    for (var c2 = 0; c2 < candidates.length; c2++) {
      var frag = candidates[c2].toLowerCase();
      for (var j = 0; j < headerRow.length; j++) {
        if (txt(headerRow[j]).toLowerCase().indexOf(frag) === 0) return j;
      }
    }
    return -1;
  }

  // ------------------------------------------------------- directory resolver

  /* Resolves sheet hotel names to directory ids, creating fallback entries for
     names the directory does not carry so referential integrity holds. */
  function makeResolver(directory, report) {
    var usedIds = {};
    directory.forEach(function (d) { if (d.id) usedIds[d.id] = true; });

    var byNorm = {};
    directory.forEach(function (d) {
      var k = dnorm(d.name);
      if (k && !byNorm[k]) byNorm[k] = d;
    });

    function uniqueId(base) {
      var id = base || 'hotel';
      var out = id, n = 1;
      while (usedIds[out]) { out = id + '-' + n; n++; }
      usedIds[out] = true;
      return out;
    }

    /* Matching runs on whole tokens rather than raw substrings.

       The previous migration ended with an unguarded `dk.includes(k)`
       fallback, which silently mis-joined short names: a three-letter
       property name can occur mid-word inside an unrelated longer name, and
       whichever directory entry came first won. That misattributed a real
       allotment to the wrong property, in a different area and from a
       different supplier.

       Aligning on whole tokens makes that impossible, while still matching
       the legitimate case where the sheet abbreviates a name to its leading
       words ('Foo' -> 'Foo Hotel'). */
    function tokensOf(s) { return s ? s.split(' ').filter(Boolean) : []; }

    function tokenPrefixMatches(k) {
      var kt = tokensOf(k);
      if (!kt.length) return [];
      var out = [];
      Object.keys(byNorm).forEach(function (dk) {
        var dt = tokensOf(dk);
        if (!dt.length) return;
        var shortSide = kt.length <= dt.length ? kt : dt;
        var longSide = kt.length <= dt.length ? dt : kt;
        for (var i = 0; i < shortSide.length; i++) {
          if (shortSide[i] !== longSide[i]) return;
        }
        out.push(byNorm[dk]);
      });
      return out;
    }

    return function resolve(name, contextType) {
      var k = dnorm(name);
      if (!k) return null;

      if (NAME_CORRECTIONS[k] && usedIds[NAME_CORRECTIONS[k]]) return NAME_CORRECTIONS[k];
      if (byNorm[k]) return byNorm[k].id;

      // Whole-token prefix in either direction: 'iro' <-> 'iro hotel'
      var cands = tokenPrefixMatches(k);
      if (cands.length) {
        if (cands.length > 1) {
          report.ambiguous.push({
            sheetName: txt(name),
            matched: cands[0].name + ' (' + cands[0].id + ')',
            alternatives: cands.slice(1, 4).map(function (c) { return c.name + ' (' + c.id + ')'; })
          });
        }
        return cands[0].id;
      }

      // Guarded raw containment as a last resort, long keys only
      var hit = null;
      Object.keys(byNorm).some(function (dk) {
        if (dk && Math.min(dk.length, k.length) >= 8 &&
            (dk.indexOf(k) !== -1 || k.indexOf(dk) !== -1)) { hit = byNorm[dk]; return true; }
        return false;
      });
      if (hit) return hit.id;

      var entry = {
        id: uniqueId(slugify(name)),
        name: txt(name),
        board: 'BB',
        stars: '3',
        supplier: 'Unspecified (added on import)',
        type: contextType || 'Allotment',
        area: '',
        place: ''
      };
      directory.push(entry);
      byNorm[k] = entry;
      report.addedHotels.push(entry.name);
      return entry.id;
    };
  }

  // --------------------------------------------------------------- sheet readers

  function readAllotments(XLSX, wb, resolve, report) {
    var sheet = findSheet(wb, ['Allotment Rooms', 'rooms']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);
    var hi = headerIndex(rows, ['hotel', 'rooms types']);
    if (hi < 0) { report.warnings.push('Allotment sheet "' + sheet + '": header row not recognised.'); return null; }

    var H = rows[hi];
    var cHotel = colOf(H, ['Hotel']);
    var cLoc = colOf(H, ['Location']);
    var cRooms = colOf(H, ['Rooms']);
    var cTypes = colOf(H, ['Rooms Types', 'Room Types']);
    var cRem = colOf(H, ['REMAINING']);
    var cNotes = colOf(H, ['Notes']);

    // Operator columns are everything between "Rooms Types" and "REMAINING"
    var opCols = [];
    for (var i = cTypes + 1; i < H.length; i++) {
      if (cRem >= 0 && i >= cRem) break;
      var label = txt(H[i]);
      if (!label) continue;
      var id = opIdFromCode(label);
      if (id) opCols.push({ col: i, id: id, label: label });
    }
    if (!opCols.length) { report.warnings.push('Allotment sheet: no operator columns found.'); return null; }
    report.operatorColumns = opCols.map(function (o) { return o.label + '→' + o.id; });

    var byHotel = {};
    var order = [];

    for (var r = hi + 1; r < rows.length; r++) {
      var row = rows[r];
      var hotelName = txt(row[cHotel]);
      if (!hotelName) continue;

      // The sheet ends with a live-formula TOTAL row — never a hotel
      if (/^(grand\s+)?(total|sum)$/i.test(hotelName)) continue;

      var typeCell = txt(row[cTypes]);
      var roomCount = Math.max(0, Math.round(num(row[cRooms])));
      var byOp = {};
      opCols.forEach(function (o) {
        var n = num(row[o.col]);
        if (n > 0) byOp[o.id] = n;
      });

      /* A row is meaningful if it names a room type OR carries rooms/allotment.
         Both halves matter:
           - Rooms Types is sometimes blank while rooms and an allotment exist,
             in which case the type falls back to "Room" because validateData
             requires a non-empty type.
           - A named type can legitimately have zero rooms and zero allotment,
             recording a contracted grade that currently holds none. */
      if (!typeCell && !roomCount && !Object.keys(byOp).length) continue;

      var hid = resolve(hotelName, 'Allotment');
      if (!hid) continue;

      var rt = parseRoomType(typeCell);

      if (!byHotel[hid]) { byHotel[hid] = { hotelId: hid, rooms: [], notes: [] }; order.push(hid); }
      var note = cNotes >= 0 ? txt(row[cNotes]) : '';
      if (note && byHotel[hid].notes.indexOf(note) === -1) byHotel[hid].notes.push(note);

      byHotel[hid].rooms.push({
        type: rt.type || 'Room',
        pax: rt.pax,
        count: roomCount,
        byOp: byOp,
        remaining: cRem >= 0 ? Math.max(0, Math.round(num(row[cRem]))) : 0
      });
    }

    var out = order.map(function (id) { return byHotel[id]; });
    report.counts.hotels = out.length;
    report.counts.rooms = out.reduce(function (a, h) { return a + h.rooms.length; }, 0);
    return out;
  }

  function readStopSales(XLSX, wb, resolve, report) {
    var sheet = findSheet(wb, ['Stop Sales & Mapping', 'stop sales informations', 'stop sales']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);
    var hi = headerIndex(rows, ['hotel', 'room']);
    if (hi < 0) { report.warnings.push('Stop sales sheet "' + sheet + '": header row not recognised.'); return null; }

    var H = rows[hi];
    var cHotel = colOf(H, ['Hotel']);
    var cRoom = colOf(H, ['Room (as sold)', 'Room']);
    var cCorrect = colOf(H, ['Correct contracted room', 'Correct room', 'Correct']);
    var cRemarks = colOf(H, ['Remarks']);

    var stopSales = [];
    var peakOpened = [];
    var inPeakSection = false;

    for (var r = hi + 1; r < rows.length; r++) {
      var row = rows[r];
      var a = txt(row[cHotel]);
      var room = cRoom >= 0 ? txt(row[cRoom]) : '';
      var correct = cCorrect >= 0 ? txt(row[cCorrect]) : '';
      var remarks = cRemarks >= 0 ? txt(row[cRemarks]) : '';

      // The sheet ends with a "PEAK POINT — hotels already opened" banner,
      // after which each row is just a hotel name.
      if (/peak\s*point/i.test(a)) { inPeakSection = true; continue; }
      if (inPeakSection) {
        if (!a) continue;
        var pid = resolve(a, 'Peak Point');
        if (pid && peakOpened.indexOf(pid) === -1) peakOpened.push(pid);
        continue;
      }

      // Rows where the hotel name landed in the room column
      if (!a && room && MISPLACED_HOTEL_NAMES.indexOf(room.toUpperCase()) !== -1) {
        a = room; room = '';
      }
      if (!a && !room && !remarks) continue;
      if (!a) continue;

      var hid = resolve(a, 'StopSale Only');
      if (!hid) continue;
      stopSales.push({ hotelId: hid, room: room, correctRoom: correct, remarks: remarks });
    }

    report.counts.stopSales = stopSales.length;
    report.counts.peakOpened = peakOpened.length;
    return { stopSales: stopSales, peakOpened: peakOpened };
  }

  function readExclusivities(XLSX, wb, resolve, report) {
    // test.xlsx carries a dedicated sheet; the Bible encodes it on Hotels
    var sheet = findSheet(wb, ['exclusivities', 'exclusivity']);
    if (sheet) {
      var rows = rowsOf(XLSX, wb, sheet);
      // Header is ["", "Trend", "T.O", ""] — find it by the Trend/T.O pair
      var hi = -1;
      for (var i = 0; i < Math.min(rows.length, 8); i++) {
        var j = rows[i].map(function (c) { return txt(c).toLowerCase(); });
        if (j.indexOf('trend') !== -1 && (j.indexOf('t.o') !== -1 || j.indexOf('to') !== -1)) { hi = i; break; }
      }
      if (hi < 0) { report.warnings.push('Exclusivities sheet: header row not recognised.'); return null; }
      var H = rows[hi];
      var cTrend = colOf(H, ['Trend']);
      var cTo = colOf(H, ['T.O', 'TO']);
      var cHotel = 0;
      var cOp = Math.max(cTrend, cTo) + 1;

      var out = [];
      for (var r = hi + 1; r < rows.length; r++) {
        var name = txt(rows[r][cHotel]);
        if (!name) continue;
        var hid = resolve(name, 'Exclusivity Only');
        if (!hid) continue;
        var opRaw = txt(rows[r][cOp]);
        out.push({
          hotelId: hid,
          trend: txt(rows[r][cTrend]),
          to: txt(rows[r][cTo]),
          operatorId: opRaw ? (opIdFromCode(opRaw) || '') : ''
        });
      }
      report.counts.exclusivities = out.length;
      return out;
    }

    var hSheet = findSheet(wb, ['Hotels']);
    if (!hSheet) return null;
    report.warnings.push('No dedicated exclusivities sheet; derived from the Hotels sheet "Exclusive to" column, which records fewer agreements than a full exclusivities tab.');
    var hrows = rowsOf(XLSX, wb, hSheet);
    var hhi = headerIndex(hrows, ['hotel', 'exclusive']);
    if (hhi < 0) return null;
    var HH = hrows[hhi];
    var cH = colOf(HH, ['Hotel']);
    var cEx = colOf(HH, ['Exclusive to', 'Exclusive']);
    var res = [];
    for (var k = hhi + 1; k < hrows.length; k++) {
      var nm = txt(hrows[k][cH]);
      var ex = txt(hrows[k][cEx]);
      if (!nm || !ex || ex === '—' || /^-+$/.test(ex)) continue;
      var id2 = resolve(nm, 'Exclusivity Only');
      if (!id2) continue;
      var opName = ex.replace(/\(.*?\)/g, '').trim();
      res.push({ hotelId: id2, trend: 'YES', to: 'YES', operatorId: opIdFromCode(opName) || '' });
    }
    report.counts.exclusivities = res.length;
    return res;
  }

  function readFlights(XLSX, wb, report) {
    var sheet = findSheet(wb, ['Flights', 'flight dates']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);

    // Header is either ["Operator","HER period",...] or ["","HER","SEATS","DAYS","","CHQ",...]
    var hi = -1, style = '';
    for (var i = 0; i < Math.min(rows.length, 8); i++) {
      var j = rows[i].map(function (c) { return txt(c).toLowerCase(); });
      if (j.some(function (c) { return c.indexOf('her period') === 0; })) { hi = i; style = 'bible'; break; }
      if (j.indexOf('her') !== -1 && j.indexOf('seats') !== -1) { hi = i; style = 'raw'; break; }
    }
    if (hi < 0) { report.warnings.push('Flights sheet: header row not recognised.'); return null; }

    var H = rows[hi], cOp, cHP, cHS, cHD, cCP, cCS, cCD;
    if (style === 'bible') {
      cOp = colOf(H, ['Operator']); cHP = colOf(H, ['HER period']); cHS = colOf(H, ['HER seats']);
      cHD = colOf(H, ['HER days']); cCP = colOf(H, ['CHQ period']); cCS = colOf(H, ['CHQ seats']); cCD = colOf(H, ['CHQ days']);
    } else {
      // ["", "HER", "SEATS", "DAYS", "", "CHQ", "SEATS", "DAYS"]
      var herAt = H.findIndex(function (c) { return txt(c).toUpperCase() === 'HER'; });
      var chqAt = H.findIndex(function (c) { return txt(c).toUpperCase() === 'CHQ'; });
      cOp = 0; cHP = herAt; cHS = herAt + 1; cHD = herAt + 2;
      cCP = chqAt; cCS = chqAt + 1; cCD = chqAt + 2;
    }

    var out = [];
    for (var r = hi + 1; r < rows.length; r++) {
      var opRaw = txt(rows[r][cOp]);
      if (!opRaw) continue;
      var id = opIdFromCode(opRaw);
      if (!id) continue;
      out.push({
        operatorId: id,
        herP: txt(rows[r][cHP]), herS: rows[r][cHS] === '' ? '' : rows[r][cHS], herD: rows[r][cHD] === '' ? '' : rows[r][cHD],
        chqP: cCP >= 0 ? txt(rows[r][cCP]) : '', chqS: cCS >= 0 && rows[r][cCS] !== '' ? rows[r][cCS] : '', chqD: cCD >= 0 && rows[r][cCD] !== '' ? rows[r][cCD] : ''
      });
    }
    report.counts.flights = out.length;
    return out;
  }

  /* The calendar is one wide grid per airport: a block header row carrying the
     airport code and the month names at their starting columns, then day
     numbers, weekday letters, a '*' flight-day row, then one row per
     programme whose cells hold seat counts on operating days. */
  function readArrivals(XLSX, wb, report) {
    var sheet = findSheet(wb, ['Arrival Calendar', 'flight dates per arrival']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);

    var blocks = [];
    for (var i = 0; i < rows.length; i++) {
      var first = txt(rows[i][0]).toUpperCase();
      if (first === 'HER' || first === 'CHQ') blocks.push({ air: first, at: i });
    }
    if (!blocks.length) { report.warnings.push('Arrival calendar: no HER/CHQ block headers found.'); return null; }

    var days = null;
    var result = { days: [], HER: [], CHQ: [] };

    blocks.forEach(function (block, bi) {
      var end = bi + 1 < blocks.length ? blocks[bi + 1].at : rows.length;
      var headerRow = rows[block.at];
      var dayRow = rows[block.at + 1] || [];
      var dowRow = rows[block.at + 2] || [];

      // Month name -> starting column
      var monthAt = [];
      for (var c = 0; c < headerRow.length; c++) {
        var mv = txt(headerRow[c]).toUpperCase();
        if (MONTH_ABBR[mv]) monthAt.push({ col: c, m: MONTH_ABBR[mv] });
      }

      function monthForCol(col) {
        var m = '';
        for (var k = 0; k < monthAt.length; k++) if (col >= monthAt[k].col) m = monthAt[k].m;
        return m;
      }

      // Build the day axis once, from the first block
      if (!days) {
        days = [];
        for (var col = 1; col < dayRow.length; col++) {
          var d = num(dayRow[col]);
          if (!d) continue;
          days.push({ col: col, d: d, dow: txt(dowRow[col]), m: monthForCol(col) });
        }
        result.days = days;
      }

      // Programme rows: skip the day/dow/flag rows
      for (var r = block.at + 3; r < end; r++) {
        var label = txt(rows[r][0]);
        if (!label) continue;
        // The '*' flag row has no label, so anything labelled is a programme
        var flags = [], seats = [], any = false;
        for (var di = 0; di < days.length; di++) {
          var cell = rows[r][days[di].col];
          var s = txt(cell);
          var on = s !== '' && s !== '—';
          flags.push(on ? 1 : 0);
          seats.push(on ? Math.round(num(cell)) : 0);
          if (on) any = true;
        }
        if (!any) continue;
        result[block.air].push({
          label: label,
          days: flags,
          // Per-date seat counts, which the previous pipeline discarded.
          // Additive: consumers fall back to the flights table when absent.
          seatsByDay: seats
        });
      }
    });

    report.counts.arrivalDays = result.days.length;
    report.counts.arrivalRows = result.HER.length + result.CHQ.length;
    return result;
  }

  function readContacts(XLSX, wb, report) {
    var sheet = findSheet(wb, ['Contacts']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);
    var hi = headerIndex(rows, ['area', 'phone']);
    if (hi < 0) { report.warnings.push('Contacts sheet: header row not recognised.'); return null; }
    var H = rows[hi];
    var cGroup = colOf(H, ['Operator group', 'Group']);
    var cArea = colOf(H, ['Area']);
    var cName = colOf(H, ['Contact', 'Name']);
    var cPhone = colOf(H, ['Phone']);
    var cStaff = colOf(H, ['Staff']);

    var out = [];
    for (var r = hi + 1; r < rows.length; r++) {
      var name = txt(rows[r][cName]);
      var phone = txt(rows[r][cPhone]);
      if (!name && !phone) continue;
      out.push({
        group: cGroup >= 0 ? txt(rows[r][cGroup]) : '',
        area: cArea >= 0 ? txt(rows[r][cArea]) : '',
        name: name,
        phone: phone,
        staff: cStaff >= 0 ? txt(rows[r][cStaff]) : ''
      });
    }
    report.counts.contacts = out.length;
    return out;
  }

  function readTax(XLSX, wb, report) {
    var sheet = findSheet(wb, ['hotel info', 'tax']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);
    var out = [];
    for (var r = 0; r < rows.length; r++) {
      var stars = txt(rows[r][0]);
      if (!/^\d\s*\*/.test(stars)) continue;
      out.push({ stars: stars.replace(/\s+/g, ''), rate: num(rows[r][1]) });
    }
    if (!out.length) return null;
    report.counts.tax = out.length;
    return out;
  }

  /* Operators are merged: the sheet refreshes descriptive fields, while the
     hotel-relation arrays (guaranty / allotment / exclusive) are kept from the
     existing database because they are id-joined and not fully derivable here. */
  function readOperators(XLSX, wb, existing, report) {
    var sheet = findSheet(wb, ['Operators (Quick-Ref)', 'Operators']);
    if (!sheet) return null;
    var rows = rowsOf(XLSX, wb, sheet);
    var hi = headerIndex(rows, ['operator', 'market']);
    if (hi < 0) return null;
    var H = rows[hi];
    var cName = colOf(H, ['Operator']);
    var cMarket = colOf(H, ['Market']);
    var cType = colOf(H, ['Type']);
    var cChannel = colOf(H, ['Booking channel', 'Channel']);
    var cAir = colOf(H, ['Airports']);

    var byId = {};
    existing.forEach(function (o) { if (o.id) byId[o.id] = o; });

    var seen = {};
    for (var r = hi + 1; r < rows.length; r++) {
      var nm = txt(rows[r][cName]);
      if (!nm) continue;
      var id = slugify(nm);
      if (!id || seen[id]) continue;
      seen[id] = true;
      var prev = byId[id] || {};
      byId[id] = {
        id: id,
        name: nm,
        market: cMarket >= 0 ? txt(rows[r][cMarket]) : (prev.market || ''),
        type: cType >= 0 ? txt(rows[r][cType]) : (prev.type || ''),
        channel: cChannel >= 0 ? txt(rows[r][cChannel]) : (prev.channel || ''),
        airports: cAir >= 0 ? txt(rows[r][cAir]) : (prev.airports || ''),
        guarantyHotels: prev.guarantyHotels || [],
        allotHotels: prev.allotHotels || [],
        exclHotels: prev.exclHotels || []
      };
    }

    var out = Object.keys(byId).map(function (k) { return byId[k]; });
    report.counts.operators = out.length;
    return out;
  }

  // ------------------------------------------------------------------- entry

  /**
   * @param {object} XLSX     SheetJS namespace
   * @param {ArrayBuffer} buf workbook bytes
   * @param {object} current  existing database (preserved where the sheets are silent)
   * @returns {{data: object, report: object}}
   */
  function importWorkbook(XLSX, buf, current) {
    loadMappings(current);
    var wb = XLSX.read(buf, { type: 'array', cellDates: false });

    var report = {
      sheets: (wb.SheetNames || []).slice(),
      used: [],
      counts: {},
      addedHotels: [],
      warnings: [],
      ambiguous: [],
      operatorColumns: []
    };

    // Deep clone so a failed import cannot leave the live database half-written
    var base = JSON.parse(JSON.stringify(current || {}));
    var directory = Array.isArray(base.directory) ? base.directory : [];
    var resolve = makeResolver(directory, report);

    var hotels = readAllotments(XLSX, wb, resolve, report);
    var stops = readStopSales(XLSX, wb, resolve, report);
    var excl = readExclusivities(XLSX, wb, resolve, report);
    var flights = readFlights(XLSX, wb, report);
    var arrivals = readArrivals(XLSX, wb, report);
    var contacts = readContacts(XLSX, wb, report);
    var tax = readTax(XLSX, wb, report);
    var operators = readOperators(XLSX, wb, Array.isArray(base.operators) ? base.operators : [], report);

    if (hotels) { base.hotels = hotels; report.used.push('Allotment rooms'); }
    if (stops) { base.stopSales = stops.stopSales; base.peakOpened = stops.peakOpened; report.used.push('Stop sales'); }
    if (excl) { base.exclusivities = excl; report.used.push('Exclusivities'); }
    if (flights) { base.flights = flights; report.used.push('Flights'); }
    if (arrivals) { base.arrivals = arrivals; report.used.push('Arrival calendar'); }
    if (contacts) { base.contacts = contacts; report.used.push('Contacts'); }
    if (tax) { base.tax = tax; report.used.push('Tax'); }
    if (operators) { base.operators = operators; report.used.push('Operators'); }
    base.directory = directory;

    // Every operator id the data references must exist in operators, or
    // validateData rejects the import.
    var opIds = {};
    (base.operators || []).forEach(function (o) { if (o.id) opIds[o.id] = true; });
    var missing = {};
    function need(id) { if (id && !opIds[id]) missing[id] = true; }
    (base.hotels || []).forEach(function (h) {
      (h.rooms || []).forEach(function (r) { Object.keys(r.byOp || {}).forEach(need); });
    });
    (base.exclusivities || []).forEach(function (e) { need(e.operatorId); });
    (base.flights || []).forEach(function (f) { need(f.operatorId); });

    Object.keys(missing).forEach(function (id) {
      base.operators.push({
        id: id,
        name: id.replace(/-/g, ' ').replace(/\b\w/g, function (c) { return c.toUpperCase(); }),
        market: '', type: '', channel: '', airports: '',
        guarantyHotels: [], allotHotels: [], exclHotels: []
      });
      opIds[id] = true;
      report.warnings.push('Operator "' + id + '" was referenced by the sheets but absent from the operators list; a stub entry was added.');
    });

    // Roster + display names the console reads on load
    var tallies = {};
    (base.hotels || []).forEach(function (h) {
      (h.rooms || []).forEach(function (r) {
        Object.keys(r.byOp || {}).forEach(function (k) { tallies[k] = (tallies[k] || 0) + (r.byOp[k] || 0); });
      });
    });
    var roster = Object.keys(tallies).sort(function (a, b) { return tallies[b] - tallies[a] || a.localeCompare(b); });
    var opFull = {};
    (base.operators || []).forEach(function (o) { opFull[o.id] = o.name; });

    base.meta = {
      season: (base.meta && base.meta.season) || String(new Date().getFullYear()),
      source: 'xlsx import',
      generated: new Date().toISOString().slice(0, 10),
      ops: roster,
      opFull: opFull,
      // Carried forward, or the next import loses its lookup tables
      importMappings: (current && current.meta && current.meta.importMappings) || undefined
    };
    if (!base.meta.importMappings) delete base.meta.importMappings;

    report.counts.directory = directory.length;
    return { data: base, report: report };
  }

  var api = { importWorkbook: importWorkbook, parseRoomType: parseRoomType, dnorm: dnorm, slugify: slugify, opIdFromCode: opIdFromCode };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.XlsxImport = api;
})(typeof window !== 'undefined' ? window : globalThis);
