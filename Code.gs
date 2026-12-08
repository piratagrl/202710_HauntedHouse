/**
 * HAUNTED OFFICE — October 2027
 * Standalone Google Apps Script Backend (Code.gs)
 * Uses native SpreadsheetApp, Session, LockService, and HtmlService.
 * Zero external APIs or third-party servers.
 */

const PLAYERS_SHEET_NAME = 'Players';
const ESCAPE_LOG_SHEET_NAME = 'EscapeLog';
const FREEZE_TIMESTAMP_MS = new Date('2027-11-01T00:00:00-07:00').getTime();

const PLAYERS_HEADERS = [
  'Email',
  'Alias',
  'SpookPoints',
  'BuildingsCleared',
  'Lives',
  'MaxLives',
  'WeaponDurability',
  'HasMasterKey',
  'Potions',
  'DuctTape',
  'RelicsHeldJSON',
  'CurrentFloor',
  'CurrentRoomId',
  'ActiveEncounterJSON',
  'ActivePuzzleJSON',
  'PersonalBuildingJSON',
];

const ESCAPE_LOG_HEADERS = [
  'Timestamp',
  'Email',
  'BuildingNumber',
  'FinalPoints',
];

const MONSTER_META = {
  ghost_pedestrian: {
    name: 'Ghost Pedestrian',
    title: 'Class-I Spectral False Positive',
    points: 75,
    potionPoints: 100,
    maxHp: 8,
    desc: 'A translucent figure drifting across the aisle, tripping every ultrasonic and LiDAR proximity alarm even though nothing solid is there.',
  },
  winged_cone: {
    name: 'Winged Traffic Cone',
    title: 'Airborne Reflective Menace',
    points: 75,
    potionPoints: 100,
    maxHp: 8,
    desc: 'A reflective orange construction cone sprouting leathery bat wings, dive-bombing from the drop-ceiling tiles.',
  },
  redlight_spider: {
    name: 'Forever-Red-Light Spider',
    title: 'Eight-Eyed Signal Stalker',
    points: 75,
    potionPoints: 100,
    maxHp: 8,
    desc: 'A shadowy arachnid crouching between server racks with eight glowing crimson traffic-light eyes that never turn green.',
  },
  rooftop_cone_alpha: {
    name: 'Rooftop Winged Cone Alpha',
    title: 'Apex Buffet Ambush',
    points: 150,
    potionPoints: 175,
    maxHp: 12,
    desc: 'A towering reflective barricade cone with six-foot bat wings guarding the abandoned pizza trays under the October moon!',
  },
  rooftop_satellite_spider: {
    name: 'Giant Satellite Spider',
    title: 'Apex Rooftop Ambush',
    points: 150,
    potionPoints: 175,
    maxHp: 12,
    desc: 'A massive dish-nesting arachnid with eight pulsing red beacon eyes descending from the rooftop telemetry mast!',
  },
};

function getMonsterMaxHp_(monster, floor) {
  if (monster === 'rooftop_cone_alpha' || monster === 'rooftop_satellite_spider') {
    return 12;
  }
  const clamped = Math.max(1, Math.min(4, Number(floor) || 1));
  return 1 + clamped * 2;
}

function getMonsterPoints_(monster, floor, isPotion) {
  const meta = MONSTER_META[monster];
  const bonus = Math.max(0, Math.min(4, Number(floor) || 1) - 1) * 25;
  return (isPotion ? meta.potionPoints : meta.points) + bonus;
}

const RELIC_META = {
  brass_joystick: 'Brass Joystick',
  sapphire_lens: 'Sapphire Sensor Lens',
  platinum_killswitch: 'Platinum Kill-Switch',
};

const FLOOR_CONFIG = {
  1: { name: 'Floor 1', subtitle: 'Pitch-Black Ground Level', isOutdoorMoonlit: false },
  2: { name: 'Floor 2', subtitle: 'Unlit Interior Level', isOutdoorMoonlit: false },
  3: { name: 'Floor 3', subtitle: 'Unlit Interior Level', isOutdoorMoonlit: false },
  4: { name: 'Floor 4', subtitle: 'Unlit Interior Level', isOutdoorMoonlit: false },
  5: { name: 'Rooftop', subtitle: 'Moonlit Open-Air Deck', isOutdoorMoonlit: true },
};

const ROOM_FLAVOR = {
  lobby_exit: {
    names: ['Main Lobby & Exit'],
    descriptions: [
      'A glowing green EXIT sign hums above locked glass doors. The security badge reader awaits all 3 Golden Override Console components.',
    ],
  },
  breakroom: {
    names: ['Night-Shift Breakroom', 'Espresso Alcove', 'Vending Annex'],
    descriptions: [
      'Cold fluorescent tubes flicker above a burnt coffee carafe and a softly rattling vending machine. A crumpled operator log lies on the table.',
      'Stale donuts petrify beside an industrial espresso bar. Something tapped on the microwave glass from the inside.',
    ],
  },
  stairwell: {
    names: ['Concrete Stairwell'],
    descriptions: [
      'Echoing steel risers spiral into the dark above and below. Yellow safety tape peels off the handrail.',
    ],
  },
  elevator: {
    names: ['Service Elevator Shaft'],
    descriptions: [
      'The heavy freight cage shudders behind ribbed steel doors. Its floor indicator blinks "OCT 31" on a loop.',
    ],
  },
  cubicles: {
    names: ['Cubicle Bay A', 'Dispatch Pod B', 'Night Ops Bullpen', 'Annotation Row'],
    descriptions: [
      'You feel along the fabric wall of a dark cubicle. A dusty headset whispers static, and a sticky note reads "DO NOT REBOOT" in faded red ink.',
      'Cyan CRT-era diagnostic screens illuminate rows of empty ergonomic chairs slowly spinning on their casters.',
    ],
  },
  server_crypt: {
    names: ['Server Crypt North', 'LiDAR Replay Vault', 'Cold Aisle Rack 7', 'Telemetry Bus Room'],
    descriptions: [
      'Towering matte-black server cabinets exhale icy air while status LEDs blink like watchful eyes in the fog.',
      'Network topology diagrams glow faintly on a glass whiteboard. Coils of fiber-optic cable slither softly across the raised tiles.',
    ],
  },
  conference: {
    names: ['War Room Zero', 'Incident Review Suite', 'Glass Briefing Room'],
    descriptions: [
      'A dry-erase marker hovers slightly above the glass table before clattering down. Ghostly bounding boxes drift on the projector.',
    ],
  },
  executive: {
    names: ['VP of Autonomy Suite', 'Corner Penthouse Office', 'Boardroom Observatory'],
    descriptions: [
      'Cracked floor-to-ceiling windows rattle in the October wind, framing dark palm silhouettes against the distant desert hills.',
      'Mahogany paneling groans under invisible footsteps. A brass nameplate hangs crookedly from one nail.',
    ],
  },
  supply_closet: {
    names: ['Custodial Supply Closet', 'Hardware Crib', 'Field Kit Locker'],
    descriptions: [
      'Shelves of spare mechanical keyboards, zip-ties, and silver duct tape smell faintly of ozone and floor wax.',
    ],
  },
  rooftop_buffet: {
    names: ['Pizza Party Catering Deck'],
    descriptions: [
      'Pale moonlight illuminates folding banquet tables loaded with forgotten pepperoni pizza boxes, sub platters, and tangled October party streamers.',
    ],
  },
  rooftop_terrace: {
    names: ['Pizza Party Open Patio'],
    descriptions: [
      'The wide-open rooftop party area stretches out beneath the October moon with coolers, overturned lawn chairs, and dead string lights along the parapet rail.',
    ],
  },
  rooftop_satellite: {
    names: ['Pizza Party Observation Wing'],
    descriptions: [
      'A slowly rotating satellite dish looms beside the open-air catering tables, humming softly under the cool moonlight.',
    ],
  },
};

function doGet() {
  ensureSheetsInitialized_();
  if (isFrozen_()) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('Seasonal Break — Coming Soon')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('HAUNTED OFFICE — October 2027')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getConstructionHtml() {
  return HtmlService.createHtmlOutputFromFile('construction').getContent();
}

function isFrozen_() {
  return Date.now() >= FREEZE_TIMESTAMP_MS;
}

function getOperatorEmail_() {
  const email = Session.getActiveUser().getEmail();
  if (email && email.trim() !== '') {
    return email.trim().toLowerCase();
  }
  return 'operator@av-response.local';
}

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheetsInitialized_() {
  const ss = getSpreadsheet_();
  let playersSheet = ss.getSheetByName(PLAYERS_SHEET_NAME);
  if (!playersSheet) {
    playersSheet = ss.insertSheet(PLAYERS_SHEET_NAME);
    playersSheet.getRange(1, 1, 1, PLAYERS_HEADERS.length).setValues([PLAYERS_HEADERS]);
    playersSheet.setFrozenRows(1);
  } else if (playersSheet.getLastRow() === 0) {
    playersSheet.getRange(1, 1, 1, PLAYERS_HEADERS.length).setValues([PLAYERS_HEADERS]);
    playersSheet.setFrozenRows(1);
  }

  let logSheet = ss.getSheetByName(ESCAPE_LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(ESCAPE_LOG_SHEET_NAME);
    logSheet.getRange(1, 1, 1, ESCAPE_LOG_HEADERS.length).setValues([ESCAPE_LOG_HEADERS]);
    logSheet.setFrozenRows(1);
  } else if (logSheet.getLastRow() === 0) {
    logSheet.getRange(1, 1, 1, ESCAPE_LOG_HEADERS.length).setValues([ESCAPE_LOG_HEADERS]);
    logSheet.setFrozenRows(1);
  }
  return { playersSheet: playersSheet, logSheet: logSheet };
}

function randInt_(min, max) {
  return Math.floor(Math.random() * (max - min + 1)) + min;
}

function pickRandom_(arr) {
  return arr[Math.floor(Math.random() * arr.length)];
}

function shuffle_(arr) {
  const copy = arr.slice();
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const tmp = copy[i];
    copy[i] = copy[j];
    copy[j] = tmp;
  }
  return copy;
}

function makeRoomId_(floor, row, col) {
  return 'f' + floor + '_r' + row + '_c' + col;
}

function makeDoorId_(floor, a, b) {
  return a < b ? floor + ':' + a + ':' + b : floor + ':' + b + ':' + a;
}

function createRoom_(floor, row, col, kind, opts) {
  const flavor = ROOM_FLAVOR[kind];
  const o = opts || {};
  return {
    id: makeRoomId_(floor, row, col),
    floor: floor,
    row: row,
    col: col,
    name: o.name || pickRandom_(flavor.names),
    kind: kind,
    description: o.description || pickRandom_(flavor.descriptions),
    discovered: Boolean(o.discovered),
    stairsUp: Boolean(o.stairsUp),
    stairsDown: Boolean(o.stairsDown),
    elevatorUp: Boolean(o.elevatorUp),
    elevatorDown: Boolean(o.elevatorDown),
    isLobbyExit: Boolean(o.isLobbyExit),
    hasBuffet: Boolean(o.hasBuffet),
    buffetUsedCount: 0,
    monster: o.monster || null,
    monsterDefeated: false,
    retreatedWarning: false,
    relic: o.relic || null,
    supply: o.supply || null,
    knownWalls: {},
    knownLockedDoors: {},
    knownOpenDoors: {},
  };
}

function getNeighbors_(row, col) {
  const res = [];
  if (row > 0) res.push({ row: row - 1, col: col });
  if (row < 1) res.push({ row: row + 1, col: col });
  if (col > 0) res.push({ row: row, col: col - 1 });
  if (col < 3) res.push({ row: row, col: col + 1 });
  return res;
}

function sameCoordPair_(a, b) {
  return a.row === b.row && a.col === b.col;
}

function pickCoordExcluding_(excludes) {
  const all = [];
  for (let r = 0; r < 2; r++) {
    for (let c = 0; c < 4; c++) {
      let excluded = false;
      for (let i = 0; i < excludes.length; i++) {
        if (excludes[i].row === r && excludes[i].col === c) {
          excluded = true;
          break;
        }
      }
      if (!excluded) all.push({ row: r, col: c });
    }
  }
  return pickRandom_(all);
}

function buildIndoorFloor_(floor, shafts) {
  const targetRooms = randInt_(6, 8);
  const placed = {};
  const placedList = [];

  function addCell(r, c) {
    const key = r + ',' + c;
    if (!placed[key]) {
      placed[key] = { row: r, col: c };
      placedList.push(placed[key]);
    }
  }

  if (shafts.stairUp) addCell(shafts.stairUp.row, shafts.stairUp.col);
  if (shafts.stairDown) addCell(shafts.stairDown.row, shafts.stairDown.col);
  if (shafts.elevUp) addCell(shafts.elevUp.row, shafts.elevUp.col);
  if (shafts.elevDown) addCell(shafts.elevDown.row, shafts.elevDown.col);
  let floor1SecondCoord = null;
  if (floor === 1) {
    addCell(1, 0);
    const directCandidates = [{ row: 0, col: 0 }, { row: 1, col: 1 }].filter(function (n) {
      const hitStair = shafts.stairUp && sameCoordPair_(n, shafts.stairUp);
      const hitElev = shafts.elevUp && sameCoordPair_(n, shafts.elevUp);
      return !hitStair && !hitElev;
    });
    if (directCandidates.length > 0) {
      floor1SecondCoord = pickRandom_(directCandidates);
      addCell(floor1SecondCoord.row, floor1SecondCoord.col);
    }
  }

  const edges = {};
  function addEdge(r1, c1, r2, c2) {
    const a = makeRoomId_(floor, r1, c1);
    const b = makeRoomId_(floor, r2, c2);
    const key = a < b ? a + '|' + b : b + '|' + a;
    edges[key] = [a, b];
  }

  const coords = placedList.slice();
  for (let i = 1; i < coords.length; i++) {
    let curR = coords[0].row;
    let curC = coords[0].col;
    const target = coords[i];
    while (curR !== target.row || curC !== target.col) {
      const nextR = curR !== target.row ? curR + (target.row > curR ? 1 : -1) : curR;
      const nextC = curR === target.row && curC !== target.col ? curC + (target.col > curC ? 1 : -1) : curC;
      addCell(nextR, nextC);
      addEdge(curR, curC, nextR, nextC);
      curR = nextR;
      curC = nextC;
    }
  }
  if (floor === 1 && floor1SecondCoord) {
    addEdge(1, 0, floor1SecondCoord.row, floor1SecondCoord.col);
  }

  let safety = 0;
  while (placedList.length < targetRooms && safety < 100) {
    safety++;
    const base = pickRandom_(placedList);
    const candidates = shuffle_(getNeighbors_(base.row, base.col)).filter(function (n) {
      return !placed[n.row + ',' + n.col];
    });
    if (candidates.length > 0) {
      const pick = candidates[0];
      addCell(pick.row, pick.col);
      addEdge(base.row, base.col, pick.row, pick.col);
    }
  }

  const loopCandidates = [];
  for (let i = 0; i < placedList.length; i++) {
    const cell = placedList[i];
    const nbs = getNeighbors_(cell.row, cell.col);
    for (let j = 0; j < nbs.length; j++) {
      const nb = nbs[j];
      if (placed[nb.row + ',' + nb.col]) {
        const a = makeRoomId_(floor, cell.row, cell.col);
        const b = makeRoomId_(floor, nb.row, nb.col);
        const key = a < b ? a + '|' + b : b + '|' + a;
        if (!edges[key]) {
          loopCandidates.push([cell.row, cell.col, nb.row, nb.col]);
        }
      }
    }
  }

  const extraLoops = shuffle_(loopCandidates).slice(0, randInt_(1, 2));
  for (let i = 0; i < extraLoops.length; i++) {
    addEdge(extraLoops[i][0], extraLoops[i][1], extraLoops[i][2], extraLoops[i][3]);
  }

  const allIndoorKinds = [
    'cubicles',
    'server_crypt',
    'conference',
    'executive',
    'breakroom',
    'supply_closet',
    'cubicles',
    'server_crypt',
  ];

  const rooms = [];
  const kindPool = shuffle_(allIndoorKinds);
  let kindIdx = 0;

  for (let i = 0; i < placedList.length; i++) {
    const cell = placedList[i];
    const isLobby = floor === 1 && cell.row === 1 && cell.col === 0;
    const isStairUp = shafts.stairUp ? sameCoordPair_(cell, shafts.stairUp) : false;
    const isStairDown = shafts.stairDown ? sameCoordPair_(cell, shafts.stairDown) : false;
    const isElevUp = shafts.elevUp ? sameCoordPair_(cell, shafts.elevUp) : false;
    const isElevDown = shafts.elevDown ? sameCoordPair_(cell, shafts.elevDown) : false;

    if (isLobby) {
      rooms.push(createRoom_(floor, cell.row, cell.col, 'lobby_exit', { discovered: true, isLobbyExit: true }));
    } else if (isStairUp || isStairDown) {
      const upLabel = floor + 1 === 5 ? 'Rooftop' : 'Floor ' + (floor + 1);
      const downLabel = 'Floor ' + (floor - 1);
      rooms.push(createRoom_(floor, cell.row, cell.col, 'stairwell', {
        name: isStairUp ? 'Upward Stairwell (→ ' + upLabel + ')' : 'Downward Stairwell (← ' + downLabel + ')',
        description: isStairUp
          ? 'Dusty concrete steps spiral upward into ' + upLabel + '.'
          : 'Echoing stairwell steps descend back down to ' + downLabel + '.',
        stairsUp: isStairUp,
        stairsDown: isStairDown,
      }));
    } else if (isElevUp || isElevDown) {
      const upLabel = floor + 1 === 5 ? 'Rooftop' : 'Floor ' + (floor + 1);
      const downLabel = 'Floor ' + (floor - 1);
      rooms.push(createRoom_(floor, cell.row, cell.col, 'elevator', {
        name: isElevUp ? 'Service Lift (→ ' + upLabel + ')' : 'Service Lift Landing (← ' + downLabel + ')',
        description: isElevUp
          ? 'A rattling freight elevator cage wired up to ' + upLabel + '.'
          : 'Freight lift doors open onto this level from ' + downLabel + '.',
        elevatorUp: isElevUp,
        elevatorDown: isElevDown,
      }));
    } else {
      const kind = kindPool[kindIdx % kindPool.length];
      kindIdx++;
      rooms.push(createRoom_(floor, cell.row, cell.col, kind));
    }
  }

  const ringByFloor = floor <= 2 ? 2 : floor === 3 ? 3 : 4;
  const doors = Object.keys(edges).map(function (key) {
    const pair = edges[key];
    return {
      id: makeDoorId_(floor, pair[0], pair[1]),
      floor: floor,
      roomA: pair[0],
      roomB: pair[1],
      locked: false,
      unlocked: true,
      ringCount: ringByFloor,
    };
  });

  const lockCandidates = shuffle_(doors).filter(function (d) {
    return !(floor === 1 && (d.roomA === 'f1_r1_c0' || d.roomB === 'f1_r1_c0'));
  });
  const lockCount = floor === 1 ? 1 : randInt_(1, 2);
  let lockedApplied = 0;
  for (let i = 0; i < lockCandidates.length && lockedApplied < lockCount; i++) {
    const cand = lockCandidates[i];
    if (floor === 1) {
      const vis = { 'f1_r1_c0': true };
      const q = ['f1_r1_c0'];
      let eligibleReachable = 0;
      while (q.length > 0) {
        const cur = q.shift();
        let rObj = null;
        for (let ri = 0; ri < rooms.length; ri++) {
          if (rooms[ri].id === cur) { rObj = rooms[ri]; break; }
        }
        if (
          rObj &&
          cur !== 'f1_r1_c0' &&
          !rObj.stairsUp &&
          !rObj.stairsDown &&
          !rObj.elevatorUp &&
          !rObj.elevatorDown &&
          !rObj.isLobbyExit
        ) {
          eligibleReachable++;
        }
        for (let di = 0; di < doors.length; di++) {
          const d = doors[di];
          if (d.id === cand.id || (d.locked && !d.unlocked)) continue;
          const nb = d.roomA === cur ? d.roomB : (d.roomB === cur ? d.roomA : null);
          if (nb && !vis[nb]) {
            vis[nb] = true;
            q.push(nb);
          }
        }
      }
      if (eligibleReachable < 2) continue;
    }
    cand.locked = true;
    cand.unlocked = false;
    lockedApplied++;
  }

  const cfg = FLOOR_CONFIG[floor];
  return {
    floor: floor,
    name: cfg.name,
    subtitle: cfg.subtitle,
    isOutdoorMoonlit: cfg.isOutdoorMoonlit,
    rooms: rooms,
    doors: doors,
  };
}

function buildRooftopFloor_(shaftCoord, useLift) {
  const sr = shaftCoord.row;
  const sc = shaftCoord.col;
  const partyPairs = [];
  if (sc + 2 <= 3) {
    partyPairs.push({ entry: { row: sr, col: sc + 1 }, wing: { row: sr, col: sc + 2 } });
  }
  if (sc - 2 >= 0) {
    partyPairs.push({ entry: { row: sr, col: sc - 1 }, wing: { row: sr, col: sc - 2 } });
  }
  const otherRow = 1 - sr;
  if (sc + 1 <= 3) {
    partyPairs.push({ entry: { row: otherRow, col: sc }, wing: { row: otherRow, col: sc + 1 } });
  }
  if (sc - 1 >= 0) {
    partyPairs.push({ entry: { row: otherRow, col: sc }, wing: { row: otherRow, col: sc - 1 } });
  }
  const chosen = pickRandom_(partyPairs);

  const shaftRoom = useLift
    ? createRoom_(5, sr, sc, 'elevator', {
        name: 'Rooftop Service Lift (← Floor 4)',
        description: 'Cool night air rushes past the rattling freight lift cage descending back to Floor 4.',
        elevatorUp: false,
        elevatorDown: true,
      })
    : createRoom_(5, sr, sc, 'stairwell', {
        name: 'Rooftop Stairwell Hatch (← Floor 4)',
        description: 'Cold October wind whistles up from the stairwell hatch descending back to Floor 4.',
        stairsUp: false,
        stairsDown: true,
      });

  const partyBuffetRoom = createRoom_(5, chosen.entry.row, chosen.entry.col, 'rooftop_buffet', { hasBuffet: true, supply: 'pizza' });
  const partyWingRoom = createRoom_(5, chosen.wing.row, chosen.wing.col, 'rooftop_terrace');
  const rooms = [shaftRoom, partyBuffetRoom, partyWingRoom];

  function makeRoofDoor(a, b, isOpenSpan) {
    const rA = a.id < b.id ? a.id : b.id;
    const rB = a.id < b.id ? b.id : a.id;
    const doorObj = {
      id: makeDoorId_(5, rA, rB),
      floor: 5,
      roomA: rA,
      roomB: rB,
      locked: false,
      unlocked: true,
      ringCount: 2,
    };
    if (isOpenSpan) doorObj.isOpenSpan = true;
    return doorObj;
  }

  const doors = [
    makeRoofDoor(shaftRoom, partyBuffetRoom, false),
    makeRoofDoor(partyBuffetRoom, partyWingRoom, true),
  ];

  const cfg = FLOOR_CONFIG[5];
  return {
    floor: 5,
    name: cfg.name,
    subtitle: cfg.subtitle,
    isOutdoorMoonlit: cfg.isOutdoorMoonlit,
    rooms: rooms,
    doors: doors,
  };
}

function generateBuilding_(buildingNumber, options) {
  const opts = options || {};
  const includeCandle = opts.includeCandle !== false;
  const includeKeyboard = opts.includeKeyboard !== false;
  const stair12 = pickCoordExcluding_([{ row: 1, col: 0 }]);
  const stairBlocksLobbyNb =
    (stair12.row === 0 && stair12.col === 0) || (stair12.row === 1 && stair12.col === 1);
  const elev12 = pickCoordExcluding_(
    stairBlocksLobbyNb
      ? [{ row: 1, col: 0 }, stair12, { row: 0, col: 0 }, { row: 1, col: 1 }]
      : [{ row: 1, col: 0 }, stair12]
  );
  const stair23 = pickCoordExcluding_([stair12, elev12]);
  const stair34 = pickCoordExcluding_([stair23]);
  const elev34 = pickCoordExcluding_([stair23, stair34]);
  const roofShaft = pickCoordExcluding_([stair34, elev34]);
  const roofUseLift = Math.random() < 0.5;

  const f4Cfg = { stairDown: stair34, elevDown: elev34 };
  if (roofUseLift) f4Cfg.elevUp = roofShaft;
  else f4Cfg.stairUp = roofShaft;

  const floors = {
    '1': buildIndoorFloor_(1, { stairUp: stair12, elevUp: elev12 }),
    '2': buildIndoorFloor_(2, { stairDown: stair12, elevDown: elev12, stairUp: stair23 }),
    '3': buildIndoorFloor_(3, { stairDown: stair23, stairUp: stair34, elevUp: elev34 }),
    '4': buildIndoorFloor_(4, f4Cfg),
    '5': buildRooftopFloor_(roofShaft, roofUseLift),
  };

  // Reserve an unlocked-reachable Floor 1 non-shaft room (1+ doors from Lobby) for the Battery-Powered Fake Candle
  const f1 = floors['1'];
  const f1Visited = { 'f1_r1_c0': true };
  const f1Queue = [{ id: 'f1_r1_c0', dist: 0 }];
  const f1Reachable = [];
  while (f1Queue.length > 0) {
    const cur = f1Queue.shift();
    let curRoomObj = null;
    for (let ri = 0; ri < f1.rooms.length; ri++) {
      if (f1.rooms[ri].id === cur.id) { curRoomObj = f1.rooms[ri]; break; }
    }
    if (
      curRoomObj &&
      cur.dist > 0 &&
      !curRoomObj.stairsUp &&
      !curRoomObj.stairsDown &&
      !curRoomObj.elevatorUp &&
      !curRoomObj.elevatorDown &&
      !curRoomObj.isLobbyExit
    ) {
      f1Reachable.push({ room: curRoomObj, dist: cur.dist });
    }
    for (let di = 0; di < f1.doors.length; di++) {
      const d = f1.doors[di];
      if (d.locked && !d.unlocked) continue;
      const nbId = d.roomA === cur.id ? d.roomB : d.roomB === cur.id ? d.roomA : null;
      if (nbId && !f1Visited[nbId]) {
        f1Visited[nbId] = true;
        f1Queue.push({ id: nbId, dist: cur.dist + 1 });
      }
    }
  }
  const f1Adjacent = [];
  const f1Close = [];
  for (let i = 0; i < f1Reachable.length; i++) {
    if (f1Reachable[i].dist === 1) f1Adjacent.push(f1Reachable[i].room);
    if (f1Reachable[i].dist <= 2) f1Close.push(f1Reachable[i].room);
  }
  const candlePool = f1Adjacent.length > 0
    ? f1Adjacent
    : f1Close.length > 0
      ? f1Close
      : f1Reachable.map(function (x) { return x.room; });
  let candleRoom = includeCandle && candlePool.length > 0 ? pickRandom_(candlePool) : null;
  if (includeCandle && !candleRoom) {
    for (let ri = 0; ri < f1.rooms.length; ri++) {
      const rm = f1.rooms[ri];
      if (!rm.stairsUp && !rm.stairsDown && !rm.elevatorUp && !rm.elevatorDown && !rm.isLobbyExit) {
        candleRoom = rm;
        break;
      }
    }
  }

  const allEligibleRooms = [];
  for (let f = 1; f <= 5; f++) {
    const fl = floors[String(f)];
    for (let i = 0; i < fl.rooms.length; i++) {
      const r = fl.rooms[i];
      if (!r.stairsUp && !r.stairsDown && !r.elevatorUp && !r.elevatorDown && !r.isLobbyExit && !r.hasBuffet) {
        r.supply = null;
        allEligibleRooms.push(r);
      }
    }
  }

  if (includeCandle && candleRoom) {
    candleRoom.supply = 'candle';
  }

  // Place Keyboard of Justice early on Floor 1 (unlocked-reachable nearest non-candle room off Lobby)
  const kbCandidates = f1Reachable
    .filter(function (x) { return !candleRoom || x.room.id !== candleRoom.id; })
    .sort(function (a, b) { return a.dist - b.dist; });
  const kbMinDist = kbCandidates.length > 0 ? kbCandidates[0].dist : 99;
  const kbClosePool = kbCandidates
    .filter(function (x) { return x.dist <= Math.max(2, kbMinDist); })
    .map(function (x) { return x.room; });
  let keyboardRoom = includeKeyboard && kbClosePool.length > 0 ? pickRandom_(kbClosePool) : null;
  if (includeKeyboard && !keyboardRoom) {
    for (let ri = 0; ri < f1.rooms.length; ri++) {
      const rm = f1.rooms[ri];
      if (!rm.stairsUp && !rm.stairsDown && !rm.elevatorUp && !rm.elevatorDown && !rm.isLobbyExit && (!candleRoom || rm.id !== candleRoom.id)) {
        keyboardRoom = rm;
        break;
      }
    }
  }
  if (includeKeyboard && keyboardRoom) {
    keyboardRoom.supply = 'keyboard';
  }

  const nonStartGearEligible = allEligibleRooms.filter(function (r) {
    if (candleRoom && r.id === candleRoom.id) return false;
    if (keyboardRoom && r.id === keyboardRoom.id) return false;
    return true;
  });
  const shuffledAll = shuffle_(nonStartGearEligible);
  const relicIds = ['brass_joystick', 'sapphire_lens', 'platinum_killswitch'];
  for (let i = 0; i < relicIds.length && i < shuffledAll.length; i++) {
    shuffledAll[i].relic = relicIds[i];
  }

  for (let i = 0; i < shuffledAll.length; i++) {
    if (!shuffledAll[i].relic && !shuffledAll[i].supply) {
      shuffledAll[i].supply = 'master_keycard';
      break;
    }
  }

  const monsterCandidates = shuffle_(nonStartGearEligible.filter(function (r) { return r.floor !== 5; }));
  const totalMonsters = Math.min(randInt_(12, 15), monsterCandidates.length);
  const extraMonsters = shuffle_(['ghost_pedestrian', 'winged_cone', 'redlight_spider']);
  const monsterDeck = shuffle_([
    'ghost_pedestrian',
    'ghost_pedestrian',
    'ghost_pedestrian',
    'ghost_pedestrian',
    'winged_cone',
    'winged_cone',
    'winged_cone',
    'winged_cone',
    'redlight_spider',
    'redlight_spider',
    'redlight_spider',
    'redlight_spider',
    extraMonsters[0],
    extraMonsters[1],
    extraMonsters[2],
  ].slice(0, totalMonsters));
  for (let i = 0; i < totalMonsters; i++) {
    monsterCandidates[i].monster = monsterDeck[i];
  }

  for (let i = 0; i < allEligibleRooms.length; i++) {
    const r = allEligibleRooms[i];
    if (!r.relic && !r.supply) {
      if (r.kind === 'breakroom' || r.kind === 'rooftop_satellite') {
        r.supply = Math.random() < 0.75 ? 'potion' : 'duct_tape';
      } else if (r.kind === 'supply_closet') {
        r.supply = Math.random() < 0.75 ? 'duct_tape' : 'potion';
      } else if (Math.random() < 0.44) {
        r.supply = Math.random() < 0.55 ? 'potion' : 'duct_tape';
      }
    }
  }

  return {
    buildingNumber: buildingNumber,
    stairwellCoord: stair12,
    elevatorCoord: elev12,
    floors: floors,
  };
}

function getRoomCenter_(room) {
  return {
    x: 32 + room.col * 224 + 112,
    y: 28 + room.row * 252 + 126,
  };
}

function getLobbyFrontDoorSpawn_(room) {
  return {
    x: 32 + room.col * 224 + 112,
    y: 28 + room.row * 252 + 252 - 68,
  };
}

function rowToPlayer_(row) {
  const pb = JSON.parse(row[15]);
  if (pb && pb.floors) {
    for (let f = 1; f <= 5; f++) {
      const fl = pb.floors[String(f)];
      if (fl) {
        fl.name = f === 5 ? 'Rooftop' : 'Floor ' + f;
        fl.subtitle = f === 5 ? 'Moonlit Open-Air Deck' : 'Unlit Interior Level';
      }
    }
    const f5 = pb.floors['5'];
    const f4 = pb.floors['4'];
    if (f5 && f4 && (f5.rooms.length > 3 || !f5.doors.some(function (d) { return Boolean(d.isOpenSpan); }))) {
      let upRoom = f4.rooms[0];
      for (let i = 0; i < f4.rooms.length; i++) {
        if (f4.rooms[i].stairsUp || f4.rooms[i].elevatorUp) {
          upRoom = f4.rooms[i];
          break;
        }
      }
      const useLift = Boolean(upRoom && upRoom.elevatorUp);
      const oldRelics = [];
      const oldSupplies = [];
      const oldMonsters = [];
      for (let i = 0; i < f5.rooms.length; i++) {
        const rm = f5.rooms[i];
        if (rm.relic) oldRelics.push(rm.relic);
        if (rm.supply) oldSupplies.push(rm.supply);
        if (rm.monster && !rm.monsterDefeated) oldMonsters.push(rm.monster);
      }
      const newF5 = buildRooftopFloor_({ row: upRoom.row, col: upRoom.col }, useLift);
      let partyWing = null;
      for (let i = 0; i < newF5.rooms.length; i++) {
        const rm = newF5.rooms[i];
        if (!rm.stairsDown && !rm.elevatorDown && !rm.hasBuffet) {
          partyWing = rm;
          break;
        }
      }
      const f4Eligible = f4.rooms.filter(function (r) {
        return !r.stairsUp && !r.stairsDown && !r.elevatorUp && !r.elevatorDown && !r.relic;
      });
      if (oldRelics.length > 0 && partyWing) {
        partyWing.relic = oldRelics[0];
        for (let i = 1; i < oldRelics.length && i - 1 < f4Eligible.length; i++) {
          f4Eligible[i - 1].relic = oldRelics[i];
        }
      }
      if (oldSupplies.length > 0) {
        const prio = oldSupplies.indexOf('master_keycard') !== -1 ? 'master_keycard' : oldSupplies[0];
        if (partyWing && !partyWing.supply) {
          partyWing.supply = prio;
        } else {
          for (let i = 0; i < f4Eligible.length; i++) {
            if (!f4Eligible[i].supply) { f4Eligible[i].supply = prio; break; }
          }
        }
      }
      pb.floors['5'] = newF5;
      if (Number(row[11] || 1) === 5) {
        let landing = newF5.rooms[0];
        for (let i = 0; i < newF5.rooms.length; i++) {
          if (newF5.rooms[i].stairsDown || newF5.rooms[i].elevatorDown) {
            landing = newF5.rooms[i];
            break;
          }
        }
        landing.discovered = true;
        const lc = getRoomCenter_(landing);
        pb.posX = lc.x;
        pb.posY = lc.y;
        row[12] = landing.id;
      }
    }
    if (pb.floors['5'] && Array.isArray(pb.floors['5'].rooms)) {
      for (let i = 0; i < pb.floors['5'].rooms.length; i++) {
        pb.floors['5'].rooms[i].monster = null;
        pb.floors['5'].rooms[i].monsterDefeated = false;
        pb.floors['5'].rooms[i].retreatedWarning = false;
        if (pb.floors['5'].rooms[i].hasBuffet && !pb.floors['5'].rooms[i].supply && !(pb.floors['5'].rooms[i].buffetUsedCount > 0)) {
          pb.floors['5'].rooms[i].supply = 'pizza';
        }
      }
    }
    for (let f = 1; f <= 5; f++) {
      const flSep = pb.floors[String(f)];
      if (!flSep || !Array.isArray(flSep.rooms)) continue;
      for (let ri = 0; ri < flSep.rooms.length; ri++) {
        const rm = flSep.rooms[ri];
        if (rm.relic && rm.supply) {
          const displaced = rm.supply;
          rm.supply = null;
          for (let ci = 0; ci < flSep.rooms.length; ci++) {
            const cand = flSep.rooms[ci];
            if (cand.id !== rm.id && !cand.relic && !cand.supply && !cand.isLobbyExit && !cand.stairsUp && !cand.stairsDown && !cand.elevatorUp && !cand.elevatorDown && !cand.hasBuffet) {
              cand.supply = displaced;
              break;
            }
          }
        }
      }
    }
  }

  let hasCandle;
  if (pb && typeof pb.hasCandle === 'boolean') {
    hasCandle = pb.hasCandle;
  } else {
    const f1 = pb && pb.floors ? pb.floors['1'] : null;
    const alreadyHasCandleRoom = f1 && Array.isArray(f1.rooms) && f1.rooms.some(function (r) { return r.supply === 'candle'; });
    if (alreadyHasCandleRoom) {
      hasCandle = false;
    } else if (Number(row[2] || 0) === 0 && Number(row[11] || 1) === 1 && f1 && Array.isArray(f1.rooms)) {
      let fallbackRoom = null;
      for (let ri = 0; ri < f1.rooms.length; ri++) {
        const rm = f1.rooms[ri];
        if (!rm.stairsUp && !rm.stairsDown && !rm.elevatorUp && !rm.elevatorDown && !rm.isLobbyExit) {
          fallbackRoom = rm;
          break;
        }
      }
      if (fallbackRoom) {
        fallbackRoom.supply = 'candle';
        fallbackRoom.monster = null;
        fallbackRoom.monsterDefeated = false;
      }
      hasCandle = false;
    } else {
      hasCandle = true;
    }
    if (pb) pb.hasCandle = hasCandle;
  }

  let hasKeyboard;
  if (pb && typeof pb.hasKeyboard === 'boolean') {
    hasKeyboard = pb.hasKeyboard;
  } else {
    const f1Kb = pb && pb.floors ? pb.floors['1'] : null;
    const hasF1KeyboardRoom = f1Kb && Array.isArray(f1Kb.rooms) && f1Kb.rooms.some(function (r) { return r.supply === 'keyboard'; });
    hasKeyboard = !hasF1KeyboardRoom;
    if (pb) pb.hasKeyboard = hasKeyboard;
  }

  const rawDurability = row[6] !== '' && row[6] !== undefined && row[6] !== null ? Number(row[6]) : (hasKeyboard ? 100 : 0);
  if ((hasCandle || hasKeyboard) && pb && pb.floors) {
    for (let f = 1; f <= 5; f++) {
      const fl = pb.floors[String(f)];
      if (!fl || !Array.isArray(fl.rooms)) continue;
      for (let ri = 0; ri < fl.rooms.length; ri++) {
        if (hasCandle && fl.rooms[ri].supply === 'candle') fl.rooms[ri].supply = null;
        if (hasKeyboard && fl.rooms[ri].supply === 'keyboard') fl.rooms[ri].supply = null;
      }
    }
  }

  return {
    email: String(row[0] || ''),
    alias: String(row[1] || ''),
    spookPoints: Number(row[2] || 0),
    buildingsCleared: Number(row[3] || 0),
    lives: Number(row[4] || 3),
    maxLives: Number(row[5] || 3),
    weaponDurability: hasKeyboard ? rawDurability : 0,
    hasKeyboard: hasKeyboard,
    hasCandle: hasCandle,
    hasMasterKey: row[7] === true || String(row[7]).toUpperCase() === 'TRUE',
    potions: Number(row[8] || 0),
    ductTape: Number(row[9] || 0),
    relicsHeld: JSON.parse(row[10] || '[]'),
    currentFloor: Number(row[11] || 1),
    currentRoomId: String(row[12] || 'f1_r1_c0'),
    posX: pb && typeof pb.posX === 'number' ? pb.posX : undefined,
    posY: pb && typeof pb.posY === 'number' ? pb.posY : undefined,
    activeEncounter: row[13] ? JSON.parse(row[13]) : null,
    activePuzzle: row[14] ? JSON.parse(row[14]) : null,
    personalBuilding: pb,
    narrationLog: [],
  };
}

function playerToRow_(p) {
  if (p.personalBuilding) {
    p.personalBuilding.hasCandle = Boolean(p.hasCandle);
    p.personalBuilding.hasKeyboard = Boolean(p.hasKeyboard);
  }
  return [
    p.email,
    p.alias,
    p.spookPoints,
    p.buildingsCleared,
    p.lives,
    p.maxLives,
    p.weaponDurability,
    Boolean(p.hasMasterKey),
    p.potions,
    p.ductTape,
    JSON.stringify(p.relicsHeld || []),
    p.currentFloor,
    p.currentRoomId,
    p.activeEncounter ? JSON.stringify(p.activeEncounter) : '',
    p.activePuzzle ? JSON.stringify(p.activePuzzle) : '',
    JSON.stringify(p.personalBuilding),
  ];
}

function loadOrCreatePlayer_(playersSheet, email) {
  const lastRow = playersSheet.getLastRow();
  if (lastRow >= 2) {
    const data = playersSheet.getRange(2, 1, lastRow - 1, PLAYERS_HEADERS.length).getValues();
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === email) {
        return { rowIndex: i + 2, player: rowToPlayer_(data[i]), isNew: false };
      }
    }
  }

  const building = generateBuilding_(1);
  const startRoom = building.floors['1'].rooms.filter(function (r) { return r.isLobbyExit; })[0] || building.floors['1'].rooms[0];
  const spawn = getLobbyFrontDoorSpawn_(startRoom);
  building.posX = spawn.x;
  building.posY = spawn.y;
  building.hasCandle = false;
  building.hasKeyboard = false;
  const player = {
    email: email,
    alias: '',
    spookPoints: 0,
    buildingsCleared: 0,
    lives: 3,
    maxLives: 3,
    weaponDurability: 0,
    hasKeyboard: false,
    hasCandle: false,
    hasMasterKey: false,
    potions: 0,
    ductTape: 0,
    relicsHeld: [],
    currentFloor: 1,
    currentRoomId: startRoom.id,
    posX: spawn.x,
    posY: spawn.y,
    activeEncounter: null,
    activePuzzle: null,
    personalBuilding: building,
    narrationLog: [],
  };

  playersSheet.appendRow(playerToRow_(player));
  return { rowIndex: playersSheet.getLastRow(), player: player, isNew: true };
}

function savePlayer_(playersSheet, rowIndex, player) {
  playersSheet.getRange(rowIndex, 1, 1, PLAYERS_HEADERS.length).setValues([playerToRow_(player)]);
}

function buildLeaderboard_(playersSheet) {
  const lastRow = playersSheet.getLastRow();
  if (lastRow < 2) return [];
  const data = playersSheet.getRange(2, 1, lastRow - 1, PLAYERS_HEADERS.length).getValues();
  const list = [];
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    const email = String(r[0] || '');
    const alias = String(r[1] || '') || email.split('@')[0];
    const relics = JSON.parse(r[10] || '[]');
    const cleared = Number(r[3] || 0);
    list.push({
      email: email,
      alias: alias,
      spookPoints: Number(r[2] || 0),
      buildingsCleared: cleared,
      buildingNumber: cleared + 1,
      currentFloor: Number(r[11] || 1),
      relicsCount: relics.length,
    });
  }
  list.sort(function (a, b) {
    if (b.spookPoints !== a.spookPoints) return b.spookPoints - a.spookPoints;
    return b.buildingsCleared - a.buildingsCleared;
  });
  return list;
}

function buildEscapeLog_(logSheet, playersSheet) {
  const lastRow = logSheet.getLastRow();
  if (lastRow < 2) return [];
  const aliasMap = {};
  const pLast = playersSheet.getLastRow();
  if (pLast >= 2) {
    const pData = playersSheet.getRange(2, 1, pLast - 1, 2).getValues();
    for (let i = 0; i < pData.length; i++) {
      aliasMap[String(pData[i][0]).toLowerCase()] = String(pData[i][1] || '');
    }
  }
  const data = logSheet.getRange(2, 1, lastRow - 1, ESCAPE_LOG_HEADERS.length).getValues();
  const entries = [];
  for (let i = data.length - 1; i >= Math.max(0, data.length - 30); i--) {
    const email = String(data[i][1] || '').toLowerCase();
    entries.push({
      timestamp: String(data[i][0]),
      email: email,
      alias: aliasMap[email] || email.split('@')[0],
      buildingNumber: Number(data[i][2] || 1),
      finalPoints: Number(data[i][3] || 0),
    });
  }
  return entries;
}

function buildResponsePayload_(player, playersSheet, logSheet, logMessage, logTone) {
  if (typeof player.posX !== 'number' || typeof player.posY !== 'number') {
    const rm = findRoom_(player.personalBuilding, player.currentFloor, player.currentRoomId);
    const c = rm ? getRoomCenter_(rm) : { x: 144, y: 406 };
    player.posX = typeof player.personalBuilding.posX === 'number' ? player.personalBuilding.posX : c.x;
    player.posY = typeof player.personalBuilding.posY === 'number' ? player.personalBuilding.posY : c.y;
  }
  return {
    ok: true,
    player: player,
    leaderboard: buildLeaderboard_(playersSheet),
    escapeLog: buildEscapeLog_(logSheet, playersSheet),
    frozen: isFrozen_(),
    isFirstLaunch: !player.alias || player.alias.trim() === '',
    logMessage: logMessage || null,
    logTone: logTone || 'info',
  };
}

function withPlayerLock_(fn) {
  const lock = LockService.getScriptLock();
  const acquired = lock.tryLock(10000);
  if (!acquired) {
    return { ok: false, busy: true, error: 'Sheet is busy saving another step; retrying shortly.' };
  }
  try {
    const sheets = ensureSheetsInitialized_();
    const email = getOperatorEmail_();
    const loaded = loadOrCreatePlayer_(sheets.playersSheet, email);
    return fn(loaded.player, loaded.rowIndex, sheets.playersSheet, sheets.logSheet);
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

function getInitialState() {
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    if (player.activePuzzle && !isRocketPuzzlePerfectSolvable_(player.activePuzzle)) {
      const pz = player.activePuzzle;
      const fl = player.personalBuilding.floors[String(pz.floor)];
      let door = null;
      if (fl && fl.doors) {
        for (let i = 0; i < fl.doors.length; i++) {
          if (fl.doors[i].id === pz.doorId) { door = fl.doors[i]; break; }
        }
      }
      if (!door) {
        door = { id: pz.doorId, floor: pz.floor, roomA: pz.fromRoomId, roomB: pz.targetRoomId, locked: true, unlocked: false };
      }
      player.activePuzzle = createRocketPuzzle_(door, pz.fromRoomId, pz.targetRoomId);
      savePlayer_(playersSheet, rowIndex, player);
    }
    return buildResponsePayload_(player, playersSheet, logSheet);
  });
}

function setAlias(newAlias) {
  const clean = String(newAlias || '').trim().slice(0, 36);
  if (!clean) {
    return { ok: false, error: 'Alias cannot be empty.' };
  }
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    player.alias = clean;
    savePlayer_(playersSheet, rowIndex, player);
    return buildResponsePayload_(player, playersSheet, logSheet, 'Operator callsign updated to "' + clean + '".', 'info');
  });
}

function findRoom_(building, floor, roomId) {
  const fl = building.floors[String(floor)];
  if (!fl) return null;
  for (let i = 0; i < fl.rooms.length; i++) {
    if (fl.rooms[i].id === roomId) return fl.rooms[i];
  }
  return null;
}

function enterRoomOnFloor_(player, fromRoom, targetRoom) {
  const wasDiscovered = targetRoom.discovered;
  targetRoom.discovered = true;
  const center = getRoomCenter_(targetRoom);
  if (targetRoom.monster && !targetRoom.monsterDefeated) {
    const meta = MONSTER_META[targetRoom.monster];
    const scaledMaxHp = getMonsterMaxHp_(targetRoom.monster, targetRoom.floor);
    player.activeEncounter = {
      id: 'enc_' + Date.now(),
      floor: targetRoom.floor,
      roomId: targetRoom.id,
      fromFloor: fromRoom.floor,
      fromRoomId: fromRoom.id,
      monster: targetRoom.monster,
      isAmbush: false,
      rewardPoints: getMonsterPoints_(targetRoom.monster, targetRoom.floor, false),
      monsterHp: scaledMaxHp,
      monsterMaxHp: scaledMaxHp,
      narration: meta.name + ' blocks ' + targetRoom.name + '! ' + meta.desc,
    };
    player.currentFloor = targetRoom.floor;
    player.currentRoomId = targetRoom.id;
    player.posX = center.x;
    player.posY = center.y;
    player.personalBuilding.posX = center.x;
    player.personalBuilding.posY = center.y;
    return { msg: 'AMBUSH in ' + targetRoom.name + ': ' + meta.name + '!', tone: 'danger' };
  }

  player.currentFloor = targetRoom.floor;
  player.currentRoomId = targetRoom.id;
  player.posX = center.x;
  player.posY = center.y;
  player.personalBuilding.posX = center.x;
  player.personalBuilding.posY = center.y;
  if (!wasDiscovered) {
    player.spookPoints += 15;
  }
  return { msg: 'Entered ' + targetRoom.name + '. ' + targetRoom.description, tone: 'info' };
}

const OPPOSITE_DIR_ = { north: 'south', south: 'north', east: 'west', west: 'east' };
const DIR_DELTA_ = {
  north: { dr: -1, dc: 0, label: 'North' },
  south: { dr: 1, dc: 0, label: 'South' },
  east: { dr: 0, dc: 1, label: 'East' },
  west: { dr: 0, dc: -1, label: 'West' },
};
const WALL_THUD_QUIPS_ = {
  lobby_exit: ['THUD! You walk straight into a frosted lobby glass panel', 'THUD! Your Keyboard of Justice clacks against a marble reception pillar'],
  breakroom: ['THUD! You bump face-first into a humming vending machine', 'THUD! Solid breakroom cabinetry blocks your stride'],
  stairwell: ['THUD! Concrete stairwell masonry stops you cold', 'THUD! Your shoulder hits a steel fire-door frame'],
  elevator: ['THUD! Brushed steel elevator bulkhead—no opening', 'THUD! Ribbed freight shaft wall blocks your path'],
  cubicles: ['THUD! You bump face-first into a solid cubicle partition', 'THUD! A fabric-covered workstation wall stops you dead'],
  server_crypt: ['THUD! Your shin meets a locked server-rack bulkhead', 'THUD! Cold raised-floor aisle paneling blocks the way'],
  conference: ['THUD! You bonk your nose on a tinted war-room glass wall', 'THUD! Acoustic wood paneling refuses to budge'],
  executive: ['THUD! Heavy mahogany executive drywall blocks your path', 'THUD! A reinforced corner-suite wall echoes back'],
  supply_closet: ['THUD! Steel shelving bolted to the wall blocks you'],
  rooftop_buffet: ['THUD! You bump into the rooftop catering parapet rail'],
  rooftop_terrace: ['THUD! Cold steel rooftop safety railing prevents a plunge'],
  rooftop_satellite: ['THUD! The satellite dish mast housing blocks that edge'],
};

function markPassageOpen_(fromRoom, toRoom) {
  let dir = null;
  if (toRoom.row === fromRoom.row - 1 && toRoom.col === fromRoom.col) dir = 'north';
  else if (toRoom.row === fromRoom.row + 1 && toRoom.col === fromRoom.col) dir = 'south';
  else if (toRoom.row === fromRoom.row && toRoom.col === fromRoom.col + 1) dir = 'east';
  else if (toRoom.row === fromRoom.row && toRoom.col === fromRoom.col - 1) dir = 'west';
  if (!dir) return;
  fromRoom.knownOpenDoors = fromRoom.knownOpenDoors || {};
  fromRoom.knownOpenDoors[dir] = true;
  if (fromRoom.knownLockedDoors) delete fromRoom.knownLockedDoors[dir];
  const opp = OPPOSITE_DIR_[dir];
  toRoom.knownOpenDoors = toRoom.knownOpenDoors || {};
  toRoom.knownOpenDoors[opp] = true;
  if (toRoom.knownLockedDoors) delete toRoom.knownLockedDoors[opp];
}

function moveByDirection(direction) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    if (player.activeEncounter) throw new Error('Resolve your active encounter first.');
    if (player.activePuzzle) throw new Error('Complete or close the security lock puzzle first.');

    const floorData = player.personalBuilding.floors[String(player.currentFloor)];
    const curRoom = findRoom_(player.personalBuilding, player.currentFloor, player.currentRoomId);
    const info = DIR_DELTA_[direction];
    if (!curRoom || !info) throw new Error('Invalid direction.');

    const targetRow = curRoom.row + info.dr;
    const targetCol = curRoom.col + info.dc;
    let targetRoom = null;
    for (let i = 0; i < floorData.rooms.length; i++) {
      if (floorData.rooms[i].row === targetRow && floorData.rooms[i].col === targetCol) {
        targetRoom = floorData.rooms[i];
        break;
      }
    }

    let door = null;
    if (targetRoom) {
      for (let i = 0; i < floorData.doors.length; i++) {
        const d = floorData.doors[i];
        if ((d.roomA === curRoom.id && d.roomB === targetRoom.id) || (d.roomB === curRoom.id && d.roomA === targetRoom.id)) {
          door = d;
          break;
        }
      }
    }

    if (!targetRoom || !door) {
      curRoom.knownWalls = curRoom.knownWalls || {};
      curRoom.knownWalls[direction] = true;
      const quip = pickRandom_(WALL_THUD_QUIPS_[curRoom.kind] || ['THUD! Solid wall blocks your path']);
      savePlayer_(playersSheet, rowIndex, player);
      const res = buildResponsePayload_(player, playersSheet, logSheet, quip + ' to the ' + info.label + '.', 'info');
      res.moveOutcome = 'wall';
      res.bumpDirection = direction;
      return res;
    }

    if (door.locked && !door.unlocked) {
      curRoom.knownLockedDoors = curRoom.knownLockedDoors || {};
      curRoom.knownLockedDoors[direction] = true;
      player.activePuzzle = createRocketPuzzle_(door, curRoom.id, targetRoom.id);
      savePlayer_(playersSheet, rowIndex, player);
      const res = buildResponsePayload_(player, playersSheet, logSheet, 'CLANG! You feel a locked security door in the dark to the ' + info.label + '!', 'puzzle');
      res.moveOutcome = 'locked';
      res.bumpDirection = direction;
      return res;
    }

    markPassageOpen_(curRoom, targetRoom);
    const entered = enterRoomOnFloor_(player, curRoom, targetRoom);
    savePlayer_(playersSheet, rowIndex, player);
    const res = buildResponsePayload_(player, playersSheet, logSheet, entered.msg, entered.tone);
    res.moveOutcome = player.activeEncounter ? 'encounter' : 'moved';
    res.bumpDirection = null;
    return res;
  });
}

function moveOrInteractDoor(targetFloor, targetRoomId, syncPayload, clientRoll) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    applySyncPayload_(player, syncPayload);
    if (player.activeEncounter) throw new Error('Resolve your active encounter first.');
    if (player.activePuzzle) throw new Error('Complete or close the security lock puzzle first.');

    const curFloor = player.personalBuilding.floors[String(player.currentFloor)];
    const curRoom = findRoom_(player.personalBuilding, player.currentFloor, player.currentRoomId);
    const tgtFloor = player.personalBuilding.floors[String(targetFloor)];
    const tgtRoom = findRoom_(player.personalBuilding, targetFloor, targetRoomId);
    if (!curRoom || !tgtRoom) throw new Error('Room not found.');

    if (targetFloor !== player.currentFloor) {
      const diff = targetFloor - player.currentFloor;
      if (Math.abs(diff) !== 1 || curRoom.row !== tgtRoom.row || curRoom.col !== tgtRoom.col) {
        throw new Error('Move one floor at a time via aligned stairwells or elevator.');
      }
      const canStair =
        (diff === 1 && curRoom.stairsUp && tgtRoom.stairsDown) ||
        (diff === -1 && curRoom.stairsDown && tgtRoom.stairsUp);
      const canElev =
        (diff === 1 && curRoom.elevatorUp && tgtRoom.elevatorDown) ||
        (diff === -1 && curRoom.elevatorDown && tgtRoom.elevatorUp);
      if (!canStair && !canElev) throw new Error('No vertical shaft connects these rooms.');

      const wasDisc = tgtRoom.discovered;
      tgtRoom.discovered = true;
      const center = getRoomCenter_(tgtRoom);
      player.currentFloor = targetFloor;
      player.currentRoomId = tgtRoom.id;
      player.posX = center.x;
      player.posY = center.y;
      player.personalBuilding.posX = center.x;
      player.personalBuilding.posY = center.y;
      if (!wasDisc) player.spookPoints += 15;

      // FOD trip hazard when walking DOWN the stairwell (much higher without Candle!)
      if (canStair && diff === -1) {
        const fodChance = player.hasCandle ? 0.12 : 0.45;
        const tripped = (clientRoll && typeof clientRoll.fodTripped === 'boolean')
          ? clientRoll.fodTripped
          : (Math.random() < fodChance);
        if (tripped) {
          const hadCandle = Boolean(player.hasCandle);
          player.lives = Math.max(0, player.lives - 1);
          const blackedOut = player.lives <= 0;
          let desc = '';
          if (blackedOut) {
            const lobby = player.personalBuilding.floors['1'].rooms.filter(function (r) { return r.isLobbyExit; })[0] || player.personalBuilding.floors['1'].rooms[0];
            const lc = getRoomCenter_(lobby);
            player.lives = 1;
            player.currentFloor = 1;
            player.currentRoomId = lobby.id;
            player.posX = lc.x;
            player.posY = lc.y;
            player.personalBuilding.posX = lc.x;
            player.personalBuilding.posY = lc.y;
            desc = hadCandle
              ? 'You caught your boot on a pile of FOD (Foreign Object Debris — dry leaves & loose cables) descending to ' + tgtFloor.name + ' and tumbled down! Out of Lives, you woke up at the Floor 1 Lobby Desk with 1 Life.'
              : 'In total darkness without a candle, you tripped over a massive pile of FOD (Foreign Object Debris — dry leaves & stray bolts) walking down the stairs! Out of Lives, you woke up at the Floor 1 Lobby Desk with 1 Life.';
          } else {
            desc = hadCandle
              ? 'Watch your step! Even by candlelight, you clipped a sneaky pile of FOD (Foreign Object Debris — October leaves & zip-ties) heading down to ' + tgtFloor.name + ' (-1 Life, ' + player.lives + '/' + player.maxLives + ' remaining).'
              : 'Pitch-black misstep! Without the Fake Candle, you tripped over a pile of FOD (Foreign Object Debris — crunching leaves & office clutter) walking down the stairwell to ' + tgtFloor.name + ' (-1 Life, ' + player.lives + '/' + player.maxLives + ' remaining)!';
          }
          savePlayer_(playersSheet, rowIndex, player);
          const tripPayload = buildResponsePayload_(player, playersSheet, logSheet, 'FOD TRIP! ' + desc, 'danger');
          tripPayload.fodHazard = {
            location: 'stairwell',
            title: 'Tripped Over FOD on the Stairs!',
            description: desc,
            lifeLost: 1,
            blackedOut: blackedOut,
            hadCandle: hadCandle,
          };
          return tripPayload;
        }
      }

      savePlayer_(playersSheet, rowIndex, player);
      return buildResponsePayload_(
        player,
        playersSheet,
        logSheet,
        (canElev ? 'Service elevator chimes' : 'Footsteps echo') + ' onto ' + tgtFloor.name + ' — ' + tgtRoom.name + '. ' + tgtRoom.description,
        'info'
      );
    }

    if (targetRoomId === curRoom.id) {
      return buildResponsePayload_(player, playersSheet, logSheet);
    }

    let door = null;
    for (let i = 0; i < curFloor.doors.length; i++) {
      const d = curFloor.doors[i];
      if ((d.roomA === curRoom.id && d.roomB === tgtRoom.id) || (d.roomB === curRoom.id && d.roomA === tgtRoom.id)) {
        door = d;
        break;
      }
    }
    if (!door) throw new Error('No doorway connects these rooms.');

    if (door.locked && !door.unlocked) {
      player.activePuzzle = createRocketPuzzle_(door, curRoom.id, tgtRoom.id);
      savePlayer_(playersSheet, rowIndex, player);
      return buildResponsePayload_(
        player,
        playersSheet,
        logSheet,
        'Security lock engaged on door to ' + tgtRoom.name + '. Rocket-slide the Spectral Imp to the Red Exit Button or swipe a keycard.',
        'puzzle'
      );
    }

    const res = enterRoomOnFloor_(player, curRoom, tgtRoom);
    savePlayer_(playersSheet, rowIndex, player);
    return buildResponsePayload_(player, playersSheet, logSheet, res.msg, res.tone);
  });
}

function clampRoll_(val, min, max) {
  if (typeof val === 'number' && isFinite(val)) {
    return Math.max(min, Math.min(max, Math.round(val)));
  }
  return randInt_(min, max);
}

function resolveCombatAction(action, clientRoll) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    const enc = player.activeEncounter;
    if (!enc) throw new Error('No active encounter.');
    const room = findRoom_(player.personalBuilding, enc.floor, enc.roomId);
    const meta = MONSTER_META[enc.monster];
    const scaledDefaultHp = getMonsterMaxHp_(enc.monster, enc.floor);
    const curHp = typeof enc.monsterHp === 'number' ? enc.monsterHp : scaledDefaultHp;
    const maxHp = typeof enc.monsterMaxHp === 'number' ? enc.monsterMaxHp : scaledDefaultHp;
    let msg = '';
    let tone = 'info';
    let fodHazard = null;

    function applyBlackout_() {
      const lobby = player.personalBuilding.floors['1'].rooms.filter(function (r) { return r.isLobbyExit; })[0] || player.personalBuilding.floors['1'].rooms[0];
      const lc = getRoomCenter_(lobby);
      player.lives = 1;
      player.currentFloor = 1;
      player.currentRoomId = lobby.id;
      player.posX = lc.x;
      player.posY = lc.y;
      player.personalBuilding.posX = lc.x;
      player.personalBuilding.posY = lc.y;
      player.activeEncounter = null;
      if (room && !enc.isAmbush) room.retreatedWarning = true;
    }

    if (action === 'retreat') {
      const fodChance = player.hasCandle ? 0.22 : 0.35;
      const tripped = (clientRoll && typeof clientRoll.fodTripped === 'boolean')
        ? clientRoll.fodTripped
        : (Math.random() < fodChance);
      if (tripped) {
        player.lives = Math.max(0, player.lives - 1);
        if (player.lives <= 0) {
          applyBlackout_();
          msg = 'TRIPPED OVER FOD! As you bolted from ' + meta.name + ', your foot caught a pile of Foreign Object Debris (leaves & loose cables) and ' + meta.name + ' got you! Out of Lives, you woke up at the Floor 1 Lobby Desk with 1 Life.';
          tone = 'danger';
          fodHazard = {
            location: 'retreat',
            title: 'Tripped Over FOD — ' + meta.name + ' Caught You!',
            description: msg,
            lifeLost: 1,
            blackedOut: true,
            hadCandle: Boolean(player.hasCandle),
          };
        } else {
          msg = 'TRIPPED OVER FOD! Trying to flee, you stumbled over Foreign Object Debris (leaves & office clutter) and ' + meta.name + ' caught you! (-1 Life, ' + player.lives + '/' + player.maxLives + ' remaining)';
          tone = 'danger';
          enc.monsterHp = curHp;
          enc.monsterMaxHp = maxHp;
          enc.lastRoll = {
            action: 'retreat',
            damage: 0,
            counterHit: true,
            counterDamage: 1,
            fodTripped: true,
            summary: msg,
          };
        }
      } else {
        if (room && !enc.isAmbush) room.retreatedWarning = true;
        const fromRm = findRoom_(player.personalBuilding, enc.fromFloor, enc.fromRoomId);
        const rc = fromRm ? getRoomCenter_(fromRm) : { x: 144, y: 406 };
        player.currentFloor = enc.fromFloor;
        player.currentRoomId = enc.fromRoomId;
        player.posX = rc.x;
        player.posY = rc.y;
        player.personalBuilding.posX = rc.x;
        player.personalBuilding.posY = rc.y;
        player.activeEncounter = null;
        msg = 'Dodged the FOD and retreated safely from ' + meta.name + '! Marked ' + (room ? room.name : 'the room') + ' with a ⚠️ hazard warning.';
      }
    } else {
      let die = 1;
      let sides = 6;
      let damage = 0;
      let counterHit = false;
      let weaponSnapped = false;
      const isPotion = action === 'potion';

      if (isPotion) {
        if (player.potions <= 0) throw new Error('No Espresso Machine Potions left!');
        player.potions -= 1;
        sides = 8;
        die = clampRoll_(clientRoll && clientRoll.die, 1, 8);
        damage = die === 8 ? 10 : die + 1;
      } else if (!player.hasKeyboard) {
        throw new Error('You have not found the Keyboard of Justice yet! Use an Espresso Machine Potion or retreat to search Floor 1.');
      } else if (player.weaponDurability >= 25) {
        player.weaponDurability = Math.max(0, player.weaponDurability - 25);
        sides = 6;
        die = clampRoll_(clientRoll && clientRoll.die, 1, 6);
        damage = die === 6 ? 8 : die;
      } else {
        weaponSnapped = true;
        sides = 4;
        die = clampRoll_(clientRoll && clientRoll.die, 1, 4);
        damage = die;
        counterHit = true;
      }

      const nextHp = Math.max(0, curHp - damage);
      const pts = enc.isAmbush ? 150 : getMonsterPoints_(enc.monster, enc.floor, isPotion);

      if (nextHp <= 0) {
        let blackedOutKill = false;
        if (weaponSnapped) {
          player.lives = Math.max(0, player.lives - 1);
          if (player.lives <= 0) {
            applyBlackout_();
            msg = 'Rolled ' + die + '/1d4 with your snapped Keyboard of Justice against ' + meta.name + ', taking lethal recoil! You woke up at the Floor 1 Lobby Desk with 1 Life.';
            tone = 'danger';
            blackedOutKill = true;
          }
        }
        if (!blackedOutKill) {
          player.spookPoints += pts;
          if (room && !enc.isAmbush) {
            room.monsterDefeated = true;
            room.retreatedWarning = false;
          }
          player.activeEncounter = null;
          const critTag = die === sides && !weaponSnapped ? ' CRITICAL!' : '';
          msg = isPotion
            ? 'Rolled ' + die + '/1d8' + critTag + ' (' + damage + ' DMG) with an Espresso Machine Potion & banished ' + meta.name + '! (+' + pts + ' Spook Points, 0% wear).'
            : weaponSnapped
              ? 'Desperate smash rolled ' + die + '/1d4 (' + damage + ' DMG) to finish ' + meta.name + ', taking -1 Life recoil! (+' + pts + ' Spook Points).'
              : 'Rolled ' + die + '/1d6' + critTag + ' (' + damage + ' DMG) with Keyboard of Justice & defeated ' + meta.name + '! (+' + pts + ' Spook Points, Durability ' + player.weaponDurability + '%).';
          tone = weaponSnapped ? 'danger' : 'reward';
        }
      } else {
        if (!weaponSnapped) {
          if (die === 1) counterHit = true;
          else if (die === sides) counterHit = false;
          else if (isPotion) counterHit = clampRoll_(clientRoll && clientRoll.counterRoll, 1, 6) >= 5;
          else counterHit = clampRoll_(clientRoll && clientRoll.counterRoll, 1, 6) >= 4;
        }
        if (counterHit) {
          player.lives = Math.max(0, player.lives - 1);
        }
        if (counterHit && player.lives <= 0) {
          applyBlackout_();
          msg = 'Rolled ' + die + '/1d' + sides + ' (' + damage + ' DMG), leaving ' + meta.name + ' at ' + nextHp + '/' + maxHp + ' HP — it struck back for your last Life! You woke up at the Floor 1 Lobby Desk with 1 Life.';
          tone = 'danger';
        } else {
          const critTag = die === sides && !weaponSnapped ? ' CRITICAL!' : (die === 1 && !weaponSnapped ? ' FUMBLE!' : '');
          const actionLabel = isPotion ? 'Espresso Machine Potion' : (weaponSnapped ? 'Desperate Keyboard Smash' : 'Keyboard of Justice');
          const counterText = counterHit ? (meta.name + ' struck back (-1 Life)!') : (meta.name + ' recoiled and missed!');
          msg = 'Rolled ' + die + '/1d' + sides + critTag + ' with ' + actionLabel + ' (' + damage + ' DMG → ' + nextHp + '/' + maxHp + ' HP left). ' + counterText;
          tone = counterHit ? 'danger' : 'info';
          enc.monsterHp = nextHp;
          enc.monsterMaxHp = maxHp;
          enc.lastRoll = {
            action: action,
            die: die,
            sides: sides,
            damage: damage,
            counterHit: counterHit,
            counterDamage: counterHit ? 1 : 0,
            summary: msg,
          };
        }
      }
    }

    savePlayer_(playersSheet, rowIndex, player);
    const payload = buildResponsePayload_(player, playersSheet, logSheet, msg, tone);
    if (fodHazard) payload.fodHazard = fodHazard;
    return payload;
  });
}

const ROCKET_TEMPLATES_F1_ = [
  { start: [5, 5], exit: [0, 3], blocks: [[1, 6], [0, 6], [4, 4], [1, 2]], orbs: [[0, 0], [5, 1]] },
  { start: [1, 3], exit: [0, 0], blocks: [[6, 2], [6, 5], [0, 4], [4, 6]], orbs: [[4, 0], [5, 0]] },
  { start: [5, 5], exit: [6, 6], blocks: [[2, 1], [4, 3], [2, 3], [0, 2]], orbs: [[6, 1], [1, 0]] },
  { start: [5, 1], exit: [6, 5], blocks: [[5, 2], [0, 1], [4, 6], [3, 1]], orbs: [[4, 1], [4, 4]] },
];

const ROCKET_TEMPLATES_F2_ = [
  { start: [6, 4], exit: [0, 2], blocks: [[5, 4], [3, 3], [5, 2], [0, 0], [3, 5]], orbs: [[3, 0], [1, 3], [2, 0]] },
  { start: [6, 5], exit: [5, 4], blocks: [[1, 5], [5, 1], [0, 6], [4, 6], [4, 3]], orbs: [[4, 0], [1, 0], [0, 0]] },
  { start: [2, 5], exit: [6, 0], blocks: [[0, 6], [5, 3], [5, 0], [3, 1], [4, 5]], orbs: [[0, 0], [0, 2], [3, 0]] },
  { start: [0, 0], exit: [6, 3], blocks: [[5, 0], [4, 2], [2, 3], [4, 3], [3, 2]], orbs: [[6, 5], [2, 0], [1, 0]] },
];

const ROCKET_TEMPLATES_F3_ = [
  { start: [0, 4], exit: [2, 0], blocks: [[4, 1], [1, 4], [6, 0], [0, 0], [1, 5], [3, 4]], orbs: [[5, 4], [2, 6], [6, 4], [0, 1]] },
  { start: [6, 4], exit: [0, 1], blocks: [[6, 5], [4, 0], [6, 2], [0, 3], [1, 1], [5, 5]], orbs: [[0, 5], [0, 2], [1, 4], [0, 4]] },
  { start: [6, 5], exit: [1, 4], blocks: [[4, 2], [2, 5], [3, 6], [0, 6], [5, 4], [1, 6]], orbs: [[6, 0], [6, 1], [1, 3], [4, 3]] },
  { start: [3, 0], exit: [1, 5], blocks: [[2, 1], [0, 2], [6, 3], [5, 4], [3, 5], [6, 1]], orbs: [[0, 1], [3, 1], [4, 5], [2, 0]] },
];

const ROCKET_TEMPLATES_F4_ = [
  { start: [3, 3], exit: [2, 1], blocks: [[2, 0], [6, 0], [5, 4], [4, 5], [6, 1], [3, 2], [3, 5]], orbs: [[5, 0], [3, 4], [0, 3], [1, 4]] },
  { start: [3, 4], exit: [0, 4], blocks: [[1, 6], [4, 5], [6, 4], [5, 4], [1, 4], [0, 0], [2, 4]], orbs: [[2, 6], [1, 3], [0, 2], [4, 1]] },
  { start: [1, 4], exit: [4, 3], blocks: [[2, 2], [5, 3], [0, 3], [6, 0], [1, 3], [6, 6], [5, 0]], orbs: [[5, 6], [1, 1], [5, 5], [6, 5]] },
  { start: [2, 4], exit: [3, 3], blocks: [[5, 3], [0, 0], [2, 0], [0, 3], [5, 6], [2, 1], [6, 1]], orbs: [[2, 6], [3, 2], [1, 5], [2, 5]] },
];

function transformCoord_(coord, rotations, flipH) {
  let r = coord[0];
  let c = coord[1];
  if (flipH) c = 6 - c;
  for (let i = 0; i < rotations; i++) {
    const nextR = c;
    const nextC = 6 - r;
    r = nextR;
    c = nextC;
  }
  return [r, c];
}

function createRocketPuzzle_(door, fromRoomId, targetRoomId) {
  const pool =
    door.floor <= 1
      ? ROCKET_TEMPLATES_F1_
      : door.floor === 2
        ? ROCKET_TEMPLATES_F2_
        : door.floor === 3
          ? ROCKET_TEMPLATES_F3_
          : ROCKET_TEMPLATES_F4_;
  const tpl = pickRandom_(pool);
  const rotations = randInt_(0, 3);
  const flipH = Math.random() < 0.5;
  const startToken = transformCoord_(tpl.start, rotations, flipH);
  return {
    doorId: door.id,
    floor: door.floor,
    fromRoomId: fromRoomId,
    targetRoomId: targetRoomId,
    gridSize: 7,
    startToken: startToken,
    token: [startToken[0], startToken[1]],
    exit: transformCoord_(tpl.exit, rotations, flipH),
    blocks: tpl.blocks.map(function (b) { return transformCoord_(b, rotations, flipH); }),
    orbs: tpl.orbs.map(function (o) { return transformCoord_(o, rotations, flipH); }),
    collectedOrbs: [],
    movesCount: 0,
    lastImpactDir: null,
    lastImpactId: 0,
  };
}

function isRocketPuzzlePerfectSolvable_(puzzle) {
  const n = puzzle.gridSize || 7;
  const bSet = {};
  for (let i = 0; i < puzzle.blocks.length; i++) {
    bSet[puzzle.blocks[i][0] + ',' + puzzle.blocks[i][1]] = true;
  }
  const oMap = {};
  for (let i = 0; i < puzzle.orbs.length; i++) {
    oMap[puzzle.orbs[i][0] + ',' + puzzle.orbs[i][1]] = i;
  }
  const fullMask = (1 << puzzle.orbs.length) - 1;
  const dirs = [[-1, 0], [1, 0], [0, -1], [0, 1]];
  const initKey = puzzle.startToken[0] + ',' + puzzle.startToken[1];
  const initMask = typeof oMap[initKey] === 'number' ? (1 << oMap[initKey]) : 0;
  const queue = [[puzzle.startToken[0], puzzle.startToken[1], initMask]];
  const visited = {};
  visited[puzzle.startToken[0] + ',' + puzzle.startToken[1] + ',' + initMask] = true;

  while (queue.length > 0) {
    const cur = queue.shift();
    const r = cur[0], c = cur[1], mask = cur[2];
    for (let d = 0; d < 4; d++) {
      let nr = r, nc = c, nmask = mask;
      let touchedExit = false;
      while (true) {
        const tr = nr + dirs[d][0];
        const tc = nc + dirs[d][1];
        if (tr < 0 || tr >= n || tc < 0 || tc >= n || bSet[tr + ',' + tc]) break;
        nr = tr;
        nc = tc;
        const k = nr + ',' + nc;
        if (typeof oMap[k] === 'number') nmask |= (1 << oMap[k]);
        if (nr === puzzle.exit[0] && nc === puzzle.exit[1]) {
          touchedExit = true;
          break;
        }
      }
      if (touchedExit) {
        if (nmask === fullMask) return true;
        continue;
      }
      const sKey = nr + ',' + nc + ',' + nmask;
      if (!visited[sKey]) {
        visited[sKey] = true;
        queue.push([nr, nc, nmask]);
      }
    }
  }
  return false;
}

function resolvePuzzleAction(action, direction, directions) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    const puzzle = player.activePuzzle;
    if (!puzzle) throw new Error('No active puzzle.');

    if (action === 'close') {
      player.activePuzzle = null;
      savePlayer_(playersSheet, rowIndex, player);
      return buildResponsePayload_(player, playersSheet, logSheet, 'Stepped back from the security lock.', 'info');
    }

    if (action === 'reset') {
      if (!isRocketPuzzlePerfectSolvable_(puzzle)) {
        const flReset = player.personalBuilding.floors[String(puzzle.floor)];
        let doorReset = null;
        if (flReset && flReset.doors) {
          for (let i = 0; i < flReset.doors.length; i++) {
            if (flReset.doors[i].id === puzzle.doorId) { doorReset = flReset.doors[i]; break; }
          }
        }
        if (!doorReset) {
          doorReset = { id: puzzle.doorId, floor: puzzle.floor, roomA: puzzle.fromRoomId, roomB: puzzle.targetRoomId, locked: true, unlocked: false };
        }
        player.activePuzzle = createRocketPuzzle_(doorReset, puzzle.fromRoomId, puzzle.targetRoomId);
        savePlayer_(playersSheet, rowIndex, player);
        return buildResponsePayload_(player, playersSheet, logSheet, 'Lock mechanism recalibrated to a valid tumbler layout.', 'puzzle');
      }
      puzzle.token = [puzzle.startToken[0], puzzle.startToken[1]];
      puzzle.collectedOrbs = [];
      puzzle.movesCount = 0;
      puzzle.lastImpactDir = null;
      savePlayer_(playersSheet, rowIndex, player);
      return buildResponsePayload_(player, playersSheet, logSheet);
    }

    const floorData = player.personalBuilding.floors[String(puzzle.floor)];
    let door = null;
    for (let i = 0; i < floorData.doors.length; i++) {
      if (floorData.doors[i].id === puzzle.doorId) {
        door = floorData.doors[i];
        break;
      }
    }
    const fromRoom = findRoom_(player.personalBuilding, puzzle.floor, puzzle.fromRoomId);
    const targetRoom = findRoom_(player.personalBuilding, puzzle.floor, puzzle.targetRoomId);

    if (action === 'swipe_keycard') {
      if (!player.hasMasterKey) throw new Error('You do not hold the Bent Janitor’s Keycard.');
      player.hasMasterKey = false;
      if (door) {
        door.unlocked = true;
        door.locked = false;
      }
      player.activePuzzle = null;
      player.spookPoints += 100;
      if (fromRoom && targetRoom) markPassageOpen_(fromRoom, targetRoom);
      const enterRes = fromRoom && targetRoom ? enterRoomOnFloor_(player, fromRoom, targetRoom) : { msg: 'Unlocked!', tone: 'reward' };
      savePlayer_(playersSheet, rowIndex, player);
      const keycardPayload = buildResponsePayload_(
        player,
        playersSheet,
        logSheet,
        'Swiped the Bent Janitor’s Keycard! It snapped inside the reader, unlocking ' + (targetRoom ? targetRoom.name : 'the door') + ' (+100 Spook Points). ' + enterRes.msg,
        'reward'
      );
      keycardPayload.puzzleMeta = {
        solved: true,
        perfectLockpick: false,
        keycardUsed: true,
        orbCount: puzzle.orbs.length,
      };
      return keycardPayload;
    }

    const dirList = Array.isArray(directions) && directions.length > 0
      ? directions
      : (direction ? [direction] : []);
    if (action !== 'slide' || dirList.length === 0) throw new Error('Invalid slide direction.');

    const deltas = { up: [-1, 0], down: [1, 0], left: [0, -1], right: [0, 1] };
    const blockSet = {};
    for (let i = 0; i < puzzle.blocks.length; i++) {
      blockSet[puzzle.blocks[i][0] + ',' + puzzle.blocks[i][1]] = true;
    }
    const orbSet = {};
    for (let i = 0; i < puzzle.orbs.length; i++) {
      orbSet[puzzle.orbs[i][0] + ',' + puzzle.orbs[i][1]] = true;
    }
    const collectedSet = {};
    for (let i = 0; i < puzzle.collectedOrbs.length; i++) {
      collectedSet[puzzle.collectedOrbs[i][0] + ',' + puzzle.collectedOrbs[i][1]] = true;
    }

    let curR = puzzle.token[0];
    let curC = puzzle.token[1];
    let anyOrbCollected = false;

    for (let di = 0; di < dirList.length; di++) {
      const dir = dirList[di];
      const delta = deltas[dir];
      if (!delta) continue;
      let moved = false;

      while (true) {
        const nextR = curR + delta[0];
        const nextC = curC + delta[1];
        if (nextR < 0 || nextR >= puzzle.gridSize || nextC < 0 || nextC >= puzzle.gridSize || blockSet[nextR + ',' + nextC]) {
          break;
        }
        curR = nextR;
        curC = nextC;
        moved = true;
        const key = curR + ',' + curC;
        if (orbSet[key] && !collectedSet[key]) {
          collectedSet[key] = true;
          puzzle.collectedOrbs.push([curR, curC]);
          anyOrbCollected = true;
        }
        if (curR === puzzle.exit[0] && curC === puzzle.exit[1]) {
          break;
        }
      }

      puzzle.token = [curR, curC];
      if (moved) puzzle.movesCount += 1;
      puzzle.lastImpactDir = dir;
      puzzle.lastImpactId = (puzzle.lastImpactId || 0) + 1;

      if (curR === puzzle.exit[0] && curC === puzzle.exit[1]) {
        const allOrbs = puzzle.collectedOrbs.length >= puzzle.orbs.length;
        if (door) {
          door.unlocked = true;
          door.locked = false;
        }
        player.activePuzzle = null;
        player.spookPoints += 100;
        let unlockMsg = 'Landed on the Red Exit Button (+100 Spook Points)! ';
        if (allOrbs) {
          player.spookPoints += 150;
          player.potions += 1;
          unlockMsg = 'PERFECT LOCKPICK! Swept all ' + puzzle.orbs.length + ' Orbs and hit the Red Exit Button (+100 Unlock, +150 Bonus Spook Points, +1 Free Espresso Machine Potion)! ';
        }
        if (fromRoom && targetRoom) markPassageOpen_(fromRoom, targetRoom);
        const enterRes = fromRoom && targetRoom ? enterRoomOnFloor_(player, fromRoom, targetRoom) : { msg: 'Unlocked!', tone: 'reward' };
        savePlayer_(playersSheet, rowIndex, player);
        const solvedPayload = buildResponsePayload_(player, playersSheet, logSheet, unlockMsg + enterRes.msg, 'reward');
        solvedPayload.puzzleMeta = {
          solved: true,
          perfectLockpick: allOrbs,
          keycardUsed: false,
          orbCount: puzzle.orbs.length,
          orbCollected: anyOrbCollected,
        };
        return solvedPayload;
      }
    }

    savePlayer_(playersSheet, rowIndex, player);
    const stepPayload = buildResponsePayload_(player, playersSheet, logSheet);
    stepPayload.puzzleMeta = {
      solved: false,
      perfectLockpick: false,
      keycardUsed: false,
      orbCount: puzzle.orbs.length,
      orbCollected: anyOrbCollected,
    };
    return stepPayload;
  });
}

function resolveRoomAction(action, syncPayload) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    applySyncPayload_(player, syncPayload);
    const room = findRoom_(player.personalBuilding, player.currentFloor, player.currentRoomId);
    if (!room) throw new Error('Current room not found.');

    let msg = '';
    let tone = 'info';
    let collectedItems = [];
    let escapedRun = null;

    if (action === 'use_duct_tape') {
      if (!player.hasKeyboard) throw new Error('Find the Keyboard of Justice on Floor 1 before repairing it!');
      if (player.ductTape <= 0) throw new Error('No Duct Tape remaining.');
      if (player.weaponDurability >= 100) throw new Error('Keyboard of Justice is already at 100%.');
      player.ductTape -= 1;
      player.weaponDurability = Math.min(100, player.weaponDurability + 50);
      msg = 'Wrapped Duct Tape around Keyboard of Justice. Durability restored to ' + player.weaponDurability + '%.';
      tone = 'reward';
    } else if (action === 'collect_room_loot') {
      const parts = [];
      const RELIC_DESCS = {
        brass_joystick: 'Heavy tarnished manual override stick recovered from the haunted bay.',
        sapphire_lens: 'Cryo-cooled optical prism that sees straight through phantom clutter.',
        platinum_killswitch: 'Master E-Stop relay forged for the Golden Override Console.',
      };
      if (room.relic) {
        if (player.relicsHeld.indexOf(room.relic) === -1) player.relicsHeld.push(room.relic);
        player.spookPoints += 100;
        parts.push(RELIC_META[room.relic] + ' (+100 Spook Points)');
        const allRelicsFound = player.relicsHeld.length >= 3;
        collectedItems.push({
          kind: 'relic',
          id: room.relic,
          tag: allRelicsFound
            ? 'ALL 3/3 CONSOLE PIECES FOUND · RETURN TO FRONT DOOR!'
            : 'GOLDEN OVERRIDE CONSOLE · ' + player.relicsHeld.length + '/3 FOUND',
          title: "You've found the " + RELIC_META[room.relic] + '!',
          description: (RELIC_DESCS[room.relic] || '') + (allRelicsFound
            ? ' (+100 Spook Points) You have all 3 pieces! Return to the Floor 1 Lobby Front Door and walk through it to escape and win!'
            : ' (+100 Spook Points) Gather all 3 Golden Override Console pieces and return to the Floor 1 Front Door to win!'),
        });
        room.relic = null;
      }
      if (room.supply) {
        if (room.supply === 'potion') {
          player.potions += 1;
          parts.push('Espresso Machine Potion');
          collectedItems.push({
            kind: 'supply',
            id: 'potion',
            tag: 'COMBAT POTION · 1D8+1 DMG',
            title: "You've found an Espresso Machine Potion!",
            description: 'Splash this in combat to roll 1d8+1 damage (10 DMG on a Crit 8) with zero wear on your Keyboard of Justice. Defeating a monster with it grants +100 Spook Points, though tough foes can survive a low roll.',
          });
        } else if (room.supply === 'duct_tape') {
          player.ductTape += 1;
          parts.push('Roll of Silver Duct Tape');
          collectedItems.push({
            kind: 'supply',
            id: 'duct_tape',
            tag: 'WEAPON FIELD REPAIR',
            title: "You've found a Roll of Silver Duct Tape!",
            description: 'Wrap it around your Keyboard of Justice anytime from the top status bar to restore +50% durability.',
          });
        } else if (room.supply === 'master_keycard') {
          player.hasMasterKey = true;
          parts.push("Bent Janitor's Keycard");
          collectedItems.push({
            kind: 'supply',
            id: 'master_keycard',
            tag: 'SINGLE-USE SECURITY BYPASS',
            title: "You've found the Janitor's Keycard!",
            description: 'This single-use card can bypass any door lock in the building.',
          });
        } else if (room.supply === 'candle') {
          player.hasCandle = true;
          if (player.personalBuilding) player.personalBuilding.hasCandle = true;
          parts.push('Battery-Powered Fake Candle');
          collectedItems.push({
            kind: 'supply',
            id: 'candle',
            tag: 'PORTABLE LIGHT SOURCE',
            title: "You've found a Battery-Powered Fake Candle!",
            description: 'Flipping its switch casts a warm flickering light circle around you, revealing walls, doorways, and nearby hazards.',
          });
        } else if (room.supply === 'keyboard') {
          player.hasKeyboard = true;
          player.weaponDurability = 100;
          if (player.personalBuilding) player.personalBuilding.hasKeyboard = true;
          parts.push('Keyboard of Justice (100% Ready)');
          collectedItems.push({
            kind: 'supply',
            id: 'keyboard',
            tag: 'PRIMARY MELEE WEAPON',
            title: "You've found the Keyboard of Justice!",
            description: 'Swing this heavy mechanical keyboard in combat to roll 1d6 damage (8 DMG on a Crit 6, -25% durability per swing). Keep it repaired with Silver Duct Tape or Rooftop Pizza!',
          });
        } else if (room.supply === 'pizza') {
          player.lives = player.maxLives;
          if (player.hasKeyboard) player.weaponDurability = 100;
          room.buffetUsedCount = (room.buffetUsedCount || 0) + 1;
          parts.push(player.hasKeyboard ? 'Rooftop Pepperoni Pizza (Lives 3/3 & Keyboard 100%)' : 'Rooftop Pepperoni Pizza (Lives 3/3)');
          collectedItems.push({
            kind: 'supply',
            id: 'pizza',
            tag: 'ROOFTOP PIZZA PARTY RESTORE',
            title: "You've found Rooftop Pepperoni Pizza!",
            description: 'Eating a warm slice under the October moonlight restores all Lives (3/3) and repairs your Keyboard of Justice to 100%.',
          });
        }
        room.supply = null;
      }
      if (parts.length === 0) throw new Error('Nothing left to pick up in this room.');
      msg = 'Recovered ' + parts.join(' & ') + '.';
      tone = 'reward';
    } else if (action === 'grab_buffet_plate') {
      if (!room.hasBuffet) throw new Error('Must be at the Rooftop Catering Buffet.');
      room.buffetUsedCount = (room.buffetUsedCount || 0) + 1;
      player.lives = player.maxLives;
      if (player.hasKeyboard) player.weaponDurability = 100;
      msg = player.hasKeyboard
        ? 'Grabbed a warm plate of leftover pepperoni pizza & subs under the peaceful October moonlight! Lives restored to 3/3 and Keyboard of Justice repaired to 100%.'
        : 'Grabbed a warm plate of leftover pepperoni pizza & subs under the peaceful October moonlight! Lives restored to 3/3.';
      tone = 'reward';
    } else if (action === 'attempt_escape') {
      if (!room.isLobbyExit) throw new Error('Return to the Floor 1 Lobby Front Door to escape and win.');
      if (player.relicsHeld.length < 3) throw new Error('Front Door Locked: gather all 3 Golden Override Console pieces (' + player.relicsHeld.length + '/3 collected) and return here to win.');
      const clearedNum = player.personalBuilding.buildingNumber;
      player.spookPoints += 500;
      const finalPoints = player.spookPoints;
      player.buildingsCleared += 1;

      logSheet.appendRow([new Date().toISOString(), player.email, clearedNum, finalPoints]);

      const nextNum = clearedNum + 1;
      const nextBuilding = generateBuilding_(nextNum, {
        includeCandle: !player.hasCandle,
        includeKeyboard: !player.hasKeyboard,
      });
      const nextStart = nextBuilding.floors['1'].rooms.filter(function (r) { return r.isLobbyExit; })[0] || nextBuilding.floors['1'].rooms[0];
      const sc = getLobbyFrontDoorSpawn_(nextStart);
      nextBuilding.posX = sc.x;
      nextBuilding.posY = sc.y;

      player.relicsHeld = [];
      player.hasMasterKey = false;
      player.activeEncounter = null;
      player.activePuzzle = null;
      player.currentFloor = 1;
      player.currentRoomId = nextStart.id;
      player.posX = sc.x;
      player.posY = sc.y;
      player.personalBuilding = nextBuilding;

      escapedRun = { buildingNumber: clearedNum, nextBuildingNumber: nextNum, finalPoints: finalPoints, bonusPoints: 500 };
      msg = player.hasCandle
        ? 'ESCAPED Building #' + clearedNum + ' (+500 Bonus)! Carrying your lit Fake Candle into procedural Building #' + nextNum + '...'
        : 'ESCAPED Building #' + clearedNum + ' (+500 Bonus)! Entering procedural Building #' + nextNum + '...';
      tone = 'escape';
    }

    savePlayer_(playersSheet, rowIndex, player);
    const payload = buildResponsePayload_(player, playersSheet, logSheet, msg, tone);
    if (collectedItems.length > 0) payload.collectedItems = collectedItems;
    if (escapedRun) payload.escapedRun = escapedRun;
    return payload;
  });
}

function applySyncPayload_(player, sync) {
  if (!sync) return;
  const floorNum = typeof sync.floor === 'number' ? sync.floor : player.currentFloor;
  const floorData = player.personalBuilding.floors[String(floorNum)];
  if (!floorData) return;

  if (typeof sync.posX === 'number' && typeof sync.posY === 'number') {
    player.posX = sync.posX;
    player.posY = sync.posY;
    player.personalBuilding.posX = sync.posX;
    player.personalBuilding.posY = sync.posY;
  }

  if (Array.isArray(sync.discoveredRoomIds)) {
    for (let i = 0; i < sync.discoveredRoomIds.length; i++) {
      const rm = findRoom_(player.personalBuilding, floorNum, sync.discoveredRoomIds[i]);
      if (rm && !rm.discovered) {
        rm.discovered = true;
        player.spookPoints += 15;
      }
    }
  }

  if (sync.roomId) {
    const prevRm = findRoom_(player.personalBuilding, floorNum, player.currentRoomId);
    const nextRm = findRoom_(player.personalBuilding, floorNum, sync.roomId);
    if (nextRm) {
      if (prevRm && prevRm.id !== nextRm.id) markPassageOpen_(prevRm, nextRm);
      player.currentFloor = floorNum;
      player.currentRoomId = nextRm.id;
    }
  }
}

function syncExplorerState(syncPayload) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    applySyncPayload_(player, syncPayload);
    savePlayer_(playersSheet, rowIndex, player);
    return buildResponsePayload_(player, playersSheet, logSheet);
  });
}

function openLockedDoorOnFloor(doorId, fromRoomId, targetRoomId, direction, syncPayload, clientPuzzle) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    applySyncPayload_(player, syncPayload);
    if (player.activePuzzle || player.activeEncounter) {
      return buildResponsePayload_(player, playersSheet, logSheet);
    }
    const floorData = player.personalBuilding.floors[String(player.currentFloor)];
    let door = null;
    for (let i = 0; i < floorData.doors.length; i++) {
      if (floorData.doors[i].id === doorId) {
        door = floorData.doors[i];
        break;
      }
    }
    if (!door || !door.locked || door.unlocked) {
      return buildResponsePayload_(player, playersSheet, logSheet);
    }
    const fromRoom = findRoom_(player.personalBuilding, player.currentFloor, fromRoomId);
    if (fromRoom && direction) {
      fromRoom.knownLockedDoors = fromRoom.knownLockedDoors || {};
      fromRoom.knownLockedDoors[direction] = true;
    }
    if (
      clientPuzzle &&
      clientPuzzle.doorId === door.id &&
      Number(clientPuzzle.gridSize) === 7 &&
      isRocketPuzzlePerfectSolvable_(clientPuzzle)
    ) {
      player.activePuzzle = {
        doorId: door.id,
        floor: door.floor,
        fromRoomId: fromRoomId,
        targetRoomId: targetRoomId,
        gridSize: 7,
        startToken: [clientPuzzle.startToken[0], clientPuzzle.startToken[1]],
        token: [clientPuzzle.startToken[0], clientPuzzle.startToken[1]],
        exit: [clientPuzzle.exit[0], clientPuzzle.exit[1]],
        blocks: clientPuzzle.blocks.map(function (b) { return [b[0], b[1]]; }),
        orbs: clientPuzzle.orbs.map(function (o) { return [o[0], o[1]]; }),
        collectedOrbs: [],
        movesCount: 0,
        lastImpactDir: null,
        lastImpactId: 0,
      };
    } else {
      player.activePuzzle = createRocketPuzzle_(door, fromRoomId, targetRoomId);
    }
    savePlayer_(playersSheet, rowIndex, player);
    return buildResponsePayload_(player, playersSheet, logSheet, 'CLANG! You feel a locked security door blocking the dark passage!', 'puzzle');
  });
}

function triggerEncounterAtRoom(roomId, fromRoomId, syncPayload) {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    applySyncPayload_(player, syncPayload);
    if (player.activeEncounter || player.activePuzzle) {
      return buildResponsePayload_(player, playersSheet, logSheet);
    }
    const room = findRoom_(player.personalBuilding, player.currentFloor, roomId);
    if (!room || !room.monster || room.monsterDefeated) {
      return buildResponsePayload_(player, playersSheet, logSheet);
    }
    room.discovered = true;
    const meta = MONSTER_META[room.monster];
    const scaledMaxHp = getMonsterMaxHp_(room.monster, room.floor);
    player.activeEncounter = {
      id: 'enc_' + Date.now(),
      floor: room.floor,
      roomId: room.id,
      fromFloor: room.floor,
      fromRoomId: fromRoomId || room.id,
      monster: room.monster,
      isAmbush: false,
      rewardPoints: getMonsterPoints_(room.monster, room.floor, false),
      monsterHp: scaledMaxHp,
      monsterMaxHp: scaledMaxHp,
      narration: meta.name + ' looms out of the darkness in ' + room.name + '! ' + meta.desc,
    };
    player.currentRoomId = room.id;
    savePlayer_(playersSheet, rowIndex, player);
    return buildResponsePayload_(player, playersSheet, logSheet, 'AMBUSH in ' + room.name + ': ' + meta.name + '!', 'danger');
  });
}

function resetRun() {
  if (isFrozen_()) return { ok: false, error: 'October 2027 event has concluded. Standings are frozen.' };
  return withPlayerLock_(function (player, rowIndex, playersSheet, logSheet) {
    const building = generateBuilding_(1);
    const startRoom = building.floors['1'].rooms.filter(function (r) { return r.isLobbyExit; })[0] || building.floors['1'].rooms[0];
    const spawn = getLobbyFrontDoorSpawn_(startRoom);
    building.posX = spawn.x;
    building.posY = spawn.y;
    building.hasCandle = false;
    building.hasKeyboard = false;

    const fresh = {
      email: player.email,
      alias: player.alias || '',
      spookPoints: 0,
      buildingsCleared: 0,
      lives: 3,
      maxLives: 3,
      weaponDurability: 0,
      hasKeyboard: false,
      hasCandle: false,
      hasMasterKey: false,
      potions: 0,
      ductTape: 0,
      relicsHeld: [],
      currentFloor: 1,
      currentRoomId: startRoom.id,
      posX: spawn.x,
      posY: spawn.y,
      activeEncounter: null,
      activePuzzle: null,
      personalBuilding: building,
      narrationLog: [],
    };

    savePlayer_(playersSheet, rowIndex, fresh);
    return buildResponsePayload_(
      fresh,
      playersSheet,
      logSheet,
      'Started a New Game inside the Floor 1 Front Door empty-handed — walk toward the glowing Fake Candle visible in the next room!',
      'info'
    );
  });
}

function getLeaderboard() {
  try {
    const sheets = ensureSheetsInitialized_();
    return {
      ok: true,
      leaderboard: buildLeaderboard_(sheets.playersSheet),
      escapeLog: buildEscapeLog_(sheets.logSheet, sheets.playersSheet),
      frozen: isFrozen_(),
    };
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}
