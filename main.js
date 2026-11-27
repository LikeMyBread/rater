const DEFAULT_CONFIG = {
  spreadsheetId: "1AhkYrsKOsmfsqRusrvzFEGrKByYeiXDiiQrq5tRrlTQ",
  sheetName: "All SFA Games",
  sheetColumns: {
    season: "Season",
    week: "Week",
    awayTeam: "Away Team",
    homeTeam: "Home Team",
    score: "Score",
  },
  requestTimeoutMs: 15000,
  maxTransitiveDepth: 5,
  scoreDecimalPlaces: 3,
  reverseDisplayOrder: false,
};

let jsonpRequestCounter = 0;

/**
 * Queries a public Google Sheet via Google Visualization JSONP.
 * Using JSONP avoids CORS failures when index.html is opened directly over file://.
 */
function queryGoogleSheet(spreadsheetId, sheetName, query, timeoutMs = DEFAULT_CONFIG.requestTimeoutMs) {
  return new Promise((resolve, reject) => {
    const callbackName = `__sfaSheetCallback_${Date.now()}_${++jsonpRequestCounter}`;
    const script = document.createElement("script");
    let settled = false;

    const cleanup = () => {
      clearTimeout(timerId);
      delete window[callbackName];
      if (script.parentNode) {
        script.parentNode.removeChild(script);
      }
    };

    const timerId = setTimeout(() => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup();
      reject(new Error(`Timed out loading Google Sheet "${sheetName}".`));
    }, timeoutMs);

    window[callbackName] = (response) => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup();

      if (!response || response.status !== "ok" || !response.table) {
        const details = response?.errors
          ?.map((err) => err.detailed_message || err.message)
          .filter(Boolean)
          .join("; ");
        reject(new Error(details || `Failed to query Google Sheet "${sheetName}".`));
        return;
      }

      resolve(response.table);
    };

    script.onerror = () => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup();
      reject(new Error(`Network error loading Google Sheet "${sheetName}".`));
    };

    const params = new URLSearchParams({
      sheet: sheetName,
      tq: query,
      tqx: `out:json;responseHandler:${callbackName}`,
    });
    script.async = true;
    script.src = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/gviz/tq?${params.toString()}`;
    (document.head || document.body).appendChild(script);
  });
}

function getCellValue(row, index) {
  const cell = row?.c?.[index];
  return cell ? cell.v : null;
}

function parseScore(value) {
  if (value === null || value === undefined || value === "") {
    return null;
  }
  const numeric = Number(value);
  return Number.isFinite(numeric) ? numeric : null;
}

/**
 * Resolves required column IDs dynamically from the sheet header metadata.
 */
function resolveSheetColumns(cols, columnNames = DEFAULT_CONFIG.sheetColumns) {
  const normalizedLabels = cols.map((col) => (col.label ?? "").trim());

  const seasonIndex = normalizedLabels.indexOf(columnNames.season);
  const weekIndex = normalizedLabels.indexOf(columnNames.week);
  const awayTeamIndex = normalizedLabels.indexOf(columnNames.awayTeam);
  const homeTeamIndex = normalizedLabels.indexOf(columnNames.homeTeam);

  const awayScoreIndex =
    awayTeamIndex === -1
      ? -1
      : normalizedLabels.indexOf(columnNames.score, awayTeamIndex + 1);
  const homeScoreIndex =
    homeTeamIndex === -1
      ? -1
      : normalizedLabels.indexOf(columnNames.score, homeTeamIndex + 1);

  const missing = [];
  if (seasonIndex === -1) missing.push(columnNames.season);
  if (awayTeamIndex === -1) missing.push(columnNames.awayTeam);
  if (awayScoreIndex === -1) missing.push(`${columnNames.awayTeam} ${columnNames.score}`);
  if (homeTeamIndex === -1) missing.push(columnNames.homeTeam);
  if (homeScoreIndex === -1) missing.push(`${columnNames.homeTeam} ${columnNames.score}`);

  if (missing.length > 0) {
    throw new Error(`Sheet is missing expected columns: ${missing.join(", ")}.`);
  }

  return {
    season: cols[seasonIndex],
    week: weekIndex === -1 ? null : cols[weekIndex],
    awayTeam: cols[awayTeamIndex],
    awayScore: cols[awayScoreIndex],
    homeTeam: cols[homeTeamIndex],
    homeScore: cols[homeScoreIndex],
  };
}

/**
 * Converts queried sheet rows into completed `{ week, winner, loser }` game results.
 */
function extractGameResultsFromTable(table, hasWeekColumn) {
  const results = [];
  const offset = hasWeekColumn ? 1 : 0;

  for (const row of table.rows ?? []) {
    const weekValue = hasWeekColumn ? getCellValue(row, 0) : null;
    const awayTeam = String(getCellValue(row, offset) ?? "").trim();
    const awayScore = parseScore(getCellValue(row, offset + 1));
    const homeTeam = String(getCellValue(row, offset + 2) ?? "").trim();
    const homeScore = parseScore(getCellValue(row, offset + 3));

    if (!awayTeam || !homeTeam || awayScore === null || homeScore === null) {
      continue;
    }
    if (awayScore === homeScore) {
      continue;
    }

    const winner = awayScore > homeScore ? awayTeam : homeTeam;
    const loser = awayScore > homeScore ? homeTeam : awayTeam;
    const week = weekValue === null || weekValue === undefined ? null : String(weekValue).trim();

    results.push({ week, winner, loser });
  }

  return results;
}

/**
 * Splits a season's games into all games and prior-week games for week-over-week rank deltas.
 */
function splitCurrentAndPreviousGames(seasonGames) {
  const weeks = seasonGames.map((game) => game.week).filter(Boolean);
  const distinctWeeks = new Set(weeks);

  if (distinctWeeks.size < 2) {
    return {
      latestWeek: weeks[weeks.length - 1] ?? null,
      currentGames: seasonGames,
      previousGames: [],
    };
  }

  const latestWeek = weeks[weeks.length - 1];
  const previousGames = seasonGames.filter((game) => game.week !== latestWeek);
  return {
    latestWeek,
    currentGames: seasonGames,
    previousGames,
  };
}

/**
 * Loads only the latest season's games from the configured Google Sheet.
 */
async function loadLatestSeasonGames(config = DEFAULT_CONFIG, queryFn = queryGoogleSheet) {
  const { spreadsheetId, sheetName, sheetColumns, requestTimeoutMs } = config;

  const schemaTable = await queryFn(spreadsheetId, sheetName, "select * limit 0", requestTimeoutMs);
  const columns = resolveSheetColumns(schemaTable.cols ?? [], sheetColumns);

  let latestSeason;
  let seasonFilterClause;

  if (columns.season.type === "number") {
    const maxTable = await queryFn(
      spreadsheetId,
      sheetName,
      `select max(${columns.season.id})`,
      requestTimeoutMs
    );
    latestSeason = getCellValue(maxTable.rows?.[0], 0);
    if (latestSeason === null || latestSeason === undefined) {
      return { latestSeason: null, latestWeek: null, currentGames: [], previousGames: [] };
    }
    seasonFilterClause = `${columns.season.id} = ${latestSeason}`;
  } else {
    const allSeasonsTable = await queryFn(
      spreadsheetId,
      sheetName,
      `select ${columns.season.id}`,
      requestTimeoutMs
    );
    const seasonValues = (allSeasonsTable.rows ?? [])
      .map((row) => getCellValue(row, 0))
      .filter((value) => value !== null && value !== undefined && String(value).trim() !== "");

    if (seasonValues.length === 0) {
      return { latestSeason: null, latestWeek: null, currentGames: [], previousGames: [] };
    }

    latestSeason = seasonValues.reduce((max, value) => {
      const maxNum = Number(max);
      const valNum = Number(value);
      if (Number.isFinite(maxNum) && Number.isFinite(valNum)) {
        return valNum > maxNum ? value : max;
      }
      return String(value) > String(max) ? value : max;
    });
    const escapedSeason = String(latestSeason).replace(/'/g, "\\'");
    seasonFilterClause = `${columns.season.id} = '${escapedSeason}'`;
  }

  const hasWeekColumn = Boolean(columns.week);
  const selectedIds = [
    ...(hasWeekColumn ? [columns.week.id] : []),
    columns.awayTeam.id,
    columns.awayScore.id,
    columns.homeTeam.id,
    columns.homeScore.id,
  ];

  const gamesTable = await queryFn(
    spreadsheetId,
    sheetName,
    `select ${selectedIds.join(", ")} where ${seasonFilterClause}`,
    requestTimeoutMs
  );

  const seasonGames = extractGameResultsFromTable(gamesTable, hasWeekColumn);
  const { latestWeek, currentGames, previousGames } = splitCurrentAndPreviousGames(seasonGames);

  return {
    latestSeason,
    latestWeek,
    currentGames,
    previousGames,
  };
}

/**
 * Returns the median of an array of numbers (or 0 if empty).
 */
function getMedian(numbers) {
  if (numbers.length === 0) {
    return 0;
  }
  const sorted = [...numbers].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)];
}

/**
 * Picks the transitive depth from (median games played + 1), clamped to [1, maxDepth].
 */
function determineTransitiveDepth(gameList, maxDepth = DEFAULT_CONFIG.maxTransitiveDepth) {
  if (gameList.length === 0) {
    return 1;
  }

  const gameCountsByTeam = new Map();
  for (const { winner, loser } of gameList) {
    gameCountsByTeam.set(winner, (gameCountsByTeam.get(winner) ?? 0) + 1);
    gameCountsByTeam.set(loser, (gameCountsByTeam.get(loser) ?? 0) + 1);
  }

  const medianGames = getMedian([...gameCountsByTeam.values()]);
  return Math.max(1, Math.min(medianGames + 1, maxDepth));
}

/**
 * Computes direct (level 0) and transitive (levels 1..depth-1) win/loss counts for all teams.
 */
function calculateTransitiveRecords(gameList, depth) {
  const recordsByTeam = new Map();

  const getOrCreateRecord = (team) => {
    let record = recordsByTeam.get(team);
    if (!record) {
      record = {
        team,
        levels: Array.from({ length: depth }, () => ({ wins: 0, losses: 0 })),
      };
      recordsByTeam.set(team, record);
    }
    return record;
  };

  for (const { winner, loser } of gameList) {
    getOrCreateRecord(winner).levels[0].wins += 1;
    getOrCreateRecord(loser).levels[0].losses += 1;
  }

  for (let level = 1; level < depth; level++) {
    for (const { winner, loser } of gameList) {
      const winnerRecord = recordsByTeam.get(winner);
      const loserRecord = recordsByTeam.get(loser);
      winnerRecord.levels[level].wins += loserRecord.levels[level - 1].wins;
      loserRecord.levels[level].losses += winnerRecord.levels[level - 1].losses;
    }
  }

  return [...recordsByTeam.values()];
}

function getNetRecord(record, levelIndex) {
  const { wins, losses } = record.levels[levelIndex];
  return wins - losses;
}

/**
 * Compares two team records from highest transitive order down to direct record.
 * Returns < 0 if `a` ranks above `b`, > 0 if `b` ranks above `a`, or 0 if tied.
 */
function compareTeamRatings(a, b, depth) {
  for (let level = depth - 1; level >= 0; level--) {
    const netA = getNetRecord(a, level);
    const netB = getNetRecord(b, level);
    if (netA !== netB) {
      return netB - netA;
    }
  }
  return 0;
}

function sortTeamRecords(records, depth) {
  return [...records].sort((a, b) => {
    const ratingDiff = compareTeamRatings(a, b, depth);
    if (ratingDiff !== 0) {
      return ratingDiff;
    }
    return a.team.localeCompare(b.team, undefined, { sensitivity: "base" });
  });
}

function formatNormalizedScore(value, minValue, maxValue, decimalPlaces) {
  const range = maxValue - minValue;
  if (range === 0) {
    return (0).toFixed(decimalPlaces);
  }
  const normalized = (value - minValue) / range;
  const scale = 10 ** decimalPlaces;
  return (Math.round(normalized * scale) / scale).toFixed(decimalPlaces);
}

/**
 * Assigns rank labels (including "T" prefix for ties) to already-sorted team records.
 */
function assignRankLabels(sortedRecords, depth) {
  const labels = [];
  let tieGroupStart = 0;

  for (let i = 0; i < sortedRecords.length; i++) {
    const isTiedWithPrevious =
      i > 0 && compareTeamRatings(sortedRecords[i], sortedRecords[i - 1], depth) === 0;
    if (!isTiedWithPrevious) {
      tieGroupStart = i;
    }

    const isTiedWithNext =
      i + 1 < sortedRecords.length &&
      compareTeamRatings(sortedRecords[i], sortedRecords[i + 1], depth) === 0;

    const isTied = isTiedWithPrevious || isTiedWithNext;
    labels.push(isTied ? `T${tieGroupStart + 1}` : String(i + 1));
  }

  return labels;
}

/**
 * Computes full ranked results including normalized scores, tie labels, and rank deltas.
 */
function buildRankings(currentGames, previousGames = [], config = DEFAULT_CONFIG) {
  const depth = determineTransitiveDepth(currentGames, config.maxTransitiveDepth);
  const previousDepth = determineTransitiveDepth(previousGames, config.maxTransitiveDepth);

  const currentSorted = sortTeamRecords(
    calculateTransitiveRecords(currentGames, depth),
    depth
  );
  const previousSorted = sortTeamRecords(
    calculateTransitiveRecords(previousGames, previousDepth),
    previousDepth
  );

  const previousIndexByTeam = new Map(
    previousSorted.map((record, index) => [record.team, index])
  );

  const primaryLevel = depth - 1;
  const totals = currentSorted.map((record) => getNetRecord(record, primaryLevel));
  const minTotal = totals.length > 0 ? Math.min(...totals) : 0;
  const maxTotal = totals.length > 0 ? Math.max(...totals) : 0;
  const rankLabels = assignRankLabels(currentSorted, depth);

  const rankedEntries = currentSorted.map((record, index) => {
    const previousIndex = previousIndexByTeam.get(record.team);
    const rankChange = previousIndex === undefined ? 0 : previousIndex - index;
    const score = formatNormalizedScore(
      totals[index],
      minTotal,
      maxTotal,
      config.scoreDecimalPlaces
    );

    return {
      rank: rankLabels[index],
      place: index + 1,
      team: record.team,
      levels: record.levels,
      score,
      change: rankChange,
    };
  });

  if (config.reverseDisplayOrder) {
    rankedEntries.reverse();
  }

  return { depth, rankings: rankedEntries };
}

function formatRankChange(delta) {
  if (delta === 0) {
    return "";
  }
  return delta > 0 ? ` [+${delta}]` : ` [${delta}]`;
}

function getLevelHeaderLabel(levelIndex) {
  return levelIndex === 0 ? "W-L" : `W${levelIndex + 1}-L${levelIndex + 1}`;
}

function createTextCell(tagName, text) {
  const cell = document.createElement(tagName);
  cell.textContent = String(text);
  return cell;
}

function renderResultsTable(container, rankings, depth) {
  const table = document.createElement("table");
  const headerRow = document.createElement("tr");

  const headers = [
    "Rank",
    "Team",
    ...Array.from({ length: depth }, (_, i) => getLevelHeaderLabel(i)),
    "Score",
    "Change",
    "Place",
  ];
  for (const label of headers) {
    headerRow.appendChild(createTextCell("th", label));
  }
  table.appendChild(headerRow);

  for (const entry of rankings) {
    const row = document.createElement("tr");
    row.appendChild(createTextCell("td", entry.rank));
    row.appendChild(createTextCell("td", entry.team));

    for (const level of entry.levels) {
      row.appendChild(createTextCell("td", `${level.wins}-${level.losses}`));
    }

    row.appendChild(createTextCell("td", entry.score));
    row.appendChild(createTextCell("td", entry.change));
    row.appendChild(createTextCell("td", entry.place));
    table.appendChild(row);
  }

  container.replaceChildren(table);
}

function renderCopyableSummary(textarea, rankings) {
  const lines = rankings.map((entry) => {
    const direct = entry.levels[0];
    return `${entry.rank}. ${entry.team} (${direct.wins}-${direct.losses})${formatRankChange(entry.change)}`;
  });

  const text = lines.length > 0 ? `${lines.join("\n")}\n` : "";
  textarea.value = text;

  const maxLineLength = lines.reduce((max, line) => Math.max(max, line.length), 0);
  textarea.rows = Math.max(lines.length + 1, 1);
  textarea.cols = Math.max(maxLineLength, 1);
}

async function main() {
  const statusContainer = document.getElementById("status");
  const resultsContainer = document.getElementById("results");
  const copyableTextarea = document.getElementById("copyable");
  if (!resultsContainer || !copyableTextarea) {
    return;
  }

  if (statusContainer) {
    statusContainer.textContent = `Loading latest season from "${DEFAULT_CONFIG.sheetName}"...`;
  }

  try {
    const { latestSeason, latestWeek, currentGames, previousGames } =
      await loadLatestSeasonGames(DEFAULT_CONFIG);

    const { depth, rankings } = buildRankings(currentGames, previousGames, DEFAULT_CONFIG);
    renderResultsTable(resultsContainer, rankings, depth);
    renderCopyableSummary(copyableTextarea, rankings);

    if (statusContainer) {
      const weekSuffix = latestWeek ? ` (through Week ${latestWeek})` : "";
      statusContainer.textContent = `Season ${latestSeason}${weekSuffix} — ${currentGames.length} games, ${rankings.length} teams, depth ${depth}`;
    }
  } catch (error) {
    if (statusContainer) {
      statusContainer.textContent = `Error loading games: ${error.message}`;
    }
    console.error(error);
  }
}

if (typeof document !== "undefined") {
  main();
}
