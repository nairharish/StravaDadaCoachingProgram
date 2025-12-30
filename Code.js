function doGet(e) {
  if (e && e.parameter && e.parameter.code && e.parameter.state) {
    return handleStravaCallback(e);
  }

  const template = HtmlService.createTemplateFromFile("index");
  return template.evaluate();
}


function getUserProfile() {
  const user = Session.getActiveUser();
  return {
    email: user.getEmail(),
    userId: user.getUserLoginId()
  };
}

function submitRegistration(data) {
  const sheet = getSheet_(SHEETS.USERS)

  const email = Session.getActiveUser().getEmail();
  const userId = Session.getActiveUser().getUserLoginId();

  // Fetch existing emails (Column C)
  const lastRow = sheet.getLastRow();
  const emails = lastRow > 1
    ? sheet.getRange(2, 3, lastRow - 1, 1).getValues().flat()
    : [];

  // Prevent duplicate registration
  if (emails.includes(email)) {
    return { status: "exists" };
  }

  // Append new row with extended profile
  sheet.appendRow([
    new Date(),                 // A: Registration Timestamp
    data.fullName,              // B: Full Name (from UI)
    email,                      // C: Email
    userId,                     // D: Google User ID
    data.programName,           // E: Program Name
    "Yes",                      // F: Consent Given
    "Registered",               // G: Status


    data.ageGroup || "",        // H: Age Group
    data.gender || "",          // I: Gender
    data.city || "",            // J: City
    data.primarySport || "",    // K: Primary Sport
    data.experienceLevel || "", // L: Experience Level
    data.weeklyFrequency || "", // M: Weekly Training Frequency
    data.primaryGoal || "",     // N: Primary Goal
    data.targetEvent || "",      // O: Target Event
    "Not Connected"          // P: Strava Status
  ]);

  return { status: "registered" };
}

function markStravaPending() {
  const sheet = getSheet_(SHEETS.USERS);
  const email = Session.getActiveUser().getEmail();

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][2] === email) { // Column C = Email
      sheet.getRange(i + 1, 16).setValue("Pending"); // Column P
      break;
    }
  }
}
/* ===============================
   GET CONFIG PROPERTIES
   =============================== */
function getStravaConfig_() {
  const props = PropertiesService.getScriptProperties();
  return {
    clientId: props.getProperty("STRAVA_CLIENT_ID"),
    clientSecret: props.getProperty("STRAVA_CLIENT_SECRET")
  };
}

function getAppConfig_() {
  const props = PropertiesService.getScriptProperties();

  return {
    ACTIVITY_SUMMARY_SHEET: props.getProperty("ACTIVITY_SUMMARY_SHEET") || "Activity_Summary",
    EMAIL_HEADER: "Email"
  };
}

function getActivitySummarySheet_() {
  const config = getAppConfig_();
  const sheet = getSheet_(SHEETS.ACTIVITY_SUMMARY);

  if (!sheet) {
    throw new Error(`Summary sheet not found: ${config.ACTIVITY_SUMMARY_SHEET}`);
  }

  return sheet;
}

function getStravaAuthUrl() {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty("STRAVA_CLIENT_ID");

  const redirectUri =
    ScriptApp.getService().getUrl() + "?action=stravaCallback";

  const scope = "read,activity:read";
  const state = Session.getActiveUser().getEmail();

  const authUrl =
    "https://www.strava.com/oauth/authorize" +
    "?client_id=" + clientId +
    "&response_type=code" +
    "&redirect_uri=" + encodeURIComponent(redirectUri) +
    "&approval_prompt=force" +
    "&scope=" + scope +
    "&state=" + encodeURIComponent(state);

  return authUrl;
}

// Build Header → Column Index Map (CRITICAL)
function getHeaderIndexMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};

  headers.forEach((h, i) => {
    if (h) map[h.trim()] = i + 1; // 1-based
  });

  return map;
}

/* ===============================
   GET CONFIG PROPERTIES - END
   =============================== */
   
function getUserOnboardingState() {
  const email = Session.getActiveUser().getEmail();
  const usersSheet = getSheet_(SHEETS.USERS);
  const data = usersSheet.getDataRange().getValues();
  const headers = data[0];

  const emailCol = headers.indexOf("Email");
  const stravaCol = headers.indexOf("Strava Status");

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol] === email) {
      const stravaStatus = data[i][stravaCol];

      if (stravaStatus === "Connected") {
        return { state: "COMPLETED" };
      }
      return { state: "REGISTERED_NOT_CONNECTED" };
    }
  }

  return { state: "NOT_REGISTERED" };
}


//Get or Create Row by Email
function getOrCreateRowByEmail_(sheet, email) {
  const headerMap = getHeaderIndexMap_(sheet);
  const emailCol = headerMap["Email"];

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      return i + 1;
    }
  }

  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, emailCol).setValue(email);
  return newRow;
}


// Persist Summary Object
function persistActivitySummary(email, summary) {
  const sheet = getActivitySummarySheet_();
  const headerMap = getHeaderIndexMap_(sheet);
  const row = getOrCreateRowByEmail_(sheet, email);
  const now = new Date();

  const fieldMap = {
    "Period Start Date": summary.periodStartDate,
    "Period End Date": summary.periodEndDate,
    "Last Activity Date": summary.lastActivityDate,

    "Activities Count": summary.activitiesCount,
    "Total Distance (km)": summary.totalDistanceKm,
    "Total Moving Time (min)": summary.totalMovingTimeMin,
    "Total Elevation Gain (m)": summary.totalElevationGainM,

    "Avg Pace (min/km)": summary.avgPaceMinPerKm,
    "Avg Speed (km/h)": summary.avgSpeedKmh,

    "Avg Heart Rate (bpm)": summary.avgHeartRate,
    "Max Heart Rate (bpm)": summary.maxHeartRate,
    "HR Coverage (%)": summary.hrCoveragePercent,
    "Longest Activity Avg HR (bpm)": summary.longestActivityAvgHr,

    "Longest Activity Distance (km)": summary.longestActivityDistanceKm,
    "Avg Activity Duration (min)": summary.avgActivityDurationMin,
    "Activity Type Breakdown": summary.activityTypeBreakdown,

    "PB 5K Time (min)": summary.pbs["5k"],
    "PB 10K Time (min)": summary.pbs["10k"],
    "PB Half Marathon Time (min)": summary.pbs["hm"],
    "PB Full Marathon Time (min)": summary.pbs["fm"],

    "PB Last Updated": now,
    "PB Source Activity ID": summary.pbSourceActivityId,

    "Last Strava Sync At": now,
    "Sync Status": "Success",
    "Sync Error Message": ""
  };

  Object.keys(fieldMap).forEach(header => {
    if (headerMap[header]) {
      sheet.getRange(row, headerMap[header]).setValue(fieldMap[header]);
    }
  });
}


//Orchestrator Function (One-Click Sync)
function syncAthleteActivitySummary() {
  const email = Session.getActiveUser().getEmail();
  const sheet = getActivitySummarySheet_();
  const headerMap = getHeaderIndexMap_(sheet);
  const row = getOrCreateRowByEmail_(sheet, email);

  try {
    const activities = fetchStravaActivities(email);
    const summary = compute30DaySummary_(activities);
    persistActivitySummary(email, summary);

  } catch (err) {
    if (headerMap["Sync Status"]) {
      sheet.getRange(row, headerMap["Sync Status"]).setValue("Failed");
    }
    if (headerMap["Sync Error Message"]) {
      sheet.getRange(row, headerMap["Sync Error Message"]).setValue(err.message);
    }
    throw err;
  }
}

function getAllStravaConnectedAthletes_() {
  const sheet = getSheet_(SHEETS.USERS);

  if (!sheet) throw new Error("Users sheet not found");

  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const emailCol = headers.indexOf("Email");
  const stravaCol = headers.indexOf("Strava Status");

  if (emailCol === -1 || stravaCol === -1) {
    throw new Error("Required columns missing in Users sheet");
  }

  const athletes = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][stravaCol] === "Connected") {
      athletes.push(data[i][emailCol]);
    }
  }

  return athletes;
}

//Global Sync Orchestrator
function syncAllAthleteSummaries() {
  const athletes = getAllStravaConnectedAthletes_();

  Logger.log(`Starting scheduled sync for ${athletes.length} athletes`);

  athletes.forEach(email => {
    try {
      Logger.log(`Daily activities for ${email}`);
      // 1️⃣ Incremental daily activity sync
      syncDailyActivitiesForEmail_(email);

      Logger.log(`Activity Summary for ${email}`);
      // 2️⃣ Refresh rolling summary (30/60/90 days)
      syncAthleteActivitySummaryForEmail_(email);

      Logger.log(`Weekly trends for ${email}`);
      // weekly trends
      computeAndPersistWeeklyTrendsForEmail_(user.email);
      
      Logger.log(`Sync successful for ${email}`);

    } catch (err) {
      Logger.log(`Sync failed for ${email}: ${err.message}`);
      // Do NOT throw – continue with other athletes
    }
  });

  Logger.log("Scheduled sync completed");
}

//Email-Specific Sync Wrapper
function syncAthleteActivitySummaryForEmail_(email) {
  const activities = fetchStravaActivities(email);
  const summary = compute30DaySummary_(activities);
  persistActivitySummary(email, summary);
}

// Daily Activity - check if exists
function activityExists_(sheet, activityId) {
  const headerMap = getHeaderIndexMap_(sheet);
  const idCol = headerMap["Activity ID"];
  const lastRow = sheet.getLastRow();

  // ✅ No data rows yet (only header)
  if (lastRow < 2) {
    return false;
  }
  const data = sheet.getRange(2, idCol, sheet.getLastRow() - 1, 1).getValues();
  return data.some(row => String(row[0]) === String(activityId));
}

// Persist one activity
function persistDailyActivity_(normalized) {
  const sheet = getSheet_(SHEETS.ACTIVITY_DAILY);
  const headerMap = getHeaderIndexMap_(sheet);

  if (activityExists_(sheet, normalized.activityId)) {
    return; // skip duplicates
  }

  const row = sheet.getLastRow() + 1;

  const fieldMap = {
    "Email": normalized.email,
    "Activity ID": normalized.activityId,
    "Activity Date": normalized.activityDate,
    "Activity Name": normalized.activityName,
    "Activity Type": normalized.activityType,
    "Distance (km)": normalized.distanceKm,
    "Moving Time (min)": normalized.movingTimeMin,
    "Avg Pace (min/km)": normalized.avgPaceMinPerKm,
    "Avg Speed (km/h)": normalized.avgSpeedKmh,
    "Avg Heart Rate (bpm)": normalized.avgHeartRate,
    "Max Heart Rate (bpm)": normalized.maxHeartRate,
    "Elevation Gain (m)": normalized.elevationGain,
    "Is PB Candidate": normalized.isPBCandidate,
    "Strava Activity URL": normalized.stravaUrl,
    "Synced At": normalized.syncedAt
  };

  Object.keys(fieldMap).forEach(header => {
    if (headerMap[header]) {
      sheet.getRange(row, headerMap[header]).setValue(fieldMap[header]);
    }
  });
}

// Fetch activity for one athlete
function syncDailyActivitiesForEmail_(email) {
  const lastSyncAt = getLastActivitySyncAt_(email);
  let activities = [];

  try {
    if (lastSyncAt) {
      // 🔁 Incremental fetch
      activities = fetchStravaActivitiesSince_(email, lastSyncAt);
      Logger.log(
        `Incremental sync for ${email}: fetched ${activities.length} activities`
      );
    } else {
      // 🆕 First-time sync
      activities = fetchStravaActivities(email);
      Logger.log(
        `First-time sync for ${email}: fetched ${activities.length} activities`
      );
    }

    // Persist activities (dedupe happens inside)
    activities.forEach(activity => {
      const normalized = normalizeActivity_(email, activity);
      persistDailyActivity_(normalized);
    });

    // ✅ Update sync timestamp ONLY after success
    updateLastActivitySyncAt_(email, new Date());

  } catch (err) {
    Logger.log(`Daily activity sync failed for ${email}: ${err.message}`);
    throw err; // Let orchestrator/logging handle retries
  }
}


//Read “Last Activity Sync At” safely (per athlete)
function getLastActivitySyncAt_(email) {
  const sheet = getSheet_(SHEETS.USERS);
  const headerMap = getHeaderIndexMap_(sheet);

  const emailCol = headerMap["Email"];
  const syncCol = headerMap["Last Activity Sync At"];

  if (!emailCol || !syncCol) {
    throw new Error("Required columns missing: Email or Last Activity Sync At");
  }

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      return data[i][syncCol - 1] || null;
    }
  }

  return null;
}

//Update “Last Activity Sync At” after a successful sync
function updateLastActivitySyncAt_(email, date) {
  const sheet = getSheet_(SHEETS.USERS);
  const headerMap = getHeaderIndexMap_(sheet);

  const emailCol = headerMap["Email"];
  const syncCol = headerMap["Last Activity Sync At"];

  if (!emailCol || !syncCol) {
    throw new Error("Required columns missing: Email or Last Activity Sync At");
  }

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      sheet.getRange(i + 1, syncCol).setValue(date);
      return;
    }
  }

  throw new Error(`User not found while updating sync timestamp: ${email}`);
}

function getIncrementalAfterEpoch_(lastSyncAt) {
  const SAFETY_WINDOW_MINUTES = 10; // small, safe overlap
  const bufferMs = SAFETY_WINDOW_MINUTES * 60 * 1000;

  return Math.floor((lastSyncAt.getTime() - bufferMs) / 1000);
}


function getWeekStartDate_(date) {
  const d = new Date(date);
  const day = d.getDay(); // 0 = Sun, 1 = Mon, ...
  const diff = d.getDate() - day + (day === 0 ? -6 : 1); // Monday start
  return new Date(d.setDate(diff));
}


/********************/
/*WEEKLY GROUPING    */
/********************/
function groupActivitiesByWeek_(activities) {
  const weeklyMap = {};

  activities.forEach(act => {
    const rawDate =
      act["Activity Date"] ||
      act.activityDate ||
      act.startDate;

    if (!rawDate) return;

    const activityDate = new Date(rawDate);
    const weekStart = getWeekStartDate_(activityDate);
    const key = weekStart.toISOString().slice(0, 10);

    if (!weeklyMap[key]) {
      weeklyMap[key] = [];
    }

    weeklyMap[key].push(act);
  });

  return weeklyMap;
}


//Add weekly aggregation helper
function computeWeeklyAggregate_(activities) {
  let totalDistance = 0;
  let totalMovingTime = 0;
  let totalHrTime = 0;
  let weightedHrSum = 0;

  activities.forEach(act => {
    const distance = Number(act["Distance (km)"] || 0);
    const movingTime = Number(act["Moving Time (min)"] || 0);
    const avgHr = Number(act["Avg Heart Rate (bpm)"] || 0);

    totalDistance += distance;
    totalMovingTime += movingTime;

    if (avgHr && movingTime) {
      weightedHrSum += avgHr * movingTime;
      totalHrTime += movingTime;
    }
  });

  const avgPace =
    totalDistance > 0 ? totalMovingTime / totalDistance : null;

  const avgHr =
    totalHrTime > 0 ? weightedHrSum / totalHrTime : null;

  return {
    activitiesCount: activities.length,
    totalDistanceKm: round_(totalDistance, 2),
    avgPaceMinPerKm: avgPace !== null ? round_(avgPace, 2) : null,
    avgHeartRate: avgHr !== null ? round_(avgHr, 1) : null
  };
}


//Delta computation helper
function computeWeeklyDeltas_(currentWeek, previousWeek) {
  if (!previousWeek) {
    return {
      previousDistanceKm: null,
      distanceDeltaPercent: null,
      paceDeltaSecPerKm: null,
      hrDeltaBpm: null,
      trainingLoadIndicator: "N/A"
    };
  }

  const distanceDeltaPercent =
    previousWeek.totalDistanceKm > 0
      ? ((currentWeek.totalDistanceKm - previousWeek.totalDistanceKm) /
         previousWeek.totalDistanceKm) * 100
      : null;

  const paceDeltaSec =
    currentWeek.avgPaceMinPerKm && previousWeek.avgPaceMinPerKm
      ? (currentWeek.avgPaceMinPerKm - previousWeek.avgPaceMinPerKm) * 60
      : null;

  const hrDelta =
    currentWeek.avgHeartRate && previousWeek.avgHeartRate
      ? currentWeek.avgHeartRate - previousWeek.avgHeartRate
      : null;

  return {
    previousDistanceKm: previousWeek.totalDistanceKm,
    distanceDeltaPercent: distanceDeltaPercent !== null
      ? round_(distanceDeltaPercent, 1)
      : null,
    paceDeltaSecPerKm: paceDeltaSec !== null
      ? round_(paceDeltaSec, 0)
      : null,
    hrDeltaBpm: hrDelta !== null
      ? round_(hrDelta, 1)
      : null,
    trainingLoadIndicator: computeTrainingLoadIndicator_(
      distanceDeltaPercent,
      paceDeltaSec,
      hrDelta
    )
  };
}

function computeTrainingLoadIndicator_(distanceDeltaPercent, paceDeltaSec, hrDelta) {
  if (distanceDeltaPercent === null) return "N/A";

  // Simple, coach-friendly heuristics
  if (distanceDeltaPercent > 10 && (hrDelta === null || hrDelta <= 3)) {
    return "Load ↑ (Good)";
  }

  if (distanceDeltaPercent > 15 && hrDelta !== null && hrDelta > 5) {
    return "Overload Risk";
  }

  if (distanceDeltaPercent < -10) {
    return "Load ↓";
  }

  return "Stable";
}

//Read daily activities for an athlete
function getDailyActivitiesForEmail_(email) {
  const sheet = getSheet_(SHEETS.ACTIVITY_DAILY);
  const headerMap = getHeaderIndexMap_(sheet);
  const data = sheet.getDataRange().getValues();

  const emailCol = headerMap["Email"];
  if (!emailCol) throw new Error("Email column missing in Activity_Daily");

  const activities = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      activities.push(mapRowToObject_(data[i], headerMap));
    }
  }

  return activities;
}

//Upsert weekly trend row
function upsertWeeklyTrendRow_(row) {
  const sheet = getSheet_(SHEETS.ACTIVITY_WEEKLY_TRENDS);
  //Logger.log("Sheet:" + sheet.getName());

  const headerMap = getHeaderIndexMap_(sheet);
  const data = sheet.getDataRange().getValues();

  const emailCol = headerMap["Email"];
  const weekStartCol = headerMap["Week Start Date"];

  if (!emailCol || !weekStartCol) {
    throw new Error("Email or Week Start Date column missing");
  }

  for (let i = 1; i < data.length; i++) {
    if (
      data[i][emailCol - 1] === row.Email &&
      new Date(data[i][weekStartCol - 1]).getTime() ===
        new Date(row["Week Start Date"]).getTime()
    ) {
      // overwrite
      writeRowByHeader_(sheet, i + 1, row, headerMap);
      return;
    }
  }

  // insert
  writeRowByHeader_(sheet, sheet.getLastRow() + 1, row, headerMap);
}

//Build weekly trends for one athlete
function computeAndPersistWeeklyTrendsForEmail_(email) {
  const activities = getDailyActivitiesForEmail_(email);
  if (!activities.length) return;

  const grouped = groupActivitiesByWeek_(activities);
  const weekKeys = Object.keys(grouped).sort(); // chronological

  let previousWeekAggregate = null;

  weekKeys.forEach(weekKey => {
    const weekActivities = grouped[weekKey];
    const weekStart = new Date(weekKey);
    const weekEnd = getWeekEndDate_(weekStart);

    const aggregate = computeWeeklyAggregate_(weekActivities);
    const deltas = computeWeeklyDeltas_(aggregate, previousWeekAggregate);

    const row = {
      "Email": email,
      "Week Start Date": weekStart,
      "Week End Date": weekEnd,
      "Activities Count": aggregate.activitiesCount,
      "Total Distance (km)": aggregate.totalDistanceKm,
      "Avg Pace (min/km)": aggregate.avgPaceMinPerKm,
      "Avg Heart Rate (bpm)": aggregate.avgHeartRate,
      "Previous Week Distance (km)": deltas.previousDistanceKm,
      "Distance Delta (%)": deltas.distanceDeltaPercent,
      "Pace Delta (sec/km)": deltas.paceDeltaSecPerKm,
      "HR Delta (bpm)": deltas.hrDeltaBpm,
      "Training Load Indicator": deltas.trainingLoadIndicator,
      "Computed At": new Date()
    };

    upsertWeeklyTrendRow_(row);
    previousWeekAggregate = aggregate;
  });
}

//Backend helper: fetch latest week per athlete
function getLatestWeeklyTrendForAllAthletes_() {
  const sheet = getSheet_(SHEETS.ACTIVITY_WEEKLY_TRENDS);
  const headerMap = getHeaderIndexMap_(sheet);
  const data = sheet.getDataRange().getValues();

  const emailCol = headerMap["Email"];
  const weekStartCol = headerMap["Week Start Date"];

  const latestByEmail = {};

  for (let i = 1; i < data.length; i++) {
    const row = mapRowToObject_(data[i], headerMap);
    const email = row["Email"];
    const weekStart = new Date(row["Week Start Date"]);

    if (
      !latestByEmail[email] ||
      weekStart > new Date(latestByEmail[email]["Week Start Date"])
    ) {
      latestByEmail[email] = row;
    }
  }

  return Object.values(latestByEmail);
}

function getCoachAthleteList_() {
  const sheet = getSheet_(SHEETS.USERS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const emailCol = headers.indexOf("Email");
  const nameCol = headers.indexOf("Full Name");
  const stravaCol = headers.indexOf("Strava Status");

  const athletes = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][stravaCol] === "Connected") {
      athletes.push({
        email: data[i][emailCol],
        name: data[i][nameCol]
      });
    }
  }

  return athletes;
}

function getAthleteSummaryForDashboard_(email) {
  const sheet = getSheet_(SHEETS.ACTIVITY_SUMMARY);
  const headerMap = getHeaderIndexMap_(sheet);
  const data = sheet.getDataRange().getValues();

  const emailCol = headerMap["Email"];
  if (!emailCol) {
    throw new Error("Email column missing in Activity_Summary");
  }

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      return mapRowToObject_(data[i], headerMap);
    }
  }

  return null;
}

function getWeeklyTrendsForDashboard_(email, limitWeeks = 12) {
  const sheet = getSheet_(SHEETS.ACTIVITY_WEEKLY_TRENDS);
  const headerMap = getHeaderIndexMap_(sheet);
  const data = sheet.getDataRange().getValues();

  const emailCol = headerMap["Email"];
  const weekStartCol = headerMap["Week Start Date"];

  if (!emailCol || !weekStartCol) {
    throw new Error("Required columns missing in Activity_Weekly_Trends");
  }

  const rows = [];

  for (let i = 1; i < data.length; i++) {
    if (data[i][emailCol - 1] === email) {
      rows.push(mapRowToObject_(data[i], headerMap));
    }
  }

  rows.sort((a, b) =>
    new Date(a["Week Start Date"]) - new Date(b["Week Start Date"])
  );

  return rows.slice(-limitWeeks);
}

function showCoachDashboard() {
  return HtmlService
    .createHtmlOutputFromFile("coach_dashboard")
    .setTitle("Coach Dashboard");
}



/****************************************** */
function testfunction(){
  getCoachAthleteList_();
}

function testGetAthleteSummaryForDashboard() {
  const email = "nairharish@gmail.com"; // replace
  const summary = getAthleteSummaryForDashboard_(email);
  Logger.log(summary);
}

function testGetWeeklyTrendsForDashboard() {
  const email = "nairharish@gmail.com"; // replace
  const weeks = getWeeklyTrendsForDashboard_(email, 8);
  Logger.log(weeks);
}



