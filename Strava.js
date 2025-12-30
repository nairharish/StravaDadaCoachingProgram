/* ===============================
   GET CONFIG PROPERTIES
   =============================== */
function getSummaryWindowDays_() {
  const props = PropertiesService.getScriptProperties();
  const days = parseInt(props.getProperty("ACTIVITY_SUMMARY_WINDOW_DAYS"), 10);

  // Safety fallback
  return (!days || days <= 0) ? 30 : days;
}

/* ===============================
   STRAVA OAUTH HANDLING
   =============================== */

function handleStravaCallback(e) {
  const code = e.parameter.code;
  const email = e.parameter.state;

  const tokenData = exchangeCodeForToken_(code);
  storeStravaToken_(email, tokenData);
  updateStravaStatus_(email, tokenData.athlete.id);

  // IMMEDIATE SUMMARY SYNC
  try {
    syncAthleteActivitySummaryForEmail_(email);
  } catch (err) {
    // Do NOT fail OAuth UX if sync fails
    Logger.log("Initial sync failed for " + email + ": " + err.message);
  }
  
  return HtmlService.createHtmlOutput(`
    <!DOCTYPE html>
    <html>
      <head>
        <base target="_top">
        <style>
          body {
            font-family: Arial, sans-serif;
            background-color: #f5f7fb;
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
            margin: 0;
          }
          .card {
            background: #ffffff;
            padding: 32px;
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
            text-align: center;
            max-width: 420px;
          }
          h2 {
            margin-top: 0;
            color: #188038;
          }
          p {
            color: #555;
          }
          button {
            margin-top: 20px;
            padding: 10px 16px;
            background-color: #1a73e8;
            color: white;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 14px;
          }
        </style>
      </head>
      <body>
        <div class="card">
          <h2>✅ Strava Connected</h2>
          <p>Your Strava account has been successfully linked.</p>
          <p>You may now return to the coaching app.</p>
          <button onclick="window.close()">Close this tab</button>
        </div>
      </body>
    </html>
  `);
  
}

/* ===============================
   TOKEN EXCHANGE
   =============================== */

function exchangeCodeForToken_(code) {
  const props = PropertiesService.getScriptProperties();

  const response = UrlFetchApp.fetch(
    "https://www.strava.com/oauth/token",
    {
      method: "post",
      payload: {
        client_id: props.getProperty("STRAVA_CLIENT_ID"),
        client_secret: props.getProperty("STRAVA_CLIENT_SECRET"),
        code: code,
        grant_type: "authorization_code"
      }
    }
  );

  return JSON.parse(response.getContentText());
}

/* ===============================
   TOKEN STORAGE
   =============================== */

function storeStravaToken_(email, tokenData) {
  const props = PropertiesService.getScriptProperties();

  props.setProperty(
    "STRAVA_TOKEN_" + email,
    JSON.stringify({
      access_token: tokenData.access_token,
      refresh_token: tokenData.refresh_token,
      expires_at: tokenData.expires_at
    })
  );
}

/* ===============================
   GOOGLE SHEET UPDATE
   =============================== */

function updateStravaStatus_(email, athleteId) {
  const sheet = getSheet_(SHEETS.USERS);

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][2] === email) {        // Column C = Email
      sheet.getRange(i + 1, 16).setValue("Connected"); // Column P
      sheet.getRange(i + 1, 17).setValue(athleteId);   // Column Q
      break;
    }
  }
}

function getStravaStatus() {
  const email = Session.getActiveUser().getEmail();
  const sheet = getSheet_(SHEETS.USERS);

  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][2] === email) { // Column C = Email
      return data[i][15];       // Column P = Strava Status
    }
  }

  return "Unknown";
}

// Get Stored Token (Read-only)
function getStoredStravaToken_(email) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty("STRAVA_TOKEN_" + email);

  if (!raw) {
    throw new Error("No Strava token found for user");
  }

  return JSON.parse(raw);
}
// Check If Token Is Expired
function isTokenExpired_(token) {
  const now = Math.floor(Date.now() / 1000);
  return token.expires_at <= now;
}

//Refresh Access Token (Critical)
function refreshStravaToken_(refreshToken) {
  const props = PropertiesService.getScriptProperties();

  const response = UrlFetchApp.fetch(
    "https://www.strava.com/oauth/token",
    {
      method: "post",
      payload: {
        client_id: props.getProperty("STRAVA_CLIENT_ID"),
        client_secret: props.getProperty("STRAVA_CLIENT_SECRET"),
        refresh_token: refreshToken,
        grant_type: "refresh_token"
      }
    }
  );

  return JSON.parse(response.getContentText());
}

//Unified Token Access
function getValidStravaAccessToken(email) {
  const token = getStoredStravaToken_(email);

  if (!isTokenExpired_(token)) {
    return token.access_token;
  }

  const refreshed = refreshStravaToken_(token.refresh_token);

  // Persist refreshed token
  PropertiesService.getScriptProperties().setProperty(
    "STRAVA_TOKEN_" + email,
    JSON.stringify({
      access_token: refreshed.access_token,
      refresh_token: refreshed.refresh_token,
      expires_at: refreshed.expires_at
    })
  );

  return refreshed.access_token;
}


function safeFetchStravaActivities(email) {
  try {
    return fetchStravaActivities(email);
  } catch (err) {
    Logger.log("Strava fetch failed for " + email + ": " + err.message);
    return [];
  }
}

function fetchStravaActivities(email) {
  const accessToken = getValidStravaAccessToken(email);

  const now = Math.floor(Date.now() / 1000);
  const days = getSummaryWindowDays_();
  const after = now - (days * 24 * 60 * 60);

  // pagination logic unchanged
  let page = 1;
  const perPage = 50;
  let allActivities = [];

  while (true) {
    const url =
      "https://www.strava.com/api/v3/athlete/activities" +
      "?after=" + after +
      "&page=" + page +
      "&per_page=" + perPage;

    const response = UrlFetchApp.fetch(url, {
      headers: {
        Authorization: "Bearer " + accessToken
      }
    });

    const activities = JSON.parse(response.getContentText());

    if (!activities || activities.length === 0) {
      break;
    }

    // Filter only relevant activity types
    const filtered = activities.filter(a =>
      a.type === "Run" || a.type === "Ride"
    );

    allActivities = allActivities.concat(filtered);
    page++;
  }

  return allActivities;
}

//Core Summary Calculator
function compute30DaySummary_(activities) {
  const days = getSummaryWindowDays_();
  const endDate = new Date();
  const startDate = new Date(endDate.getTime() - (days * 24 * 60 * 60 * 1000));

  if (!activities || activities.length === 0) {
    return null;
  }

  let totalDistance = 0;
  let totalMovingTime = 0;
  let totalElevation = 0;
  let speedSum = 0;

  let hrSum = 0;
  let hrCount = 0;
  let maxHr = 0;

  let longestActivity = { distance: 0, avgHr: null };

  const typeCount = {};
  const pbs = {
    "5k": null,
    "10k": null,
    "hm": null,
    "fm": null
  };
  let pbSourceActivityId = null;

  let latestDate = null;

  activities.forEach(a => {
    const distanceKm = a.distance / 1000;
    const movingTimeMin = a.moving_time / 60;

    totalDistance += distanceKm;
    totalMovingTime += movingTimeMin;
    totalElevation += a.total_elevation_gain || 0;
    speedSum += (a.average_speed || 0);

    // HR
    if (a.average_heartrate) {
      hrSum += a.average_heartrate;
      hrCount++;
      maxHr = Math.max(maxHr, a.max_heartrate || 0);
    }

    // Longest activity
    if (distanceKm > longestActivity.distance) {
      longestActivity.distance = distanceKm;
      longestActivity.avgHr = a.average_heartrate || null;
    }

    // Activity type breakdown
    typeCount[a.type] = (typeCount[a.type] || 0) + 1;

    // PB detection (activity-based)
    detectPB_(a, pbs, function (activityId) {
      pbSourceActivityId = activityId;
    });

    // Latest activity date
    const startDate = new Date(a.start_date);
    if (!latestDate || startDate > latestDate) {
      latestDate = startDate;
    }
  });

  const avgSpeed = speedSum / activities.length;
  const avgPace = avgSpeed ? (1000 / (avgSpeed * 60)) : null;
  const validActivities = activities.filter(a => a.moving_time > 0);

  return {
    activitiesCount: activities.length,
    totalDistanceKm: round_(totalDistance),
    totalMovingTimeMin: round_(totalMovingTime),
    totalElevationGainM: round_(totalElevation),
    avgSpeedKmh: round_(avgSpeed * 3.6),
    avgPaceMinPerKm: round_(avgPace),
    avgHeartRate: hrCount ? round_(hrSum / hrCount) : null,
    maxHeartRate: maxHr || null,
    hrCoveragePercent: round_((hrCount / activities.length) * 100),
    longestActivityAvgHr: longestActivity.avgHr,
    longestActivityDistanceKm: round_(longestActivity.distance),
    avgActivityDurationMin: round_(totalMovingTime / activities.length),
    activityTypeBreakdown: formatTypeBreakdown_(typeCount),
    pbs,
    pbSourceActivityId,
    periodStartDate: startDate,
    periodEndDate: endDate,
    lastActivityDate: latestDate
  };
}

//PB Detection 
function detectPB_(activity, pbs, recordSource) {
  const distanceKm = activity.distance / 1000;
  const timeMin = activity.moving_time / 60;
  const id = String(activity.id);

  if (distanceKm >= 5 && (!pbs["5k"] || timeMin < pbs["5k"])) {
    pbs["5k"] = round_(timeMin);
    recordSource(id);
  }

  if (distanceKm >= 10 && (!pbs["10k"] || timeMin < pbs["10k"])) {
    pbs["10k"] = round_(timeMin);
    recordSource(id);
  }

  if (distanceKm >= 21.0975 && (!pbs["hm"] || timeMin < pbs["hm"])) {
    pbs["hm"] = round_(timeMin);
    recordSource(id);
  }

  if (distanceKm >= 42.195 && (!pbs["fm"] || timeMin < pbs["fm"])) {
    pbs["fm"] = round_(timeMin);
    recordSource(id);
  }
}

//Utilities
function round_(value) {
  return value ? Math.round(value * 100) / 100 : null;
}

function formatTypeBreakdown_(typeCount) {
  const total = Object.values(typeCount).reduce((a, b) => a + b, 0);
  return Object.keys(typeCount)
    .map(t => `${t}: ${Math.round((typeCount[t] / total) * 100)}%`)
    .join(", ");
}

// Daily activity fetch - normalize
function normalizeActivity_(email, activity) {
  const distanceKm = activity.distance / 1000;
  const movingTimeMin = activity.moving_time / 60;
  const avgSpeedKmh = activity.average_speed ? activity.average_speed * 3.6 : null;
  const avgPace = avgSpeedKmh ? 60 / avgSpeedKmh : null;

  return {
    email,
    activityId: String(activity.id),
    activityDate: new Date(activity.start_date),
    activityName: activity.name,
    activityType: activity.type,
    distanceKm: round_(distanceKm),
    movingTimeMin: round_(movingTimeMin),
    avgPaceMinPerKm: round_(avgPace),
    avgSpeedKmh: round_(avgSpeedKmh),
    avgHeartRate: activity.average_heartrate || null,
    maxHeartRate: activity.max_heartrate || null,
    elevationGain: activity.total_elevation_gain || 0,
    isPBCandidate: distanceKm >= 5, // simple rule for now
    stravaUrl: `https://www.strava.com/activities/${activity.id}`,
    syncedAt: new Date()
  };
}

//Fetch activities incrementally from Strava (after-based)
function fetchStravaActivitiesSince_(email, lastSyncAt) {
  const accessToken = getValidStravaAccessToken(email);

  const afterEpoch = getIncrementalAfterEpoch_(lastSyncAt);
  const perPage = 200;
  let page = 1;
  let allActivities = [];

  while (true) {
    const url =
      `https://www.strava.com/api/v3/athlete/activities` +
      `?after=${afterEpoch}&page=${page}&per_page=${perPage}`;

    const response = UrlFetchApp.fetch(url, {
      headers: {
        Authorization: `Bearer ${accessToken}`
      },
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) {
      throw new Error(response.getContentText());
    }

    const activities = JSON.parse(response.getContentText());
    if (!activities.length) break;

    allActivities = allActivities.concat(activities);
    if (activities.length < perPage) break;
    page++;
  }

  return allActivities;
}






