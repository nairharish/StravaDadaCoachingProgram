/*******************/
/*TESTERS          */
/*******************/
//Temp Test Compute Summary
function testComputeSummary() {
  const email = Session.getActiveUser().getEmail();
  const activities = fetchStravaActivities(email);
  const summary = compute30DaySummary_(activities);
  Logger.log(summary);
}

//Temp : Testing function to check access token
function testTokenAccess() {
  const email = Session.getActiveUser().getEmail();
  const token = getValidStravaAccessToken(email);
  Logger.log("Access token retrieved successfully");
}

//Temp testing - fetch activities
function testFetchActivities() {
  const email = Session.getActiveUser().getEmail();
  const activities = safeFetchStravaActivities(email);
  Logger.log("Fetched activities count: " + activities.length);
}

function testFetchStravaActivitiesSince() {
  const email = Session.getActiveUser().getEmail();
  const lastSyncAt = new Date(Date.now() - 24 * 60 * 60 * 1000); // 24h ago

  const activities = fetchStravaActivitiesSince_(email, lastSyncAt);
  Logger.log(`Fetched ${activities.length} activities`);
}


//Testers - end


/*******************/
/*TESTERS          */
/*******************/
function testSyncDailyActivities(){
  syncDailyActivitiesForEmail_(Session.getActiveUser().getEmail());
}

function fnDebug(s){
  debugMode = true;
  if(debugMode){
    document.getElementById("divDebug").innerHTML += s + "<br>";
  }
}

function testGetLastActivitySyncAt() {
  const email = Session.getActiveUser().getEmail();
  Logger.log(getLastActivitySyncAt_(email));
}

function testGetIncrementalAfterEpoch() {
  const d = new Date();
  Logger.log(getIncrementalAfterEpoch_(d));
}

function testWeekGrouping() {
  const sample = [
    { activityDate: "2025-09-01" }, // Mon
    { activityDate: "2025-09-02" },
    { activityDate: "2025-09-07" }, // Sun
    { activityDate: "2025-09-08" }  // Next Mon
  ];

  const grouped = groupActivitiesByWeek_(sample);
  Logger.log(grouped);
}
function testWeeklyAggregate() {
  const activities = [
    { distanceKm: 10, movingTimeMin: 70, avgHeartRate: 145 },
    { distanceKm: 5, movingTimeMin: 32, avgHeartRate: 150 }
  ];

  Logger.log(computeWeeklyAggregate_(activities));
}

function testWeeklyDeltas() {
  const prev = {
    totalDistanceKm: 40,
    avgPaceMinPerKm: 6.5,
    avgHeartRate: 145
  };

  const curr = {
    totalDistanceKm: 48,
    avgPaceMinPerKm: 6.4,
    avgHeartRate: 147
  };

  Logger.log(computeWeeklyDeltas_(curr, prev));
}

function testcomputeAndPersistWeeklyTrendsForEmail()
{
  computeAndPersistWeeklyTrendsForEmail_("nairharish@gmail.com");
}

