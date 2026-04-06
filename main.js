function test() {
  ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0");
  sheet = ssheet.getSheetByName("Sheet1")
  console.log(sheet.getRange(1, 1).getValue())

  week_info = getWeekBoundaries(new Date().getTime())
  tasks = getAllTasks(week_info.startOfWeek, week_info.endOfWeek)
  tasks.forEach(task => console.log(task.getTitle()))
}


function syncFromCalendar(date_epochMs = new Date().getTime()) {
  console.time("syncFromCalendar")

  try {
    const weekInfo = getWeekBoundaries(date_epochMs);

    const tasks_eventObj = getAllTasks(weekInfo.startOfWeek, weekInfo.endOfWeek);

    setCalendarTasks(tasks_eventObj);

    Logger.log("Sync completed successfully for week starting: " + weekInfo.mondayReadable);

  } catch (error) {
    const customMessage = "Failed to sync calendar tasks to Spreadsheet.";

    Logger.log(`${customMessage}\nError: ${error.message}\nStack Trace:\n${error.stack}`);

    throw new Error(`${customMessage} Original Error: ${error.message}`);
  }

  console.timeEnd("syncFromCalendar")
}



/**
 * Processes calendar event objects and synchronizes them to Google Sheet.
 * * This function performs a full refresh of the "calendarTasks" and "appTasks" sheet. It extracts 
 * specific metadata from a pre-filtered array of "task" events and generates a 
 * composite `eventUniqueId` (Series ID + Start Epoch + End Epoch) to uniquely 
 * identify instances of recurring events.
 *
 * @param {GoogleAppsScript.Calendar.CalendarEvent[]} tasks_eventObj - An array of 
 * CalendarEvent objects pre-filtered as "tasks".
 * @throws {Error} Throws an error if the number of data columns does not match 
 * the number of predefined headings.
 * @returns {void}
 */
function setCalendarTasks(tasks_eventObj) {
  const headings = [
    "eventUniqueId", //eventSeriesId + eventStart_epochMs + eventEnd_epochMs
    "eventSeriesId",
    "calendarId",
    "calendarName",
    "eventName",
    "eventStart_epochMs",
    "eventEnd_epochMs",
    "eventDescription",
    "eventColor_num"
  ]

  const tasks_data = []
  tasks_eventObj.forEach(task => {
    const eventSeriesId = task.getId()
    const calendarID = task.getOriginalCalendarId()
    const eventStart_epochMs = task.getStartTime().getTime()
    const eventEnd_epochMs = task.getEndTime().getTime()
    tasks_data.push(
      [
        `${eventSeriesId}${eventStart_epochMs}${eventEnd_epochMs}`,
        eventSeriesId,
        calendarID,
        CalendarApp.getCalendarById(calendarID).getName(),
        task.getTitle(),
        eventStart_epochMs,
        eventEnd_epochMs,
        task.getDescription(),
        Number(task.getColor())
      ]
    )
  })

  if (headings.length != tasks_data[0].length) {
    throw new Error("Unequal number of columns between headings and tasks_data")
  }

  const sheet_data = [headings, ...tasks_data]

  const ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0")
  const calendarTasks_sheet = ssheet.getSheetByName("calendarTasks")
  const appTasks_sheet = ssheet.getSheetByName("appTasks")


  calendarTasks_sheet.getDataRange().clearContent()
  calendarTasks_sheet.getRange(
    1,
    1,
    sheet_data.length,
    sheet_data[0].length
  ).setValues(sheet_data)
  appTasks_sheet.getDataRange().clearContent()
  appTasks_sheet.getRange(
    1,
    1,
    sheet_data.length,
    sheet_data[0].length
  ).setValues(sheet_data)
}

/**
 * Retrieves and filters tasks from all owned Google Calendars.
 * * This function iterates through every calendar owned by the user, fetches all 
 * events within the specified time range, and filters them based on a naming 
 * convention where the title must start with the prefix "t.".
 *
 * @param {number} startEpochMs - The start of the time range in milliseconds from epoch.
 * @param {number} endEpochMs - The end of the time range in milliseconds from epoch.
 * @returns {GoogleAppsScript.Calendar.CalendarEvent[]} An array of filtered CalendarEvent objects.
 */
function getAllTasks(startEpochMs, endEpochMs) {
  const calendars = CalendarApp.getAllOwnedCalendars()
  const startDate = new Date(startEpochMs);
  const endDate = new Date(endEpochMs);

  let allEvents = []
  calendars.forEach(calendar => {
    allEvents.push(...calendar.getEvents(startDate, endDate))
  });

  tasks = allEvents.filter(event => {
    eventTitle = event.getTitle()
    return (eventTitle[0] == "t" && eventTitle[1] == ".")
  })

  return tasks;
}

/**
 * Calculates the start of Monday and end of Sunday for a given epoch.
 * @param {number} epochMs - The time in milliseconds from epoch.
 * @return {object} An object containing startOfWeek and endOfWeek in ms.
 */
function getWeekBoundaries(epochMs) {
  const date = new Date(epochMs);

  // getDay() is 0 (Sun) to 6 (Sat)
  const day = date.getDay();

  // Adjust so Monday is day 0 and Sunday is day 6
  // (day + 6) % 7 turns Sun(0)->6, Mon(1)->0, Tue(2)->1, etc.
  const diffToMonday = (day === 0) ? 6 : day - 1;

  // 1. Calculate Start of Monday (00:00:00.000)
  const monday = new Date(epochMs);
  monday.setDate(date.getDate() - diffToMonday);
  monday.setHours(0, 0, 0, 0);

  // 2. Calculate End of Sunday (23:59:59.999)
  const sunday = new Date(monday.getTime());
  sunday.setDate(monday.getDate() + 6);
  sunday.setHours(23, 59, 59, 999);

  return {
    startOfWeek: monday.getTime(),
    endOfWeek: sunday.getTime(),
    mondayReadable: monday.toISOString(), // For debugging
    sundayReadable: sunday.toISOString()   // For debugging
  };
}
