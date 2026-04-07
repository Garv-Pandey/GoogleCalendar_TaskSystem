/**
 * Orchestrates the synchronization of calendar events to the spreadsheet for a specific week.
 * Fetches events, filters them as tasks, and performs a full refresh of the data sheets.
 * @param {Date} [date_DTObj=new Date()] - The reference date used to determine the target week.
 * @throws {Error} Wraps and re-throws errors encountered during the sync process with custom context.
 * @returns {void}
 */
function syncFromCalendar(date_DTObj = new Date()) {
  console.time("syncFromCalendar")

  // appsheet passes date as string;
  // apps script trigger passes event object as argument
  let date = new Date(date_DTObj)
  if (isNaN(date.getTime())) {
    date = new Date()
  }

  try {
    const weekInfo = getWeekBoundaries(date);

    const tasks_eventObj = getAllTasks(weekInfo.startOfWeek, weekInfo.endOfWeek);

    setCalendarTasks(tasks_eventObj);

    Logger.log("Sync completed successfully for week starting: " + weekInfo.startOfWeek);

  } catch (error) {
    const customMessage = "Failed to sync calendar tasks to Spreadsheet.";

    Logger.log(`${customMessage}\nError: ${error.message}\nStack Trace:\n${error.stack}`);

    throw new Error(`${customMessage} Original Error: ${error.message}`);
  }

  console.timeEnd("syncFromCalendar")
}


/**
 * Processes calendar event objects and synchronizes them to Google Sheets.
 * This function performs a full refresh of "calendarTasks" and "appTasks" sheets. 
 * It generates a composite `eventUniqueId` (Series ID + Start Epoch + End Epoch) 
 * to uniquely identify instances of recurring events.
 *
 * @param {GoogleAppsScript.Calendar.CalendarEvent[]} tasks_eventObj - An array of 
 * CalendarEvent objects to be logged.
 * @throws {Error} Throws an error if the number of data columns generated does not 
 * match the number of predefined headings.
 * @returns {void}
 */
function setCalendarTasks(tasks_eventObj) {
  const headings = [
    "eventUniqueId", //eventSeriesId + eventStart_epochMs + eventEnd_epochMs
    "eventSeriesId",
    "calendarId",
    "calendarName",
    "eventName",
    "eventStart_DTime",
    "eventEnd_DTime",
    "eventDescription",
    "eventColor_num"
  ]

  const tasks_data = []
  tasks_eventObj.forEach(task => {
    const eventSeriesId = task.getId()
    const calendarID = task.getOriginalCalendarId()
    const eventStart_epochMs = task.getStartTime()
    const eventEnd_epochMs = task.getEndTime()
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
 * Iterates through every calendar owned by the user, fetches events within the 
 * specified date range, and filters for titles starting with the "t." prefix.
 *
 * @param {Date} startDTime_DTObj - The start boundary of the search range.
 * @param {Date} endDTime_DTobj - The end boundary of the search range.
 * @returns {GoogleAppsScript.Calendar.CalendarEvent[]} An array of filtered CalendarEvent objects.
 */
function getAllTasks(startDTime_DTObj, endDTime_DTobj) {
  const calendars = CalendarApp.getAllOwnedCalendars()

  let allEvents = []
  calendars.forEach(calendar => {
    allEvents.push(...calendar.getEvents(startDTime_DTObj, endDTime_DTobj))
  });

  tasks = allEvents.filter(event => {
    eventTitle = event.getTitle()
    return (eventTitle[0] == "t" && eventTitle[1] == ".")
  })

  return tasks;
}

/**
 * Calculates the start of Monday (00:00:00) and the end of Sunday (23:59:59) 
 * for the week encompassing the provided date.
 * @param {Date} date_DTObj- The input date to calculate boundaries for.
 * @returns {Object} weekInfo
 * @returns {Date} weekInfo.startOfWeek - Date object representing Monday at 00:00:00.000.
 * @returns {Date} weekInfo.endOfWeek - Date object representing Sunday at 23:59:59.999.
 */
function getWeekBoundaries(date_DTObj) {

  // getDay() is 0 (Sun) to 6 (Sat)
  const day = date_DTObj.getDay();

  // Adjust so Monday is day 0 and Sunday is day 6
  // (day + 6) % 7 turns Sun(0)->6, Mon(1)->0, Tue(2)->1, etc.
  const diffToMonday = (day === 0) ? 6 : day - 1;

  // 1. Calculate Start of Monday (00:00:00.000)
  const monday = new Date(date_DTObj)
  monday.setDate(date_DTObj.getDate() - diffToMonday);
  monday.setHours(0, 0, 0, 0);

  // 2. Calculate End of Sunday (23:59:59.999)
  const sunday = new Date(monday.getTime());
  sunday.setDate(monday.getDate() + 6);
  sunday.setHours(23, 59, 59, 999);

  return {
    startOfWeek: monday,
    endOfWeek: sunday,
  };
}
