/**
 * Orchestrates the synchronization of calendar events to the spreadsheet for a specific week.
 * Fetches events, filters them as tasks, and performs a full refresh of the data sheets.
 * @param {Date|string} [date_DTObj=new Date()] - The reference date (Date object or AppSheet date string).
 * @throws {Error} Wraps and re-throws errors encountered during the sync process.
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

    const calendarToEvents_map = getAllEvents(weekInfo.startOfWeek, weekInfo.endOfWeek);

    const tasksSheetData = getTasksSheetData(calendarToEvents_map)

    const ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0")
    const tasks_sheet = ssheet.getSheetByName("appSheet_tasks")

    tasks_sheet.clearContents()
    console.log(`Setting ${tasksSheetData.length} tasks on History sheet`)
    tasks_sheet.getRange(1, 1, tasksSheetData.length, tasksSheetData[0].length).setValues(tasksSheetData)

    Logger.log("Sync completed successfully for week starting: " + weekInfo.startOfWeek);

  }

  catch (error) {

    const customMessage = "Failed to sync calendar tasks to Spreadsheet.";

    Logger.log(`${customMessage}\nError: ${error.message}\nStack Trace:\n${error.stack}`);

    throw new Error(`${customMessage} Original Error: ${error.message}`);
  }

  console.timeEnd("syncFromCalendar")
}


/**
 * Processes a Map of calendar events and formats them for Google Sheets.
 * Filters for tasks with "t." prefix and generates unique instance IDs.
 * * @param {Map<{calendarId: string, calendarName: string}, GoogleAppsScript.Calendar.CalendarEvent[]>} calendarToEvents_map - 
 * Map where keys are calendar metadata objects and values are arrays of CalendarEvents.
 * @throws {Error} If the row width does not match the headings length.
 * @returns {Array<Array<any>>} 2D array ready for SpreadsheetApp setValues().
 */
function getTasksSheetData(calendarToEvents_map) {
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

  const tasks_data = [headings]

  for (const calObj of calendarToEvents_map.keys()) {

    const calendarId = calObj.calendarId
    const calendarName = calObj.calendarName

    const events = calendarToEvents_map.get(calObj)

    events.forEach(event => {
      const eventName = event.getTitle()

      if (!(eventName[0] == "t" && eventName[1] == ".")) {
        return
      }

      const eventSeriesId = event.getId()
      const eventStart_DTime = event.getStartTime()
      const eventEnd_DTime = event.getEndTime()
      const eventUniqueId = `${eventSeriesId}${eventStart_DTime}${eventEnd_DTime}`
      const eventDescription = event.getDescription()
      const eventColor_num = Number(event.getColor())

      tasks_data.push([
        eventUniqueId,
        eventSeriesId,
        calendarId,
        calendarName,
        eventName,
        eventStart_DTime,
        eventEnd_DTime,
        eventDescription,
        eventColor_num
      ])

    })

  }

  if (headings.length != tasks_data[0].length) {
    throw new Error("Unequal number of columns between headings and tasks_data")
  }

  return tasks_data
}


/**
 * Retrieves events from all owned Google Calendars and groups them in a Map.
 *
 * @param {Date} startDTime_DTObj - Search range start.
 * @param {Date} endDTime_DTobj - Search range end.
 * @returns {Map<Object, GoogleAppsScript.Calendar.CalendarEvent[]>} Map of Calendar metadata to Event arrays.
 */
function getAllEvents(startDTime_DTObj, endDTime_DTobj) {
  const calendars = CalendarApp.getAllOwnedCalendars()

  const calendarToEvents_map = new Map()
  calendars.forEach(calendar => {

    const events = calendar.getEvents(startDTime_DTObj, endDTime_DTobj)

    const key = {
      calendarId: calendar.getId(),
      calendarName: calendar.getName()
    }

    calendarToEvents_map.set(key, events)

  });

  return calendarToEvents_map;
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
