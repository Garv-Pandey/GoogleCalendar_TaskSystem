/**
 * Main execution function that fetches calendar events from the last 365 days,
 * transforms them into a task-specific 2D array, and overwrites the "History" 
 * sheet in the specified spreadsheet.
 * @param {Object} [params] - Optional parameters (currently unused by the logic).
 * @return {void}
 */
function setHistory(params) {
  console.time("setHistory")
  try {

    const eventsByCalendar_obj = getPastEvents(365)

    const taskData = getTaskData(eventsByCalendar_obj)

    const ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0")
    const history_sheet = ssheet.getSheetByName("History")

    history_sheet.clearContents()
    console.log(`Setting ${taskData.length} tasks on History sheet`)
    history_sheet.getRange(1, 1, taskData.length, taskData[0].length).setValues(taskData)
  }
  catch (error) {
    console.error(error.message + "\n" + error.stack)
  }

  console.timeEnd("setHistory")
}

/**
 * Retrieves calendar events from the past specified number of days for all owned calendars.
 * Groups events into an object where each key is the calendar name and the value is an 
 * array of raw CalendarEvent objects.
 *
 * @param {number} days_int - The number of days in the past to search (e.g., 365).
 * @return {Object.<string, GoogleAppsScript.Calendar.CalendarEvent[]>} An object keyed by calendar names containing arrays of event objects.
 */
function getPastEvents(days_int) {
  const calendars = CalendarApp.getAllOwnedCalendars()

  let eventsByCalendar = {}

  const start_DTime = new Date()
  start_DTime.setDate(start_DTime.getDate() - days_int)
  start_DTime.setHours(0, 0, 0, 0)

  const end_DTime = new Date()
  end_DTime.setHours(23, 59, 59, 999)

  calendars.forEach(calendar => {
    eventsByCalendar[calendar.getName()] = calendar.getEvents(start_DTime, end_DTime)
  });

  return eventsByCalendar
}


/**
 * Processes a grouped object of calendar events and flattens them into a 2D array
 * suitable for spreadsheet insertion. Filters events to only include those 
 * whose titles start with "t.".
 *
 * @param {Object.<string, GoogleAppsScript.Calendar.CalendarEvent[]>} eventsByCalendar_obj - 
 * An object where keys are calendar names and values are arrays of CalendarEvent objects.
 * @return {Array<Array<string|number|Date>>} A 2D array (table) with a header row followed by task data rows.
 */
function getTaskData(eventsByCalendar_obj) {
  const headings = [
    "eventUniqeID",
    "eventSeriesId",
    "calendarName",
    "eventTitle",
    "eventStart_DTime",
    "eventEnd_DTime",
    "eventColorCode_num"
  ]

  let taskData = [headings]

  const calendarNames = Object.keys(eventsByCalendar_obj)

  calendarNames.forEach(calendar => {

    const events = eventsByCalendar_obj[calendar]

    events.forEach(event => {

      const eventTitle = event.getTitle()

      if (!(eventTitle[0] == "t" && eventTitle[1] == '.')) {
        return
      }

      const eventSeriesId = event.getId()
      const eventStart_DTime = event.getStartTime()
      const eventEnd_DTime = event.getEndTime()
      const eventUniqeID = `${eventSeriesId}${eventStart_DTime}${eventEnd_DTime}`
      const eventColorCode_num = Number(event.getColor())

      taskData.push([
        eventUniqeID,
        eventSeriesId,
        calendar,
        eventTitle,
        eventStart_DTime,
        eventEnd_DTime,
        eventColorCode_num
      ])

    })

  })

  return taskData
}
