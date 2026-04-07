function setHistory(params) {
  console.time("setHistory")
  const allEvents = getPastEvents(365)


  const ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0")
  const history_sheet = ssheet.getSheetByName("History")

  console.timeEnd("setHistory")
}

function getPastEvents(days_int) {
  const calendars = CalendarApp.getAllOwnedCalendars()

  let allEvents = []

  const start_DTime = new Date()
  start_DTime.setDate(start_DTime.getDate() - days_int)
  start_DTime.setHours(0, 0, 0, 0)

  const end_DTime = new Date()
  end_DTime.setHours(23, 59, 59, 999)

  calendars.forEach(calendar => {
    allEvents.push(...calendar.getEvents(start_DTime, end_DTime))
  });

  return allEvents

}

