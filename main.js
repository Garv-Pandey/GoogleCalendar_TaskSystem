function test() {
  ssheet = SpreadsheetApp.openByUrl("https://docs.google.com/spreadsheets/d/1qzLyXLtdE66-g9hwldpUBR1kLWg5T-G_4jBP77DIpLA/edit?gid=0#gid=0");
  sheet = ssheet.getSheetByName("Sheet1")
  console.log(sheet.getRange(1, 1).getValue())

  week_info = getWeekBoundaries(new Date().getTime())
  tasks = getAllTasks(week_info.startOfWeek, week_info.endOfWeek)
  tasks.forEach(task => console.log(task.getTitle()))
}

