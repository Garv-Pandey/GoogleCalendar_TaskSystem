/**
 * Deletes a specific event from a designated calendar using its ID, name, and time range.
 * * @param {string} calendarId - The ID of the calendar containing the event.
 * @param {string} eventName - The exact title of the event (e.g., "t. My Task").
 * @param {Date} startTime - The start DateTime object of the event.
 * @param {Date} endTime - The end DateTime object of the event.
 * @returns {boolean} Returns true if the event was found and deleted, false otherwise.
 */
function deleteCalendarEvent(calendarId, eventName, startTime, endTime) {
  try {
    const calendar = CalendarApp.getCalendarById(calendarId);

    if (!calendar) {
      throw new Error("Calendar not found: " + calendarId);
    }

    const events = calendar.getEvents(new Date(startTime), new Date(endTime));

    const eventToDelete = events.find(event => event.getTitle() === eventName);

    if (eventToDelete) {
      eventToDelete.deleteEvent();
      Logger.log(`Successfully deleted "${eventName}" from calendar: ${calendar.getName()}`);
      return true;
    } else {
      throw new Error(`Event "${eventName}" not found in the given time range.`);
    }

  } catch (error) {
    console.error(`Error deleting event: ${error.message}\n${error.stack}`);
    return false;
  }
}

/**
 * Updates the color of a specific calendar event.
 * * @param {string} calendarId - The ID of the calendar containing the event.
 * @param {string} eventName - The exact title of the event.
 * @param {Date} startTime - The start DateTime of the event.
 * @param {Date} endTime - The end DateTime of the event.
 * @param {number|string} eventColor_num- The Google Calendar color index (1-11).
 * @returns {boolean} True if the color was updated, false otherwise.
 */
function setCalendarEventColor(calendarId, eventName, startTime, endTime, eventColor_num) {
  try {
    const calendar = CalendarApp.getCalendarById(calendarId);
    if (!calendar) {
      throw new Error("Calendar not found: " + calendarId);
    }

    const events = calendar.getEvents(new Date(startTime), new Date(endTime));

    const eventToUpdate = events.find(event => event.getTitle() === eventName);

    if (eventToUpdate) {
      eventToUpdate.setColor(eventColor_num);

      Logger.log(`Updated color for "${eventName}" to index ${eventColor_num}`);
      return true;
    } else {
      throw new Error(`Event "${eventName}" not found to update color.`);
    }

  } catch (error) {
    console.error(`Error updating event color: ${error.message}\n${error.stack}`);
    return false;
  }
}
