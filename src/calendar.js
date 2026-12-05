/**
 * Calendar access for ReplyRadar (free/busy lookup).
 */

var RRCalendar = (function () {
  'use strict';

  /**
   * Get busy intervals from the user's default calendar within a window.
   * options: { ignoreDeclined: true, ignoreTransparent: true, ignoreAllDay: false }
   * Returns Array of { startMs, endMs, title } (title only for logging/debug).
   */
  function getBusyIntervals(windowStart, windowEnd, options) {
    options = options || {};
    var ignoreDeclined = options.ignoreDeclined !== false;
    var ignoreTransparent = options.ignoreTransparent !== false;
    var ignoreAllDay = options.ignoreAllDay === true;

    var cal = CalendarApp.getDefaultCalendar();
    var events = cal.getEvents(windowStart, windowEnd);
    var busy = [];

    (events || []).forEach(function (ev) {
      try {
        if (ignoreAllDay && ev.isAllDayEvent()) return;

        // Ignore declined events
        if (ignoreDeclined) {
          var status = ev.getMyStatus();
          if (status === CalendarApp.GuestStatus.NO) return;
        }

        // Ignore transparent/free events
        if (ignoreTransparent) {
          var transparency = ev.getTransparency();
          if (transparency === CalendarApp.EventTransparency.TRANSPARENT) return;
        }

        var startMs = ev.getStartTime().getTime();
        var endMs = ev.getEndTime().getTime();
        if (endMs > startMs) {
          busy.push({ startMs: startMs, endMs: endMs });
        }
      } catch (e) {
        // Skip problematic event
      }
    });

    return busy;
  }

  return {
    getBusyIntervals: getBusyIntervals
  };
})();
