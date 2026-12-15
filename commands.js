/*
 * Classic Tools for Outlook
 * Two toolbar buttons:
 *   1. "Make Meeting"   - on any email (reading or writing): opens a new meeting
 *                         invite with the email's people, subject and message.
 *   2. "Duplicate Event" - on any calendar event: opens a new invite with the same
 *                         details (old Teams/Zoom join link removed).
 */

/* global Office */

var MAX_BODY_CHARS = 30000; // Outlook limits a new-invite body to 32 KB
var DEFAULT_MEETING_MINUTES = 30;

Office.onReady(function () {});

/* ---------- helpers ---------- */

// In "read" mode a property is a plain value; in "compose"/"organizer" mode it
// is an object with getAsync(). This returns the value either way.
function readProp(prop) {
  return new Promise(function (resolve, reject) {
    if (prop && typeof prop.getAsync === "function") {
      prop.getAsync(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(r.error);
      });
    } else {
      resolve(prop);
    }
  });
}

function getBodyText(item) {
  return new Promise(function (resolve) {
    if (!item.body || typeof item.body.getAsync !== "function") return resolve("");
    item.body.getAsync(Office.CoercionType.Text, function (r) {
      resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value || "" : "");
    });
  });
}

// Turns a list of people into unique email addresses, leaving out you.
function uniqueAddresses(list, myAddress, exclude) {
  var seen = {};
  (exclude || []).forEach(function (a) { seen[a] = true; });
  var out = [];
  (list || []).forEach(function (p) {
    if (!p) return;
    var addr = (typeof p === "string" ? p : p.emailAddress || "").trim();
    var key = addr.toLowerCase();
    if (!addr || key === myAddress || seen[key]) return;
    seen[key] = true;
    out.push(addr);
  });
  return out;
}

// Removes "RE:", "FW:", "FWD:" from the start of a subject.
function cleanSubject(subject) {
  return (subject || "").replace(/^\s*((re|fw|fwd)\s*:\s*)+/i, "").trim();
}

// Removes an old Teams or Zoom join block so a duplicated invite doesn't carry
// a link to the original meeting.
function stripMeetingLink(text) {
  text = text || "";
  var block = text.search(/_{20,}[\s\S]{0,300}?(Microsoft Teams|Zoom)/i);
  if (block >= 0) text = text.slice(0, block);
  return text
    .split(/\r?\n/)
    .filter(function (line) {
      return !/(teams\.microsoft\.com\/l\/meetup-join|teams\.live\.com\/meet|zoom\.us\/(j|my|w)\/)/i.test(line);
    })
    .join("\n")
    .replace(/\s+$/, "");
}

function truncate(text) {
  if (!text || text.length <= MAX_BODY_CHARS) return text || "";
  return text.slice(0, MAX_BODY_CHARS) + "\n\n[Message shortened to fit the invite]";
}

// The next half hour, e.g. 2:10 -> 2:30.
function nextSlot(minutes) {
  var start = new Date();
  start.setSeconds(0, 0);
  start.setMinutes(start.getMinutes() < 30 ? 30 : 60);
  var end = new Date(start.getTime() + minutes * 60000);
  return { start: start, end: end };
}

function openAppointment(params) {
  return new Promise(function (resolve, reject) {
    var mailbox = Office.context.mailbox;
    if (typeof mailbox.displayNewAppointmentFormAsync === "function") {
      mailbox.displayNewAppointmentFormAsync(params, function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(r.error);
      });
    } else {
      mailbox.displayNewAppointmentForm(params);
      resolve();
    }
  });
}

function showError(item, message) {
  try {
    item.notificationMessages.replaceAsync("classicToolsError", {
      type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
      message: ("Classic Tools: " + message).slice(0, 150),
    });
  } catch (e) {
    /* nothing else we can do */
  }
}

function myAddress() {
  var p = Office.context.mailbox.userProfile;
  return ((p && p.emailAddress) || "").toLowerCase();
}

/* ---------- 1. Make Meeting from an email ---------- */

function makeMeetingFromEmail(event) {
  var item = Office.context.mailbox.item;
  var me = myAddress();
  var isRead = typeof item.subject === "string";

  Promise.all([readProp(item.to), readProp(item.cc), readProp(item.subject), getBodyText(item)])
    .then(function (v) {
      var to = v[0] || [];
      var cc = v[1] || [];
      var people = isRead && item.from ? [item.from].concat(to) : to;
      var required = uniqueAddresses(people, me);
      var optional = uniqueAddresses(cc, me, required.map(function (a) { return a.toLowerCase(); }));
      var slot = nextSlot(DEFAULT_MEETING_MINUTES);
      return openAppointment({
        requiredAttendees: required.slice(0, 100),
        optionalAttendees: optional.slice(0, 100),
        subject: cleanSubject(v[2]),
        body: truncate(v[3]),
        start: slot.start,
        end: slot.end,
      });
    })
    .catch(function (err) {
      showError(item, "couldn't create the meeting. " + ((err && err.message) || ""));
    })
    .then(function () {
      event.completed();
    });
}

/* ---------- 2. Duplicate an event ---------- */

function duplicateEvent(event) {
  var item = Office.context.mailbox.item;
  var me = myAddress();

  Promise.all([
    readProp(item.subject),
    readProp(item.start),
    readProp(item.end),
    readProp(item.location),
    readProp(item.requiredAttendees),
    readProp(item.optionalAttendees),
    getBodyText(item),
  ])
    .then(function (v) {
      // If you're duplicating someone else's meeting, invite the original organizer too.
      var organizer = item.organizer && typeof item.organizer.getAsync !== "function" ? [item.organizer] : [];
      var required = uniqueAddresses(organizer.concat(v[4] || []), me);
      var optional = uniqueAddresses(v[5] || [], me, required.map(function (a) { return a.toLowerCase(); }));
      return openAppointment({
        requiredAttendees: required.slice(0, 100),
        optionalAttendees: optional.slice(0, 100),
        subject: v[0] || "",
        location: (v[3] || "").replace(/Microsoft Teams Meeting;?\s*/i, "").trim(),
        body: truncate(stripMeetingLink(v[6])),
        start: new Date(v[1]),
        end: new Date(v[2]),
      });
    })
    .catch(function (err) {
      showError(item, "couldn't duplicate the event. " + ((err && err.message) || ""));
    })
    .then(function () {
      event.completed();
    });
}

/* ---------- register buttons ---------- */

if (typeof window !== "undefined") {
  window.makeMeetingFromEmail = makeMeetingFromEmail;
  window.duplicateEvent = duplicateEvent;
}
if (Office.actions && typeof Office.actions.associate === "function") {
  Office.actions.associate("makeMeetingFromEmail", makeMeetingFromEmail);
  Office.actions.associate("duplicateEvent", duplicateEvent);
}
if (typeof module !== "undefined") {
  module.exports = { makeMeetingFromEmail: makeMeetingFromEmail, duplicateEvent: duplicateEvent,
    stripMeetingLink: stripMeetingLink, cleanSubject: cleanSubject, uniqueAddresses: uniqueAddresses, nextSlot: nextSlot };
}
