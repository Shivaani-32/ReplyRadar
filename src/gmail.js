/**
 * Gmail access layer for ReplyRadar.
 * Uses GmailApp (and Advanced Gmail service only if needed).
 */

var RRGmail = (function () {
  'use strict';

  var LABELS = {
    WAITING: 'RR/waiting',
    OVERDUE: 'RR/overdue',
    GHOSTED: 'RR/ghosted',
    RETURNED: 'RR/returned',
    FREE_PREFIX: 'RR/free-'
  };

  function getLabelNames() {
    return [LABELS.WAITING, LABELS.OVERDUE, LABELS.GHOSTED, LABELS.RETURNED, 'RR/free-15', 'RR/free-30', 'RR/free-60'];
  }

  function getOrCreateLabel_(name) {
    return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
  }

  function getLabel_(name) {
    return GmailApp.getUserLabelByName(name);
  }

  function ensureLabels() {
    var created = [];
    getLabelNames().forEach(function (name) {
      var existing = getLabel_(name);
      if (!existing) {
        getOrCreateLabel_(name);
        created.push(name);
      }
    });
    return created;
  }

  function removeLabelFromThread_(thread, labelName) {
    var label = getLabel_(labelName);
    if (label) thread.removeLabel(label);
  }

  function addLabelToThread_(thread, labelName) {
    var label = getOrCreateLabel_(labelName);
    thread.addLabel(label);
  }

  function getMyEmails_() {
    var emails = [];
    try {
      var me = Session.getActiveUser().getEmail();
      if (me) emails.push(String(me).toLowerCase());
    } catch (e) { /* ignore */ }
    try {
      var aliases = GmailApp.getAliases();
      (aliases || []).forEach(function (a) { if (a) emails.push(String(a).toLowerCase()); });
    } catch (e) { /* ignore */ }
    // Also include "me" marker by convention
    emails.push('me');
    // de-dup
    var seen = {};
    return emails.filter(function (e) {
      e = RRCore.normalizeEmail(e);
      if (!e || seen[e]) return false;
      seen[e] = true;
      return true;
    });
  }

  function isFromMe_(fromRaw, myEmails) {
    var from = RRCore.normalizeEmail(fromRaw);
    if (!from) return false;
    for (var i = 0; i < myEmails.length; i++) {
      if (from === myEmails[i]) return true;
    }
    return false;
  }

  /**
   * Normalize a GmailMessage into a plain object for core logic.
   */
  function normalizeMessage_(msg, myEmails) {
    var from = msg.getFrom();
    return {
      id: msg.getId(),
      from: RRCore.normalizeEmail(from),
      fromRaw: from,
      to: String(msg.getTo() || ''),
      cc: String(msg.getCc() || ''),
      dateMs: msg.getDate().getTime(),
      isMe: isFromMe_(from, myEmails),
      subject: msg.getSubject() || '',
      isDraft: msg.isDraft()
    };
  }

  function getThreadMessages_(thread, myEmails) {
    var msgs = thread.getMessages();
    return msgs.map(function (m) { return normalizeMessage_(m, myEmails); });
  }

  /**
   * Determine the primary contact for a thread (the other party).
   * Strategy: find the first non-me, non-ignored recipient/sender from the latest message.
   */
  function primaryContactForThread_(messages, myEmails, ignoreRegexStr) {
    // Look at messages in reverse for a non-me participant
    for (var i = messages.length - 1; i >= 0; i--) {
      var m = messages[i];
      if (!m.isMe) {
        var c = RRCore.normalizeEmail(m.from);
        if (c && !RRCore.isIgnoredSender(c, ignoreRegexStr)) return c;
      }
    }
    // If all from me, look at To/CC of last message
    if (messages.length > 0) {
      var last = messages[messages.length - 1];
      var candidates = parseAddressList_(last.to).concat(parseAddressList_(last.cc));
      for (var j = 0; j < candidates.length; j++) {
        var cand = RRCore.normalizeEmail(candidates[j]);
        if (cand && !isFromMe_(cand, myEmails) && !RRCore.isIgnoredSender(cand, ignoreRegexStr)) return cand;
      }
    }
    return '';
  }

  function parseAddressList_(raw) {
    if (!raw) return [];
    // Split on commas not inside angle brackets (simple heuristic)
    var parts = String(raw).split(',');
    return parts.map(function (p) { return p.trim(); }).filter(Boolean);
  }

  /**
   * Is this thread waiting for a reply?
   * Definition: last message is from me, not a draft, and there is at least one
   * non-me recipient (contact) who hasn't replied after that last message.
   */
  function threadWaitingInfo_(thread, myEmails, ignoreRegexStr) {
    var messages = getThreadMessages_(thread, myEmails);
    if (messages.length === 0) return null;
    // Ignore chats/drafts-only
    var nonDraft = messages.filter(function (m) { return !m.isDraft; });
    if (nonDraft.length === 0) return null;
    var last = nonDraft[nonDraft.length - 1];
    if (!last.isMe) return null; // they replied last
    var contact = primaryContactForThread_(nonDraft, myEmails, ignoreRegexStr);
    if (!contact) return null;
    // Find the last sent message time by me (the one awaiting reply) - it's `last`
    return {
      threadId: thread.getId(),
      subject: last.subject || thread.getFirstMessageSubject() || '',
      contact: contact,
      lastSentMs: last.dateMs,
      lastMessageId: last.id,
      messageCount: nonDraft.length
    };
  }

  /**
   * Search sent threads in batches.
   * query: Gmail search query
   * start: offset
   * max: batch size
   */
  function searchThreads(query, start, max) {
    return GmailApp.search(query, start, max);
  }

  function getThreadById_(threadId) {
    // GmailApp.getThreadById exists
    try {
      return GmailApp.getThreadById(threadId);
    } catch (e) {
      return null;
    }
  }

  function getInboxThreadById_(threadId) {
    return getThreadById_(threadId);
  }

  // ---- Actions (callers must respect DRY_RUN) ----

  function markWaiting_(thread) {
    addLabelToThread_(thread, LABELS.WAITING);
    removeLabelFromThread_(thread, LABELS.OVERDUE);
    removeLabelFromThread_(thread, LABELS.GHOSTED);
  }

  function markOverdueAndNudge_(thread) {
    addLabelToThread_(thread, LABELS.OVERDUE);
    addLabelToThread_(thread, LABELS.WAITING);
    thread.moveToInbox();
    thread.markUnread();
  }

  function clearWaitingLabels_(thread) {
    removeLabelFromThread_(thread, LABELS.WAITING);
    removeLabelFromThread_(thread, LABELS.OVERDUE);
  }

  function markGhosted_(thread) {
    removeLabelFromThread_(thread, LABELS.WAITING);
    addLabelToThread_(thread, LABELS.GHOSTED);
  }

  function archiveThread_(thread) {
    thread.moveToArchive();
  }

  function returnToInbox_(thread) {
    thread.moveToInbox();
    thread.markUnread();
  }

  function hasLabel_(thread, labelName) {
    var labels = thread.getLabels();
    for (var i = 0; i < labels.length; i++) {
      if (labels[i].getName() === labelName) return true;
    }
    return false;
  }

  function getThreadLabelNames_(thread) {
    return thread.getLabels().map(function (l) { return l.getName(); });
  }

  function getFreeSlotLabel_(thread) {
    var names = getThreadLabelNames_(thread);
    for (var i = 0; i < names.length; i++) {
      if (names[i].indexOf(LABELS.FREE_PREFIX) === 0) return names[i];
    }
    return null;
  }

  function parseFreeMinutes_(labelName) {
    if (!labelName) return null;
    var m = String(labelName).match(/RR\/free-(\d+)/);
    if (!m) return null;
    return parseInt(m[1], 10);
  }

  return {
    LABELS: LABELS,
    getLabelNames: getLabelNames,
    getOrCreateLabel_: getOrCreateLabel_,
    ensureLabels: ensureLabels,
    getMyEmails_: getMyEmails_,
    isFromMe_: isFromMe_,
    normalizeMessage_: normalizeMessage_,
    getThreadMessages_: getThreadMessages_,
    primaryContactForThread_: primaryContactForThread_,
    threadWaitingInfo_: threadWaitingInfo_,
    searchThreads: searchThreads,
    getThreadById_: getThreadById_,
    markWaiting_: markWaiting_,
    markOverdueAndNudge_: markOverdueAndNudge_,
    clearWaitingLabels_: clearWaitingLabels_,
    markGhosted_: markGhosted_,
    archiveThread_: archiveThread_,
    returnToInbox_: returnToInbox_,
    hasLabel_: hasLabel_,
    getThreadLabelNames_: getThreadLabelNames_,
    getFreeSlotLabel_: getFreeSlotLabel_,
    parseFreeMinutes_: parseFreeMinutes_,
    addLabelToThread_: addLabelToThread_,
    removeLabelFromThread_: removeLabelFromThread_
  };
})();
