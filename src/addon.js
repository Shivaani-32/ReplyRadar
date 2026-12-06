/**
 * Gmail Add-on (Workspace Add-on) UI for ReplyRadar.
 * One-click onboarding: user clicks button; Google handles authorization; setup runs.
 */

function buildAddOnHomepage() {
  return RRAddon.buildHomepageCard_();
}

function connectAndSetup() {
  return RRAddon.connectAndSetup_();
}

function rrAddonStatus() {
  return RRAddon.statusCard_();
}

var RRAddon = (function () {
  'use strict';

  function buildHomepageCard_() {
    var status = safeStatus_();
    var card = CardService.newCardBuilder();
    card.setHeader(CardService.newCardHeader()
      .setTitle('ReplyRadar')
      .setSubtitle('Private follow-up radar for Gmail')
      .setImageUrl('https://www.gstatic.com/images/icons/material/system/1x/mark_email_unread_black_24dp.png'));

    var intro = CardService.newCardSection().setHeader('One-click setup');
    intro.addWidget(CardService.newTextParagraph().setText(
      'Connect ReplyRadar to your own Google account. Google will show the permission screen, then ReplyRadar will initialize automatically.'
    ));
    intro.addWidget(CardService.newTextParagraph().setText(
      '<b>Why permissions are needed:</b><br>' +
      '• Gmail: read sent threads/labels and (only when DRY_RUN is off) label/move/mark unread.<br>' +
      '• Calendar: check busy/free slots for snooze return.<br>' +
      '• Sheets: store your config/logs/state in your own spreadsheet.<br>' +
      '• Script triggers: schedule automated runs.'
    ));
    intro.addWidget(CardService.newTextButton()
      .setText('Connect & Set Up ReplyRadar')
      .setTextButtonStyle(CardService.TextButtonStyle.FILLED)
      .setOnClickAction(CardService.newAction().setFunctionName('connectAndSetup')));
    intro.addWidget(CardService.newTextButton()
      .setText('Refresh status')
      .setOnClickAction(CardService.newAction().setFunctionName('rrAddonStatus')));
    card.addSection(intro);

    card.addSection(statusSection_(status));
    return card.build();
  }

  function connectAndSetup_() {
    try {
      var result = RR.setup();
      var status = safeStatus_();
      var card = CardService.newCardBuilder();
      card.setHeader(CardService.newCardHeader()
        .setTitle('ReplyRadar is connected and ready!')
        .setSubtitle('Setup completed for this Google account'));
      var s = CardService.newCardSection().setHeader('Status');
      s.addWidget(CardService.newKeyValue().setTopLabel('Gmail connection').setContent(status.gmail));
      s.addWidget(CardService.newKeyValue().setTopLabel('Calendar connection').setContent(status.calendar));
      s.addWidget(CardService.newKeyValue().setTopLabel('Sheets initialization').setContent(status.sheets));
      s.addWidget(CardService.newKeyValue().setTopLabel('Scheduled triggers').setContent(status.triggers));
      s.addWidget(CardService.newKeyValue().setTopLabel('DRY_RUN').setContent(status.dryRun));
      s.addWidget(CardService.newTextParagraph().setText('DRY_RUN stays ON by default. No emails are sent/deleted/trashed. Gmail changes happen only when you turn DRY_RUN off in the Config sheet.'));
      card.addSection(s);

      var details = CardService.newCardSection().setHeader('Details');
      details.addWidget(CardService.newTextParagraph().setText(sanitize_(result)));
      details.addWidget(CardService.newTextButton().setText('Refresh status').setOnClickAction(CardService.newAction().setFunctionName('rrAddonStatus')));
      card.addSection(details);

      return CardService.newActionResponseBuilder()
        .setNavigation(CardService.newNavigation().updateCard(card.build()))
        .setNotification(CardService.newNotification().setText('ReplyRadar connected and ready.'))
        .build();
    } catch (e) {
      return errorResponse_(e);
    }
  }

  function statusCard_() {
    try {
      var status = safeStatus_();
      var card = CardService.newCardBuilder();
      card.setHeader(CardService.newCardHeader().setTitle('ReplyRadar status'));
      card.addSection(statusSection_(status));
      var section = CardService.newCardSection();
      section.addWidget(CardService.newTextButton()
        .setText('Connect & Set Up ReplyRadar')
        .setTextButtonStyle(CardService.TextButtonStyle.FILLED)
        .setOnClickAction(CardService.newAction().setFunctionName('connectAndSetup')));
      card.addSection(section);
      return CardService.newActionResponseBuilder()
        .setNavigation(CardService.newNavigation().updateCard(card.build()))
        .build();
    } catch (e) {
      return errorResponse_(e);
    }
  }

  function statusSection_(status) {
    var section = CardService.newCardSection().setHeader('Current status');
    section.addWidget(CardService.newKeyValue().setTopLabel('Gmail connection').setContent(status.gmail));
    section.addWidget(CardService.newKeyValue().setTopLabel('Calendar connection').setContent(status.calendar));
    section.addWidget(CardService.newKeyValue().setTopLabel('Sheets initialization').setContent(status.sheets));
    section.addWidget(CardService.newKeyValue().setTopLabel('Scheduled triggers').setContent(status.triggers));
    section.addWidget(CardService.newKeyValue().setTopLabel('DRY_RUN').setContent(status.dryRun));
    section.addWidget(CardService.newTextParagraph().setText('<i>Authorization is handled by Google. If access is missing/revoked, click Connect & Set Up and approve the Google consent screen.</i>'));
    return section;
  }

  function isAuthorized_() {
    try {
      var auth = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL);
      return auth && auth.getAuthorizationStatus() === ScriptApp.AuthorizationStatus.NOT_REQUIRED;
    } catch (e) {
      return false;
    }
  }

  function safeStatus_() {
    var status = {
      gmail: 'Not connected',
      calendar: 'Not connected',
      sheets: 'Not initialized',
      triggers: 'Not configured',
      dryRun: 'ON (safe default)'
    };
    if (!isAuthorized_()) {
      status.gmail = 'Authorization required';
      status.calendar = 'Authorization required';
      status.sheets = 'Authorization required';
      status.triggers = 'Authorization required';
      status.dryRun = 'ON by default';
      return status;
    }
    try { status.gmail = GmailApp.getUserLabelByName('RR/waiting') || GmailApp.getUserLabelByName('RR/overdue') ? 'Connected' : 'Connected (labels pending setup)'; }
    catch (e) { status.gmail = 'Not authorized/available'; }
    try { CalendarApp.getDefaultCalendar(); status.calendar = 'Connected'; }
    catch (e) { status.calendar = 'Not authorized/available'; }
    try {
      var ssId = RRStore.getSpreadsheetId();
      status.sheets = ssId ? 'Initialized' : 'Not initialized';
    } catch (e) { status.sheets = 'Not initialized'; }
    try {
      var want = {}; RRCore.triggerPlan().forEach(function (p) { want[p.handler] = true; });
      var triggers = ScriptApp.getProjectTriggers().filter(function (t) { return want[t.getHandlerFunction()]; });
      status.triggers = triggers.length ? ('Configured (' + triggers.length + ' managed triggers)') : 'Not configured';
    } catch (e) { status.triggers = 'Not configured'; }
    try { status.dryRun = RRStore.getConfig().DRY_RUN ? 'ON (safe default)' : 'OFF'; }
    catch (e) { status.dryRun = 'ON by default (until initialized)'; }
    return status;
  }

  function errorResponse_(e) {
    var msg = String(e && e.message || e);
    var card = CardService.newCardBuilder();
    card.setHeader(CardService.newCardHeader().setTitle('ReplyRadar setup needs attention'));
    var section = CardService.newCardSection();
    section.addWidget(CardService.newTextParagraph().setText('Setup could not be completed. ' + sanitize_(msg)));
    section.addWidget(CardService.newTextParagraph().setText('If you denied or revoked permissions, click "Connect & Set Up ReplyRadar" again and approve the Google consent screen. No emails were sent/deleted/trashed.'));
    section.addWidget(CardService.newTextButton().setText('Try again').setOnClickAction(CardService.newAction().setFunctionName('connectAndSetup')));
    card.addSection(section);
    return CardService.newActionResponseBuilder().setNavigation(CardService.newNavigation().updateCard(card.build())).build();
  }

  function sanitize_(s) {
    return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  }

  return {
    buildHomepageCard_: buildHomepageCard_,
    connectAndSetup_: connectAndSetup_,
    statusCard_: statusCard_,
    safeStatus_: safeStatus_
  };
})();

if (typeof module !== 'undefined' && module.exports) {
  module.exports = RRAddon;
}
