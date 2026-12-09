import { escapeHtml } from '../actions/links';
import type { EventRow } from './card-model';
import { buttonParameters } from './message-card';

/** Global function each add-on button calls; entry-points.ts exports it under this name. */
const BUTTON_CALLBACK = 'onCardButton';

const TITLE = 'Calendar Warden';
const NOTHING_HERE = 'Nothing for Calendar Warden in this message.';
const NOT_FOUND = 'Not found';

function card(
  ...sections: GoogleAppsScript.Card_Service.CardSection[]
): GoogleAppsScript.Card_Service.Card {
  const builder = CardService.newCardBuilder().setHeader(
    CardService.newCardHeader().setTitle(TITLE)
  );
  sections.forEach((section) => builder.addSection(section));
  return builder.build();
}

function textSection(text: string): GoogleAppsScript.Card_Service.CardSection {
  return CardService.newCardSection().addWidget(
    CardService.newTextParagraph().setText(escapeHtml(text))
  );
}

/** The card for a message that links to no events. */
export function nothingCard(): GoogleAppsScript.Card_Service.Card {
  return card(textSection(NOTHING_HERE));
}

export function errorCard(message: string): GoogleAppsScript.Card_Service.Card {
  return card(textSection(message));
}

/**
 * One section per event: when, what, Free/Busy, and a button for each card action, disabled when
 * done (a click would change nothing anyway).
 */
export function eventsCard(rows: EventRow[]): GoogleAppsScript.Card_Service.Card {
  const refs = rows.map((row) => row.ref);
  const sections = rows.map((row) => {
    const section = CardService.newCardSection();
    if (!row.found) {
      return section.addWidget(
        CardService.newDecoratedText()
          .setText(escapeHtml(row.ref.eventId))
          .setBottomLabel(NOT_FOUND)
          .setWrapText(true)
      );
    }
    const buttons = CardService.newButtonSet();
    row.buttons.forEach((button) =>
      buttons.addButton(
        CardService.newTextButton()
          .setText(button.text)
          .setDisabled(button.done)
          .setOnClickAction(
            CardService.newAction()
              .setFunctionName(BUTTON_CALLBACK)
              .setParameters(buttonParameters(button, row.ref, refs))
          )
      )
    );
    return section
      .addWidget(
        CardService.newDecoratedText()
          .setTopLabel(row.start)
          .setText(escapeHtml(row.summary))
          .setBottomLabel(row.state)
          .setWrapText(true)
      )
      .addWidget(buttons);
  });
  return card(...sections);
}

/** Redraw the card in place, with a toast. */
export function redraw(
  rows: EventRow[],
  toast: string
): GoogleAppsScript.Card_Service.ActionResponse {
  return CardService.newActionResponseBuilder()
    .setNavigation(CardService.newNavigation().updateCard(eventsCard(rows)))
    .setNotification(CardService.newNotification().setText(toast))
    .build();
}

export function toastOnly(toast: string): GoogleAppsScript.Card_Service.ActionResponse {
  return CardService.newActionResponseBuilder()
    .setNotification(CardService.newNotification().setText(toast))
    .build();
}
