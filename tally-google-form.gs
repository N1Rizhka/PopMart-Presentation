/**
 * After friends submit the Google Form, run tallyChristmasVotes.
 *
 * 1. Open the Google Form → Responses → Link to Sheets (if you have not already)
 * 2. Open the Apps Script project that created the form
 * 3. Paste this file as a second script file
 * 4. Set FORM_ID below to the Form ID from the create script logs
 * 5. Run tallyChristmasVotes
 * 6. Open the response spreadsheet: a "Tally" sheet appears with the winners
 */

const FORM_ID = "PASTE_FORM_ID_HERE";

function tallyChristmasVotes() {
  if (!FORM_ID || FORM_ID === "PASTE_FORM_ID_HERE") {
    throw new Error("Set FORM_ID to the Google Form ID first.");
  }

  const form = FormApp.openById(FORM_ID);
  const responses = form.getResponses();
  const destinationId = form.getDestinationId();
  if (!destinationId) {
    throw new Error("Link the form to a Google Sheet first: Responses → Link to Sheets.");
  }

  const ss = SpreadsheetApp.openById(destinationId);
  let sheet = ss.getSheetByName("Tally");
  if (sheet) {
    sheet.clear();
  } else {
    sheet = ss.insertSheet("Tally");
  }

  const rows = [["Question", "Winner", "Votes", "Full ranking"]];

  const items = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE);
  items.forEach(function (item) {
    const title = item.getTitle();
    if (title === "What's your name?") {
      return;
    }

    const counts = {};
    responses.forEach(function (response) {
      const answer = response.getResponseForItem(item);
      if (!answer) {
        return;
      }
      const name = String(answer.getResponse());
      counts[name] = (counts[name] || 0) + 1;
    });

    const ranking = Object.keys(counts)
      .map(function (name) {
        return { name: name, votes: counts[name] };
      })
      .sort(function (a, b) {
        return b.votes - a.votes || a.name.localeCompare(b.name);
      });

    const winner = ranking[0];
    const rankingText = ranking
      .map(function (entry) {
        return entry.name + " (" + entry.votes + ")";
      })
      .join(", ");

    rows.push([
      title,
      winner ? winner.name : "No votes yet",
      winner ? winner.votes : 0,
      rankingText || "No votes yet",
    ]);
  });

  sheet.getRange(1, 1, rows.length, 4).setValues(rows);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 4);
  Logger.log("Wrote " + (rows.length - 1) + " question results to the Tally sheet.");
}
