/**
 * Christmas Hangout — Who's Most Likely?
 *
 * Creates a real Google Form with every friend as an option.
 *
 * How to run:
 * 1. Open https://script.google.com and click New project
 * 2. Delete the starter code and paste this whole file
 * 3. Click Save, then Run → createChristmasWhoMostLikelyForm
 * 4. Approve the permissions Google asks for
 * 5. Open View → Logs (or Execution log) and copy the two links:
 *    - Edit URL: keep this for yourself
 *    - Published URL: send this to the group
 *
 * Optional: after people vote, paste tally-google-form.gs into the
 * same project and run tallyChristmasVotes.
 */

const FRIENDS = [
  "Nini",
  "Thuy",
  "Lisa",
  "Eugenia",
  "Milena",
  "Miriana",
  "Giulia",
  "Adele",
  "Giuseppe",
  "Clara",
  "JP",
  "Diego",
  "Alexis",
];

const QUESTIONS = [
  "Who's most likely to eat the cookies left out for Santa and blame the dog?",
  "Who's most likely to show up to Christmas dinner still in pajamas because \"it's festive\"?",
  "Who's most likely to cry during a Christmas commercial?",
  "Who's most likely to start karaoke before anyone has finished their first drink?",
  "Who's most likely to re-gift a present and forget the original tag is still on it?",
  "Who's most likely to take 47 photos of the tree and post exactly zero of them?",
  "Who's most likely to burn the gingerbread and call it rustic?",
  "Who's most likely to fall asleep during the Christmas movie with their mouth open?",
  "Who's most likely to start a 40-minute debate about whether Die Hard is a Christmas movie?",
  "Who's most likely to arrive 45 minutes late holding snacks like that was the plan all along?",
  "Who's most likely to win Secret Santa with a gift they bought 10 minutes ago?",
  "Who's most likely to text \"omw\" from their bed?",
  "Who's most likely to become the unofficial DJ and play the same three songs all night?",
  "Who's most likely to sneak the last slice of cake and make eye contact while doing it?",
  "Who's the funniest person in the group?",
  "Who's the messiest gift wrapper?",
  "Who's the loudest laugher at the table?",
  "Who's the most dramatic when they lose a board game?",
  "Who's the biggest snack thief?",
  "Who's the sleepiest after 9pm?",
];

function createChristmasWhoMostLikelyForm() {
  const form = FormApp.create("Christmas Hangout: Who's Most Likely?");
  form.setDescription(
    "Vote for one friend on every question. Be honest, be funny, and do not campaign for yourself. Results get revealed at the hangout."
  );
  form.setCollectEmail(false);
  form.setAllowResponseEdits(false);
  form.setLimitOneResponsePerUser(false);
  form.setShowLinkToRespondAgain(true);
  form.setProgressBar(true);
  form.setShuffleQuestions(false);

  form
    .addMultipleChoiceItem()
    .setTitle("What's your name?")
    .setChoiceValues(FRIENDS)
    .setRequired(true);

  QUESTIONS.forEach(function (question, index) {
    const sectionLabel =
      index === 0
        ? "Round 1 · Who's most likely"
        : index === 14
          ? "Round 2 · Who's the ___est"
          : null;

    if (sectionLabel) {
      form.addSectionHeaderItem().setTitle(sectionLabel);
    }

    form
      .addMultipleChoiceItem()
      .setTitle(question)
      .setChoiceValues(FRIENDS)
      .setRequired(true);
  });

  Logger.log("Edit URL: " + form.getEditUrl());
  Logger.log("Published URL: " + form.getPublishedUrl());
  Logger.log("Form ID: " + form.getId());
}
