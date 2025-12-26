export function applyCorrections(rules) {
  if (!window.Office) {
    alert("Office.js is not loaded!");
    return;
  }

  Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();

    let text = body.text;

    if (rules.fixSpelling) {
      text = text.replace(/teh/g, "the"); // example typo fix
    }
    if (rules.refineTone) {
      text = text.replace(/very good/g, "excellent"); // example tone
    }

    body.insertText(text, Word.InsertLocation.replace);
    await context.sync();
    console.log("Auto-corrections applied!");
  }).catch(console.error);
}
