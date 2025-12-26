export function insertTemplate() {
  if (!window.Office) return;

  Word.run(async (context) => {
    const body = context.document.body;

    const template = `
Report Title: 
Author: 
Date: 

Introduction:
Main Content:
Conclusion:
`;

    body.insertText(template, Word.InsertLocation.start);
    await context.sync();
    console.log("Template inserted!");
  }).catch(console.error);
}
