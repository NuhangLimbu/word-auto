// Loads Office.js
export function loadOffice(callback) {
  if (window.Office) {
    Office.onReady(() => {
      console.log("Office is loaded!");
      callback(true);
    });
  } else {
    console.error("Office.js is not available!");
    callback(false);
  }
}
