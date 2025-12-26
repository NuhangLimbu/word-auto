'use client';

import { useState, useEffect } from 'react';
import { applyCorrections, insertTemplate, summarizeSelection } from '../functions/WordFunctions';

export default function OceanButton() {
  const [officeLoaded, setOfficeLoaded] = useState(false);
  const [showConfirm, setShowConfirm] = useState(false);
  const [isChecked, setIsChecked] = useState(false);

  const rules = { fixSpelling: true, refineTone: true };

  // Wait for Office.js to load
  useEffect(() => {
    Office.onReady((info) => {
      if (info.host === Office.HostType.Word) {
        console.log("Office.js is ready in Word!");
        setOfficeLoaded(true);
      }
    });
  }, []);

  // Go to Word Online button handler
  const goToWordOnline = () => {
    if (!isChecked) {
      alert("Please check the confirmation box first!");
      return;
    }
    window.open('https://www.office.com/launch/word', '_blank');
    setShowConfirm(false);
    setIsChecked(false);
  };

  return (
    <div className="relative w-screen h-screen bg-[#1E40AF] flex flex-col justify-center items-center overflow-hidden">

      {/* Title */}
      <h1 className="text-6xl font-extrabold mb-8 relative z-10 text-center text-white">
        Welcome To Our Automation
      </h1>

      {/* Edit Doc Button */}
      <button
        onClick={() => setShowConfirm(true)}
        className="relative z-10 px-12 py-4 text-xl font-bold rounded-full border-2 overflow-hidden
                   transition-all duration-500 ease-in-out border-gray-300
                   hover:text-white text-gray-200 bg-blue-700
                   focus:outline-none focus:ring-4 focus:ring-blue-300"
      >
        Edit Doc
      </button>

      {/* Confirmation & Action Buttons */}
      {showConfirm && (
        <div className="relative mt-4 flex flex-col items-center z-10 bg-white bg-opacity-95 p-4 rounded-lg">

          {/* Checkbox */}
          <label className="flex items-center gap-2 text-black mb-2 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={isChecked}
              onChange={(e) => setIsChecked(e.target.checked)}
              className="w-5 h-5 accent-green-500"
            />
            I confirm I Want To Proceed
          </label>

          {/* Go to Word Online */}
          <button
            onClick={goToWordOnline}
            className={`px-6 py-2 font-bold rounded-full mt-2 transition
                        ${isChecked ? 'bg-green-500 hover:bg-green-600 text-white' : 'bg-gray-500 cursor-not-allowed text-gray-300'}`}
          >
            Go to Word Online
          </button>

          {/* Auto-Correct */}
          <button
            onClick={() => applyCorrections(rules)}
            disabled={!officeLoaded}
            className={`mt-2 px-6 py-2 font-bold rounded-full transition
                        ${officeLoaded ? 'bg-yellow-500 hover:bg-yellow-600 text-white' : 'bg-gray-500 cursor-not-allowed text-gray-300'}`}
          >
            Auto-Correct
          </button>

          {/* Insert Template */}
          <button
            onClick={() => insertTemplate()}
            disabled={!officeLoaded}
            className={`mt-2 px-6 py-2 font-bold rounded-full transition
                        ${officeLoaded ? 'bg-green-500 hover:bg-green-600 text-white' : 'bg-gray-500 cursor-not-allowed text-gray-300'}`}
          >
            Insert Template
          </button>

          {/* Summarize Selection */}
          <button
            onClick={() => summarizeSelection()}
            disabled={!officeLoaded}
            className={`mt-2 px-6 py-2 font-bold rounded-full transition
                        ${officeLoaded ? 'bg-purple-500 hover:bg-purple-600 text-white' : 'bg-gray-500 cursor-not-allowed text-gray-300'}`}
          >
            Summarize
          </button>

        </div>
      )}
    </div>
  );
}
