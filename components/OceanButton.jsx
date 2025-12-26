'use client';

import { useState, useRef, useEffect } from 'react';

// ---- MOCK OFFICE.JS AND FUNCTIONS FOR TESTING ----
const loadOffice = (callback) => {
  console.log("Mock: Office.js loaded");
  setTimeout(() => callback(true), 500); // simulate async load
};

const applyCorrections = (rules) => {
  console.log("Mock applyCorrections called with rules:", rules);
};

const insertTemplate = () => {
  console.log("Mock insertTemplate called");
};

const summarizeSelection = () => {
  console.log("Mock summarizeSelection called");
};
// --------------------------------------------------

export default function OceanButton() {
  const [hover, setHover] = useState(false);
  const [showConfirm, setShowConfirm] = useState(false);
  const [isChecked, setIsChecked] = useState(false);
  const [officeLoaded, setOfficeLoaded] = useState(false);

  const editButtonRef = useRef(null);

  useEffect(() => {
    loadOffice((loaded) => {
      console.log("Office loaded:", loaded);
      setOfficeLoaded(loaded);
    });
  }, []);

  const goToWordOnline = () => {
    if (!isChecked) {
      alert("Please check the confirmation box first!");
      return;
    }
    window.open('https://www.office.com/launch/word', '_blank');
    setShowConfirm(false);
    setIsChecked(false);
  };

  const rules = { fixSpelling: true, refineTone: true };

  return (
    <div className="relative w-screen h-screen bg-[#1E40AF] flex flex-col justify-center items-center overflow-hidden">
      {/* Waves Background */}
      <svg className="absolute w-full h-full bottom-0 pointer-events-none" viewBox="0 0 1440 320" preserveAspectRatio="none">
        <path fill="rgba(255,255,255,0.2)" className="animate-wave1" d="M0,160 C360,180 1080,140 1440,160 L1440,320 L0,320 Z" />
      </svg>
      <svg className="absolute w-full h-full bottom-0 pointer-events-none" viewBox="0 0 1440 320" preserveAspectRatio="none">
        <path fill="rgba(255,255,255,0.3)" className="animate-wave2" d="M0,160 C360,140 1080,180 1440,160 L1440,320 L0,320 Z" />
      </svg>
      <svg className="absolute w-full h-full bottom-0 pointer-events-none" viewBox="0 0 1440 320" preserveAspectRatio="none">
        <path fill="rgba(255,255,255,0.4)" className="animate-wave3" d="M0,160 C360,160 1080,160 1440,160 L1440,320 L0,320 Z" />
      </svg>

      {/* Title */}
      <h1 className="text-6xl font-extrabold mb-8 relative z-10 text-center shine-text">
        Welcome To Our Automation
      </h1>

      {/* Edit Doc Button */}
      <button
        ref={editButtonRef}
        onClick={() => setShowConfirm(true)}
        onMouseEnter={() => setHover(true)}
        onMouseLeave={() => setHover(false)}
        className="relative z-10 px-12 py-4 text-xl font-bold rounded-full border-2 overflow-hidden
                   transition-all duration-500 ease-in-out border-gray-300
                   hover:text-white text-gray-200 bg-blue-700
                   focus:outline-none focus:ring-4 focus:ring-blue-300"
      >
        <span className={`absolute inset-0 bg-blue-500 transform transition-transform duration-500 ease-in-out
                           ${hover ? 'translate-x-0' : '-translate-x-full'} -z-10`} />
        <span className="relative z-10">Edit Doc</span>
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

          {/* Go to Word Online Button */}
          <button
            onClick={goToWordOnline}
            className={`px-6 py-2 font-bold rounded-full mt-2 transition
                        ${isChecked ? 'bg-green-500 hover:bg-green-600 text-white' : 'bg-gray-500 cursor-not-allowed text-gray-300'}`}
          >
            Go to Word Online
          </button>

          {/* Office Functions */}
          <button
            onClick={() => applyCorrections(rules)}
            className="px-6 py-2 font-bold rounded-full bg-yellow-500 text-white mt-2 hover:bg-yellow-600"
          >
            Auto-Correct
          </button>

          <button
            onClick={() => insertTemplate()}
            className="px-6 py-2 font-bold rounded-full bg-green-500 text-white mt-2 hover:bg-green-600"
          >
            Insert Template
          </button>

          <button
            onClick={() => summarizeSelection()}
            className="px-6 py-2 font-bold rounded-full bg-purple-500 text-white mt-2 hover:bg-purple-600"
          >
            Summarize
          </button>
        </div>
      )}
    </div>
  );
}
