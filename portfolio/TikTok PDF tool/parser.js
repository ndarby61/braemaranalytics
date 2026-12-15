/*
=========================================================
Braemar Analytics
IP Session History Analyser

parser.js - Refactored Version 1.1
=========================================================
*/

"use strict";

 

// =======================================================
// Main Parser
// =======================================================
async function parsePDF(file) {
  const arrayBuffer = await file.arrayBuffer();

  const pdf = await pdfjsLib.getDocument({
    data: arrayBuffer
  }).promise;

  let fullRawText = "";

  // 1. Extract all text content sequentially
  for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
    console.log("Reading page", pageNo);
    const page = await pdf.getPage(pageNo);
    const textContent = await page.getTextContent();

    // Joining items with a single space preserves contiguous words better than newlines
    const pageText = textContent.items.map(item => item.str).join(" ");
    fullRawText += pageText + "\n";
  }

  // 2. Clean global headers/footers
  const cleanText = cleanFullText(fullRawText);

  // 3. Extract all records across the combined text
  const records = parseRecords(cleanText);

  console.log(records.length + " records extracted");
  return records;
}

// =======================================================
// Clean Header / Footer boilerplate
// =======================================================
function cleanFullText(text) {
  return text
    // Remove TikTok address blocks & headers
    .replace(/TikTok Information Technologies UK Limited[\s\S]*?UNITED KINGDOM/gi, "")
    // Remove repeated header banners if present
    .replace(/IP Session History Report/gi, "")
    // Normalize excessive whitespace while keeping logical breaks
    .replace(/[ \t]+/g, " ")
    .trim();
}

// =======================================================
// Extract Records from Full Document Text
// =======================================================
function parseRecords(text) {
  const results = [];

  // Split text stream by "Date:" markers (case-insensitive)
  const blocks = text.split(/(?=Date\s*:)/i);

  for (const block of blocks) {
    if (!block.trim()) continue;

    const record = createBlankRecord();

    // Match Date / Time / UTC
    // Captures formats like: 23/06/2026 06:57:29AM (UTC +00) or 23/06/2026 6:57 AM (UTC+0)
    const dateMatch = block.match(/Date\s*:\s*(\d{1,2}\/\d{1,2}\/\d{4})\s+([\d:]{4,8})\s*(AM|PM)?\s*\((.*?)\)/i);
    if (dateMatch) {
      record.date = dateMatch[1];
      record.time = convertTime(dateMatch[2], dateMatch[3]);
      record.utc = dateMatch[4].trim();
    }

    // Match IP Address (IPv4 & IPv6 friendly)
    const ipMatch = block.match(/IP\s*:\s*([a-fA-F0-9.:]+)/i);
    if (ipMatch) {
      record.ip = ipMatch[1].trim();
    }

    // Match Port
    const portMatch = block.match(/IP\s*Port\s*:\s*(\d+)/i);
    if (portMatch) {
      record.port = portMatch[1].trim();
    }

    // Match Country
    const countryMatch = block.match(/Country\s*:\s*([A-Za-z\s]+?)(?=\s*(?:Date:|IP|IP Port:|$))/i);
    if (countryMatch) {
      record.country = countryMatch[1].trim();
    }

    // Only commit valid sessions
    if (isComplete(record)) {
      results.push(record);
    }
  }

  return results;
}

// =======================================================
// Time Formatter
// =======================================================
function convertTime(timeStr, suffix) {
  const parts = timeStr.split(":");
  let h = parseInt(parts[0], 10);
  const m = parts[1] ? parts[1].padStart(2, "0") : "00";
  const s = parts[2] ? parts[2].padStart(2, "0") : "00";

  if (suffix) {
    const sfx = suffix.toUpperCase();
    if (sfx === "PM" && h < 12) h += 12;
    if (sfx === "AM" && h === 12) h = 0;
  }

  return `${h.toString().padStart(2, "0")}:${m}:${s}`;
}

// =======================================================
// Helpers
// =======================================================
function createBlankRecord() {
  return {
    date: "",
    time: "",
    utc: "",
    ip: "",
    port: "",
    country: ""
  };
}

function isComplete(record) {
  return record.date !== "" && record.ip !== "";
}