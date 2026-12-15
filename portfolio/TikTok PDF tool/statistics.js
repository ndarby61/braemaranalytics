/*
=========================================================
Braemar Analytics
IP Session History Analyser

statistics.js

Version 1.0
=========================================================
*/

"use strict";

//======================================================
// Update Dashboard Statistics
//======================================================

function updateStatistics() {

    if (!sessionData || sessionData.length === 0)
        return;

    document.getElementById("totalSessions").textContent =
        sessionData.length.toLocaleString();

    document.getElementById("uniqueIPs").textContent =
        getUniqueIPs().length.toLocaleString();

    document.getElementById("uniquePorts").textContent =
        getUniquePorts().length.toLocaleString();

    document.getElementById("duplicates").textContent =
        findDuplicates().toLocaleString();

    console.table(buildStatistics());

}


//======================================================
// Build Complete Statistics Object
//======================================================

function buildStatistics() {

    return {

        totalSessions: sessionData.length,

        uniqueIPs: getUniqueIPs().length,

        uniquePorts: getUniquePorts().length,

        duplicateEntries: findDuplicates(),

        firstSession: getFirstSession(),

        lastSession: getLastSession(),

        mostUsedIP: getMostUsedIP(),

        mostUsedPort: getMostUsedPort(),

        averageSessionsPerDay: getAverageSessionsPerDay(),

        longestGap: getLongestGap()

    };

}


//======================================================
// Unique IPs
//======================================================

function getUniqueIPs() {

    return [...new Set(

        sessionData.map(r => r.ip)

    )];

}


//======================================================
// Unique Ports
//======================================================

function getUniquePorts() {

    return [...new Set(

        sessionData
            .map(r => r.port)
            .filter(p => p !== "")

    )];

}


//======================================================
// Duplicate Records
//======================================================

function findDuplicates() {

    const seen = new Set();

    let duplicates = 0;

    sessionData.forEach(record => {

        const key =

            record.date +
            record.time +
            record.ip +
            record.port;

        if (seen.has(key))
            duplicates++;

        seen.add(key);

    });

    return duplicates;

}


//======================================================
// First Session
//======================================================

function getFirstSession() {

    if (sessionData.length === 0)
        return null;

    return sessionData[0];

}


//======================================================
// Last Session
//======================================================

function getLastSession() {

    if (sessionData.length === 0)
        return null;

    return sessionData[sessionData.length - 1];

}


//======================================================
// Most Used IP
//======================================================

function getMostUsedIP() {

    const counts = {};

    sessionData.forEach(r => {

        counts[r.ip] = (counts[r.ip] || 0) + 1;

    });

    let winner = "";

    let total = 0;

    Object.entries(counts).forEach(([ip, count]) => {

        if (count > total) {

            winner = ip;

            total = count;

        }

    });

    return {

        ip: winner,

        count: total

    };

}


//======================================================
// Most Used Port
//======================================================

function getMostUsedPort() {

    const counts = {};

    sessionData.forEach(r => {

        if (!r.port)
            return;

        counts[r.port] = (counts[r.port] || 0) + 1;

    });

    let winner = "";

    let total = 0;

    Object.entries(counts).forEach(([port, count]) => {

        if (count > total) {

            winner = port;

            total = count;

        }

    });

    return {

        port: winner,

        count: total

    };

}


//======================================================
// Average Sessions Per Day
//======================================================

function getAverageSessionsPerDay() {

    const days = {};

    sessionData.forEach(r => {

        days[r.date] = true;

    });

    const totalDays = Object.keys(days).length;

    if (totalDays === 0)
        return 0;

    return (

        sessionData.length / totalDays

    ).toFixed(2);

}


//======================================================
// Longest Time Gap
//======================================================

function getLongestGap() {

    if (sessionData.length < 2)
        return 0;

    let longest = 0;

    for (let i = 1; i < sessionData.length; i++) {

        const previous = parseDateTime(sessionData[i - 1]);

        const current = parseDateTime(sessionData[i]);

        const gap = current - previous;

        if (gap > longest)
            longest = gap;

    }

    return msToDuration(longest);

}


//======================================================
// Convert Record To Date Object
//======================================================

function parseDateTime(record) {

    const [day, month, year] = record.date.split("/");

    return new Date(

        year,
        month - 1,
        day,
        ...record.time.split(":").map(Number)

    );

}


//======================================================
// Milliseconds -> Duration
//======================================================

function msToDuration(ms) {

    const minutes = Math.floor(ms / 60000);

    const days = Math.floor(minutes / 1440);

    const hours = Math.floor((minutes % 1440) / 60);

    const mins = minutes % 60;

    return `${days}d ${hours}h ${mins}m`;

}


//======================================================
// Display Statistics (Future Side Panel)
//======================================================

function showStatistics() {

    const stats = buildStatistics();

    console.log("Statistics");

    console.table(stats);

}