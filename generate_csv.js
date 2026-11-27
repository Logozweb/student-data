const fs = require('fs');
const path = require('path');

// We can build a clean CSV or an XML-based Excel (.xlsx) using simple node script
const data = [
    [1, "ABANG DESIRE OTIE", "FEMALE"],
    [2, "ABANG DENIS FAVOUR OFRE", "MALE"],
    [3, "ABAH HONEST DAVID", "MALE"],
    [4, "ACHUA TOUCH NOT KENWA", "MALE"],
    [5, "APIE WISDOM KONO", "MALE"],
    [6, "ASSI SUCCESS KENWA", "MALE"],
    [7, "AWA GEORGE MBA", "MALE"],
    [8, "AKAN LOVEITH OKWOBE", "FEMALE"],
    [9, "ABUA PAULINA ANYION", "FEMALE"],
    [10, "EDOR GODSTIME AWA", "MALE"],
    [11, "EDOR RICHES OTUWE OCHI", "MALE"],
    [12, "EWA MICHEAL KONO", "MALE"],
    [13, "EWA PROSPER AJA", "MALE"],
    [14, "EWA HONEST KONO", "FEMALE"],
    [15, "EWA CHRISTABEL OYIBE", "FEMALE"],
    [16, "EDOR EMMANUEL KONO", "MALE"],
    [17, "EWA GOODNEWS UFEH", "FEMALE"],
    [18, "IFIJIKA PATRICK IKECHUKWU", "MALE"],
    [19, "KAKWA BENEDICT OTUWE OCHI", "MALE"],
    [20, "KEKONG GOODNEWS OTU OCHI", "MALE"],
    [21, "KEKONG BRIDGET AKWON", "FEMALE"],
    [22, "KEKONG PRECIOUS NJURE", "FEMALE"],
    [23, "KEKONG POSSIBLE O.", "FEMALE"],
    [24, "DONATUS HOPE ONI", "MALE"],
    [25, "MKOPE MARVELOUS OCHI", "MALE"],
    [26, "NCHA SUCCESS O.", "MALE"],
    [27, "NKU GREATNESS OKIBE", "FEMALE"],
    [28, "NKU MIRABEL OKIBE", "FEMALE"],
    [29, "NWOKORO KINGSLEY N.", "MALE"],
    [30, "OBI ABRAHAM KENWA", "MALE"]
];

let csv = "S/N,NAMES,SEX\n";
data.forEach(row => {
    csv += `"${row[0]}","${row[1]}","${row[2]}"\n`;
});

fs.writeFileSync("c:\\Users\\Paul Adisa\\Downloads\\Excel\\PRIMARY_2A_Students.csv", csv, 'utf8');
console.log("CSV written successfully.");
