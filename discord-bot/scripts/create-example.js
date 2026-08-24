const XLSX = require("xlsx");
const path = require("node:path");

const workbook = XLSX.utils.book_new();
const sheet = XLSX.utils.json_to_sheet([{
  "ID / Number": "EXAMPLE-001",
  Address: "12 Example Street",
  City: "Casablanca",
  "Postal Code": "20000",
  "Full Name": "Example Person",
  Title: "Example Title",
  "Phone Number": "+212 500 000 000",
  Email: "example@example.com",
  "Notes / Comments": "Replace this row with your own data",
}]);
XLSX.utils.book_append_sheet(workbook, sheet, "Records");
XLSX.writeFile(workbook, path.resolve(__dirname, "..", "data.xlsx"));
console.log("Created data.xlsx");