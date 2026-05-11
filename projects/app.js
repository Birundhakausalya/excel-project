const express = require("express");
const fs = require("fs");
const ExcelJS = require("exceljs");
const path = require("path");

const app = express();

app.use(express.json());

const FILE = path.join(__dirname, "data.json");

// ============================
// CREATE FILE
// ============================

if (!fs.existsSync(FILE)) {
  fs.writeFileSync(FILE, JSON.stringify([]));
}

// ============================
// GET DATA
// ============================

function getData() {
  return JSON.parse(fs.readFileSync(FILE));
}

// ============================
// SAVE DATA
// ============================

function saveData(data) {
  fs.writeFileSync(FILE, JSON.stringify(data, null, 2));
}

// ============================
// HOME
// ============================

app.get("/", (req, res) => {
  res.send("Server Running");
});

// ============================
// GET DATA
// ============================

app.get("/data", (req, res) => {
  res.json(getData());
});

// ============================
// ADD DATA
// ============================

app.post("/add", (req, res) => {

  const {
    vhNo,
    model,
    driverName,
    date,
    location,
    km,
    travelTime,
    stopTime,
    remarks,
    trips
  } = req.body;

  // =========================
  // MULTIPLE TRIPS
  // =========================

  if (trips && Array.isArray(trips)) {

    const report = {
      id: Date.now(),
      vhNo,
      model,
      driverName,
      date,
      trips
    };

    saveData(report);

    return res.json({
      message: "Multiple Trips Added",
      data: report
    });

  }

  // =========================
  // SINGLE TRIP
  // =========================

  if (!location) {
    return res.status(400).json({
      error: "Location Required"
    });
  }

  const report = {
    id: Date.now(),
    vhNo,
    model,
    driverName,
    date: date || new Date().toLocaleDateString("en-GB"),

    trips: [
      {
        location,
        km,
        travelTime,
        stopTime,
        remarks
      }
    ]
  };

  saveData(report);

  res.json({
    message: "Single Trip Added",
    data: report
  });

});

// ============================
// UPDATE DATA
// ============================

app.put("/update/:id", (req, res) => {

  const report = getData();

  if (report.id != req.params.id) {
    return res.status(404).json({
      error: "Data Not Found"
    });
  }

  const updated = {
    ...report,
    ...req.body
  };

  saveData(updated);

  res.json({
    message: "Updated Successfully",
    data: updated
  });

});

// ============================
// DELETE DATA
// ============================

app.delete("/delete", (req, res) => {

  saveData([]);

  res.json({
    message: "Deleted Successfully"
  });

});

// ============================
// DOWNLOAD EXCEL
// ============================

app.get("/download", async (req, res) => {

  try {

    const report = getData();

    if (!report || !report.trips) {
      return res.send("No Data Available");
    }

    const trips = report.trips || [];

    const workbook = new ExcelJS.Workbook();

    const sheet = workbook.addWorksheet("Report", {
      pageSetup: {
        paperSize: 9,
        orientation: "landscape",
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1
      }
    });

    // ============================
    // COLUMN WIDTH
    // ============================

    sheet.columns = [
      { width: 45 },
      { width: 10 },
      { width: 24 },
      { width: 24 },
      { width: 32 }
    ];

    // ============================
    // REMOVE GRIDLINES
    // ============================

    sheet.views = [
      {
        showGridLines: false
      }
    ];

    // ============================
    // TOP HEADER
    // ============================

    // VH NUMBER

    sheet.mergeCells("A1:E1");

    sheet.getCell("A1").value =
      `VH. No: ${report.vhNo || ""}`;

    sheet.getCell("A1").font = {
      bold: true,
      size: 14
    };

    sheet.getCell("A1").alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    // MODEL

    sheet.mergeCells("A2:E2");

    sheet.getCell("A2").value =
      `Model: ${report.model || ""}`;

    sheet.getCell("A2").font = {
      bold: true,
      size: 13
    };

    sheet.getCell("A2").alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    // DRIVER NAME

    sheet.mergeCells("A3:E3");

    sheet.getCell("A3").value =
      `Driver Name : ${report.driverName || ""}`;

    sheet.getCell("A3").font = {
      bold: true,
      size: 13
    };

    sheet.getCell("A3").alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    // ============================
    // DATE ABOVE TABLE
    // ============================

    sheet.getCell("A5").value =
      report.date || "DATE";

    sheet.getCell("A5").font = {
      bold: true,
      size: 14
    };

    sheet.getCell("A5").alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    sheet.getCell("A5").border = {
      top: { style: "thin" },
      left: { style: "thin" },
      bottom: { style: "thin" },
      right: { style: "thin" }
    };

    sheet.getRow(5).height = 24;

    // ============================
    // SPACE BEFORE TABLE
    // ============================

    sheet.getRow(6).height = 5;

    // ============================
    // TABLE HEADER
    // ============================

    const headerRow = 7;

    const headers = [
      "Location",
      "KM",
      "TRAVEL TIME",
      "Location Stop Time",
      "Remarks"
    ];

    headers.forEach((head, index) => {

      const cell =
        sheet.getRow(headerRow).getCell(index + 1);

      cell.value = head;

      cell.font = {
        bold: true,
        size: 14,
        color: {
          argb: "FF0000AA"
        }
      };

      cell.alignment = {
        horizontal: "center",
        vertical: "middle",
        wrapText: true
      };

      // LOCATION YELLOW

      if (index === 0) {

        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: {
            argb: "FFFFFF00"
          }
        };

      }

      // BORDER

      cell.border = {
        top: { style: "thin" },
        left: { style: "thin" },
        bottom: { style: "thin" },
        right: { style: "thin" }
      };

    });

    sheet.getRow(headerRow).height = 32;

    // ============================
    // TABLE DATA
    // ============================

    let rowIndex = 8;

    trips.forEach((item) => {

      const row = sheet.getRow(rowIndex);

      row.getCell(1).value = item.location || "";
      row.getCell(2).value = item.km || "";
      row.getCell(3).value = item.travelTime || "";
      row.getCell(4).value = item.stopTime || "";
      row.getCell(5).value = item.remarks || "";

      row.eachCell((cell, colNumber) => {

        cell.alignment = {
          horizontal:
            colNumber === 1 ? "left" : "center",
          vertical: "middle",
          wrapText: true
        };

        cell.font = {
          size: 11
        };

        // REMARKS RED

        if (colNumber === 5) {

          cell.font = {
            size: 11,
            bold: true,
            color: {
              argb: "FFFF0000"
            }
          };

        }

        // BORDER

        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" }
        };

      });

      row.height = 24;

      rowIndex++;

    });

    // ============================
    // TRIP SUMMARY
    // ============================

    const summaryStart = rowIndex + 3;

    sheet.mergeCells(`C${summaryStart}:D${summaryStart}`);

    const summaryTitle =
      sheet.getCell(`C${summaryStart}`);

    summaryTitle.value = "TRIP SUMMARY";

    summaryTitle.font = {
      bold: true,
      size: 16,
      color: {
        argb: "FF0000AA"
      }
    };

    summaryTitle.alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    summaryTitle.border = {
      top: { style: "thin" },
      left: { style: "thin" },
      bottom: { style: "thin" },
      right: { style: "thin" }
    };

    // TOTAL KM

    const totalKM = trips.reduce((sum, item) => {
      return sum + Number(item.km || 0);
    }, 0);

    const summaryData = [
      ["Trip Starting Time", new Date().toLocaleString()],
      ["Trip Ending Time", new Date().toLocaleString()],
      ["Running KM", totalKM],
      ["Stopping Hours", ""],
      ["Loading details", ""],
      ["Toll Expenses", ""],
      ["Mileage STD / ACT", ""],
      ["Remarks", ""]
    ];

    let sRow = summaryStart + 1;

    summaryData.forEach((item) => {

      const row = sheet.getRow(sRow);

      row.getCell(3).value = item[0];
      row.getCell(4).value = item[1];

      row.getCell(3).alignment = {
        horizontal: "left",
        vertical: "middle"
      };

      row.getCell(4).alignment = {
        horizontal: "left",
        vertical: "middle"
      };

      row.getCell(3).font = {
        size: 11
      };

      row.getCell(4).font = {
        size: 11
      };

      for (let i = 3; i <= 4; i++) {

        row.getCell(i).border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" }
        };

      }

      sRow++;

    });

    // ============================
    // SAVE FILE
    // ============================

    const filePath =
      path.join(__dirname, "report.xlsx");

    await workbook.xlsx.writeFile(filePath);

    res.download(filePath);

  } catch (err) {

    console.log(err);

    res.status(500).send("Excel Error");

  }

});

// ============================
// INVALID ROUTE
// ============================

app.use((req, res) => {
  res.status(404).send("Route Not Found");
});

// ============================
// SERVER
// ============================

app.listen(5000, () => {

  console.log(
    "Server Running -> http://localhost:5000"
  );

});