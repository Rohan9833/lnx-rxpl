
const mongoose = require("mongoose");
const ExcelJS = require("exceljs");
const path = require("path");
require("dotenv").config();

const Mr = require("./Models/MrModel");

const OUTPUT_FILE = path.join(
  __dirname,
  "Prescription_Report.xlsx"
);

// ==================================================
// CONFIG
// ==================================================

const IMAGE_BASE_URL =
  "https://rxpllnx.digilateral.com/uploads";

const BRAND_COLUMNS = [
  "Vysov",
  "Triexer",
  "RDL",
  "Re-xite Forte",
  "Metis G",
  "Tordura",
];

// ==================================================
// DATE HELPERS
// ==================================================

function parseDateParts(dateString) {
  if (!dateString) {
    return null;
  }

  const value = String(dateString).trim();
  const parts = value.split("-");

  if (parts.length !== 3) {
    return null;
  }

  const day = Number(parts[0]);
  const month = Number(parts[1]);
  const year = Number(parts[2]);

  if (
    !Number.isInteger(day) ||
    !Number.isInteger(month) ||
    !Number.isInteger(year)
  ) {
    return null;
  }

  if (
    day < 1 ||
    day > 31 ||
    month < 1 ||
    month > 12
  ) {
    return null;
  }

  return { day, month, year };
}

// ==================================================
// DATE FILTER
// 17 November 2026 to 21 November 2026 (inclusive)
// Expected format: DD-MM-YYYY
// ==================================================

function isNovember17To21_2026(dateString) {
  const date = parseDateParts(dateString);

  if (!date) {
    return false;
  }

  return (
    date.year === 2026 &&
    date.month === 11 &&
    date.day >= 17 &&
    date.day <= 21
  );
}

// ==================================================
// MONTH LABEL
// ==================================================

function getMonthLabel(dateString) {
  const date = parseDateParts(dateString);

  if (!date || date.year !== 2026) {
    return "";
  }

  const months = {
    9: "Sep-26",
    10: "Oct-26",
    11: "Nov-26",
  };

  return months[date.month] || "";
}

// ==================================================
// BRAND NAME NORMALIZATION
// ==================================================

function normalizeBrandName(value) {
  if (
    value === undefined ||
    value === null
  ) {
    return "";
  }

  return String(value)
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

// ==================================================
// SELECTED BRANDS
// ==================================================

function getSelectedBrands(upload) {
  if (!Array.isArray(upload?.SelectedBrands)) {
    return [];
  }

  return upload.SelectedBrands;
}

// ==================================================
// BRAND VALUE
// ==================================================

function getBrandValue(upload, targetBrand) {
  const selectedBrands = getSelectedBrands(upload);
  const target = normalizeBrandName(targetBrand);

  const selected = selectedBrands.find((brand) => {
    if (!brand) {
      return false;
    }

    return (
      normalizeBrandName(brand.brandName) === target
    );
  });

  if (!selected) {
    return "-";
  }

  if (
    selected.points !== undefined &&
    selected.points !== null &&
    selected.points !== ""
  ) {
    return selected.points;
  }

  return 1;
}

// ==================================================
// NUMBER OF BRANDS
// ==================================================

function getBrandCountValues(upload) {
  const rawValue = upload?.NumberOfBrands;

  const numberOfBrands =
    rawValue === null ||
    rawValue === undefined ||
    rawValue === ""
      ? null
      : Number(rawValue);

  const validNumberOfBrands =
    Number.isFinite(numberOfBrands) &&
    Number.isInteger(numberOfBrands) &&
    numberOfBrands >= 1 &&
    numberOfBrands <= 3
      ? numberOfBrands
      : null;

  return {
    oneB:
      validNumberOfBrands === 1
        ? 1
        : "-",

    twoB:
      validNumberOfBrands === 2
        ? 1
        : "-",

    threeB:
      validNumberOfBrands === 3
        ? 1
        : "-",
  };
}

// ==================================================
// TOTAL
// ==================================================

function getTotal(upload) {
  const rawValue = upload?.NumberOfBrands;

  const numberOfBrands =
    rawValue === null ||
    rawValue === undefined ||
    rawValue === ""
      ? null
      : Number(rawValue);

  if (
    Number.isFinite(numberOfBrands) &&
    numberOfBrands >= 0
  ) {
    return numberOfBrands;
  }

  const selectedBrands = getSelectedBrands(upload);

  if (selectedBrands.length > 0) {
    return selectedBrands.length;
  }

  return 0;
}

// ==================================================
// IMAGE URL
// ==================================================

function getImageUrl(filename) {
  if (
    filename === undefined ||
    filename === null ||
    String(filename).trim() === ""
  ) {
    return "";
  }

  return `${IMAGE_BASE_URL}/${encodeURIComponent(
    String(filename).trim()
  )}`;
}

// ==================================================
// MAIN
// ==================================================

async function generatePrescriptionExcel() {
  try {
    console.log(
      "========================================"
    );

    console.log("Prescription Excel Generator");

    console.log(
      "========================================"
    );

    console.log("");

    console.log("Date filter:");
    console.log("17 November 2026 to 21 November 2026");

    console.log("");

    // ==================================================
    // MONGODB
    // ==================================================

    if (!process.env.MONGO_URL) {
      throw new Error(
        "MONGO_URL is not defined in .env"
      );
    }

    console.log("Connecting to MongoDB...");

    await mongoose.connect(
      process.env.MONGO_URL
    );

    console.log("✅ MongoDB connected");

    console.log("");

    // ==================================================
    // FETCH COMPLETE MONGODB DOCUMENTS
    // ==================================================

    console.log("Fetching complete MR data...");

    const allMRs = await Mr.find({}).lean();

    console.log(
      `✅ Found ${allMRs.length} MR documents`
    );

    console.log("");

    // ==================================================
    // CREATE WORKBOOK
    // ==================================================

    const workbook = new ExcelJS.Workbook();

    workbook.creator = "RxplBackend";
    workbook.created = new Date();
    workbook.modified = new Date();

    // ==================================================
    // PRESCRIPTION SHEET
    // ==================================================

    const worksheet =
      workbook.addWorksheet("Prescriptions");

    // ==================================================
    // EXACT EXCEL COLUMNS
    // ==================================================

    worksheet.columns = [
      {
        header: "MRID",
        key: "mrid",
        width: 18,
      },
      {
        header: "MRName",
        key: "mrName",
        width: 25,
      },
      {
        header: "HQ",
        key: "hq",
        width: 22,
      },
      {
        header: "Region",
        key: "region",
        width: 18,
      },
      {
        header: "Zone",
        key: "zone",
        width: 15,
      },
      {
        header: "Current_Team",
        key: "currentTeam",
        width: 25,
      },
      {
        header: "DrName",
        key: "drName",
        width: 30,
      },
      {
        header: "Speciality",
        key: "speciality",
        width: 25,
      },
      {
        header: "1B",
        key: "oneB",
        width: 10,
      },
      {
        header: "2B",
        key: "twoB",
        width: 10,
      },
      {
        header: "3B",
        key: "threeB",
        width: 10,
      },
      {
        header: "Vysov",
        key: "vysov",
        width: 15,
      },
      {
        header: "Triexer",
        key: "triexer",
        width: 15,
      },
      {
        header: "RDL",
        key: "rdl",
        width: 15,
      },
      {
        header: "Re-xite Forte",
        key: "reXiteForte",
        width: 18,
      },
      {
        header: "Metis G",
        key: "metisG",
        width: 15,
      },
      {
        header: "Tordura",
        key: "tordura",
        width: 15,
      },
      {
        header: "Month",
        key: "month",
        width: 12,
      },
      {
        header: "NoRxns",
        key: "noRxns",
        width: 12,
      },
      {
        header: "RxnDuration",
        key: "rxnDuration",
        width: 18,
      },
      {
        header: "Total",
        key: "total",
        width: 12,
      },
      {
        header: "Status",
        key: "status",
        width: 15,
      },
      {
        header: "DateOfUpload",
        key: "dateOfUpload",
        width: 18,
      },
      {
        header: "PrescriptionImage",
        key: "prescriptionImage",
        width: 20,
      },
    ];

    // ==================================================
    // HEADER STYLE
    // ==================================================

    const headerRow = worksheet.getRow(1);

    headerRow.height = 30;

    headerRow.eachCell((cell) => {
      cell.font = {
        bold: true,
        size: 11,
      };

      cell.alignment = {
        vertical: "middle",
        horizontal: "center",
        wrapText: true,
      };

      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: {
          argb: "D9EAF7",
        },
      };

      cell.border = {
        top: {
          style: "thin",
        },
        bottom: {
          style: "thin",
        },
        left: {
          style: "thin",
        },
        right: {
          style: "thin",
        },
      };
    });

    // ==================================================
    // COUNTERS
    // ==================================================

    let totalPrescriptions = 0;
    let dateRangeCount = 0;
    let imagesLinked = 0;
    let imagesMissing = 0;
    let skippedInvalidDates = 0;
    let invalidBrandCountRecords = 0;

    // ==================================================
    // PROCESS MRs
    // ==================================================

    for (const mr of allMRs) {
      const uploads =
        Array.isArray(mr.MRUploadedData)
          ? mr.MRUploadedData
          : [];

      if (uploads.length === 0) {
        continue;
      }

      console.log(
        `Processing ${mr.MRID} - ${
          mr.USERNAME || "No Name"
        } - ${uploads.length} uploads`
      );

      // ==================================================
      // PROCESS UPLOADS
      // ==================================================

      for (const upload of uploads) {
        const dateOfUpload =
          upload?.DateOfUpload || "";

        // ==================================================
        // DATE FILTER
        // ==================================================

        if (
          !isNovember17To21_2026(dateOfUpload)
        ) {
          if (dateOfUpload) {
            skippedInvalidDates++;
          }

          continue;
        }

        totalPrescriptions++;

        // ==================================================
        // MONTH
        // ==================================================

        const month = getMonthLabel(dateOfUpload);

        dateRangeCount++;

        // ==================================================
        // BRAND COUNT
        // ==================================================

        const rawBrandCount =
          upload?.NumberOfBrands;

        const numericBrandCount =
          rawBrandCount === null ||
          rawBrandCount === undefined ||
          rawBrandCount === ""
            ? null
            : Number(rawBrandCount);

        if (
          numericBrandCount === null ||
          !Number.isFinite(numericBrandCount)
        ) {
          invalidBrandCountRecords++;
        }

        const {
          oneB,
          twoB,
          threeB,
        } = getBrandCountValues(upload);

        // ==================================================
        // PRODUCT VALUES
        // ==================================================

        const vysov =
          getBrandValue(upload, "Vysov");

        const triexer =
          getBrandValue(upload, "Triexer");

        const rdl =
          getBrandValue(upload, "RDL");

        const reXiteForte =
          getBrandValue(upload, "Re-xite Forte");

        const metisG =
          getBrandValue(upload, "Metis G");

        const tordura =
          getBrandValue(upload, "Tordura");

        // ==================================================
        // TOTAL
        // ==================================================

        const total = getTotal(upload);

        // ==================================================
        // IMAGE
        // ==================================================

        const imageFilename =
          upload?.PrescriptionImage || "";

        const imageUrl =
          getImageUrl(imageFilename);

        if (imageUrl) {
          imagesLinked++;
        } else {
          imagesMissing++;
        }

        // ==================================================
        // ADD ROW
        // ==================================================

        const row = worksheet.addRow({
          mrid: mr.MRID || "",

          mrName:
            mr.USERNAME || "",

          hq:
            mr.HQ || "",

          region:
            mr.REGION || "",

          zone:
            mr.ZONE || "",

          currentTeam:
            mr.TEAMNAME || "",

          drName:
            upload?.DrName || "",

          speciality:
            upload?.Specility || "",

          oneB,
          twoB,
          threeB,

          vysov,
          triexer,
          rdl,
          reXiteForte,
          metisG,
          tordura,

          month,

          noRxns:
            upload?.NoRxns || "",

          rxnDuration:
            upload?.RxnDuration || "",

          total,

          status:
            upload?.Status || "",

          dateOfUpload,

          prescriptionImage: "",
        });

        // ==================================================
        // CLICKABLE DOWNLOAD LINK
        // ==================================================

        const imageCell =
          row.getCell("prescriptionImage");

        if (imageUrl) {
          imageCell.value = {
            text: "Download",
            hyperlink: imageUrl,
          };

          imageCell.font = {
            color: {
              argb: "0563C1",
            },
            underline: true,
          };

          imageCell.alignment = {
            vertical: "middle",
            horizontal: "center",
          };
        } else {
          imageCell.value = "No image";

          imageCell.alignment = {
            vertical: "middle",
            horizontal: "center",
          };
        }

        // ==================================================
        // ROW STYLE
        // ==================================================

        row.eachCell((cell) => {
          cell.alignment = {
            vertical: "middle",
            wrapText: true,
          };

          cell.border = {
            top: {
              style: "thin",
            },
            bottom: {
              style: "thin",
            },
            left: {
              style: "thin",
            },
            right: {
              style: "thin",
            },
          };
        });

        // No embedded images.
        row.height = 22;

        // Progress
        if (totalPrescriptions % 500 === 0) {
          console.log(
            `Processed ${totalPrescriptions} prescriptions...`
          );
        }
      }
    }

    // ==================================================
    // FREEZE HEADER
    // ==================================================

    worksheet.views = [
      {
        state: "frozen",
        ySplit: 1,
      },
    ];

    // ==================================================
    // FILTER
    // ==================================================

    if (worksheet.rowCount > 1) {
      worksheet.autoFilter = {
        from: "A1",
        to: `X${worksheet.rowCount}`,
      };
    }

    // ==================================================
    // SUMMARY SHEET
    // ==================================================

    const summary =
      workbook.addWorksheet("Summary");

    summary.columns = [
      {
        header: "Metric",
        key: "metric",
        width: 45,
      },
      {
        header: "Value",
        key: "value",
        width: 25,
      },
    ];

    summary.addRow({
      metric: "Total MR Documents",
      value: allMRs.length,
    });

    summary.addRow({
      metric:
        "17-21 November 2026 Prescriptions",
      value: dateRangeCount,
    });

    summary.addRow({
      metric: "Total Prescriptions",
      value: totalPrescriptions,
    });

    summary.addRow({
      metric: "Images Linked",
      value: imagesLinked,
    });

    summary.addRow({
      metric: "Images Missing",
      value: imagesMissing,
    });

    summary.addRow({
      metric:
        "Records With Invalid/Missing NumberOfBrands",
      value: invalidBrandCountRecords,
    });

    summary.addRow({
      metric:
        "Uploads Skipped Due To Date Filter",
      value: skippedInvalidDates,
    });

    // ==================================================
    // SUMMARY STYLE
    // ==================================================

    summary.eachRow(
      (row, rowNumber) => {
        row.eachCell((cell) => {
          cell.border = {
            top: {
              style: "thin",
            },
            bottom: {
              style: "thin",
            },
            left: {
              style: "thin",
            },
            right: {
              style: "thin",
            },
          };

          cell.alignment = {
            vertical: "middle",
            wrapText: true,
          };
        });

        if (rowNumber === 1) {
          row.eachCell((cell) => {
            cell.font = {
              bold: true,
            };

            cell.alignment = {
              vertical: "middle",
              horizontal: "center",
            };
          });
        }
      }
    );

    // ==================================================
    // SAVE EXCEL
    // ==================================================

    console.log("");

    console.log(
      "========================================"
    );

    console.log("Saving Excel...");

    console.log(
      "========================================"
    );

    await workbook.xlsx.writeFile(OUTPUT_FILE);

    // ==================================================
    // FINAL LOGS
    // ==================================================

    console.log("");

    console.log(
      "========================================"
    );

    console.log("✅ EXCEL GENERATED SUCCESSFULLY");

    console.log(
      "========================================"
    );

    console.log(`File: ${OUTPUT_FILE}`);

    console.log(`Total MRs: ${allMRs.length}`);

    console.log(
      `17-21 November 2026: ${dateRangeCount}`
    );

    console.log(
      `Total prescriptions: ${totalPrescriptions}`
    );

    console.log(`Images linked: ${imagesLinked}`);

    console.log(`Images missing: ${imagesMissing}`);

    console.log(
      `Invalid/Missing NumberOfBrands: ${invalidBrandCountRecords}`
    );

    console.log(
      `Skipped uploads: ${skippedInvalidDates}`
    );

    console.log(
      "========================================"
    );
  } catch (error) {
    console.error("");

    console.error(
      "❌ ERROR GENERATING EXCEL"
    );

    console.error(error);

    console.error("");
  } finally {
    try {
      await mongoose.disconnect();

      console.log("MongoDB connection closed");
    } catch (disconnectError) {
      console.error(
        "Error closing MongoDB connection:",
        disconnectError
      );
    }
  }
}

// ==================================================
// RUN
// ==================================================

generatePrescriptionExcel();

