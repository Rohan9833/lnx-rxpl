const express = require("express");
const mrModel = require("../Models/MrModel");
const AdminModel = require("../Models/AdminModel");

const router = express.Router();

const ACCESS_START = new Date(2026, 8, 1);

const parseMonthRange = (monthValue) => {
  if (!monthValue) return null;
  const [monthName, yearText] = String(monthValue).split("-");
  const monthIndex = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"].indexOf(monthName);
  const year = Number(`20${yearText}`);
  if (monthIndex < 0 || !Number.isFinite(year)) return null;
  return { start: new Date(year, monthIndex, 1), end: new Date(year, monthIndex + 1, 1) };
};

router.get("/reports-export/:id", async (req, res) => {
  try {
    const admin = await AdminModel.findById(req.params.id).select("_id");
    if (!admin) return res.status(404).json({ message: "Admin not found" });

    const monthRange = parseMonthRange(req.query.month);
    const pipeline = [
      { $unwind: "$MRUploadedData" },
      {
        $addFields: {
          _uploadDate: {
            $dateFromString: {
              dateString: "$MRUploadedData.DateOfUpload",
              format: "%d-%m-%Y",
              onError: null,
            },
          },
        },
      },
      { $match: { _uploadDate: { $gte: ACCESS_START } } },
      ...(monthRange ? [{ $match: { _uploadDate: { $gte: monthRange.start, $lt: monthRange.end } } }] : []),
      { $sort: { _uploadDate: -1, "MRUploadedData._id": -1 } },
      {
        $replaceRoot: {
          newRoot: {
            $mergeObjects: [
              "$MRUploadedData",
              {
                MRID: "$MRID",
                USERNAME: "$USERNAME",
                HQ: "$HQ",
                REGION: "$REGION",
                ZONE: "$ZONE",
                TEAMNAME: "$TEAMNAME",
                TeamName: "$TEAMNAME",
              },
            ],
          },
        },
      },
    ];

    const rows = await mrModel.aggregate(pipeline).allowDiskUse(true);
    return res.status(200).json({ success: true, totalRecords: rows.length, data: rows });
  } catch (error) {
    console.error("Reports export endpoint failed:", error);
    return res.status(500).json({ message: "Unable to fetch report export data" });
  }
});

module.exports = router;
