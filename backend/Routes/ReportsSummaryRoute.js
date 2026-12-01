const express = require("express");
const mrModel = require("../Models/MrModel");

const router = express.Router();

const emptyCounts = () => ({
  totalCount: 0,
  pendingCount: 0,
  approvedCount: 0,
  rejectedCount: 0,
});

const addStatusCount = (target, status, count) => {
  target.totalCount += count;
  if (status === "Pending") target.pendingCount += count;
  else if (status === "Approved") target.approvedCount += count;
  else if (status === "Rejected") target.rejectedCount += count;
};

router.get("/reports-summary/:id", async (req, res) => {
  try {
    const { from, to, search = "" } = req.query;
    const cutoff = new Date(2026, 8, 1);
    const searchText = String(search).trim();
    const regexSpecial = new Set([".", "*", "+", "?", "^", "$", "(", ")", "[", "]", "{", "}", "|", "\\"]);\n    const escaped = Array.from(searchText, (char) => regexSpecial.has(char) ? "\\" + char : char).join("");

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
          _creationDate: {
            $dateFromString: {
              dateString: "$MRUploadedData.DateOfCreation",
              format: "%d-%m-%Y",
              onError: null,
            },
          },
          _brandCount: {
            $switch: {
              branches: [
                {
                  case: { $gt: ["$MRUploadedData.NumberOfBrands", 0] },
                  then: "$MRUploadedData.NumberOfBrands",
                },
                {
                  case: {
                    $gt: [
                      { $size: { $ifNull: ["$MRUploadedData.SelectedBrands", []] } },
                      0,
                    ],
                  },
                  then: { $size: "$MRUploadedData.SelectedBrands" },
                },
              ],
              default: {
                $cond: [
                  {
                    $and: [
                      { $ne: ["$MRUploadedData.BrandName", null] },
                      { $ne: ["$MRUploadedData.BrandName", ""] },
                    ],
                  },
                  {
                    $size: {
                      $filter: {
                        input: { $split: ["$MRUploadedData.BrandName", ","] },
                        as: "brand",
                        cond: { $ne: [{ $trim: { input: "$$brand" } }, ""] },
                      },
                    },
                  },
                  1,
                ],
              },
            },
          },
          _brands: {
            $cond: [
              { $gt: [{ $size: { $ifNull: ["$MRUploadedData.SelectedBrands", []] } }, 0] },
              { $map: { input: "$MRUploadedData.SelectedBrands", as: "brand", in: "$$brand.brandName" } },
              {
                $cond: [
                  {
                    $and: [
                      { $ne: ["$MRUploadedData.BrandName", null] },
                      { $ne: ["$MRUploadedData.BrandName", ""] },
                    ],
                  },
                  {
                    $map: {
                      input: { $split: ["$MRUploadedData.BrandName", ","] },
                      as: "brand",
                      in: { $trim: { input: "$$brand" } },
                    },
                  },
                  ["Unknown"],
                ],
              },
            ],
          },
        },
      },
      { $match: { _uploadDate: { $gte: cutoff } } },
    ];

    if (from || to) {
      const range = {};
      if (from) range.$gte = new Date(from + "T00:00:00");
      if (to) range.$lte = new Date(to + "T23:59:59.999");
      pipeline.push({ $match: { _creationDate: range } });
    }

    if (searchText) {
      pipeline.push({
        $match: {
          $or: [
            { MRID: { $regex: escaped, $options: "i" } },
            { USERNAME: { $regex: escaped, $options: "i" } },
            { HQ: { $regex: escaped, $options: "i" } },
            { REGION: { $regex: escaped, $options: "i" } },
            { ZONE: { $regex: escaped, $options: "i" } },
            { TEAMNAME: { $regex: escaped, $options: "i" } },
            { "MRUploadedData.DoctorName": { $regex: escaped, $options: "i" } },
            { "MRUploadedData.BrandName": { $regex: escaped, $options: "i" } },
            { "MRUploadedData.Speciality": { $regex: escaped, $options: "i" } },
          ],
        },
      });
    }

    pipeline.push({
      $facet: {
        categories: [
          {
            $addFields: {
              _category: {
                $switch: {
                  branches: [
                    { case: { $gte: ["$_brandCount", 3] }, then: "3B" },
                    { case: { $eq: ["$_brandCount", 2] }, then: "2B" },
                  ],
                  default: "1B",
                },
              },
            },
          },
          { $group: { _id: { category: "$_category", status: "$MRUploadedData.Status" }, count: { $sum: 1 } } },
        ],
        brands: [
          { $unwind: "$_brands" },
          { $match: { _brands: { $ne: "" } } },
          { $group: { _id: { brand: "$_brands", status: "$MRUploadedData.Status" }, count: { $sum: 1 } } },
        ],
      },
    });

    const [aggregateResult = { categories: [], brands: [] }] = await mrModel.aggregate(pipeline);
    const categoryCounts = { "1B": emptyCounts(), "2B": emptyCounts(), "3B": emptyCounts(), Total: emptyCounts() };
    const brandWiseCounts = {};

    for (const row of aggregateResult.categories || []) {
      const { category, status } = row._id;
      addStatusCount(categoryCounts[category], status, row.count);
      addStatusCount(categoryCounts.Total, status, row.count);
    }

    for (const row of aggregateResult.brands || []) {
      const { brand, status } = row._id;
      if (!brandWiseCounts[brand]) brandWiseCounts[brand] = emptyCounts();
      addStatusCount(brandWiseCounts[brand], status, row.count);
    }

    return res.json({ brandCountCategoryCounts: categoryCounts, brandWiseCounts });
  } catch (error) {
    console.error("Reports summary endpoint failed:", error);
    return res.status(500).json({ message: "Unable to calculate Reports summary" });
  }
});

module.exports = router;
