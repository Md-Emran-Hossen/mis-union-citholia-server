const express = require("express");
const cors = require("cors");
require("dotenv").config();
const helmet = require("helmet");
const { MongoClient, ServerApiVersion, ObjectId } = require('mongodb');
const XLSX = require("xlsx");
const multer = require("multer");

const app = express();

// app.use(cors({
//   origin: "http://localhost:5173"
// }));

// app.use(express.json());

app.use(
  helmet.contentSecurityPolicy({
    directives: {
      defaultSrc: ["'self'"],
      connectSrc: [
        "'self'",
        "http://localhost:5000",
        "https://my-portfolio-api.vercel.app"
      ],
    },
  })
);


app.get("/.well-known/appspecific/com.chrome.devtools.json", (req, res) => {
  res.json({});
});


const port = process.env.PORT || 5000;

app.use(cors());
app.use(express.json());



// const uri = `mongodb+srv://${process.env.DB_USER}:${process.env.DB_SECRET}@cluster0.ikm2v.mongodb.net/?retryWrites=true&w=majority&appName=Cluster0`; 

const uri = `mongodb://${process.env.DB_USER}:${process.env.DB_SECRET}@ac-bzwfexh-shard-00-00.gibb1ld.mongodb.net:27017,ac-bzwfexh-shard-00-01.gibb1ld.mongodb.net:27017,ac-bzwfexh-shard-00-02.gibb1ld.mongodb.net:27017/?ssl=true&replicaSet=atlas-2t946t-shard-0&authSource=admin`;

/*
    import { MongoClient } from 'mongodb';
    const client = new MongoClient("mongodb://<db_username>:<db_password>@ac-bzwfexh-shard-00-00.gibb1ld.mongodb.net:27017,ac-bzwfexh-shard-00-01.gibb1ld.mongodb.net:27017,ac-bzwfexh-shard-00-02.gibb1ld.mongodb.net:27017/?ssl=true&replicaSet=atlas-2t946t-shard-0&authSource=admin");
    export async function connectToMongoDB() {
      try {
        await client.connect();
        console.log("You successfully connected to MongoDB!");
        return client;
      } catch (err) {
        console.dir(err);
      }
    }
    // Call this only when your application terminates
    export async function disconnectFromMongoDB() {
      await client.close();
}
*/

// db_name: mis_union_citholia_db
// db_pass: 3zhKFGbkyo6KQyEF

// console.log("DB USER:", process.env.DB_USER);
// console.log("DB PASS:", process.env.DB_SECRET);
// console.log("DB URI VALUE:", uri);

// Create a MongoClient with a MongoClientOptions object to set the Stable API version
const client = new MongoClient(uri, {
  serverApi: {
    version: ServerApiVersion.v1,
    strict: true,
    deprecationErrors: true,
  }
});


async function run() {
  try {
    // Connect the client to the server	(optional starting in v4.7)

    // Comment out before vercel hosting.
    await client.connect();

    // Send a ping to confirm a successful connection
    const userCollection = client.db("db_mis_union_citholia").collection("users");
    const benefitCollection = client.db("db_mis_union_citholia").collection("benefits");
    const projectCollection = client.db("db_mis_union_citholia").collection("projects");
    const beneficiariesCollection = client.db("db_mis_union_citholia").collection("beneficiaries");
    const fiscalyearCollection = client.db("db_mis_union_citholia").collection("fiscalyears");
    const projecttypeCollection = client.db("db_mis_union_citholia").collection("projecttypes");
    const yearsCollection = client.db("db_mis_union_citholia").collection("years");
    const monthsCollection = client.db("db_mis_union_citholia").collection("months");
    const monthlyIncomeCollection = client.db("db_mis_union_citholia").collection("monthlyIncome");
    const monthlyExpenseCollection = client.db("db_mis_union_citholia").collection("monthlyExpense");
    const cashbookCollection = client.db("db_mis_union_citholia").collection("cashbook");

    // const movieCollection = client.db("sample_mflix").collection("movies");

    // Multer Configuration
    const storage = multer.memoryStorage();

    const upload = multer({
      storage,
      limits: {
        fileSize: 10 * 1024 * 1024
      },
      fileFilter: (req, file, cb) => {
        const allowed = /\.(xlsx|xls)$/i.test(file.originalname);

        if (allowed) {
          cb(null, true);
        } else {
          cb(new Error("Only Excel files are allowed"));
        }
      }
    });

    // Upload Excel with Benefit ID and Name
    app.post(
      "/upload-beneficiary-excel",
      upload.single("excelFile"),
      async (req, res) => {
        try {
          const { benefitsId, fiscalYearId } = req.body;

          if (!fiscalYearId || !ObjectId.isValid(fiscalYearId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Fiscal Year ID"
            });
          }

          if (!benefitsId || !ObjectId.isValid(benefitsId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Benefit ID"
            });
          }

          if (!req.file) {
            return res.status(400).send({
              success: false,
              message: "Please select an Excel file"
            });
          }


          // Find Selected Fiscal Year
          const fiscalyear = await fiscalyearCollection.findOne({
            _id: new ObjectId(fiscalYearId)
          });

          if (!fiscalyear) {
            return res.status(404).send({
              success: false,
              message: "Fiscal Year not found"
            });
          }


          // Find Selected Benefit
          const benefit = await benefitCollection.findOne({
            _id: new ObjectId(benefitsId)
          });

          if (!benefit) {
            return res.status(404).send({
              success: false,
              message: "Benefit not found"
            });
          }

          // Read Excel File
          const workbook = XLSX.read(req.file.buffer, {
            type: "buffer"
          });

          const worksheet = workbook.Sheets[workbook.SheetNames[0]];

          const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: "",
            // raw: false
            blankrows: false
          });

          if (rows.length === 0) {
            return res.status(400).send({
              success: false,
              message: "Excel file is empty"
            });
          }

          // Remove Empty Columns
          const filteredData = rows.map((item) => {
            return Object.fromEntries(
              Object.entries(item).filter(([key]) => {
                return !key.startsWith("__EMPTY");
              })
            );
          });

          // Add Benefit ID and Name to Every Row
          const documents = filteredData.map((row) => ({
            ...row,
            fiscalYearId: fiscalyear._id,
            fiscalYear: fiscalyear.fiscalYear,
            benefitsId: benefit._id,
            benefitsName: benefit.benefitsName,
            createdAt: new Date()
          }));

          // Insert MongoDB
          const result = await beneficiariesCollection
            .insertMany(documents);

          res.status(201).send({
            success: true,
            message: "Beneficiaries uploaded successfully",
            insertedCount: result.insertedCount
          });

        } catch (error) {
          console.error(error);

          res.status(500).send({
            success: false,
            message: error.message
          });
        }
      }
    );

    // Get beneficiaries Data with Pagination
    app.get("/beneficiaries-data", async (req, res) => {
      try {
        const page = parseInt(req.query.page) || 1;
        const limit = parseInt(req.query.limit) || 10;

        const skip = (page - 1) * limit;

        const totalBeneficiaries =
          await beneficiariesCollection.countDocuments();

        const result = await beneficiariesCollection
          .find({})
          .sort({ createdAt: 1 })  // -1 for descending order; 1 for assending order
          .skip(skip)
          .limit(limit)
          .toArray();

        res.send({
          beneficiaries: result,
          totalBeneficiaries,
          totalPages: Math.ceil(totalBeneficiaries / limit),
          currentPage: page,
        });
      } catch (error) {
        res.status(500).send({
          message: error.message,
        });
      }
    });

    app.get("/filter-beneficiaries-data", async (req, res) => {
      try {
        const {
          page = 1,
          limit = 10,
          fiscalYearId,
          benefitsId,
          identificationNumber,
          mobileNo,
        } = req.query;

        const currentPage = Math.max(
          1,
          parseInt(page, 10) || 1
        );

        const pageLimit = Math.min(
          100,
          Math.max(1, parseInt(limit, 10) || 10)
        );

        const skip = (currentPage - 1) * pageLimit;

        const query = {};

        // Fiscal Year Filter
        if (fiscalYearId) {
          if (!ObjectId.isValid(fiscalYearId)) {
            return res.status(400).send({
              message: "Invalid fiscal year ID",
            });
          }

          query.fiscalYearId = new ObjectId(
            fiscalYearId
          );
        }

        // Benefits Filter
        if (benefitsId) {
          if (!ObjectId.isValid(benefitsId)) {
            return res.status(400).send({
              message: "Invalid benefits ID",
            });
          }

          query.benefitsId = new ObjectId(
            benefitsId
          );
        }

        // Identification Number Filter
        if (identificationNumber) {
          query.identificationNumber = {
            $regex: identificationNumber,
            $options: "i",
          };
        }

        // Mobile Number Filter
        if (mobileNo) {
          query.mobileNo = {
            $regex: mobileNo,
            $options: "i",
          };
        }

        const totalBeneficiaries =
          await beneficiariesCollection.countDocuments(
            query
          );

        const beneficiaries =
          await beneficiariesCollection
            .find(query)
            .sort({ _id: -1 })
            .skip(skip)
            .limit(pageLimit)
            .toArray();

        const totalPages = Math.ceil(
          totalBeneficiaries / pageLimit
        );

        res.send({
          beneficiaries,
          totalBeneficiaries,
          totalPages,
          currentPage,
        });
      } catch (error) {
        console.error(error);

        res.status(500).send({
          message: "Failed to load beneficiaries",
        });
      }
    });

    // ===================================
    // COMPLETE BENEFICIARY DASHBOARD API
    // ===================================

    app.get("/api/beneficiaries/dashboard", async (req, res) => {
      try {

        const { fiscalYearId } = req.query;

        const match = {};

        if (fiscalYearId) {
          match.fiscalYearId = fiscalYearId;
        }

        // Run all database operations simultaneously
        const [
          categoryResult,
          totalDocuments,
          uniqueResult
        ] = await Promise.all([

          // 1. Category-wise Beneficiary Count
          beneficiariesCollection.aggregate([
            {
              $match: match
            },
            {
              $match: {
                benefitsName: {
                  $exists: true,
                  $nin: ["", null]
                },
                identificationNumber: {
                  $exists: true,
                  $nin: ["", null]
                }
              }
            },
            {
              $group: {
                _id: {
                  benefitsName: "$benefitsName",
                  identificationNumber: "$identificationNumber"
                }
              }
            },
            {
              $group: {
                _id: "$_id.benefitsName",
                totalBeneficiaries: {
                  $sum: 1
                }
              }
            },
            {
              $project: {
                _id: 0,
                benefitsName: "$_id",
                totalBeneficiaries: 1
              }
            },
            {
              $sort: {
                benefitsName: 1
              }
            }
          ]).toArray(),

          // 2. Total Beneficiary Records
          beneficiariesCollection.countDocuments(match),

          // 3. Total Unique Beneficiaries
          beneficiariesCollection.aggregate([
            {
              $match: {
                ...match,
                identificationNumber: {
                  $exists: true,
                  $nin: ["", null]
                }
              }
            },
            {
              $group: {
                _id: "$identificationNumber"
              }
            },
            {
              $count: "total"
            }
          ]).toArray()

        ]);

        // Unique beneficiary count
        const uniqueBeneficiaries = uniqueResult.length
          ? uniqueResult[0].total
          : 0;

        res.status(200).json({

          success: true,

          totalBeneficiaries: totalDocuments,

          uniqueBeneficiaries: uniqueBeneficiaries,

          categories: categoryResult
        });

      } catch (error) {

        console.error("Dashboard API Error:", error);

        res.status(500).json({
          success: false,
          message: error.message
        });

      }
    });

    // Beneficiaries Collection route
    app.post("/beneficiaries", async (req, res) => {
      const project = req.body;
      const result = await beneficiariesCollection.insertOne(project);
      res.send(result);
    });

    // Load Beneficiaries Get By Id
    app.get("/beneficiary/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await beneficiariesCollection.findOne(query);
      res.send(result);
    });

    // Load all Beneficiaries Data 
    app.get("/beneficiaries", async (req, res) => {
      const query = beneficiariesCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Update Beneficiaries Collection
    app.put("/beneficiary/:id", async (req, res) => {
      const bId = req.params.id;
      console.log("Beneficiary Data Found", bId);
      const beneficiaryData = req.body;
      const filter = { _id: new ObjectId(bId) };
      const option = { upsert: true };

      const updatedBeneficiaryData = {
        $set: {
          beneficiaryName: beneficiaryData.beneficiaryName,
          fatherName: beneficiaryData.fatherName,
          motherName: beneficiaryData.motherName,
          gender: beneficiaryData.gender,
          spouse: beneficiaryData.spouse,
          holdingNo: beneficiaryData.holdingNo,
          ward: beneficiaryData.ward,
          village: beneficiaryData.village,
          identificationNumber: beneficiaryData.identificationNumber,
          dob: beneficiaryData.dob,
          mobileNo: beneficiaryData.mobileNo,
          benefitsName: beneficiaryData.benefitsName,
          fiscalYear: beneficiaryData.fiscalYear
        },
      };

      const result = await beneficiariesCollection.updateOne(
        filter,
        updatedBeneficiaryData,
        option
      );
      res.send(result);
    });

    // Delete data from beneficiaries collection 
    app.delete("/beneficiary/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await beneficiariesCollection.deleteOne(query);
      res.send(result);
    });

    // Download All Beneficiaries as Excel
    app.get("/download-beneficiaries-excel", async (req, res) => {
      try {
        const { fiscalYearId } = req.query;

        // 1. MongoDB Query
        const query = {};

        if (fiscalYearId && fiscalYearId !== "all") {
          if (!ObjectId.isValid(fiscalYearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid fiscalYearId",
            });
          }

          // আপনার Database-এ fiscalYearId String হলে এটি ব্যবহার করুন
          // query.fiscalYearId = fiscalYearId;

          // যদি fiscalYearId MongoDB ObjectId হিসেবে সংরক্ষিত থাকে,
          // তাহলে উপরের লাইন পরিবর্তন করে লিখুন:
          query.fiscalYearId = new ObjectId(fiscalYearId);
        }

        // 2. Fetch All Beneficiaries
        const beneficiaries = await beneficiariesCollection
          .find(query)
          .sort({ createdAt: -1 })
          .toArray();

        if (beneficiaries.length === 0) {
          return res.status(404).json({
            success: false,
            message: "No beneficiaries found",
          });
        }

        // 3. Convert Data to Excel
        const excelData = beneficiaries.map((item, index) => ({
          "ক্রমিক নং": index + 1,
          "অর্থবছর": item.fiscalYear || "",
          "ভাতার নাম": item.benefitsName || "",
          "উপকারভোগীর নাম": item.beneficiaryName || "",
          "পিতার নাম": item.fatherName || "",
          "মাতার নাম": item.motherName || "",
          "লিঙ্গ": item.gender || "",
          "স্বামী/স্ত্রীর নাম": item.spouse || "",
          "হোল্ডিং নং": String(item.holdingNo || ""),
          "ওয়ার্ড": String(item.ward || ""),
          "গ্রাম": item.village || "",
          "জাতীয় পরিচয়পত্র": String(item.identificationNumber || ""),
          "জন্ম তারিখ": item.dob || "",
          "মোবাইল নম্বর": String(item.mobileNo || ""),
        }));

        // 4. Create Worksheet
        const worksheet = XLSX.utils.json_to_sheet(excelData);

        // 5. Set Column Width
        worksheet["!cols"] = [
          { wch: 10 },
          { wch: 18 },
          { wch: 22 },
          { wch: 25 },
          { wch: 25 },
          { wch: 25 },
          { wch: 12 },
          { wch: 25 },
          { wch: 15 },
          { wch: 10 },
          { wch: 20 },
          { wch: 25 },
          { wch: 18 },
          { wch: 18 },
        ];

        // 6. Set Header Style
        // Note: Basic SheetJS community edition does not support cell styling.
        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
          workbook,
          worksheet,
          "Beneficiaries"
        );

        // 7. Generate Excel Buffer
        const excelBuffer = XLSX.write(workbook, {
          type: "buffer",
          bookType: "xlsx",
        });

        // 8. Dynamic File Name
        const fileName = "beneficiaries.xlsx";

        // 9. Download Headers
        res.setHeader(
          "Content-Type",
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        res.setHeader(
          "Content-Disposition",
          `attachment; filename="${fileName}"`
        );

        res.setHeader("Content-Length", excelBuffer.length);

        return res.status(200).send(excelBuffer);

      } catch (error) {
        console.error("Excel Download Error:", error);

        return res.status(500).json({
          success: false,
          message: "Excel file download failed",
          error: error.message,
        });
      }
    });

    //Projects route
    // Upload Excel with Project Type ID and Name
    app.post(
      "/upload-projects-excel",
      upload.single("excelFile"),
      async (req, res) => {
        try {
          const { projectsTypeId, fiscalYearId } = req.body;

          if (!fiscalYearId || !ObjectId.isValid(fiscalYearId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Fiscal Year ID"
            });
          }

          if (!projectsTypeId || !ObjectId.isValid(projectsTypeId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Project Type ID"
            });
          }

          if (!req.file) {
            return res.status(400).send({
              success: false,
              message: "Please select an Excel file"
            });
          }


          // Find Selected Fiscal Year
          const fiscalyear = await fiscalyearCollection.findOne({
            _id: new ObjectId(fiscalYearId)
          });

          if (!fiscalyear) {
            return res.status(404).send({
              success: false,
              message: "Fiscal Year not found"
            });
          }


          // Find Selected project name
          const projectType = await projecttypeCollection.findOne({
            _id: new ObjectId(projectsTypeId)
          });

          if (!projectType) {
            return res.status(404).send({
              success: false,
              message: "Project type not found"
            });
          }

          // Read Excel File
          const workbook = XLSX.read(req.file.buffer, {
            type: "buffer"
          });

          const worksheet = workbook.Sheets[workbook.SheetNames[0]];

          const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: "",
            raw: false
          });

          if (rows.length === 0) {
            return res.status(400).send({
              success: false,
              message: "Excel file is empty"
            });
          }

          // Add Project Type ID, project Type, Fiscal Year ID and Fiscal Year  to Every Row
          const documents = rows.map((row) => ({
            ...row,
            fiscalYearId: fiscalyear._id,
            fiscalYear: fiscalyear.fiscalYear,
            projectsTypeId: projectType._id,
            projectTypes: projectType.projectTypes,
            createdAt: new Date()
          }));

          // Insert MongoDB
          const result = await projectCollection
            .insertMany(documents);

          res.status(201).send({
            success: true,
            message: "Projects uploaded successfully",
            insertedCount: result.insertedCount
          });

        } catch (error) {
          console.error(error);

          res.status(500).send({
            success: false,
            message: error.message
          });
        }
      }
    );

    // Get projects Data with Pagination
    app.get("/projects-data", async (req, res) => {
      try {
        const page = parseInt(req.query.page) || 1;
        const limit = parseInt(req.query.limit) || 10;

        const skip = (page - 1) * limit;

        const totalProjects =
          await projectCollection.countDocuments();

        const result = await projectCollection
          .find({})
          .sort({ createdAt: 1 })
          .skip(skip)
          .limit(limit)
          .toArray();

        res.send({
          projects: result,
          totalProjects,
          totalPages: Math.ceil(totalProjects / limit),
          currentPage: page,
        });
      } catch (error) {
        res.status(500).send({
          message: error.message,
        });
      }
    });

    // Project route
    app.post("/projects", async (req, res) => {
      const project = req.body;
      const result = await projectCollection.insertOne(project);
      res.send(result);
    });

    app.get("/projects", async (req, res) => {
      const query = projectCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    app.get("/filter-projects-data", async (req, res) => {
      try {
        const {
          page = 1,
          limit = 10,
          fiscalYearId,
          projectsTypeId,
          projectsName
        } = req.query;

        const currentPage = Math.max(
          1,
          parseInt(page, 10) || 1
        );

        const pageLimit = Math.min(
          100,
          Math.max(1, parseInt(limit, 10) || 10)
        );

        const skip = (currentPage - 1) * pageLimit;

        const query = {};

        // Fiscal Year Filter
        if (fiscalYearId) {
          if (!ObjectId.isValid(fiscalYearId)) {
            return res.status(400).send({
              message: "অর্থবছর সঠিক নয়",
            });
          }

          query.fiscalYearId = new ObjectId(
            fiscalYearId
          );
        }

        // Project Type Filter
        if (projectsTypeId) {
          if (!ObjectId.isValid(projectsTypeId)) {
            return res.status(400).send({
              message: "প্রকল্পের ধরনের নাম সঠিক নয়",
            });
          }

          query.projectsTypeId = new ObjectId(
            projectsTypeId
          );
        }

        // Projects Name Filter
        if (projectsName) {
          query.projectsName = {
            $regex: projectsName,
            $options: "i",
          };
        }

        const totalProjects =
          await projectCollection.countDocuments(
            query
          );

        const projects =
          await projectCollection
            .find(query)
            .sort({ _id: -1 })
            .skip(skip)
            .limit(pageLimit)
            .toArray();

        const totalPages = Math.ceil(
          totalProjects / pageLimit
        );

        res.send({
          projects,
          totalProjects,
          totalPages,
          currentPage,
        });
      } catch (error) {
        console.error(error);

        res.status(500).send({
          message: "উপকারভোগী ডেটা লোড করতে ব্যর্থ হয়েছে",
        });
      }
    });

    // Load Project Data Get By Id
    app.get("/project/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await projectCollection.findOne(query);
      res.send(result);
    });

    app.delete("/project/:id", async (req, res) => {
      const id = req.params.id;
      console.log("Deletd ID is:=", id);
      const query = { _id: new ObjectId(id) };
      const result = await projectCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/project/:id", async (req, res) => {
      const pId = req.params.id;
      const project = req.body;
      const filter = { _id: new ObjectId(pId) };
      const option = { upsert: true };

      const updatedProject = {
        $set: {
          projectsName: project.projectsName,
          projectsDetails: project.projectsDetails,
          projectBudget: project.projectBudget,
          projectImplementingPerson: project.projectImplementingPerson,
          numberOfBeneficiaries: project.numberOfBeneficiaries,
          projectLocation: project.projectLocation,
          ward: project.ward,
          village: project.village,
          locationInMap: project.locationInMap,
          fiscalYear: project.fiscalYear,
          projectTypes: project.projectTypes
        },
      };

      const result = await projectCollection.updateOne(
        filter,
        updatedProject,
        option
      );
      res.send(result);
    });

    // Load projects data for dashboard
    app.get("/api/projects/dashboard", async (req, res) => {
      try {

        const { fiscalYearId } = req.query;
        const match = {};
        if (fiscalYearId) {
          match.fiscalYearId = fiscalYearId;
        }
        const [
          categoryResult,
          totalDocuments
        ] = await Promise.all([

          // 1. Project Types-wise Count
          projectCollection.aggregate([
            {
              $match: {
                ...match,
                projectTypes: {
                  $exists: true,
                  $nin: ["", null]
                }
              }
            },
            {
              $group: {
                _id: "$projectTypes",
                totalProjects: {
                  $sum: 1
                }
              }
            },
            {
              $project: {
                _id: 0,
                projectTypes: "$_id",
                totalProjects: 1
              }
            },
            {
              $sort: {
                projectTypes: 1
              }
            }

          ]).toArray(),

          // 2. Total Projects
          projectCollection.countDocuments(match)

        ]);

        res.status(200).json({
          success: true,
          totalProjects: totalDocuments,
          categories: categoryResult
        });

      } catch (error) {

        console.error("Dashboard API Error:", error);

        res.status(500).json({
          success: false,
          message: error.message
        });
      }
    });

    // Download All Projects as Excel
    app.get("/download-projects-excel", async (req, res) => {
      try {
        const { fiscalYearId } = req.query;

        // 1. MongoDB Query
        const query = {};

        if (fiscalYearId && fiscalYearId !== "all") {
          if (!ObjectId.isValid(fiscalYearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid fiscalYearId",
            });
          }

          // আপনার Database-এ fiscalYearId String হলে এটি ব্যবহার করুন
          // query.fiscalYearId = fiscalYearId;

          // যদি fiscalYearId MongoDB ObjectId হিসেবে সংরক্ষিত থাকে,
          // তাহলে উপরের লাইন পরিবর্তন করে লিখুন:
          query.fiscalYearId = new ObjectId(fiscalYearId);
        }

        // 2. Fetch All projects data
        const projects = await projectCollection
          .find(query)
          .sort({ createdAt: -1 })
          .toArray();

        if (projects.length === 0) {
          return res.status(404).json({
            success: false,
            message: "No project data found",
          });
        }

        // 3. Convert Data to Excel
        const excelData = projects.map((item, index) => ({
          "ক্রমিক নং": index + 1,
          "অর্থবছর": item.fiscalYear || "",
          "প্রকল্পের নাম": item.projectsName || "",
          "প্রকল্পের বিস্তারিত": item.projectsDetails || "",
          "প্রকল্পের বরাদ্দ": item.projectBudget || "",
          "প্রকল্প বাস্তবায়নের মাধ্যম/ ঠিকাদার/সভাপতি": item.projectImplementingPerson || "",
          "উপকারভৌগীর সংখ্যা": item.numberOfBeneficiaries || "",
          "প্রকল্পের অবস্থান": item.projectLocation || "",
          "ওয়ার্ড নং": item.ward || "",
          "গ্রাম": item.village || "",
          "তহবিলের উৎস্য": item.projectTypes || "",
          "ম্যাপে লোকেশন": item.locationInMap || "",
        }));

        // 4. Create Worksheet
        const worksheet = XLSX.utils.json_to_sheet(excelData);

        // 5. Set Column Width
        worksheet["!cols"] = [
          { wch: 10 },
          { wch: 18 },
          { wch: 22 },
          { wch: 25 },
          { wch: 25 },
          { wch: 25 },
          { wch: 18 },
          { wch: 25 },
          { wch: 15 },
          { wch: 18 },
          { wch: 20 },
          { wch: 25 },
        ];

        // 6. Set Header Style
        // Note: Basic SheetJS community edition does not support cell styling.
        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
          workbook,
          worksheet,
          "Projects"
          // "Beneficiaries"
        );

        // 7. Generate Excel Buffer
        const excelBuffer = XLSX.write(workbook, {
          type: "buffer",
          bookType: "xlsx",
        });

        // 8. Dynamic File Name
        const fileName = "projects.xlsx";

        // 9. Download Headers
        res.setHeader(
          "Content-Type",
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        res.setHeader(
          "Content-Disposition",
          `attachment; filename="${fileName}"`
        );

        res.setHeader("Content-Length", excelBuffer.length);

        return res.status(200).send(excelBuffer);

      } catch (error) {
        console.error("Excel Download Error:", error);

        return res.status(500).json({
          success: false,
          message: "Excel file download failed",
          error: error.message,
        });
      }
    });

    // Fiscal Year route
    app.post("/fiscalYears", async (req, res) => {
      const fiscalYears = req.body;
      const result = await fiscalyearCollection.insertOne(fiscalYears);
      res.send(result);
    });

    app.get("/fiscalYears", async (req, res) => {
      const query = fiscalyearCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Load Fiscal Year Get By Id
    app.get("/fiscalYear/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await fiscalyearCollection.findOne(query);
      res.send(result);
    });

    app.delete("/fiscalYear/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await fiscalyearCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/fiscalYear/:id", async (req, res) => {
      const fyId = req.params.id;
      const project = req.body;
      const filter = { _id: new ObjectId(fyId) };
      const option = { upsert: true };

      const updatedFiscalYear = {
        $set: {
          fiscalYear: project.fiscalYear,
        },
      };

      const result = await fiscalyearCollection.updateOne(
        filter,
        updatedFiscalYear,
        option
      );
      res.send(result);
    });

    // Project Type Names route
    app.post("/projectTypes", async (req, res) => {
      const projectType = req.body;
      const result = await projecttypeCollection.insertOne(projectType);
      res.send(result);
    });

    app.get("/projectTypes", async (req, res) => {
      const query = projecttypeCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Load Project Type Get By Id
    app.get("/projectType/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await projecttypeCollection.findOne(query);
      res.send(result);
    });

    app.delete("/projectType/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await projecttypeCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/projectType/:id", async (req, res) => {
      const ptId = req.params.id;
      const project = req.body;
      const filter = { _id: new ObjectId(ptId) };
      const option = { upsert: true };

      const updatedProjectType = {
        $set: {
          projectTypes: project.projectTypes,
        },
      };

      const result = await projecttypeCollection.updateOne(
        filter,
        updatedProjectType,
        option
      );
      res.send(result);
    });

    // Benefit route
    app.post("/benefits", async (req, res) => {
      const benefit = req.body;
      const result = await benefitCollection.insertOne(benefit);
      console.log("Benefit Info: ", result);
      res.send(result);
    });

    app.get("/benefits", async (req, res) => {
      const query = benefitCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Load Benefit Get By Id
    app.get("/benefit/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await benefitCollection.findOne(query);
      res.send(result);
    });

    app.delete("/benefit/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await benefitCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/benefit/:id", async (req, res) => {
      const bId = req.params.id;
      const benefit = req.body;
      const filter = { _id: new ObjectId(bId) };
      const option = { upsert: true };

      const updatedBenefit = {
        $set: {
          benefitsName: benefit.benefitsName,
        },
      };

      const result = await benefitCollection.updateOne(
        filter,
        updatedBenefit,
        option
      );
      res.send(result);
    });

    // Year route
    app.post("/years", async (req, res) => {
      const years = req.body;
      const result = await yearsCollection.insertOne(years);
      res.send(result);
    });

    app.get("/years", async (req, res) => {
      const query = yearsCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Load Year Get By Id
    app.get("/year/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await yearsCollection.findOne(query);
      res.send(result);
    });

    app.delete("/year/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await yearsCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/year/:id", async (req, res) => {
      const yId = req.params.id;
      const year = req.body;
      const filter = { _id: new ObjectId(yId) };
      const option = { upsert: true };

      const updatedYear = {
        $set: {
          year: year.year,
        },
      };

      const result = await yearsCollection.updateOne(
        filter,
        updatedYear,
        option
      );
      res.send(result);
    });

    // Month route
    app.post("/months", async (req, res) => {
      const month = req.body;
      const result = await monthsCollection.insertOne(month);
      res.send(result);
    });

    app.get("/months", async (req, res) => {
      const query = monthsCollection.find();
      const result = await query.toArray();
      res.send(result);
    });

    // Load month Get By Id
    app.get("/month/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthsCollection.findOne(query);
      res.send(result);
    });

    app.delete("/month/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthsCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/month/:id", async (req, res) => {
      const mId = req.params.id;
      const month = req.body;
      const filter = { _id: new ObjectId(mId) };
      const option = { upsert: true };

      const updatedMonth = {
        $set: {
          monthName: month.monthName,
        },
      };

      const result = await monthsCollection.updateOne(
        filter,
        updatedMonth,
        option
      );
      res.send(result);
    });

    // Income route
    app.post(
      "/upload-monthly-income-excel",
      upload.single("excelFile"),
      async (req, res) => {
        try {
          const { yearId, monthId } = req.body;

          if (!yearId || !ObjectId.isValid(yearId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Year ID"
            });
          }

          if (!monthId || !ObjectId.isValid(monthId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Month ID"
            });
          }

          if (!req.file) {
            return res.status(400).send({
              success: false,
              message: "Please select an Excel file"
            });
          }

          // Find Selected Year
          const year = await yearsCollection.findOne({
            _id: new ObjectId(yearId)
          });

          if (!yearId) {
            return res.status(404).send({
              success: false,
              message: "Year not found"
            });
          }

          // Find Selected Month
          const month = await monthsCollection.findOne({
            _id: new ObjectId(monthId)
          });

          if (!month) {
            return res.status(404).send({
              success: false,
              message: "Month not found"
            });
          }

          // Read Excel File
          const workbook = XLSX.read(req.file.buffer, {
            type: "buffer"
          });

          const worksheet = workbook.Sheets[workbook.SheetNames[0]];

          const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: "",
            // raw: false
            blankrows: false
          });

          if (rows.length === 0) {
            return res.status(400).send({
              success: false,
              message: "Excel file is empty"
            });
          }

          // Remove Empty Columns
          const filteredData = rows.map((item) => {
            return Object.fromEntries(
              Object.entries(item).filter(([key]) => {
                return !key.startsWith("__EMPTY");
              })
            );
          });

          // Add Month and Year to Every Row
          const documents = filteredData.map((row) => ({
            ...row,
            yearId: year._id,
            year: year.year,
            monthId: month._id,
            monthName: month.monthName,
            createdAt: new Date()
          }));

          // Insert MongoDB
          const result = await monthlyIncomeCollection
            .insertMany(documents);

          res.status(201).send({
            success: true,
            message: "Monthly income uploaded successfully",
            insertedCount: result.insertedCount
          });

        } catch (error) {
          console.error(error);

          res.status(500).send({
            success: false,
            message: error.message
          });
        }
      }
    );

    app.get("/filter-monthly-income-data", async (req, res) => {
      try {
        const {
          page = 1,
          limit = 10,
          yearId,
          monthId,
          taxCollectorId,
          receiptNo,
        } = req.query;

        const currentPage = Math.max(
          1,
          parseInt(page, 10) || 1
        );

        const pageLimit = Math.min(
          100,
          Math.max(1, parseInt(limit, 10) || 10)
        );

        const skip = (currentPage - 1) * pageLimit;

        const query = {};

        // Year Filter
        if (yearId) {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).send({
              message: "Invalid Year ID",
            });
          }
          query.yearId = new ObjectId(
            yearId
          );
        }

        // Month Filter
        if (monthId) {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).send({
              message: "Invalid Month ID",
            });
          }
          query.monthId = new ObjectId(
            monthId
          );
        }

        // Tax Collector Filter
        if (taxCollectorId && taxCollectorId.trim() !== "") {
          const collectorNumber = Number(taxCollectorId);

          if (!Number.isFinite(collectorNumber)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Tax Collector ID",
            });
          }
          query.taxCollectorId = collectorNumber;
        }

        // Receipt Number Filter (Number)
        if (receiptNo && receiptNo.trim() !== "") {
          const receiptNumber = Number(receiptNo);

          if (!Number.isFinite(receiptNumber)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Receipt Number",
            });
          }
          query.receiptNo = receiptNumber;
        }

        const totalEntries =
          await monthlyIncomeCollection.countDocuments(
            query
          );

        const incomes =
          await monthlyIncomeCollection
            .find(query)
            .sort({ _id: -1 })
            .skip(skip)
            .limit(pageLimit)
            .toArray();

        const totalPages = Math.ceil(
          totalEntries / pageLimit
        );

        res.send({
          incomes,
          totalEntries,
          totalPages,
          currentPage,
        });
      } catch (error) {
        console.error(error);

        res.status(500).send({
          message: "Failed to load income data",
        });
      }
    });

    // Download all monthly income as Excel
    app.get("/download-monthly-income-excel", async (req, res) => {
      try {

        const { yearId, monthId } = req.query;

        const query = {};

        // Filter by Year ID
        if (yearId && yearId !== "all") {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Year Id",
            });
          }
          query.yearId = new ObjectId(yearId);
        }

        // Filter by Month ID
        if (monthId && monthId !== "all") {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Month Id",
            });
          }
          query.monthId = new ObjectId(monthId);
        }

        // 2. Fetch All incomes
        const incomes = await monthlyIncomeCollection
          .find(query)
          .sort({ createdAt: -1 })
          .toArray();

        if (incomes.length === 0) {
          return res.status(404).json({
            success: false,
            message: "No Income found",
          });
        }

        // 3. Convert Data to Excel
        const excelData = incomes.map((item, index) => ({
          "ক্রমিক নং": index + 1,
          "বছর": item.year || "",
          "মাস": item.monthName || "",
          "প্রাপ্তির তারিখ": item.receiveDate || "",
          "আদায়কারীর আইডি": item.taxCollectorId || "",
          "যাহার নিকট হইতে গৃহীত": String(item.incomeFromWhom || ""),
          "প্রাপ্তি রশিদ বইয়ের রশিদ নং": item.receiptNo || "",
          "গৃহীত অর্থ (টাকা)": item.receivedAmount || "",
          "হিসাবের খাত": String(item.sourceOfIncome || ""),
        }));

        // 4. Create Worksheet
        const worksheet = XLSX.utils.json_to_sheet(excelData);

        // 5. Set Column Width
        worksheet["!cols"] = [
          { wch: 10 },
          { wch: 18 },
          { wch: 16 },
          { wch: 10 },
          { wch: 15 },
          { wch: 25 },
          { wch: 12 },
          { wch: 15 },
          { wch: 25 },
        ];

        // 6. Set Header Style
        // Note: Basic SheetJS community edition does not support cell styling.
        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
          workbook,
          worksheet,
          "Incomes"
        );

        // 7. Generate Excel Buffer
        const excelBuffer = XLSX.write(workbook, {
          type: "buffer",
          bookType: "xlsx",
        });

        // 8. Dynamic File Name
        const fileName = "income.xlsx";

        // 9. Download Headers
        res.setHeader(
          "Content-Type",
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        res.setHeader(
          "Content-Disposition",
          `attachment; filename="${fileName}"`
        );

        res.setHeader("Content-Length", excelBuffer.length);

        return res.status(200).send(excelBuffer);

      } catch (error) {
        console.error("Excel Download Error:", error);

        return res.status(500).json({
          success: false,
          message: "Excel file download failed",
          error: error.message,
        });
      }
    });

    //  app.get("/incomes", async (req, res) => {
    //   const query = monthlyIncomeCollection.find();
    //   const result = await query.toArray();
    //   res.send(result);
    // });

    // Load monthly income Get By Id
    app.get("/income/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthlyIncomeCollection.findOne(query);
      res.send(result);
    });

    app.delete("/income/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthlyIncomeCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/income/:id", async (req, res) => {
      const iId = req.params.id;
      const income = req.body;
      const filter = { _id: new ObjectId(iId) };
      const option = { upsert: true };

      const updatedIncome = {
        $set: {
          receiveDate: income.receiveDate,
          taxCollectorId: income.taxCollectorId,
          incomeFromWhom: income.incomeFromWhom,
          receiptNo: income.receiptNo,
          receivedAmount: income.receivedAmount,
          sourceOfIncome: income.sourceOfIncome,
        },
      };

      const result = await monthlyIncomeCollection.updateOne(
        filter,
        updatedIncome,
        option
      );
      res.send(result);
    });

    // Expense route
    app.post(
      "/upload-monthly-expense-excel",
      upload.single("excelFile"),
      async (req, res) => {
        try {
          const { yearId, monthId } = req.body;

          if (!yearId || !ObjectId.isValid(yearId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Year ID"
            });
          }

          if (!monthId || !ObjectId.isValid(monthId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Month ID"
            });
          }

          if (!req.file) {
            return res.status(400).send({
              success: false,
              message: "Please select an Excel file"
            });
          }

          // Find Selected Year
          const year = await yearsCollection.findOne({
            _id: new ObjectId(yearId)
          });

          if (!yearId) {
            return res.status(404).send({
              success: false,
              message: "Year not found"
            });
          }

          // Find Selected Month
          const month = await monthsCollection.findOne({
            _id: new ObjectId(monthId)
          });

          if (!month) {
            return res.status(404).send({
              success: false,
              message: "Month not found"
            });
          }

          // Read Excel File
          const workbook = XLSX.read(req.file.buffer, {
            type: "buffer"
          });

          const worksheet = workbook.Sheets[workbook.SheetNames[0]];

          const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: "",
            // raw: false
            blankrows: false
          });

          if (rows.length === 0) {
            return res.status(400).send({
              success: false,
              message: "Excel file is empty"
            });
          }

          // Remove Empty Columns
          const filteredData = rows.map((item) => {
            return Object.fromEntries(
              Object.entries(item).filter(([key]) => {
                return !key.startsWith("__EMPTY");
              })
            );
          });

          // Add Month and Year to Every Row
          const documents = filteredData.map((row) => ({
            ...row,
            yearId: year._id,
            year: year.year,
            monthId: month._id,
            monthName: month.monthName,
            createdAt: new Date()
          }));

          // Insert MongoDB
          const result = await monthlyExpenseCollection
            .insertMany(documents);

          res.status(201).send({
            success: true,
            message: "Monthly income uploaded successfully",
            insertedCount: result.insertedCount
          });

        } catch (error) {
          console.error(error);

          res.status(500).send({
            success: false,
            message: error.message
          });
        }
      }
    );

    app.get("/filter-monthly-expense-data", async (req, res) => {
      try {
        const {
          page = 1,
          limit = 10,
          yearId,
          monthId,
          voucherNo,
          chequeNo,
        } = req.query;

        const currentPage = Math.max(
          1,
          parseInt(page, 10) || 1
        );

        const pageLimit = Math.min(
          100,
          Math.max(1, parseInt(limit, 10) || 10)
        );

        const skip = (currentPage - 1) * pageLimit;

        const query = {};

        // Year Filter
        if (yearId) {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).send({
              message: "Invalid Year ID",
            });
          }
          query.yearId = new ObjectId(
            yearId
          );
        }

        // Month Filter
        if (monthId) {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).send({
              message: "Invalid Month ID",
            });
          }
          query.monthId = new ObjectId(
            monthId
          );
        }

        // Voucher No Filter
        if (voucherNo && voucherNo.trim() !== "") {
          const voucherNumber = Number(voucherNo);

          if (!Number.isFinite(voucherNumber)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Voucher Number",
            });
          }
          query.voucherNo = voucherNumber;
        }

        // Cheque Number Filter (String)
        if (chequeNo && chequeNo.trim() !== "") {
          query.chequeNo = {
            $regex: chequeNo.trim(),
            $options: "i",
          };
        }

        const totalEntries =
          await monthlyExpenseCollection.countDocuments(
            query
          );

        const expenses =
          await monthlyExpenseCollection
            .find(query)
            .sort({ _id: -1 })
            .skip(skip)
            .limit(pageLimit)
            .toArray();

        const totalPages = Math.ceil(
          totalEntries / pageLimit
        );

        res.send({
          expenses,
          totalEntries,
          totalPages,
          currentPage,
        });
      } catch (error) {
        console.error(error);

        res.status(500).send({
          message: "Failed to load expense data",
        });
      }
    });

    // Load expense income Get By Id
    app.get("/expense/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthlyExpenseCollection.findOne(query);
      res.send(result);
    });

    app.delete("/expense/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await monthlyExpenseCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/expense/:id", async (req, res) => {
      const eId = req.params.id;
      const expense = req.body;
      const filter = { _id: new ObjectId(eId) };
      const option = { upsert: true };

      const updatedExpense = {
        $set: {
          dateOfPayment: expense.dateOfPayment,
          receivingPerson: expense.receivingPerson,
          voucherNo: expense.voucherNo,
          paymentAmount: expense.paymentAmount,
          detailsOfExpense: expense.detailsOfExpense,
          chequeNo: expense.chequeNo,
          chequeAmount: expense.chequeAmount,
        },
      };

      const result = await monthlyExpenseCollection.updateOne(
        filter,
        updatedExpense,
        option
      );
      res.send(result);
    });

    // Download all monthly expense as Excel
    app.get("/download-monthly-expense-excel", async (req, res) => {
      try {

        const { yearId, monthId } = req.query;

        const query = {};

        // Filter by Year ID
        if (yearId && yearId !== "all") {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Year Id",
            });
          }
          query.yearId = new ObjectId(yearId);
        }

        // Filter by Month ID
        if (monthId && monthId !== "all") {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Month Id",
            });
          }
          query.monthId = new ObjectId(monthId);
        }

        // 2. Fetch All expense
        const expenses = await monthlyExpenseCollection
          .find(query)
          .sort({ createdAt: -1 })
          .toArray();

        if (expenses.length === 0) {
          return res.status(404).json({
            success: false,
            message: "No Expense found",
          });
        }

        // 3. Convert Data to Excel
        const excelData = expenses.map((item, index) => ({
          "ক্রমিক নং": index + 1,
          "বছর": item.year || "",
          "মাস": item.monthName || "",
          "প্রদানের তারিখ": item.dateOfPayment || "",
          "যাহাকে প্রদত্ত": String(item.receivingPerson || ""),
          "ভাউচার নং": item.voucherNo || "",
          "প্রতি ভাউচারে অর্থের পরিমাণ (টাকা)": item.paymentAmount || "",
          "প্রদানের বিবরণ (খাত ভিত্তিক)": String(item.detailsOfExpense || ""),
          "চেক নং": String(item.chequeNo || ""),
          "ব্যাংক হইতে উত্তোলনকৃত মোট অর্থের পরিমাণ": item.chequeAmount || "",
        }));

        // 4. Create Worksheet
        const worksheet = XLSX.utils.json_to_sheet(excelData);

        // 5. Set Column Width
        worksheet["!cols"] = [
          { wch: 10 },
          { wch: 10 },
          { wch: 16 },
          { wch: 10 },
          { wch: 25 },
          { wch: 15 },
          { wch: 15 },
          { wch: 25 },
          { wch: 15 },
          { wch: 15 },
        ];

        // 6. Set Header Style
        // Note: Basic SheetJS community edition does not support cell styling.
        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
          workbook,
          worksheet,
          "Monthly Expenses"
        );

        // 7. Generate Excel Buffer
        const excelBuffer = XLSX.write(workbook, {
          type: "buffer",
          bookType: "xlsx",
        });

        // 8. Dynamic File Name
        const fileName = "expense.xlsx"; // name must be similiar in front-end and back-end

        // 9. Download Headers
        res.setHeader(
          "Content-Type",
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        res.setHeader(
          "Content-Disposition",
          `attachment; filename="${fileName}"`
        );

        res.setHeader("Content-Length", excelBuffer.length);

        return res.status(200).send(excelBuffer);

      } catch (error) {
        console.error("Excel Download Error:", error);

        return res.status(500).json({
          success: false,
          message: "Excel file download failed",
          error: error.message,
        });
      }
    });

    // Cash Book Route
    app.post(
      "/upload-monthly-cashbook-excel",
      upload.single("excelFile"),
      async (req, res) => {
        try {
          const { yearId, monthId } = req.body;

          if (!yearId || !ObjectId.isValid(yearId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Year ID"
            });
          }

          if (!monthId || !ObjectId.isValid(monthId)) {
            return res.status(400).send({
              success: false,
              message: "Invalid Month ID"
            });
          }

          if (!req.file) {
            return res.status(400).send({
              success: false,
              message: "Please select an Excel file"
            });
          }

          // Find Selected Year
          const year = await yearsCollection.findOne({
            _id: new ObjectId(yearId)
          });

          if (!yearId) {
            return res.status(404).send({
              success: false,
              message: "Year not found"
            });
          }

          // Find Selected Month
          const month = await monthsCollection.findOne({
            _id: new ObjectId(monthId)
          });

          if (!month) {
            return res.status(404).send({
              success: false,
              message: "Month not found"
            });
          }

          // Read Excel File
          const workbook = XLSX.read(req.file.buffer, {
            type: "buffer"
          });

          const worksheet = workbook.Sheets[workbook.SheetNames[0]];

          const rows = XLSX.utils.sheet_to_json(worksheet, {
            defval: "",
            // raw: false
            blankrows: false
          });

          if (rows.length === 0) {
            return res.status(400).send({
              success: false,
              message: "Excel file is empty"
            });
          }

          // Remove Empty Columns
          const filteredData = rows.map((item) => {
            return Object.fromEntries(
              Object.entries(item).filter(([key]) => {
                return !key.startsWith("__EMPTY");
              })
            );
          });

          // Add Month and Year to Every Row
          const documents = filteredData.map((row) => ({
            ...row,
            yearId: year._id,
            year: year.year,
            monthId: month._id,
            monthName: month.monthName,
            createdAt: new Date()
          }));

          // Insert MongoDB
          const result = await cashbookCollection
            .insertMany(documents);

          res.status(201).send({
            success: true,
            message: "Monthly cashbook data uploaded successfully",
            insertedCount: result.insertedCount
          });

        } catch (error) {
          console.error(error);

          res.status(500).send({
            success: false,
            message: error.message
          });
        }
      }
    );

    app.get("/filter-monthly-cashbook-data", async (req, res) => {
      try {
        const {
          page = 1,
          limit = 10,
          yearId,
          monthId,
          taxCollectorId,
          taxReceiptNo,
          paymentVoucherNo,
          chequeNo,
        } = req.query;

        const currentPage = Math.max(
          1,
          parseInt(page, 10) || 1
        );

        const pageLimit = Math.min(
          100,
          Math.max(1, parseInt(limit, 10) || 10)
        );

        const skip = (currentPage - 1) * pageLimit;

        const query = {};

        // Year Filter
        if (yearId) {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).send({
              message: "Invalid Year ID",
            });
          }
          query.yearId = new ObjectId(
            yearId
          );
        }

        // Month Filter
        if (monthId) {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).send({
              message: "Invalid Month ID",
            });
          }
          query.monthId = new ObjectId(
            monthId
          );
        }

        // Tax Collector Filter
        // if (taxCollectorId && taxCollectorId.trim() !== "") {
        //   const collectorNumber = Number(taxCollectorId);

        //   if (!Number.isFinite(collectorNumber)) {
        //     return res.status(400).send({
        //       success: false,
        //       message: "Invalid Tax Collector ID",
        //     });
        //   }
        //   query.taxCollectorId = collectorNumber;
        // }

        if (taxCollectorId && taxCollectorId.trim() !== "") {
          query.taxCollectorId = {
            $regex: taxCollectorId.trim(),
            $options: "i",
          };
        }

        // Receipt Number Filter (Number)
        if (taxReceiptNo && taxReceiptNo.trim() !== "") {
          query.taxReceiptNo = {
            $regex: taxReceiptNo.trim(),
            $options: "i",
          };
        }

        // Voucher filter
        if (paymentVoucherNo && paymentVoucherNo.trim() !== "") {
          query.paymentVoucherNo = {
            $regex: paymentVoucherNo.trim(),
            $options: "i",
          };
        }

        // Cheque Number Filter (String)
        if (chequeNo && chequeNo.trim() !== "") {
          query.chequeNo = {
            $regex: chequeNo.trim(),
            $options: "i",
          };
        }

        const totalEntries =
          await cashbookCollection.countDocuments(
            query
          );

        const cashbookentries =
          await cashbookCollection
            .find(query)
            .sort({ _id: -1 })
            .skip(skip)
            .limit(pageLimit)
            .toArray();

        const totalPages = Math.ceil(
          totalEntries / pageLimit
        );

        res.send({
          cashbookentries,
          totalEntries,
          totalPages,
          currentPage,
        });
      } catch (error) {
        console.error(error);

        res.status(500).send({
          message: "Failed to load Cash Book data",
        });
      }
    });

    // Download all monthly income as Excel
    app.get("/download-monthly-cashbook-excel", async (req, res) => {
      try {

        const { yearId, monthId } = req.query;

        const query = {};

        // Filter by Year ID
        if (yearId && yearId !== "all") {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Year Id",
            });
          }
          query.yearId = new ObjectId(yearId);
        }

        // Filter by Month ID
        if (monthId && monthId !== "all") {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid Month Id",
            });
          }
          query.monthId = new ObjectId(monthId);
        }

        // 2. Fetch All Cash Book Entries
        const cashbookentries = await cashbookCollection
          .find(query)
          .sort({ createdAt: -1 })
          .toArray();

        if (cashbookentries.length === 0) {
          return res.status(404).json({
            success: false,
            message: "No Entry found",
          });
        }
        // 3. Convert Data to Excel
        const excelData = cashbookentries.map((item, index) => ({
          "ক্রমিক নং": index + 1,
          "বছর": item.year || "",
          "মাস": item.monthName || "",
          "প্রাপ্তির তারিখ": String(item.taxReceiveDate || ""),
          "আদায়কারীর আইডি": String(item.taxCollectorId || ""),
          "যাহার নিকট হইতে গৃহীত": String(item.taxCollectorName || ""),
          "প্রাপ্তি রশিদ বইয়ের রশিদ নং": item.taxReceiptNo || "",
          "গৃহীত অর্থ (টাকা)": item.receivedTaxAmount || "",
          "হিসাবের খাত": String(item.sourceOfTax || ""),
          "প্রদানের তারিখ": String(item.billPaymentDate || ""),
          "যাহাকে প্রদত্ত": item.billReceivedPerson || "",
          "ভাউচার নং": String(item.paymentVoucherNo || ""),
          "প্রতি ভাউচারে অর্থের পরিমাণ (টাকা)": item.billAmount || "",
          "প্রদানের বিবরণ (খাত ভিত্তিক)": String(item.detailsOfExpense || ""),
          "চেক নং": String(item.chequeNo || ""),
          "ব্যাংক হইতে উত্তোলনকৃত মোট অর্থের পরিমাণ": item.chequeAmount || "",
          "মন্তব্য": String(item.comments || ""),
        }));

        // 4. Create Worksheet
        const worksheet = XLSX.utils.json_to_sheet(excelData);

        // 5. Set Column Width
        worksheet["!cols"] = [
          { wch: 10 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
          { wch: 15 },
        ];

        // 6. Set Header Style
        // Note: Basic SheetJS community edition does not support cell styling.
        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
          workbook,
          worksheet,
          "Cashbook Data"
        );

        // 7. Generate Excel Buffer
        const excelBuffer = XLSX.write(workbook, {
          type: "buffer",
          bookType: "xlsx",
        });

        // 8. Dynamic File Name
        const fileName = "cashbook.xlsx";

        // 9. Download Headers
        res.setHeader(
          "Content-Type",
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        );

        res.setHeader(
          "Content-Disposition",
          `attachment; filename="${fileName}"`
        );

        res.setHeader("Content-Length", excelBuffer.length);

        return res.status(200).send(excelBuffer);

      } catch (error) {
        console.error("Excel Download Error:", error);

        return res.status(500).json({
          success: false,
          message: "Excel file download failed",
          error: error.message,
        });
      }
    });

    //  app.get("/incomes", async (req, res) => {
    //   const query = cashbookCollection.find();
    //   const result = await query.toArray();
    //   res.send(result);
    // });

    // Load Cashbook Data Get By Id
    app.get("/cashbook/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await cashbookCollection.findOne(query);
      res.send(result);
    });

    app.delete("/cashbook/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await cashbookCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/cashbook/:id", async (req, res) => {
      const iId = req.params.id;
      const cashBook = req.body;
      const filter = { _id: new ObjectId(iId) };
      const option = { upsert: true };

      const updatedCashbook = {
        $set: {
          taxReceiveDate: cashBook.taxReceiveDate,
          taxCollectorId: cashBook.taxCollectorId,
          taxCollectorName: cashBook.taxCollectorName,
          taxReceiptNo: cashBook.taxReceiptNo,
          receivedTaxAmount: cashBook.receivedTaxAmount,
          sourceOfTax: cashBook.sourceOfTax,
          billPaymentDate: cashBook.billPaymentDate,
          billReceivedPerson: cashBook.billReceivedPerson,
          paymentVoucherNo: cashBook.paymentVoucherNo,
          billAmount: cashBook.billAmount,
          detailsOfExpense: cashBook.detailsOfExpense,
          chequeNo: cashBook.chequeNo,
          chequeAmount: cashBook.chequeAmount,
          comments: cashBook.comments,
        },
      };

      const result = await cashbookCollection.updateOne(
        filter,
        updatedCashbook,
        option
      );
      res.send(result);
    });

    // GET: Cashbook Data
    app.get("/api-cashbook-statement", async (req, res) => {
      try {
        const { yearId, monthId } = req.query;

        // MongoDB filter
        const matchQuery = {};

        if (yearId) {
          if (!ObjectId.isValid(yearId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid yearId",
            });
          }
          matchQuery.yearId = new ObjectId(yearId);
        }
        if (monthId) {
          if (!ObjectId.isValid(monthId)) {
            return res.status(400).json({
              success: false,
              message: "Invalid monthId",
            });
          }
          matchQuery.monthId = new ObjectId(monthId);
        }
        const result = await cashbookCollection
          .aggregate([
            {
              $match: matchQuery,
            },
            {
              $facet: {
                // All transaction records
                records: [
                  {
                    $sort: {
                      _id: -1,
                    },
                  },
                ],

                // Total amounts
                summary: [
                  {
                    $group: {
                      _id: null,

                      totalReceivedTaxAmount: {
                        $sum: {
                          $ifNull: ["$receivedTaxAmount", 0],
                        },
                      },

                      totalBillAmount: {
                        $sum: {
                          $ifNull: ["$billAmount", 0],
                        },
                      },

                      totalChequeAmount: {
                        $sum: {
                          $ifNull: ["$chequeAmount", 0],
                        },
                      },

                      totalTransactions: {
                        $sum: 1,
                      },
                    },
                  },
                  {
                    $project: {
                      _id: 0,
                      totalReceivedTaxAmount: 1,
                      totalBillAmount: 1,
                      totalChequeAmount: 1,
                      totalTransactions: 1,
                    },
                  },
                ],

                // Tax collector wise total received amount
                collectorSummary: [
                  {
                    $group: {
                      _id: "$taxCollectorId",

                      taxCollectorId: {
                        $first: "$taxCollectorId",
                      },

                      taxCollectorName: {
                        $first: "$taxCollectorName",
                      },

                      totalReceivedTaxAmount: {
                        $sum: {
                          $ifNull: ["$receivedTaxAmount", 0],
                        },
                      },

                      totalTransactions: {
                        $sum: 1,
                      },
                    },
                  },
                  {
                    $sort: {
                      totalReceivedTaxAmount: -1,
                    },
                  },
                ],
              },
            },
            {
              $project: {
                records: 1,

                summary: {
                  $ifNull: [
                    {
                      $arrayElemAt: ["$summary", 0],
                    },
                    {
                      totalReceivedTaxAmount: 0,
                      totalBillAmount: 0,
                      totalChequeAmount: 0,
                      totalTransactions: 0,
                    },
                  ],
                },

                collectorSummary: 1,
              },
            },
          ])
          .toArray();

        const dashboard = result[0] || {
          records: [],
          summary: {
            totalReceivedTaxAmount: 0,
            totalBillAmount: 0,
            totalChequeAmount: 0,
            totalTransactions: 0,
          },
          collectorSummary: [],
        };

        res.status(200).json({
          success: true,
          ...dashboard,
        });
      } catch (error) {
        console.error("Cashbook data load Error:", error);

        res.status(500).json({
          success: false,
          message: "Failed to load cashbook data",
          error: error.message,
        });
      }
    });

    // User route
    app.post("/users", async (req, res) => {
      const user = req.body;
      const result = await userCollection.insertOne(user);
      // console.log("User Info: ", result);
      res.send(result);
    });

    app.get("/users", async (req, res) => {
      const query = userCollection.find();
      const result = await query.toArray();
      res.send(result);
    });
    // Fetch a user by Firebase uid
    app.get("/user/:uid", async (req, res) => {
      const uid = req.params.uid;
      const query = { uid: uid };
      const result = await userCollection.findOne(query);
      res.send(result);
    });

    app.delete("/user/:id", async (req, res) => {
      const id = req.params.id;
      const query = { _id: new ObjectId(id) };
      const result = await userCollection.deleteOne(query);
      res.send(result);
    });

    app.put("/user/:id", async (req, res) => {
      const uId = req.params.id;
      const user = req.body;
      const filter = { _id: new ObjectId(uId) };
      const option = { upsert: true };

      const updatedUser = {
        $set: {
          displayName: user.displayName,
          phone: user.phone,
          photoUrl: user.photoUrl,
          address: user.address,
          isAdmin: user.isAdmin,
          isBlocked: user.isBlocked
        },
      };

      const result = await userCollection.updateOne(
        filter,
        updatedUser,
        option
      );
      res.send(result);
    });

    // Comment out before vercel hosting.
    await client.db("admin").command({ ping: 1 });
    console.log("Pinged your deployment. You successfully connected to MongoDB!");

  } finally {
    // Ensures that the client will close when you finish/error
    // await client.close();
  }
}
// run().catch(console.dir);
run().catch((error) => console.log(error));

app.get("/", (req, res) => {
  res.send("MIS Union Server is Running");
});

app.listen(port, () => {
  console.log(`MIS Union Server is Running on ${port}`);
});