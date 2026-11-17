const express = require("express");
const cors = require("cors");
require("dotenv").config();
const helmet = require("helmet");
const { MongoClient, ServerApiVersion, ObjectId } = require('mongodb');

const app = express();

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
    
    await client.connect();

    // Send a ping to confirm a successful connection
    const userCollection = client.db("db_mis_union_citholia").collection("users");
    const benefitCollection = client.db("db_mis_union_citholia").collection("benefits");
    const projectCollection = client.db("db_mis_union_citholia").collection("projects");

    const movieCollection = client.db("sample_mflix").collection("movies");
    
   
    const serviceCollection = client.db("my_Portfolio_db").collection("services");
    const educationCollection = client.db("my_Portfolio_db").collection("educations");
    const experienceCollection = client.db("my_Portfolio_db").collection("experiences");
    

    // User route
      app.post("/users", async (req, res) => {
        const user = req.body;
        const result = await userCollection.insertOne(user);
        console.log("User Info: ", result);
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

      app.delete("/project/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await projectCollection.deleteOne(query);
        res.send(result);
      });

      app.put("/project/:id", async (req, res) => {
        const pId = req.params.id;
        console.log("Update Data Found",pId);
        const project = req.body;
        const filter = { _id: new ObjectId(pId) };
        const option = { upsert: true };
        
        const updatedProject = {
          $set: {
            projectsName: project.projectsName,
          },
        };

        const result = await projectCollection.updateOne(
          filter,
          updatedProject,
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

      app.delete("/benefit/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await benefitCollection.deleteOne(query);
        res.send(result);
      });

      app.put("/benefit/:id", async (req, res) => {
        const bId = req.params.id;
        console.log("Update Data Found",bId);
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

    // Services route
      app.post("/services", async (req, res) => {
        const service = req.body;
        const result = await serviceCollection.insertOne(service);
        console.log("Services Info: ", result);
        res.send(result);
      });

      app.get("/services", async (req, res) => {
        const query = serviceCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/service/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await serviceCollection.deleteOne(query);
        res.send(result);
      });

    
    // project route
      app.post("/projects", async (req, res) => {
        const projects = req.body;
        const result = await projectCollection.insertOne(projects);
        console.log("Project Info: ", result);
        res.send(result);
      });

      app.get("/movies", async (req, res) => {
        const query = movieCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/project/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await projectCollection.deleteOne(query);
        res.send(result);
      });
  
      app.get("/project/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await projectCollection.findOne(query);
        res.send(result);
      });
  
      app.put("/project/:id", async (req, res) => {
        const pId = req.params.id;
        console.log("Update Data Found",pId);
        const project = req.body;
        const filter = { _id: new ObjectId(pId) };
        const option = { upsert: true };
        
        const updatedProject = {
          $set: {
            projectName: project.projectName,
            projectLiveUrl: project.projectLiveUrl,
            gitHubUrl: project.gitHubUrl,
            description: project.description,
          },
        };

        const result = await projectCollection.updateOne(
          filter,
          updatedProject,
          option
        );
        res.send(result);
      });
  

    // technology route
      app.post("/technologies", async (req, res) => {
        const technology = req.body;
        const result = await technologyCollection.insertOne(technology);
        console.log("Technology Info: ", result);
        res.send(result);
      });

      app.get("/technologies", async (req, res) => {
        const query = technologyCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/technology/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await technologyCollection.deleteOne(query);
        res.send(result);
      });

    // Services route
      app.post("/services", async (req, res) => {
        const service = req.body;
        const result = await serviceCollection.insertOne(service);
        console.log("Services Info: ", result);
        res.send(result);
      });

      app.get("/services", async (req, res) => {
        const query = serviceCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/service/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await serviceCollection.deleteOne(query);
        res.send(result);
      });

    // education section
      app.post("/educations", async (req, res) => {
        const educations = req.body;
        const result = await educationCollection.insertOne(educations);
        console.log("Education Info: ", result);
        res.send(result);
      });

      app.get("/educations", async (req, res) => {
        const query = educationCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/education/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await educationCollection.deleteOne(query);
        res.send(result);
      });

    // experience section
       app.post("/experiences", async (req, res) => {
        const experience = req.body;
        const result = await experienceCollection.insertOne(experience);
        console.log("Experience Info: ", result);
        res.send(result);
      });

      app.get("/experiences", async (req, res) => {
        const query = experienceCollection.find();
        const result = await query.toArray();
        res.send(result);
      });

      app.delete("/experience/:id", async (req, res) => {
        const id = req.params.id;
        const query = { _id: new ObjectId(id) };
        const result = await experienceCollection.deleteOne(query);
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