const express = require("express");
const fileUpload = require("express-fileupload");
const app = express();
const PORT = 4400;
const analyzeController = require("./controllers/analyzeController");
app.use(fileUpload());
app.use(express.static("public"));
app.set("view engine", "ejs");
app.set("views", "public");
app.get("/", (req, res) => {
  res.render("pages/upload");
});

app.post("/analyze", analyzeController.analyze);
app.listen(PORT, () => {
  console.log(`Server is running on port ${PORT}`);
});
