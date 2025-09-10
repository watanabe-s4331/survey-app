import express from "express";
import bodyParser from "body-parser";
import { createClient } from "@supabase/supabase-js";
import Excel from "exceljs";

const app = express();
app.use(bodyParser.json());
app.use(express.static("public"));

const supabase = createClient(process.env.SUPABASE_URL, process.env.SUPABASE_KEY);

// データ送信
app.post("/submit", async (req, res) => {
  const data = req.body;
  const { error } = await supabase.from("survey").insert([data]);
  if (error) {
    console.error(error);
    return res.status(500).send("DB保存エラー");
  }
  res.send("保存しました");
});

// Excel ダウンロード
app.get("/download", async (req, res) => {
  const { data, error } = await supabase.from("survey").select("*");
  if (error) return res.status(500).send("DB取得エラー");

  const workbook = new Excel.Workbook();
  const sheet = workbook.addWorksheet("Survey");

  sheet.addRow([
    "timestamp","Q1","Q2","Q3","Q4","Q5","Q6","Q7","Q8",
    "Q9","Q10","Q11","Q12","Q13","Q14","Q15","Q16","Q17","その他の詳細"
  ]);

  data.forEach(row => {
    sheet.addRow([
      row.timestamp, row.q1, row.q2, row.q3, row.q4, row.q5, row.q6, row.q7, row.q8,
      row.q9, row.q10, row.q11, row.q12, row.q13, row.q14, row.q15, row.q16, row.q17,
      row.otherDetail
    ]);
  });

  res.setHeader("Content-Disposition", 'attachment; filename="survey.xlsx"');
  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  await workbook.xlsx.write(res);
  res.end();
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on ${PORT}`));
