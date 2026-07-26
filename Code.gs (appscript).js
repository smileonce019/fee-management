function doGet(e) {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const students = ss.getSheetByName("Students");
  const fees = ss.getSheetByName("Feetransactions");
  const action = e.parameter.action || "";

  if (action == "student") {
    const code = String(e.parameter.code).trim();
    const studentData = students.getDataRange().getValues();
    const feeData = fees.getDataRange().getValues();

    for (let i = 1; i < studentData.length; i++) {
      if (String(studentData[i][0]).trim() == code) {
        let paid = 0;
        let history = [];
        for (let j = 1; j < feeData.length; j++) {
          if (String(feeData[j][2]).trim() == code) {
            paid += Number(feeData[j][5]) || 0;
            history.push({
              receipt: feeData[j][0],
              date: feeData[j][1],
              amount: feeData[j][5],
              mode: feeData[j][6],
              who_paid: feeData[j][8],
              remarks: feeData[j][10]
            });
          }
        }
        history.sort(function(a,b){
          return new Date(b.date)-new Date(a.date);
        });
        const totalFees = Number(studentData[i][4]) || 0;
        const balance = totalFees - paid;
        return ContentService
        .createTextOutput(JSON.stringify({
          found:true,
          student_code:studentData[i][0],
          student_name:studentData[i][1],
          standard:studentData[i][2],
          medium:studentData[i][3],
          total_fees:totalFees,
          academic_year:studentData[i][5],
          total_paid:paid,
          balance:balance,
          history:history
        }))
        .setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService
    .createTextOutput(JSON.stringify({
      found:false
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }

  if(action=="search"){
    const keyword=String(e.parameter.keyword||"").trim().toLowerCase();
    const studentData=students.getDataRange().getValues();
    const feeData=fees.getDataRange().getValues();

    let result=[];

    for(let i=1;i<studentData.length;i++){
      const rawCode=studentData[i][0];
      const rawName=studentData[i][1];
      if(rawCode===null && rawName===null) continue;
      const code=String(rawCode||"").trim();
      const name=String(rawName||"").trim();
      if(code.toLowerCase().includes(keyword) || name.toLowerCase().includes(keyword)){
        let paid=0;

        for(let j=1;j<feeData.length;j++){
          if(String(feeData[j][2]||"").trim()==code){
            paid+=Number(feeData[j][5])||0;
          }
        }

        result.push({
          code:code,
          name:name,
          standard:String(studentData[i][2]||"").trim(),
          medium:String(studentData[i][3]||"").trim(),
          totalFees:Number(studentData[i][4])||0,
          academic_year:String(studentData[i][5]||"").trim(),
          paid:paid,
          balance:(Number(studentData[i][4])||0)-paid
        });

      }

    }

    return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
  }

  if(action=="dashboard"){

    const studentData=students.getDataRange().getValues();
    const feeData=fees.getDataRange().getValues();
    let totalStudents=studentData.length-1;
    let todayCollection=0;
    let totalCollection=0;
    let pendingFees=0;

    const today=Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      "yyyy-MM-dd"
    );

    for (let i = 1; i < feeData.length; i++) {
      const amount = Number(feeData[i][5]) || 0;
      totalCollection += amount;
      if (String(feeData[i][1]) == today) {
        todayCollection += amount;
      }
    }

    for (let i = 1; i < studentData.length; i++) {
      const totalFees = Number(studentData[i][4]) || 0;
      let paid = 0;
      for (let j = 1; j < feeData.length; j++) {
        if (String(feeData[j][2]) == String(studentData[i][0])) {
          paid += Number(feeData[j][5]) || 0;
        }
      }
      pendingFees += (totalFees - paid);
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        totalStudents: totalStudents,
        todayCollection: todayCollection,
        totalCollection: totalCollection,
        pendingFees: pendingFees
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      error: "Invalid Action"
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const studentSheet = ss.getSheetByName("Students");
  const feeSheet = ss.getSheetByName("Feetransactions");
  const d = e.parameter;
  const code = String(d.student_code).trim();

  if (!code || !d.student_name || !d.total_fees) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: "Missing required fields" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (Number(d.amount) <= 0) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: "Invalid Amount" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const students = studentSheet.getDataRange().getValues();
  let exists = false;

  for (let i = 1; i < students.length; i++) {
    if (String(students[i][0]).trim() == code) {
      exists = true;
      break;
    }
  }

  if (!exists) {
    studentSheet.appendRow([
      code,
      d.student_name,
      d.std,
      d.medium,
      Number(d.total_fees),
      d.academic_year,
      "",
      "Active"
    ]);
  }

  const receipt =
    "REC" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMddHHmmssSSS");
    feeSheet.appendRow([
      receipt,
      d.date,
      code,
      d.student_name,
      d.std,
      Number(d.amount),
      d.mode,
      d.details,
      d.who_paid,
      d.academic_year,
      d.remarks
    ]);

  return ContentService
    .createTextOutput(JSON.stringify({
      success: true,
      receipt: receipt
    }))
    .setMimeType(ContentService.MimeType.JSON);

}