const SPREADSHEET_ID = "PASTE_PERSONAL_SPREADSHEET_ID_HERE";
const VERSION = "0.3.1";
const QUIZ_SIZE = 5;
const SESSION_DURATION = 21600;

function doGet() {
  return respond({success:true, version:VERSION, message:"G3 Computing Mastery Backend is online."});
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    switch (data.action) {
      case "login": return respond(login(data));
      case "logout": return respond(logout(data));
      case "getTopics": return respond(getTopics(data));
      case "startQuiz": return respond(startQuiz(data));
      case "submitQuiz": return respond(submitQuiz(data));
      case "getHistory": return respond(getHistory(data));
      case "getAttemptDetails": return respond(getAttemptDetails(data));
      default: throw new Error("Unknown API action.");
    }
  } catch (error) {
    console.error(error);
    return respond({success:false, message:error.message || "Request failed."});
  }
}

function respond(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function getSheet(name) {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(name);
  if (!sheet) throw new Error("Missing worksheet: " + name);
  return sheet;
}
function getRows(name) {
  return getSheet(name).getDataRange().getDisplayValues().slice(1);
}
function newID() { return Utilities.getUuid(); }
function shuffle(items) {
  const result = items.slice();
  for (let i=result.length-1;i>0;i--) {
    const j=Math.floor(Math.random()*(i+1));
    [result[i],result[j]]=[result[j],result[i]];
  }
  return result;
}
function withLock(callback) {
  const lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try { const result=callback(); SpreadsheetApp.flush(); return result; }
  finally { lock.releaseLock(); }
}
// An apostrophe forces text storage, preserving leading zeroes and preventing
// spreadsheet formula interpretation of student-supplied answers.
function sheetText(value) {
  return value === "" ? "" : "'" + String(value);
}

// -------- Authentication (dummy accounts only) --------
function login(data) {
  const user=getRows("Users").find(row=>row[1]===String(data.username) && row[2]===String(data.password) && row[0]);
  if (!user) throw new Error("Invalid username or password.");
  const token=newID();
  CacheService.getScriptCache().put("session_"+token,user[0],SESSION_DURATION);
  return {success:true,token:token,userID:user[0],username:user[1],role:user[3]};
}
function authenticate(token) {
  if (typeof token !== "string" || !token) throw new Error("Login required.");
  const id=CacheService.getScriptCache().get("session_"+token);
  if (!id) throw new Error("Session expired. Please log in again.");
  return id;
}
function logout(data) {
  if (typeof data.token === "string" && data.token) CacheService.getScriptCache().remove("session_"+data.token);
  return {success:true};
}

// -------- Question bank --------
function readQuestions() {
  const seen=new Set();
  return getRows("Questions").filter(row=>row[0]).map(row=>{
    const id=row[0];
    if (seen.has(id)) throw new Error("Duplicate question ID: "+id);
    seen.add(id);
    const questionType=String(row[3]||"").trim().toUpperCase();
    const active=String(row[12]||"").trim().toUpperCase()==="TRUE";
    const q={
      questionID:id,topicID:row[1],level:Number(row[2]),questionType:questionType,
      question:row[4]||"",
      options:{A:row[5]||"",B:row[6]||"",C:row[7]||"",D:row[8]||""},
      correctAnswer:row[9]||"",explanation:row[10]||"",maxScore:Number(row[11]),active:active,
      markingMethod:String(row[13]||(questionType==="MCQ"?"EXACT":"")).trim().toUpperCase(),
      questionConfig:parseConfig(row[14],id,"QuestionConfig"),
      markingConfig:parseConfig(row[15],id,"MarkingConfig"),
      validationConfig:parseConfig(row[16],id,"ValidationConfig")
    };
    return q;
  });
}
function isAvailable(q) { return q.active && validateQuestionDefinition(q); }

function getTopics(data) {
  authenticate(data.token);
  const topics=getRows("Topics"), questions=readQuestions().filter(isAvailable), chapters={};
  topics.forEach(row=>{
    if (!row[0] || !row[1]) return;
    const ch=row[1];
    if (!chapters[ch]) chapters[ch]={chapter:ch,levels:{1:0,2:0,3:0}};
    questions.filter(q=>q.topicID===row[0]).forEach(q=>chapters[ch].levels[q.level]++);
  });
  return {success:true,chapters:Object.values(chapters).sort((a,b)=>Number(a.chapter)-Number(b.chapter))};
}

// -------- Start quiz --------
function startQuiz(data) {
  const userID=authenticate(data.token), chapter=String(data.chapter), level=Number(data.level);
  if (![1,2,3].includes(level)) throw new Error("Invalid level.");
  const ids=getRows("Topics").filter(row=>row[1]===chapter).map(row=>row[0]);
  if (!ids.length) throw new Error("Invalid chapter.");
  const selected=shuffle(readQuestions().filter(q=>isAvailable(q)&&q.level===level&&ids.includes(q.topicID))).slice(0,QUIZ_SIZE);
  if (!selected.length) throw new Error("No questions are available for this selection.");
  const attemptID=newID(), maxScore=selected.reduce((n,q)=>n+q.maxScore,0);
  withLock(()=>{
    getSheet("Attempts").appendRow([attemptID,userID,chapter,level,new Date(),"",selected.length,"",maxScore,"IN_PROGRESS"]);
    const rows=selected.map((q,i)=>[newID(),attemptID,q.questionID,i+1,"","",q.maxScore,""]);
    const sheet=getSheet("Responses");
    sheet.getRange(sheet.getLastRow()+1,1,rows.length,8).setValues(rows);
  });
  return {success:true,attemptID:attemptID,chapter:chapter,level:level,questionCount:selected.length,maxScore:maxScore,
    questions:selected.map(publicQuestion)};
}

// -------- Submit quiz --------
function submitQuiz(data) {
  const userID=authenticate(data.token);
  if (!Array.isArray(data.answers)) throw new Error("Invalid answer data.");
  return withLock(()=>{
    const attempts=getRows("Attempts");
    const attemptIndex=attempts.findIndex(r=>r[0]===data.attemptID && r[1]===userID);
    if (attemptIndex<0) throw new Error("Attempt not found.");
    const attempt=attempts[attemptIndex];
    if (attempt[9]!=="IN_PROGRESS") throw new Error("This attempt has already been submitted.");
    const rows=getRows("Responses").map((row,i)=>({row:row,sheetRow:i+2}))
      .filter(x=>x.row[1]===data.attemptID).sort((a,b)=>Number(a.row[3])-Number(b.row[3]));
    if (!rows.length || rows.length!==Number(attempt[6])) throw new Error("Incomplete attempt record.");
    const assigned=new Set(rows.map(x=>x.row[2]));
    if (assigned.size!==rows.length) throw new Error("Invalid assigned question record.");
    const answers=new Map();
    data.answers.forEach(item=>{
      if (!item || !assigned.has(item.questionID)) throw new Error("Unassigned question submitted.");
      if (answers.has(item.questionID)) throw new Error("Duplicate question submitted.");
      if (typeof item.answer!=="string") throw new Error("Invalid answer data.");
      answers.set(item.questionID,item.answer);
    });
    const questionMap=new Map(readQuestions().map(q=>[q.questionID,q]));
    const validationErrors=[];
    const results=[];
    // Validate the entire quiz first. No marks or answers are written
    // if ANY nonblank answer has a format error.
    rows.forEach(item=>{
      const questionID=item.row[2], q=questionMap.get(questionID);
      if (!q || !validateQuestionDefinition(q)) throw new Error("Assigned question is missing or has invalid configuration.");
      if (q.maxScore!==Number(item.row[6])) throw new Error("Question marks changed during this attempt.");
      const answer=answers.get(questionID)||"";
      const mark=markAnswer(q,answer);
      if (!mark.valid) {
        validationErrors.push({questionID:questionID,questionOrder:Number(item.row[3]),message:mark.message});
      } else {
        results.push({sheetRow:item.sheetRow,questionID:questionID,questionOrder:Number(item.row[3]),
          questionType:q.questionType,question:q.question,options:q.questionType==="MCQ"?q.options:null,
          studentAnswer:answer,correctAnswer:q.correctAnswer,score:mark.score,maxScore:mark.maxScore,feedback:q.explanation});
      }
    });
    if (validationErrors.length) return {
      success:false, code:"VALIDATION_ERROR",
      message:"Please correct the answer formats before submitting.", validationErrors:validationErrors
    };
    const score=results.reduce((n,r)=>n+r.score,0), maxScore=results.reduce((n,r)=>n+r.maxScore,0);
    const sheet=getSheet("Responses");
    results.forEach(r=>sheet.getRange(r.sheetRow,5,1,4).setValues([[
      sheetText(r.studentAnswer),r.score,r.maxScore,sheetText(r.feedback)
    ]]));
    SpreadsheetApp.flush();
    getSheet("Attempts").getRange(attemptIndex+2,6,1,5).setValues([[
      new Date(),results.length,score,maxScore,"COMPLETED"
    ]]);
    return {success:true,attemptID:data.attemptID,score:score,maxScore:maxScore,
      percentage:Math.round(score/maxScore*100),
      results:results.map(r=>{const {sheetRow,...result}=r;return result;})};
  });
}

// -------- History --------
function getHistory(data) {
  const userID=authenticate(data.token);
  const attempts=getRows("Attempts").filter(r=>r[1]===userID && r[9]==="COMPLETED").reverse().map(r=>({
    attemptID:r[0],chapter:r[2],level:Number(r[3]),startTime:r[4],endTime:r[5],
    questionCount:Number(r[6]),score:Number(r[7]),maxScore:Number(r[8]),status:r[9],
    percentage:Math.round(Number(r[7])/Number(r[8])*100)
  }));
  return {success:true,attempts:attempts};
}
function getAttemptDetails(data) {
  const userID=authenticate(data.token);
  const a=getRows("Attempts").find(r=>r[0]===data.attemptID&&r[1]===userID&&r[9]==="COMPLETED");
  if (!a) throw new Error("Completed attempt not found.");
  const map=new Map(readQuestions().map(q=>[q.questionID,q]));
  const responses=getRows("Responses").filter(r=>r[1]===data.attemptID)
    .sort((a,b)=>Number(a[3])-Number(b[3])).map(r=>{
      const q=map.get(r[2]);
      return {questionID:r[2],questionOrder:Number(r[3]),questionType:q?q.questionType:"",
        question:q?q.question:"Question unavailable",options:q&&q.questionType==="MCQ"?q.options:null,
        studentAnswer:r[4],score:Number(r[5]),maxScore:Number(r[6]),feedback:r[7]};
    });
  return {success:true,attemptID:data.attemptID,score:Number(a[7]),maxScore:Number(a[8]),responses:responses};
}
