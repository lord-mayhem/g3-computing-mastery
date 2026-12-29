// Run these functions individually from the Apps Script editor.
function assertTest(condition, message) {
  if (!condition) throw new Error("TEST FAILED: "+message);
}
function testConnection() {
  const headers={
    Users:["UserID","Username","Password","Role"],
    Topics:["TopicID","Chapter","Subtopic"],
    Questions:["QuestionID","TopicID","Level","QuestionType","Question","OptionA","OptionB","OptionC","OptionD","CorrectAnswer","Explanation","MaxScore","Active","MarkingMethod","QuestionConfig","MarkingConfig","ValidationConfig"],
    Attempts:["AttemptID","UserID","Chapter","Level","StartTime","EndTime","QuestionCount","Score","MaxScore","Status"],
    Responses:["ResponseID","AttemptID","QuestionID","QuestionOrder","StudentAnswer","Score","MaxScore","Feedback"]
  };
  Object.keys(headers).forEach(name=>{
    const expected=headers[name];
    const actual=getSheet(name).getRange(1,1,1,expected.length).getDisplayValues()[0];
    expected.forEach((h,i)=>assertTest(actual[i]===h,name+" column "+(i+1)+": expected "+h));
    Logger.log(name+": Connected. Headers correct.");
  });
  const qs=readQuestions(), topics=new Set(getRows("Topics").map(r=>r[0]));
  qs.filter(q=>q.active).forEach(q=>{
    assertTest(topics.has(q.topicID),q.questionID+": unknown topic");
    assertTest(validateQuestionDefinition(q),q.questionID+": invalid question configuration");
  });
  const active=qs.filter(isAvailable);
  const counts={MCQ:0,SHORT_TEXT:0,NUMERIC:0};
  active.forEach(q=>counts[q.questionType]++);
  Logger.log("Total questions: "+qs.length);
  Logger.log("Available MCQ: "+counts.MCQ);
  Logger.log("Available SHORT_TEXT: "+counts.SHORT_TEXT);
  Logger.log("Available NUMERIC: "+counts.NUMERIC);
  Logger.log("ALL DATABASE CHECKS PASSED.");
}
function testValidationEngine() {
  const map=new Map(readQuestions().map(q=>[q.questionID,q]));
  const examples=[
    ["Q025","RAM",true],["Q025","ROM",true],["Q025","",true],
    ["Q027","53",true],["Q027","52",true],["Q027","abc",false],["Q027","53.5",false],
    ["Q028","11001",true],["Q028","11000",true],["Q028","11002",false],["Q028","1101",false],
    ["Q029","2f",true],["Q029","2G",false],
    ["Q030","2.44",true],["Q030","2.45",true],["Q030","2.4",false],["Q030","2.440",false],["Q030","2.44 KiB",false],
    ["Q031","16",true],["Q031","",true],["Q031","0x10",false],["Q031","Infinity",false]
  ];
  examples.forEach(([id,answer,expected])=>{
    assertTest(map.has(id),"missing "+id);
    assertTest(validateAnswer(map.get(id),answer).valid===expected,id+" format check for "+JSON.stringify(answer));
  });
  Logger.log("ALL "+examples.length+" VALIDATION TESTS PASSED.");
}
function testMarkingEngine() {
  const map=new Map(readQuestions().map(q=>[q.questionID,q]));
  const examples=[
    ["Q001","A",1],["Q001","B",0],["Q001","",0],
    ["Q025","RAM",1],["Q025","ram",1],["Q025","  Random   Access Memory  ",1],
    ["Q025","Random-Access Memory",1],["Q025","ROM",0],["Q025","",0],
    ["Q026","central processing unit",1],["Q026","Central Program Unit",0],
    ["Q027","53",1],["Q027","52",0],
    ["Q028","11001",1],["Q028","11000",0],
    ["Q029","2f",1],["Q029","2F",1],["Q029","2E",0],
    ["Q030","2.44",1],["Q030","2.45",0],
    ["Q031","16",1],["Q031","15",0],
    ["Q032","Exclusive OR gate",1],["Q032","OR",0],["Q032","",0]
  ];
  examples.forEach(([id,answer,expected])=>{
    assertTest(map.has(id),"missing "+id);
    const r=markAnswer(map.get(id),answer);
    assertTest(r.valid && r.score===expected,id+" marking "+JSON.stringify(answer));
  });
  // Also test tolerance independently of the two-decimal-place validation.
  const q={...map.get("Q030"),validationConfig:{},markingConfig:{expectedValue:2.44,tolerance:0.005}};
  assertTest(markAnswer(q,"2.442").score===1,"within tolerance");
  assertTest(markAnswer(q,"2.45").score===0,"outside tolerance");
  Logger.log("ALL "+(examples.length+2)+" MARKING TESTS PASSED.");
}
function testQuizEngine() {
  const first=login({username:"student01",password:"1234"});
  let second=null;
  try {
    const topics=getTopics({token:first.token});
    Logger.log("Available chapters: "+JSON.stringify(topics.chapters));
    const quiz=startQuiz({token:first.token,chapter:"2",level:2});
    assertTest(quiz.questionCount===4,"Chapter 2 Level 2 should have 4 questions");
    const map=new Map(readQuestions().map(q=>[q.questionID,q]));
    assertTest(new Set(quiz.questions.map(q=>q.questionID)).size===4,"duplicate question");
    quiz.questions.forEach(q=>{
      assertTest(!("correctAnswer" in q) && !("markingConfig" in q) && !("explanation" in q),"answer key leaked");
    });
    const answers=quiz.questions.map(q=>({questionID:q.questionID,answer:map.get(q.questionID).correctAnswer}));
    const bin=answers.find(a=>a.questionID==="Q028");
    assertTest(!!bin,"missing Q028");
    bin.answer="11002";
    let result=submitQuiz({token:first.token,attemptID:quiz.attemptID,answers:answers});
    assertTest(!result.success && result.code==="VALIDATION_ERROR","invalid format accepted");
    assertTest(result.validationErrors[0].questionID==="Q028","wrong validation error");
    const inProgress=getRows("Attempts").find(r=>r[0]===quiz.attemptID);
    assertTest(inProgress[9]==="IN_PROGRESS" && inProgress[7]==="","validation changed attempt");
    assertTest(getRows("Responses").filter(r=>r[1]===quiz.attemptID).every(r=>r[4]===""&&r[5]===""),"validation wrote answers");
    Logger.log("Invalid response blocked; attempt and responses unchanged.");

    bin.answer="11000"; // Well formed but wrong; the other three are correct.
    result=submitQuiz({token:first.token,attemptID:quiz.attemptID,answers:answers});
    assertTest(result.success && result.score===3 && result.maxScore===4,"expected 3/4");
    Logger.log("Corrected submission: 3/4.");
    const history=getHistory({token:first.token});
    assertTest(history.attempts.some(a=>a.attemptID===quiz.attemptID),"history missing");
    const detail=getAttemptDetails({token:first.token,attemptID:quiz.attemptID});
    assertTest(detail.responses.length===4 && detail.responses.find(r=>r.questionID==="Q028").studentAnswer==="11000","response not preserved");
    let rejected=false;
    try { submitQuiz({token:first.token,attemptID:quiz.attemptID,answers:answers}); }
    catch(e) { rejected=e.message==="This attempt has already been submitted."; }
    assertTest(rejected,"duplicate submission accepted");

    // Mixed MCQ/numerical quiz; leave the numerical answer blank.
    const mixed=startQuiz({token:first.token,chapter:"3",level:2});
    assertTest(mixed.questions.length===4 && mixed.questions.some(q=>q.questionType==="MCQ") &&
      mixed.questions.some(q=>q.questionType==="NUMERIC"),"mixed quiz missing type");
    const mixedAnswers=mixed.questions.map(q=>({questionID:q.questionID,answer:q.questionType==="NUMERIC"?"":map.get(q.questionID).correctAnswer}));
    const mixedResult=submitQuiz({token:first.token,attemptID:mixed.attemptID,answers:mixedAnswers});
    assertTest(mixedResult.success && mixedResult.score===3 && mixedResult.maxScore===4,"mixed quiz score");
    Logger.log("Mixed MCQ/numerical quiz with blank answer: 3/4.");

    second=login({username:"student02",password:"1234"});
    assertTest(!getHistory({token:second.token}).attempts.some(a=>a.attemptID===quiz.attemptID),"history isolation");
    rejected=false;
    try { getAttemptDetails({token:second.token,attemptID:quiz.attemptID}); }
    catch(e) { rejected=e.message==="Completed attempt not found."; }
    assertTest(rejected,"detail isolation");
    Logger.log("History, duplicate submission prevention and account isolation: Passed.");
    Logger.log("ALL QUIZ ENGINE TESTS PASSED.");
  } finally {
    logout({token:first.token});
    if(second) logout({token:second.token});
  }
}
