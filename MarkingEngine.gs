// v0.3.1 — reusable validation and marking functions.
const SUPPORTED_TYPES = ["MCQ", "SHORT_TEXT", "NUMERIC"];
const SUPPORTED_METHODS = ["EXACT", "NORMALISED", "ACCEPTED_LIST", "NUMERIC"];

function parseConfig(cell, questionID, name) {
  if (String(cell || "").trim() === "") return {};
  try {
    const obj = JSON.parse(cell);
    if (!obj || Array.isArray(obj) || typeof obj !== "object") throw Error();
    return obj;
  } catch (_) {
    throw new Error("Invalid " + name + " for " + questionID + ".");
  }
}

function normaliseText(value, config) {
  let text = String(value);
  if (config.trimWhitespace !== false) text = text.trim();
  if (config.collapseWhitespace === true) text = text.replace(/\s+/g, " ");
  if (config.ignoreCase === true) text = text.toLowerCase();
  return text;
}

// Decimal numbers only; reject hexadecimal, binary prefixes, Infinity,
// empty strings, units and commas. Scientific notation is not enabled yet.
function decimalValue(value) {
  if (typeof value !== "string" && typeof value !== "number") return null;
  const s = String(value).trim();
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function validationType(q) {
  return String(q.validationConfig.type || "").toUpperCase();
}

function validateQuestionDefinition(q) {
  if (!["MCQ", "SHORT_TEXT", "NUMERIC"].includes(q.questionType)) return false;
  if (!SUPPORTED_METHODS.includes(q.markingMethod)) return false;
  if (!Number.isFinite(q.maxScore) || q.maxScore <= 0 || ![1,2,3].includes(q.level)) return false;
  if (!q.question.trim()) return false;

  const c = q.markingConfig;
  const v = q.validationConfig;
  const type = validationType(q);

  if (q.questionType === "MCQ") {
    if (q.markingMethod !== "EXACT" || !["A","B","C","D"].includes(q.correctAnswer.trim().toUpperCase())) return false;
    if (Object.values(q.options).some(o => !String(o).trim())) return false;
  } else if (q.questionType === "NUMERIC" && q.markingMethod !== "NUMERIC") return false;

  if (q.markingMethod === "ACCEPTED_LIST" &&
      (!Array.isArray(c.acceptedAnswers) || !c.acceptedAnswers.length ||
       c.acceptedAnswers.some(a => typeof a !== "string" || !a.trim()))) return false;
  if (q.markingMethod === "NUMERIC") {
    if (typeof c.expectedValue !== "number" || !Number.isFinite(c.expectedValue)) return false;
    if (c.tolerance !== undefined &&
        (typeof c.tolerance !== "number" || !Number.isFinite(c.tolerance) || c.tolerance < 0)) return false;
  } else if (q.markingMethod !== "ACCEPTED_LIST" && !q.correctAnswer.trim()) return false;

  if (!["", "REGEX", "INTEGER", "NUMERIC"].includes(type)) return false;
  if (v.message !== undefined && typeof v.message !== "string") return false;
  if (type === "REGEX") {
    if (typeof v.pattern !== "string" || !v.pattern.length) return false;
    try { new RegExp(v.pattern); } catch (_) { return false; }
  }
  return true;
}

// Blank answers are valid for submission but receive zero marks.
// This function checks format only. It must not reveal correctness.
function validateAnswer(q, answer) {
  if (typeof answer !== "string") return {valid:false, message:"Enter a text answer."};
  if (answer.length > 2000) return {valid:false, message:"Answer is too long."};
  const s = answer.trim();
  if (!s) return {valid:true, blank:true};
  if (q.questionType === "MCQ" && !["A","B","C","D"].includes(s.toUpperCase())) {
    return {valid:false, message:"Select one of the four options."};
  }

  const v = q.validationConfig;
  const type = validationType(q);
  let valid = true;
  switch (type) {
    case "REGEX": valid = new RegExp(v.pattern).test(s); break;
    case "INTEGER": valid = /^[+-]?\d+$/.test(s) && decimalValue(s) !== null; break;
    case "NUMERIC": valid = decimalValue(s) !== null; break;
    case "": break;
    default: throw new Error("Unsupported validation configuration.");
  }
  if (q.questionType === "NUMERIC" && decimalValue(s) === null) valid = false;
  return valid ? {valid:true, blank:false}
    : {valid:false, message:v.message || "Enter a valid answer in the requested format."};
}

function markAnswer(q, answer) {
  const validation = validateAnswer(q, answer);
  if (!validation.valid) return {valid:false, message:validation.message};
  if (validation.blank) return {valid:true, score:0, maxScore:q.maxScore};
  const c = q.markingConfig;
  let correct = false;
  switch (q.markingMethod) {
    case "EXACT":
      correct = q.questionType === "MCQ"
        ? answer.trim().toUpperCase() === q.correctAnswer.trim().toUpperCase()
        : answer.trim() === q.correctAnswer.trim();
      break;
    case "NORMALISED":
      correct = normaliseText(answer,c) === normaliseText(q.correctAnswer,c);
      break;
    case "ACCEPTED_LIST":
      correct = c.acceptedAnswers.some(a => normaliseText(answer,c) === normaliseText(a,c));
      break;
    case "NUMERIC": {
      const n = decimalValue(answer);
      correct = n !== null && Math.abs(n-c.expectedValue) <= (c.tolerance || 0);
      break;
    }
    default: throw new Error("Unsupported marking method.");
  }
  return {valid:true, score:correct ? q.maxScore : 0, maxScore:q.maxScore};
}

// Return only display configuration and public validation rules.
// Do not send CorrectAnswer, Explanation or MarkingConfig before submission.
function publicQuestion(q) {
  const v = q.validationConfig;
  let validation = {};
  if (validationType(q)) {
    validation = {type:validationType(q), message:v.message || ""};
    if (validation.type === "REGEX") validation.pattern = v.pattern;
  }
  return {
    questionID:q.questionID, questionType:q.questionType, question:q.question,
    options:q.questionType === "MCQ" ? q.options : null,
    maxScore:q.maxScore, validationConfig:validation,
    questionConfig:{} // Reserved; whitelist future presentation properties.
  };
}
