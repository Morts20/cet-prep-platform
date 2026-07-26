import React, {
  useState,
  useEffect,
  useMemo,
  useRef,
  useCallback,
} from "react";
import * as XLSX from "xlsx";
import {
  Calculator,
  FlaskConical,
  Languages,
  BookMarked,
  Clock,
  CheckCircle2,
  XCircle,
  Circle,
  ChevronRight,
  ChevronLeft,
  Flag,
  Upload,
  AlertTriangle,
  ArrowLeft,
  RotateCcw,
  ListChecks,
  TrendingUp,
  TrendingDown,
  FileSpreadsheet,
  Info,
  Sparkles,
  Timer as TimerIcon,
  GraduationCap,
  Target,
  CircleAlert,
  CheckCircle,
  FileWarning,
} from "lucide-react";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
  Cell,
} from "recharts";

/* =========================================================================
   UTILITIES
   ========================================================================= */

const cx = (...parts) => parts.filter(Boolean).join(" ");

let __uidCounter = 1;
const uid = (prefix = "id") =>
  `${prefix}-${__uidCounter++}-${Math.random().toString(36).slice(2, 7)}`;

function normalizeText(s) {
  return (s || "")
    .toLowerCase()
    .normalize("NFKD")
    .replace(/[^\w\s]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

// Dice coefficient over character bigrams — lightweight near-duplicate detector,
// good enough to flag near-identical question text without an external library.
function bigramSimilarity(a, b) {
  const na = normalizeText(a);
  const nb = normalizeText(b);
  if (!na || !nb) return 0;
  if (na === nb) return 1;
  const bigrams = (s) => {
    const out = [];
    for (let i = 0; i < s.length - 1; i++) out.push(s.slice(i, i + 2));
    return out;
  };
  const ba = bigrams(na);
  const bb = bigrams(nb);
  if (ba.length === 0 || bb.length === 0) return 0;
  const counts = new Map();
  ba.forEach((g) => counts.set(g, (counts.get(g) || 0) + 1));
  let matches = 0;
  bb.forEach((g) => {
    const c = counts.get(g) || 0;
    if (c > 0) {
      matches++;
      counts.set(g, c - 1);
    }
  });
  return (2 * matches) / (ba.length + bb.length);
}

function shuffleArray(arr, rng = Math.random) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

// Returns a session copy of a question with A–D choice order shuffled,
// remapping correctAnswer to whichever new letter now holds the right text.
function shuffleChoices(question) {
  const letters = ["A", "B", "C", "D"];
  const entries = letters.map((L) => ({
    text: question.choices[L],
    wasCorrect: L === question.correctAnswer,
  }));
  const shuffled = shuffleArray(entries);
  const newChoices = {};
  let newCorrect = question.correctAnswer;
  shuffled.forEach((entry, idx) => {
    const L = letters[idx];
    newChoices[L] = entry.text;
    if (entry.wasCorrect) newCorrect = L;
  });
  return { ...question, choices: newChoices, correctAnswer: newCorrect };
}

function formatClock(totalSeconds) {
  const s = Math.max(0, Math.round(totalSeconds));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const sec = s % 60;
  const pad = (n) => String(n).padStart(2, "0");
  return h > 0 ? `${h}:${pad(m)}:${pad(sec)}` : `${pad(m)}:${pad(sec)}`;
}

function tierForAccuracy(pct) {
  if (pct >= 80) return "Strong";
  if (pct >= 50) return "Needs Improvement";
  return "Least Mastered";
}

const TIER_COLOR = {
  Strong: {
    text: "text-emerald-700",
    bg: "bg-emerald-50",
    ring: "ring-emerald-200",
    bar: "#0d9488",
  },
  "Needs Improvement": {
    text: "text-amber-700",
    bg: "bg-amber-50",
    ring: "ring-amber-200",
    bar: "#b45309",
  },
  "Least Mastered": {
    text: "text-red-800",
    bg: "bg-red-50",
    ring: "ring-red-200",
    bar: "#991b1b",
  },
};

/* =========================================================================
   SECTION CONFIG
   ========================================================================= */

const SECTIONS = [
  {
    key: "math",
    label: "Math",
    icon: Calculator,
    questionsPerTest: 60,
    timeLimitMinutes: 60,
    accent: "#7f1d1d",
    accentSoft: "#fef2f2",
  },
  {
    key: "science",
    label: "Science",
    icon: FlaskConical,
    questionsPerTest: 60,
    timeLimitMinutes: 60,
    accent: "#7f1d1d",
    accentSoft: "#fef2f2",
  },
  {
    key: "language",
    label: "Language Proficiency",
    icon: Languages,
    questionsPerTest: 100,
    timeLimitMinutes: 90,
    accent: "#7f1d1d",
    accentSoft: "#fef2f2",
  },
  {
    key: "reading",
    label: "Reading Comprehension",
    icon: BookMarked,
    questionsPerTest: 60,
    timeLimitMinutes: 75,
    accent: "#7f1d1d",
    accentSoft: "#fef2f2",
  },
];

const SECTION_BY_KEY = Object.fromEntries(SECTIONS.map((s) => [s.key, s]));
const TEST_NUMBERS = [1, 2, 3, 4, 5, 6, 7];
const testType = (testNumber) => (testNumber <= 2 ? "Diagnostic" : "Regular");

function sectionCode(key) {
  return { math: "MATH", science: "SCI", language: "LANG", reading: "READ" }[
    key
  ];
}

/* =========================================================================
   SEED QUESTION BANK — hand-written, hand-verified starter content.
   Covers Test 1 (Diagnostic) and Test 3 (Regular) for every section.
   Everything else is real and clickable but shows "no questions yet"
   until content is imported — see MASTER BUILD PROMPT §5 / this file's
   companion Excel template.
   ========================================================================= */

function q(partial) {
  return {
    id: partial.id,
    section: partial.section,
    testNumber: partial.testNumber,
    testType: testType(partial.testNumber),
    questionType: "MC",
    difficulty: partial.difficulty,
    topic: partial.topic,
    subtopic: partial.subtopic || "",
    passageId: partial.passageId || null,
    passageText: partial.passageText || null,
    questionText: partial.questionText,
    choices: partial.choices,
    correctAnswer: partial.correctAnswer,
    explanation: partial.explanation,
    competency: partial.competency,
    skillTag: partial.skillTag,
    source: "Original — written for this demo bank",
    sourceType: "Original",
  };
}

const SEED_QUESTIONS = [
  // ---------------- MATH — Test 1 (Diagnostic) ----------------
  q({
    id: "MATH-T1-Q01",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Percentages",
    competency: "Numerical Reasoning",
    skillTag: "percentage-discount",
    questionText:
      "A shirt originally priced at ₱850 is on sale for 20% off. What is the sale price?",
    choices: { A: "₱680", B: "₱765", C: "₱700", D: "₱630" },
    correctAnswer: "A",
    explanation:
      "20% of ₱850 is ₱170, so the sale price is ₱850 − ₱170 = ₱680.",
  }),
  q({
    id: "MATH-T1-Q02",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Ratio & Proportion",
    competency: "Numerical Reasoning",
    skillTag: "ratio-proportion",
    questionText:
      "The ratio of boys to girls in a class is 3:5. If there are 24 boys, how many girls are there?",
    choices: { A: "32", B: "40", C: "45", D: "36" },
    correctAnswer: "B",
    explanation:
      "Since 3 parts = 24 boys, each part = 8; girls = 5 parts × 8 = 40.",
  }),
  q({
    id: "MATH-T1-Q03",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Algebra",
    subtopic: "Linear Equations",
    competency: "Algebraic Reasoning",
    skillTag: "linear-equation-one-var",
    questionText: "Solve for x: 4x − 7 = 21.",
    choices: { A: "6", B: "8", C: "7", D: "5.25" },
    correctAnswer: "C",
    explanation:
      "Add 7 to both sides to get 4x = 28, then divide by 4 to get x = 7.",
  }),
  q({
    id: "MATH-T1-Q04",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Geometry",
    subtopic: "Mensuration",
    competency: "Spatial Reasoning",
    skillTag: "rectangle-area",
    questionText:
      "A rectangular garden is 12 m long and 9 m wide. What is its area?",
    choices: { A: "96 m²", B: "108 m²", C: "120 m²", D: "21 m²" },
    correctAnswer: "B",
    explanation: "Area of a rectangle = length × width = 12 × 9 = 108 m².",
  }),
  q({
    id: "MATH-T1-Q05",
    section: "math",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Word Problems",
    subtopic: "Age Problems",
    competency: "Numerical Reasoning",
    skillTag: "age-word-problem",
    questionText:
      "Maria is twice as old as her son. In 5 years, the sum of their ages will be 61. How old is Maria now?",
    choices: { A: "34", B: "32", C: "36", D: "30" },
    correctAnswer: "A",
    explanation:
      "Let the son's age be x and Maria's be 2x; (x+5)+(2x+5)=61 gives x=17, so Maria is 2(17)=34.",
  }),
  q({
    id: "MATH-T1-Q06",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Statistics & Probability",
    subtopic: "Measures of Central Tendency",
    competency: "Data Interpretation",
    skillTag: "mean-calculation",
    questionText:
      "The scores of 5 students are 78, 85, 90, 82, and 95. What is the mean score?",
    choices: { A: "84", B: "86", C: "88", D: "85" },
    correctAnswer: "B",
    explanation:
      "The sum of the scores is 430; dividing by 5 students gives a mean of 86.",
  }),
  q({
    id: "MATH-T1-Q07",
    section: "math",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Number Sense",
    subtopic: "Fractions & Decimals",
    competency: "Numerical Reasoning",
    skillTag: "fraction-to-decimal",
    questionText:
      "What is 3/8 expressed as a decimal, rounded to the nearest hundredth?",
    choices: { A: "0.30", B: "0.36", C: "0.38", D: "0.40" },
    correctAnswer: "C",
    explanation:
      "3 ÷ 8 = 0.375, which rounds to 0.38 at the nearest hundredth.",
  }),
  q({
    id: "MATH-T1-Q08",
    section: "math",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Sequences & Series",
    competency: "Pattern Recognition",
    skillTag: "arithmetic-sequence",
    questionText: "What is the next term in the sequence 3, 7, 11, 15, __?",
    choices: { A: "17", B: "18", C: "20", D: "19" },
    correctAnswer: "D",
    explanation:
      "Each term increases by 4, so the next term after 15 is 15 + 4 = 19.",
  }),

  // ---------------- MATH — Test 3 (Regular) ----------------
  q({
    id: "MATH-T3-Q01",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Algebra",
    subtopic: "Systems of Equations",
    competency: "Algebraic Reasoning",
    skillTag: "system-of-equations",
    questionText: "If x + y = 10 and x − y = 4, what is the value of x?",
    choices: { A: "7", B: "6", C: "8", D: "5" },
    correctAnswer: "A",
    explanation: "Adding both equations eliminates y: 2x = 14, so x = 7.",
  }),
  q({
    id: "MATH-T3-Q02",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Algebra",
    subtopic: "Quadratic Equations",
    competency: "Algebraic Reasoning",
    skillTag: "quadratic-factoring",
    questionText: "One of the roots of x² − 5x + 6 = 0 is:",
    choices: { A: "1", B: "2", C: "4", D: "6" },
    correctAnswer: "B",
    explanation:
      "Factoring gives (x−2)(x−3)=0, so the roots are 2 and 3; only 2 appears among the choices.",
  }),
  q({
    id: "MATH-T3-Q03",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Geometry",
    subtopic: "Coordinate Geometry",
    competency: "Spatial Reasoning",
    skillTag: "distance-formula",
    questionText: "What is the distance between points (3, 4) and (7, 1)?",
    choices: { A: "4", B: "6", C: "5", D: "7" },
    correctAnswer: "C",
    explanation:
      "Using the distance formula, √[(7−3)²+(1−4)²] = √(16+9) = √25 = 5.",
  }),
  q({
    id: "MATH-T3-Q04",
    section: "math",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Trigonometry",
    competency: "Spatial Reasoning",
    skillTag: "right-triangle-trig",
    questionText:
      "In a right triangle, if one angle is 30° and the hypotenuse is 10, what is the length of the side opposite the 30° angle?",
    choices: { A: "5", B: "5√3", C: "10", D: "8.66" },
    correctAnswer: "A",
    explanation:
      "The side opposite a 30° angle equals the hypotenuse × sin(30°) = 10 × 0.5 = 5.",
  }),
  q({
    id: "MATH-T3-Q05",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Statistics & Probability",
    competency: "Data Interpretation",
    skillTag: "basic-probability",
    questionText:
      "A bag contains 4 red balls and 6 blue balls. What is the probability of picking a red ball at random?",
    choices: { A: "2/5", B: "3/5", C: "1/4", D: "1/2" },
    correctAnswer: "A",
    explanation:
      "There are 4 red balls out of 10 total, giving a probability of 4/10, which simplifies to 2/5.",
  }),
  q({
    id: "MATH-T3-Q06",
    section: "math",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Word Problems",
    subtopic: "Work & Rate",
    competency: "Numerical Reasoning",
    skillTag: "work-rate-problem",
    questionText:
      "Worker A can finish a job in 6 hours, and Worker B can finish the same job in 3 hours. How long will it take them to finish the job together?",
    choices: { A: "1.5 hours", B: "2.5 hours", C: "3 hours", D: "2 hours" },
    correctAnswer: "D",
    explanation:
      "Their combined rate is 1/6 + 1/3 = 1/2 of the job per hour, so together they finish in 2 hours.",
  }),
  q({
    id: "MATH-T3-Q07",
    section: "math",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Word Problems",
    subtopic: "Mixture Problems",
    competency: "Numerical Reasoning",
    skillTag: "mixture-problem",
    questionText:
      "How many liters of a 10% salt solution must be added to 5 liters of a 40% salt solution to make a 20% salt solution?",
    choices: { A: "5", B: "8", C: "10", D: "12" },
    correctAnswer: "C",
    explanation:
      "Setting 0.10x + 0.40(5) = 0.20(x+5) and solving gives x = 10 liters.",
  }),
  q({
    id: "MATH-T3-Q08",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Exponents & Radicals",
    competency: "Algebraic Reasoning",
    skillTag: "exponent-rules",
    questionText: "Simplify: (2³)(2⁴) ÷ 2².",
    choices: { A: "16", B: "64", C: "128", D: "32" },
    correctAnswer: "D",
    explanation:
      "Adding and subtracting exponents with the same base gives 2^(3+4−2) = 2⁵ = 32.",
  }),
  q({
    id: "MATH-T3-Q09",
    section: "math",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Algebra",
    subtopic: "Inequalities",
    competency: "Algebraic Reasoning",
    skillTag: "linear-inequality",
    questionText: "Solve for x: 3x − 4 ≤ 11.",
    choices: { A: "x ≤ 5", B: "x ≥ 5", C: "x ≤ 4", D: "x ≤ 15" },
    correctAnswer: "A",
    explanation:
      "Adding 4 to both sides gives 3x ≤ 15, and dividing by 3 gives x ≤ 5.",
  }),
  q({
    id: "MATH-T3-Q10",
    section: "math",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Statistics & Probability",
    subtopic: "Data Interpretation",
    competency: "Data Interpretation",
    skillTag: "percentage-of-survey",
    questionText:
      "A survey of 200 students found that 120 prefer online classes. What percentage of students prefer online classes?",
    choices: { A: "50%", B: "55%", C: "60%", D: "65%" },
    correctAnswer: "C",
    explanation: "120 out of 200 is 120/200 = 0.60, or 60%.",
  }),

  // ---------------- SCIENCE — Test 1 (Diagnostic) ----------------
  q({
    id: "SCI-T1-Q01",
    section: "science",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Biology",
    subtopic: "Cell Biology",
    competency: "Scientific Reasoning",
    skillTag: "cell-organelles",
    questionText:
      "Which cell organelle is primarily responsible for producing ATP through cellular respiration?",
    choices: {
      A: "Mitochondrion",
      B: "Ribosome",
      C: "Golgi apparatus",
      D: "Nucleus",
    },
    correctAnswer: "A",
    explanation:
      "The mitochondrion breaks down glucose in the presence of oxygen to produce ATP, the cell's main energy currency.",
  }),
  q({
    id: "SCI-T1-Q02",
    section: "science",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Biology",
    subtopic: "Human Biology",
    competency: "Scientific Reasoning",
    skillTag: "blood-types",
    questionText: "Which blood type is known as the 'universal donor'?",
    choices: { A: "AB", B: "A", C: "O-negative", D: "B-positive" },
    correctAnswer: "C",
    explanation:
      "O-negative blood lacks A, B, and Rh antigens, so it can typically be given to patients of any blood type in an emergency.",
  }),
  q({
    id: "SCI-T1-Q03",
    section: "science",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Chemistry",
    subtopic: "Atomic Structure",
    competency: "Scientific Reasoning",
    skillTag: "atomic-number",
    questionText: "What does the atomic number of an element equal?",
    choices: {
      A: "Number of protons",
      B: "Number of neutrons",
      C: "Atomic mass",
      D: "Number of electrons + neutrons",
    },
    correctAnswer: "A",
    explanation:
      "The atomic number is defined as the number of protons in an atom's nucleus, which also determines the element's identity.",
  }),
  q({
    id: "SCI-T1-Q04",
    section: "science",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Chemistry",
    subtopic: "Matter",
    competency: "Scientific Reasoning",
    skillTag: "physical-vs-chemical-change",
    questionText: "Which of the following is a physical change?",
    choices: {
      A: "Rusting of iron",
      B: "Burning of paper",
      C: "Melting of ice",
      D: "Digestion of food",
    },
    correctAnswer: "C",
    explanation:
      "Melting ice only changes water's state from solid to liquid without altering its chemical composition, unlike the other options.",
  }),
  q({
    id: "SCI-T1-Q05",
    section: "science",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Physics",
    subtopic: "Newton's Laws",
    competency: "Scientific Reasoning",
    skillTag: "newtons-first-law",
    questionText:
      "According to Newton's First Law, an object at rest will remain at rest unless acted upon by:",
    choices: {
      A: "Gravity alone",
      B: "An unbalanced (net) force",
      C: "Friction only",
      D: "Its own mass",
    },
    correctAnswer: "B",
    explanation:
      "Newton's First Law states that an object stays at rest or in uniform motion unless a net external force changes its state.",
  }),
  q({
    id: "SCI-T1-Q06",
    section: "science",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Physics",
    subtopic: "Units & Measurement",
    competency: "Scientific Reasoning",
    skillTag: "si-units",
    questionText: "What is the SI unit of force?",
    choices: { A: "Joule", B: "Watt", C: "Newton", D: "Pascal" },
    correctAnswer: "C",
    explanation:
      "Force is measured in newtons (N), defined as the force needed to accelerate 1 kg at 1 m/s².",
  }),
  q({
    id: "SCI-T1-Q07",
    section: "science",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Earth & Space",
    subtopic: "Earth Structure",
    competency: "Scientific Reasoning",
    skillTag: "earth-layers",
    questionText:
      "Which layer of the Earth is primarily liquid and generates Earth's magnetic field?",
    choices: { A: "Crust", B: "Mantle", C: "Inner core", D: "Outer core" },
    correctAnswer: "D",
    explanation:
      "The outer core is molten iron and nickel, and its movement generates Earth's magnetic field, unlike the solid inner core.",
  }),
  q({
    id: "SCI-T1-Q08",
    section: "science",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Earth & Space",
    subtopic: "Astronomy",
    competency: "Scientific Reasoning",
    skillTag: "solar-system-facts",
    questionText: "Which planet is known as the 'Red Planet'?",
    choices: { A: "Venus", B: "Mars", C: "Jupiter", D: "Mercury" },
    correctAnswer: "B",
    explanation:
      "Mars appears red due to iron oxide (rust) covering much of its surface.",
  }),

  // ---------------- SCIENCE — Test 3 (Regular) ----------------
  q({
    id: "SCI-T3-Q01",
    section: "science",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Biology",
    subtopic: "Photosynthesis",
    competency: "Scientific Reasoning",
    skillTag: "photosynthesis-energy-source",
    questionText:
      "During photosynthesis, plants convert carbon dioxide and water into glucose and oxygen using energy from:",
    choices: {
      A: "Sunlight",
      B: "Chlorophyll only",
      C: "Soil nutrients",
      D: "Nitrogen gas",
    },
    correctAnswer: "A",
    explanation:
      "Sunlight provides the energy that chlorophyll captures to drive the chemical reactions of photosynthesis.",
  }),
  q({
    id: "SCI-T3-Q02",
    section: "science",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Biology",
    subtopic: "Genetics",
    competency: "Scientific Reasoning",
    skillTag: "monohybrid-cross",
    questionText:
      "In genetics, if both parents are heterozygous (Aa) for a trait, what fraction of their offspring is expected to show the recessive phenotype?",
    choices: { A: "1/2", B: "1/4", C: "3/4", D: "1/3" },
    correctAnswer: "B",
    explanation:
      "A Punnett square for Aa × Aa gives a genotype ratio of 1 AA : 2 Aa : 1 aa, so 1/4 of offspring are expected to show the recessive trait.",
  }),
  q({
    id: "SCI-T3-Q03",
    section: "science",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Chemistry",
    subtopic: "Balancing Equations",
    competency: "Scientific Reasoning",
    skillTag: "balancing-equations",
    questionText:
      "Balance the equation: __H₂ + __O₂ → __H₂O. What coefficient goes before H₂O?",
    choices: { A: "1", B: "4", C: "2", D: "3" },
    correctAnswer: "C",
    explanation:
      "The balanced equation is 2H₂ + O₂ → 2H₂O, so the coefficient before H₂O is 2.",
  }),
  q({
    id: "SCI-T3-Q04",
    section: "science",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Chemistry",
    subtopic: "Acids & Bases",
    competency: "Scientific Reasoning",
    skillTag: "ph-scale",
    questionText: "A solution with a pH of 3 is:",
    choices: {
      A: "Strongly basic",
      B: "Neutral",
      C: "Slightly basic",
      D: "Strongly acidic",
    },
    correctAnswer: "D",
    explanation:
      "pH values below 7 are acidic, and a pH of 3 is well below neutral, indicating a strongly acidic solution.",
  }),
  q({
    id: "SCI-T3-Q05",
    section: "science",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Physics",
    subtopic: "Motion",
    competency: "Scientific Reasoning",
    skillTag: "acceleration-calc",
    questionText:
      "A car accelerates from rest to 20 m/s in 4 seconds. What is its acceleration?",
    choices: { A: "4 m/s²", B: "5 m/s²", C: "8 m/s²", D: "80 m/s²" },
    correctAnswer: "B",
    explanation:
      "Acceleration equals change in velocity divided by time: (20 − 0) / 4 = 5 m/s².",
  }),
  q({
    id: "SCI-T3-Q06",
    section: "science",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Physics",
    subtopic: "Energy",
    competency: "Scientific Reasoning",
    skillTag: "elastic-potential-energy",
    questionText: "Which type of energy is stored in a stretched rubber band?",
    choices: {
      A: "Kinetic energy",
      B: "Thermal energy",
      C: "Elastic potential energy",
      D: "Chemical energy",
    },
    correctAnswer: "C",
    explanation:
      "A stretched rubber band stores elastic potential energy, which converts to kinetic energy when released.",
  }),
  q({
    id: "SCI-T3-Q07",
    section: "science",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Earth & Space",
    subtopic: "Astronomy",
    competency: "Scientific Reasoning",
    skillTag: "eclipses",
    questionText:
      "The phenomenon where the Moon completely blocks the Sun's light as seen from Earth is called a:",
    choices: {
      A: "Lunar eclipse",
      B: "Equinox",
      C: "Solstice",
      D: "Solar eclipse",
    },
    correctAnswer: "D",
    explanation:
      "A solar eclipse occurs when the Moon passes between the Sun and Earth, blocking sunlight from part of Earth.",
  }),
  q({
    id: "SCI-T3-Q08",
    section: "science",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Earth & Space",
    subtopic: "Weather & Climate",
    competency: "Scientific Reasoning",
    skillTag: "weather-vs-climate",
    questionText:
      "Which of the following best describes weather versus climate?",
    choices: {
      A: "Weather is short-term atmospheric conditions, climate is the long-term pattern",
      B: "Weather is long-term, climate is short-term",
      C: "Weather and climate mean the same thing",
      D: "Climate only refers to temperature",
    },
    correctAnswer: "A",
    explanation:
      "Weather describes day-to-day atmospheric conditions, while climate describes long-term patterns averaged over many years.",
  }),
  q({
    id: "SCI-T3-Q09",
    section: "science",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Biology",
    subtopic: "Ecology",
    competency: "Scientific Reasoning",
    skillTag: "food-chain-roles",
    questionText:
      "In a food chain, organisms that make their own food using sunlight are called:",
    choices: {
      A: "Consumers",
      B: "Producers",
      C: "Decomposers",
      D: "Predators",
    },
    correctAnswer: "B",
    explanation:
      "Producers, such as plants and algae, use photosynthesis to make their own food from sunlight.",
  }),
  q({
    id: "SCI-T3-Q10",
    section: "science",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Chemistry",
    subtopic: "Matter",
    competency: "Scientific Reasoning",
    skillTag: "physical-vs-chemical-change",
    questionText: "Which of the following is an example of a chemical change?",
    choices: {
      A: "Boiling water",
      B: "Melting butter",
      C: "Iron rusting",
      D: "Cutting paper",
    },
    correctAnswer: "C",
    explanation:
      "Rusting forms a new substance, iron oxide, through a chemical reaction with oxygen, unlike the other purely physical changes listed.",
  }),

  // ---------------- LANGUAGE PROFICIENCY — Test 1 (Diagnostic, EN/FIL interleaved) ----------------
  q({
    id: "LANG-T1-Q01",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Grammar",
    subtopic: "Subject-Verb Agreement",
    competency: "Language Application",
    skillTag: "subject-verb-agreement",
    questionText: "Choose the sentence with correct subject-verb agreement:",
    choices: {
      A: "The list of items are on the table.",
      B: "The list of items is on the table.",
      C: "The lists of item is on the table.",
      D: "The list of item are on the table.",
    },
    correctAnswer: "B",
    explanation:
      "The subject of the sentence is the singular noun 'list,' so it takes the singular verb 'is,' regardless of the plural noun in between.",
  }),
  q({
    id: "LANG-T1-Q02",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Wastong Gamit ng Pandiwa",
    subtopic: "Aspekto ng Pandiwa",
    competency: "Language Application",
    skillTag: "verb-aspect-filipino",
    questionText:
      "Piliin ang pangungusap na wasto ang gamit ng aspekto ng pandiwa.",
    choices: {
      A: "Ang mga bata ay tumakbo sa parke kahapon.",
      B: "Ang mga bata ay tumatakbo sa parke kahapon.",
      C: "Ang mga bata ay tatakbo sa parke kahapon.",
      D: "Ang mga bata ay nagtatakbo sa parke bukas.",
    },
    correctAnswer: "A",
    explanation:
      "Dahil ginamit ang panahong 'kahapon,' kailangan ng pandiwang pangnagdaan gaya ng 'tumakbo,' hindi ng pangkasalukuyan o panghinaharap.",
  }),
  q({
    id: "LANG-T1-Q03",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Vocabulary",
    subtopic: "Synonyms",
    competency: "Language Application",
    skillTag: "synonym-context",
    questionText: "Choose the word that is closest in meaning to 'meticulous':",
    choices: {
      A: "Careless",
      B: "Fast",
      C: "Careful and precise",
      D: "Confused",
    },
    correctAnswer: "C",
    explanation:
      "'Meticulous' describes someone who pays very close attention to detail, which matches 'careful and precise.'",
  }),
  q({
    id: "LANG-T1-Q04",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Talasalitaan",
    subtopic: "Kasingkahulugan",
    competency: "Language Application",
    skillTag: "kasingkahulugan",
    questionText: "Piliin ang kasingkahulugan ng salitang 'matalino':",
    choices: {
      A: "Matalas ang isip",
      B: "Mabagal",
      C: "Matapang",
      D: "Mahina",
    },
    correctAnswer: "A",
    explanation:
      "Ang 'matalino' ay tumutukoy sa taong mabilis umunawa o mag-isip, katulad ng 'matalas ang isip.'",
  }),
  q({
    id: "LANG-T1-Q05",
    section: "language",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Context Clues",
    competency: "Language Application",
    skillTag: "context-clue-fill-in",
    questionText:
      "The detective's ______ observations helped him solve the case quickly.",
    choices: { A: "dull", B: "slow", C: "keen", D: "careless" },
    correctAnswer: "C",
    explanation:
      "'Keen' means sharp or perceptive, which fits a detective whose observations help solve a case quickly.",
  }),
  q({
    id: "LANG-T1-Q06",
    section: "language",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Pagbuo ng Pangungusap",
    competency: "Language Application",
    skillTag: "sentence-construction",
    questionText: "Alin sa mga sumusunod ang wastong ayos ng pangungusap?",
    choices: {
      A: "Kumain bata ang ng mansanas.",
      B: "Mansanas kumain bata ang ng.",
      C: "Ng mansanas ang bata ay kumain.",
      D: "Ang bata ay kumain ng mansanas.",
    },
    correctAnswer: "D",
    explanation:
      "Sinusunod nito ang karaniwang ayos ng pangungusap sa Filipino: paksa (ang bata), pandiwa (kumain), at layon (ng mansanas).",
  }),
  q({
    id: "LANG-T1-Q07",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Error Identification",
    competency: "Language Application",
    skillTag: "subject-verb-agreement",
    questionText: "Identify the sentence with an error:",
    choices: {
      A: "She don't like coffee.",
      B: "They don't like coffee.",
      C: "We don't like coffee.",
      D: "She doesn't like coffee.",
    },
    correctAnswer: "A",
    explanation:
      "The subject 'she' is singular and requires 'doesn't,' not 'don't.'",
  }),
  q({
    id: "LANG-T1-Q08",
    section: "language",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Talasalitaan",
    subtopic: "Kasalungat",
    competency: "Language Application",
    skillTag: "kasalungat",
    questionText:
      "Piliin ang tamang kasalungat (antonym) ng salitang 'mabait':",
    choices: { A: "Magalang", B: "Masipag", C: "Masungit", D: "Matulungin" },
    correctAnswer: "C",
    explanation:
      "Ang 'masungit' ay kabaligtaran ng 'mabait,' dahil tumutukoy ito sa taong magaspang kumilos o hindi magiliw.",
  }),

  // ---------------- LANGUAGE PROFICIENCY — Test 3 (Regular, EN/FIL interleaved) ----------------
  q({
    id: "LANG-T3-Q01",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Grammar",
    subtopic: "Parallel Structure",
    competency: "Language Application",
    skillTag: "parallel-structure",
    questionText:
      "Choose the sentence that demonstrates correct parallel structure:",
    choices: {
      A: "She likes hiking, swimming, and biking.",
      B: "She likes hiking, to swim, and biking.",
      C: "She likes to hike, swimming, and to bike.",
      D: "She likes hiking, swims, and biking.",
    },
    correctAnswer: "A",
    explanation:
      "All three activities are expressed in the same grammatical form (gerunds), which is what parallel structure requires.",
  }),
  q({
    id: "LANG-T3-Q02",
    section: "language",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Pang-ugnay",
    subtopic: "'Dahil sa'",
    competency: "Language Application",
    skillTag: "pang-ugnay-dahil-sa",
    questionText:
      "Piliin ang pangungusap na wasto ang gamit ng pang-ugnay na 'dahil sa':",
    choices: {
      A: "Hindi siya nakapasok dahil sa pagkakasakit niya.",
      B: "Hindi siya nakapasok dahil sa siya ay may sakit.",
      C: "Hindi siya nakapasok dahil siya ay may sakit.",
      D: "Hindi siya nakapasok dahil sa may sakit siya.",
    },
    correctAnswer: "A",
    explanation:
      "Ang 'dahil sa' ay dapat sundan ng pangngalan o pariralang pangngalan tulad ng 'pagkakasakit niya,' hindi ng buong sugnay.",
  }),
  q({
    id: "LANG-T3-Q03",
    section: "language",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Modifiers",
    subtopic: "Dangling Modifiers",
    competency: "Language Application",
    skillTag: "dangling-modifier",
    questionText: "Identify the sentence with a dangling modifier:",
    choices: {
      A: "While walking to school, I got caught in the rain.",
      B: "As I walked to school, it started to rain.",
      C: "Walking to school, the rain started to fall.",
      D: "The rain started to fall as I walked to school.",
    },
    correctAnswer: "C",
    explanation:
      "The phrase 'walking to school' should describe a person, but the sentence attaches it to 'the rain,' which cannot walk.",
  }),
  q({
    id: "LANG-T3-Q04",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Talasalitaan",
    subtopic: "Idyoma",
    competency: "Language Application",
    skillTag: "idyoma",
    questionText: "Ano ang kahulugan ng idyomang 'nagbibilang ng poste'?",
    choices: {
      A: "Abala sa trabaho",
      B: "Mabilis kumilos",
      C: "Malungkot na malungkot",
      D: "Walang ginagawa/tamad",
    },
    correctAnswer: "D",
    explanation:
      "Ang idyomang ito ay tumutukoy sa taong walang ginagawa o nagpapalipas lamang ng oras nang walang layunin.",
  }),
  q({
    id: "LANG-T3-Q05",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Context Clues",
    competency: "Language Application",
    skillTag: "context-clue-fill-in",
    questionText:
      "The company's profits have been on a steady decline, so the board decided to implement ______ measures to cut costs.",
    choices: { A: "austerity", B: "lenient", C: "generous", D: "celebratory" },
    correctAnswer: "A",
    explanation:
      "'Austerity' measures involve strict cost-cutting, which fits a company responding to declining profits.",
  }),
  q({
    id: "LANG-T3-Q06",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Wastong Gamit ng Pandiwa",
    subtopic: "Aspekto ng Pandiwa",
    competency: "Language Application",
    skillTag: "verb-aspect-filipino",
    questionText:
      "Piliin ang pangungusap na may wastong gamit ng aspekto ng pandiwa.",
    choices: {
      A: "Kahapon, kumakain siya ng almusal bago pumasok.",
      B: "Kahapon, kumain siya ng almusal bago pumasok.",
      C: "Kahapon, kakain siya ng almusal bago pumasok.",
      D: "Kahapon, nagkakain siya ng almusal bago pumasok.",
    },
    correctAnswer: "B",
    explanation:
      "Ang 'kumain' ay tapos na aspekto, angkop para sa pangyayaring naganap na noong 'kahapon.'",
  }),
  q({
    id: "LANG-T3-Q07",
    section: "language",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Grammar",
    subtopic: "Verb Tense",
    competency: "Language Application",
    skillTag: "past-perfect-tense",
    questionText: "Choose the sentence with the correct verb tense:",
    choices: {
      A: "By the time we arrived, the movie already started.",
      B: "By the time we arrive, the movie had already started.",
      C: "By the time we arrived, the movie had already started.",
      D: "By the time we arrived, the movie has already started.",
    },
    correctAnswer: "C",
    explanation:
      "The past perfect tense ('had already started') correctly shows an action completed before another past action ('arrived').",
  }),
  q({
    id: "LANG-T3-Q08",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Pang-ugnay",
    subtopic: "Pangatnig",
    competency: "Language Application",
    skillTag: "pangatnig-usage",
    questionText:
      "Piliin ang tamang pangatnig na dapat gamitin: 'Nag-aral siya nang mabuti, ______ nakapasa siya sa pagsusulit.'",
    choices: { A: "subalit", B: "dahil", C: "o", D: "kaya" },
    correctAnswer: "D",
    explanation:
      "Ang 'kaya' ay nagpapahiwatig ng resulta o bunga, na akma sa ugnayan ng pag-aaral at pagpasa sa pagsusulit.",
  }),
  q({
    id: "LANG-T3-Q09",
    section: "language",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Grammar",
    subtopic: "Pronoun-Antecedent Agreement",
    competency: "Language Application",
    skillTag: "pronoun-antecedent-agreement",
    questionText:
      "Choose the sentence with correct pronoun-antecedent agreement:",
    choices: {
      A: "The team celebrated its victory after the final match.",
      B: "The company announced that they will release its earnings report next week.",
      C: "Every student must bring their own laptop, and it should be fully charged.",
      D: "Each student must submit their own report by Friday, and they will be graded individually.",
    },
    correctAnswer: "A",
    explanation:
      "'Team' is treated as a singular collective noun, so it correctly takes 'its'; choice B inconsistently mixes 'they' and 'its' for the same antecedent.",
  }),
  q({
    id: "LANG-T3-Q10",
    section: "language",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Pang-ugnay",
    subtopic: "Pang-ukol",
    competency: "Language Application",
    skillTag: "pang-ukol-sa",
    questionText: "Piliin ang tamang gamit ng pang-ukol na 'sa':",
    choices: {
      A: "Pumunta siya ng palengke kahapon.",
      B: "Pumunta siya sa palengke kahapon.",
      C: "Pumunta siya ang palengke kahapon.",
      D: "Pumunta siya ni palengke kahapon.",
    },
    correctAnswer: "B",
    explanation:
      "Ang pang-ukol na 'sa' ang wastong ginagamit upang ipahiwatig ang direksyon o hantungan, gaya ng 'sa palengke.'",
  }),

  // ---------------- READING COMPREHENSION — Test 1 (Diagnostic) ----------------
  q({
    id: "READ-T1-Q01",
    section: "reading",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Main Idea",
    competency: "Reading Comprehension",
    skillTag: "main-idea",
    passageId: "READ-T1-P1",
    passageText:
      "In many small towns across the Philippines, a single request for help can turn into a community-wide effort. When a family needs to move to a new house, it is not unusual for neighbors, relatives, and even casual acquaintances to arrive at dawn, ready to carry furniture, disassemble bamboo walls, or simply cook a large pot of rice for everyone working. This custom, often called bayanihan, did not begin as an organized program; it grew naturally out of the practical reality that a nipa hut was too heavy for one family to lift alone. Over time, however, bayanihan came to represent something broader than logistics. It became a marker of social trust, a way of saying that hardship shared is hardship halved. Modern life, with its long commutes and smaller family compounds, has made the literal house-carrying less common, but the underlying habit, showing up when someone needs help without being asked twice, still shapes how many communities respond to typhoons, medical emergencies, and other sudden crises.",
    questionText: "What is the main idea of the passage?",
    choices: {
      A: "Bayanihan began as a practical solution to a shared problem and grew into a broader tradition of mutual aid.",
      B: "Bayanihan is a government program for disaster relief.",
      C: "Modern Filipinos no longer practice any form of bayanihan.",
      D: "Bayanihan only refers to literally carrying a house.",
    },
    correctAnswer: "A",
    explanation:
      "The passage traces bayanihan from its practical origin to its broader meaning as a lasting tradition of mutual aid.",
  }),
  q({
    id: "READ-T1-Q02",
    section: "reading",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Supporting Details",
    competency: "Reading Comprehension",
    skillTag: "detail-recall",
    passageId: "READ-T1-P1",
    questionText:
      "According to the passage, why did bayanihan originally begin?",
    choices: {
      A: "Because a local leader organized it.",
      B: "Because of a religious requirement.",
      C: "Because a nipa hut was too heavy for one family to move alone.",
      D: "Because of a national law.",
    },
    correctAnswer: "C",
    explanation:
      "The passage states that bayanihan grew out of the practical reality that a nipa hut was too heavy for one family to lift alone.",
  }),
  q({
    id: "READ-T1-Q03",
    section: "reading",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Vocabulary in Context",
    competency: "Reading Comprehension",
    skillTag: "vocabulary-in-context",
    passageId: "READ-T1-P1",
    questionText:
      "As used in the passage, the phrase 'hardship shared is hardship halved' most nearly means:",
    choices: {
      A: "Problems should always be divided equally among neighbors.",
      B: "Sharing a problem with others makes it easier to bear.",
      C: "Difficulties disappear once shared.",
      D: "Hardship is only real when experienced alone.",
    },
    correctAnswer: "B",
    explanation:
      "The phrase figuratively means that support from others makes a burden feel lighter, not that it must be split equally.",
  }),
  q({
    id: "READ-T1-Q04",
    section: "reading",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Inference",
    competency: "Reading Comprehension",
    skillTag: "inference",
    passageId: "READ-T1-P1",
    questionText:
      "Based on the passage, what can be inferred about why literal house-carrying has become less common?",
    choices: {
      A: "Filipinos no longer trust their neighbors.",
      B: "Houses are no longer made of bamboo anywhere in the country.",
      C: "Bayanihan has been officially banned.",
      D: "Changes in modern living, such as long commutes and smaller family compounds, have altered daily routines.",
    },
    correctAnswer: "D",
    explanation:
      "The passage links the decline of literal house-carrying to modern changes like long commutes and smaller family compounds.",
  }),
  q({
    id: "READ-T1-Q05",
    section: "reading",
    testNumber: 1,
    difficulty: "Hard",
    topic: "Author's Purpose",
    competency: "Reading Comprehension",
    skillTag: "authors-purpose",
    passageId: "READ-T1-P1",
    questionText:
      "The author's purpose in writing this passage is most likely to:",
    choices: {
      A: "Explain the origins of bayanihan and show how its underlying spirit persists today.",
      B: "Criticize modern Filipino communities for abandoning tradition.",
      C: "Provide step-by-step instructions for organizing a bayanihan event.",
      D: "Argue that bayanihan should be replaced by government programs.",
    },
    correctAnswer: "A",
    explanation:
      "The passage traces bayanihan's origin and shows how its underlying spirit still shapes community responses today.",
  }),
  q({
    id: "READ-T1-Q06",
    section: "reading",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Main Idea",
    competency: "Reading Comprehension",
    skillTag: "main-idea",
    passageId: "READ-T1-P2",
    passageText:
      "Maraming mag-aaral ang nahihirapang mag-ipon dahil sa dami ng gastusin sa araw-araw, mula sa pamasahe hanggang sa pagkain. Gayunpaman, may mga simpleng paraan upang matulungan ang isang estudyante na mag-ipon nang kaunti bawat linggo. Halimbawa, ang paghahanda ng baon mula sa bahay ay maaaring makatipid ng malaking halaga kumpara sa pagbili ng pagkain sa labas. Bukod dito, ang paglista ng mga gastusin bawat araw ay nakakatulong upang makita kung saan talaga napupunta ang pera, at kung saan maaaring bawasan ang paggastos nang hindi apektado ang mga pangunahing pangangailangan.",
    questionText: "Ano ang pangunahing paksa ng talata?",
    choices: {
      A: "Ang kahirapan ng mga estudyante sa Pilipinas.",
      B: "Kasaysayan ng pera sa Pilipinas.",
      C: "Mga simpleng paraan para makatipid ang isang estudyante.",
      D: "Kahalagahan ng pagbili ng pagkain sa labas.",
    },
    correctAnswer: "C",
    explanation:
      "Nagbibigay ang talata ng mga simpleng paraan upang makatipid ang mga estudyante, tulad ng paghahanda ng baon at paglista ng gastusin.",
  }),
  q({
    id: "READ-T1-Q07",
    section: "reading",
    testNumber: 1,
    difficulty: "Easy",
    topic: "Supporting Details",
    competency: "Reading Comprehension",
    skillTag: "detail-recall",
    passageId: "READ-T1-P2",
    questionText:
      "Ayon sa talata, ano ang isang halimbawa ng paraan para makatipid?",
    choices: {
      A: "Ang pagbili ng pagkain sa labas araw-araw.",
      B: "Ang paghiram ng pera sa kaibigan.",
      C: "Ang pag-iwan ng trabaho.",
      D: "Ang paghahanda ng baon mula sa bahay.",
    },
    correctAnswer: "D",
    explanation:
      "Malinaw na binanggit sa talata na ang paghahanda ng baon mula sa bahay ay makatitipid kumpara sa pagbili ng pagkain sa labas.",
  }),
  q({
    id: "READ-T1-Q08",
    section: "reading",
    testNumber: 1,
    difficulty: "Medium",
    topic: "Inference",
    competency: "Reading Comprehension",
    skillTag: "authors-purpose",
    passageId: "READ-T1-P2",
    questionText: "Batay sa talata, ano ang layunin ng may-akda?",
    choices: {
      A: "Upang hikayatin ang mga estudyante na huminto sa pag-aaral.",
      B: "Upang magbigay ng payo sa pagtitipid para sa mga estudyante.",
      C: "Upang ipaliwanag ang kasaysayan ng paaralan.",
      D: "Upang pintasan ang mga estudyante.",
    },
    correctAnswer: "B",
    explanation:
      "Ang buong talata ay nagbibigay ng mga praktikal na payo para makatipid ang mga estudyante, hindi upang pintasan sila.",
  }),

  // ---------------- READING COMPREHENSION — Test 3 (Regular) ----------------
  q({
    id: "READ-T3-Q01",
    section: "reading",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Main Idea",
    competency: "Reading Comprehension",
    skillTag: "main-idea",
    passageId: "READ-T3-P1",
    passageText:
      "The Philippines receives some of the highest levels of solar radiation in Southeast Asia, yet solar power still accounts for a small fraction of the country's total electricity generation. Proponents argue that expanding solar capacity could reduce dependence on imported coal and diesel, lower long-term electricity costs for households, and cut greenhouse gas emissions. Critics, however, point out that solar power is intermittent, meaning it only generates electricity when the sun is shining, and that without adequate battery storage, a grid relying heavily on solar could experience shortages during cloudy days or at night. Some utility companies have also expressed concern about the upfront cost of upgrading transmission infrastructure to handle power that fluctuates throughout the day. Despite these obstacles, several provinces have begun installing floating solar panels on reservoirs, a method that avoids competing with agricultural land while taking advantage of the cooling effect of water, which can improve panel efficiency. Whether solar power becomes a dominant part of the country's energy mix will likely depend less on the technology itself, which continues to improve and become cheaper, and more on decisions about storage infrastructure, government incentives, and how quickly transmission systems can be modernized to handle a more variable supply of electricity.",
    questionText: "What is the passage primarily about?",
    choices: {
      A: "The benefits and challenges of expanding solar power in the Philippines.",
      B: "A history of coal power in the Philippines.",
      C: "A step-by-step guide to installing solar panels at home.",
      D: "A comparison between Philippine and Japanese energy policy.",
    },
    correctAnswer: "A",
    explanation:
      "The passage discusses both potential benefits and the practical challenges of expanding solar power in the country.",
  }),
  q({
    id: "READ-T3-Q02",
    section: "reading",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Fact / Evidence",
    competency: "Reading Comprehension",
    skillTag: "detail-recall",
    passageId: "READ-T3-P1",
    questionText:
      "According to the passage, what is one concern critics raise about relying heavily on solar power?",
    choices: {
      A: "Solar panels are illegal in most provinces.",
      B: "Solar power produces more emissions than coal.",
      C: "Solar power is intermittent and may cause shortages without adequate storage.",
      D: "Solar panels cannot be installed near water.",
    },
    correctAnswer: "C",
    explanation:
      "The passage states that without adequate battery storage, a grid relying heavily on solar could face shortages during cloudy days or at night.",
  }),
  q({
    id: "READ-T3-Q03",
    section: "reading",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Vocabulary in Context",
    competency: "Reading Comprehension",
    skillTag: "vocabulary-in-context",
    passageId: "READ-T3-P1",
    questionText: "As used in the passage, 'intermittent' most nearly means:",
    choices: {
      A: "Constant and unchanging.",
      B: "Extremely powerful.",
      C: "Illegal or banned.",
      D: "Occurring at irregular intervals, not continuous.",
    },
    correctAnswer: "D",
    explanation:
      "'Intermittent' describes something that stops and starts, matching how solar power only generates electricity when the sun shines.",
  }),
  q({
    id: "READ-T3-Q04",
    section: "reading",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Fact vs. Inference",
    competency: "Reading Comprehension",
    skillTag: "fact-vs-inference",
    passageId: "READ-T3-P1",
    questionText:
      "Which of the following is a reasonable inference from the passage, rather than a fact directly stated in it?",
    choices: {
      A: "Floating solar panels avoid competing with agricultural land.",
      B: "Some utility companies are concerned about upgrading transmission infrastructure.",
      C: "The Philippines receives high levels of solar radiation.",
      D: "Water's cooling effect suggests floating solar installations might outperform equivalent land-based panels in hot climates.",
    },
    correctAnswer: "D",
    explanation:
      "The passage directly states that water's cooling effect improves efficiency, but it never directly compares floating versus land-based performance — that comparison must be inferred.",
  }),
  q({
    id: "READ-T3-Q05",
    section: "reading",
    testNumber: 3,
    difficulty: "Hard",
    topic: "Argument Structure",
    competency: "Reading Comprehension",
    skillTag: "argument-structure",
    passageId: "READ-T3-P1",
    questionText:
      "How does the author structure the discussion of solar power in the passage?",
    choices: {
      A: "By listing solar power statistics without any analysis.",
      B: "By presenting proponents' arguments, then critics' concerns, then a nuanced conclusion about what will determine solar's future role.",
      C: "By arguing that solar power is entirely impractical for the Philippines.",
      D: "By presenting only the benefits of solar power.",
    },
    correctAnswer: "B",
    explanation:
      "The passage first presents proponents' case, then critics' concerns, and closes with a balanced conclusion about the real deciding factors.",
  }),
  q({
    id: "READ-T3-Q06",
    section: "reading",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Tone",
    competency: "Reading Comprehension",
    skillTag: "tone-identification",
    passageId: "READ-T3-P1",
    questionText: "The overall tone of the passage is best described as:",
    choices: {
      A: "Alarmist and one-sided.",
      B: "Dismissive of renewable energy.",
      C: "Purely promotional/sales-oriented.",
      D: "Balanced and analytical.",
    },
    correctAnswer: "D",
    explanation:
      "The passage weighs both benefits and drawbacks evenhandedly rather than favoring one side, reflecting a balanced, analytical tone.",
  }),
  q({
    id: "READ-T3-Q07",
    section: "reading",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Main Idea",
    competency: "Reading Comprehension",
    skillTag: "main-idea",
    passageId: "READ-T3-P2",
    passageText:
      "Sa maraming paaralan sa Pilipinas, karaniwang nabibili sa kantina o sa labas ng gate ang iba't ibang uri ng chichirya, matamis na inumin, at iba pang pagkaing may mataas na asukal o asin. Bagama't mura at masarap ang mga ito, patuloy na nagbababala ang mga eksperto sa kalusugan tungkol sa epekto ng regular na pagkain ng ganitong uri ng pagkain sa mga bata, kabilang na ang panganib ng labis na timbang at iba pang problema sa kalusugan sa hinaharap. Ilang paaralan na ang nagsimulang magpatupad ng patakaran laban sa pagbebenta ng junk food sa loob ng kampus, habang ang iba naman ay pumipili na lamang na magturo tungkol sa masustansyang pagkain sa klase, sa halip na ipagbawal ang mga produkto.",
    questionText: "Ano ang pangunahing paksa ng talata?",
    choices: {
      A: "Ang alalahanin tungkol sa junk food sa mga paaralan at ang iba't ibang paraan ng pagtugon dito.",
      B: "Ang kasaysayan ng mga paaralan sa Pilipinas.",
      C: "Kung paano magluto ng masustansyang pagkain.",
      D: "Ang presyo ng chichirya sa palengke.",
    },
    correctAnswer: "A",
    explanation:
      "Tinatalakay ng talata ang alalahanin tungkol sa junk food sa paaralan pati na ang magkaibang tugon dito ng mga paaralan.",
  }),
  q({
    id: "READ-T3-Q08",
    section: "reading",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Supporting Details",
    competency: "Reading Comprehension",
    skillTag: "detail-recall",
    passageId: "READ-T3-P2",
    questionText:
      "Ayon sa talata, ano ang ginagawa ng ilang paaralan sa halip na ipagbawal ang junk food?",
    choices: {
      A: "Nagpapataw ng multa sa mga estudyante.",
      B: "Nagtuturo tungkol sa masustansyang pagkain sa klase.",
      C: "Ipinagbibili ang junk food nang mas mura.",
      D: "Isinasara ang kantina.",
    },
    correctAnswer: "B",
    explanation:
      "Sinabi sa talata na sa halip na ipagbawal ang junk food, pinipili ng ilang paaralan na magturo na lamang tungkol sa masustansyang pagkain.",
  }),
  q({
    id: "READ-T3-Q09",
    section: "reading",
    testNumber: 3,
    difficulty: "Medium",
    topic: "Inference",
    competency: "Reading Comprehension",
    skillTag: "inference",
    passageId: "READ-T3-P2",
    questionText:
      "Batay sa talata, ano ang maaaring ipahiwatig tungkol sa saloobin ng mga eksperto sa kalusugan?",
    choices: {
      A: "Sang-ayon sila sa regular na pagkain ng junk food.",
      B: "Wala silang pakialam sa kalusugan ng mga bata.",
      C: "Naniniwala sila na mas mahalaga ang presyo kaysa kalusugan.",
      D: "Nag-aalala sila sa pangmatagalang epekto ng junk food sa kalusugan ng mga bata.",
    },
    correctAnswer: "D",
    explanation:
      "Ipinahihiwatig ng talata na patuloy na nagbababala ang mga eksperto tungkol sa epekto ng junk food sa hinaharap na kalusugan ng mga bata.",
  }),
  q({
    id: "READ-T3-Q10",
    section: "reading",
    testNumber: 3,
    difficulty: "Easy",
    topic: "Vocabulary in Context",
    competency: "Reading Comprehension",
    skillTag: "vocabulary-in-context",
    passageId: "READ-T3-P2",
    questionText:
      "Sa talata, ang salitang 'nagbababala' ay pinakamalapit sa kahulugan ng:",
    choices: {
      A: "Nagdiriwang",
      B: "Nagtatago",
      C: "Nagtitinda",
      D: "Nagpapaalala/nagbibigay babala",
    },
    correctAnswer: "D",
    explanation:
      "Ang 'nagbababala' ay nangangahulugang nagbibigay-alerto o nagpapaalala tungkol sa isang panganib.",
  }),
];

function buildInitialBank(seedList) {
  // In the seed data, only the first question in a passage group carries the
  // full passage text (to keep the source readable); backfill it onto every
  // sibling question that shares the same passageId so the passage stays
  // visible no matter which question in the group is being shown.
  const passageTextById = {};
  seedList.forEach((qu) => {
    if (qu.passageId && qu.passageText)
      passageTextById[qu.passageId] = qu.passageText;
  });

  const bank = {};
  SECTIONS.forEach((s) => {
    bank[s.key] = {};
    TEST_NUMBERS.forEach((t) => (bank[s.key][t] = []));
  });
  seedList.forEach((qu) => {
    const filled =
      qu.passageId && !qu.passageText && passageTextById[qu.passageId]
        ? { ...qu, passageText: passageTextById[qu.passageId] }
        : qu;
    bank[filled.section][filled.testNumber].push(filled);
  });
  return bank;
}

const REQUIRED_FIELDS = [
  "Question ID",
  "Section",
  "Test Number",
  "Diagnostic/Regular",
  "Question Text",
  "Choice A",
  "Choice B",
  "Choice C",
  "Choice D",
  "Correct Answer",
];

/* =========================================================================
   SCORING / ANALYTICS ENGINE
   ========================================================================= */

// answers: { [questionId]: { selected: 'A'|'B'|'C'|'D'|null, timedOut: bool } }
function scoreAttempt(questions, answers) {
  let correct = 0,
    incorrect = 0,
    unanswered = 0;
  const perTopic = {}; // topic -> {correct, total}
  questions.forEach((qu) => {
    const a = answers[qu.id];
    const topic = qu.topic || "General";
    if (!perTopic[topic]) perTopic[topic] = { correct: 0, total: 0 };
    perTopic[topic].total += 1;
    if (!a || a.selected == null) {
      unanswered += 1;
    } else if (a.selected === qu.correctAnswer) {
      correct += 1;
      perTopic[topic].correct += 1;
    } else {
      incorrect += 1;
    }
  });
  const total = questions.length;
  const scorePct = total > 0 ? Math.round((correct / total) * 1000) / 10 : 0;
  const topicRows = Object.entries(perTopic)
    .map(([topic, v]) => ({
      topic,
      correct: v.correct,
      total: v.total,
      accuracy: v.total > 0 ? Math.round((v.correct / v.total) * 1000) / 10 : 0,
    }))
    .sort((a, b) => a.accuracy - b.accuracy);

  const tiers = { Strong: [], "Needs Improvement": [], "Least Mastered": [] };
  topicRows.forEach((row) => tiers[tierForAccuracy(row.accuracy)].push(row));

  const reviewNext = topicRows.length > 0 ? topicRows[0] : null;

  return {
    correct,
    incorrect,
    unanswered,
    total,
    scorePct,
    topicRows,
    tiers,
    reviewNext,
  };
}

/* =========================================================================
   EXCEL IMPORT VALIDATION
   ========================================================================= */

function validateImportRows(rows, existingBank) {
  const validQuestions = [];
  const errors = []; // { rowIndex, reasons: [] }
  const warnings = []; // { rowIndex, reasons: [] }
  const seenIdsThisImport = new Set();

  const existingById = new Map();
  const existingTexts = [];
  Object.values(existingBank).forEach((byTest) => {
    Object.values(byTest).forEach((list) => {
      list.forEach((qu) => {
        existingById.set(qu.id, qu);
        existingTexts.push(qu.questionText);
      });
    });
  });

  rows.forEach((row, idx) => {
    const reasons = [];
    const warnReasons = [];

    REQUIRED_FIELDS.forEach((field) => {
      const val = row[field];
      if (val === undefined || val === null || String(val).trim() === "") {
        reasons.push(`Missing required field "${field}"`);
      }
    });

    const qid = String(row["Question ID"] || "").trim();
    if (qid) {
      if (seenIdsThisImport.has(qid))
        reasons.push(`Duplicate Question ID "${qid}" within this import file`);
      if (existingById.has(qid))
        reasons.push(`Question ID "${qid}" already exists in the loaded bank`);
      seenIdsThisImport.add(qid);
    }

    const sectionRaw = String(row["Section"] || "")
      .trim()
      .toLowerCase();
    const matchedSection = SECTIONS.find(
      (s) => s.key === sectionRaw || s.label.toLowerCase() === sectionRaw
    );
    if (row["Section"] && !matchedSection) {
      reasons.push(
        `Section "${row["Section"]}" does not match Math, Science, Language Proficiency, or Reading Comprehension`
      );
    }

    const testNumRaw = row["Test Number"];
    const testNum = parseInt(testNumRaw, 10);
    if (row["Test Number"] && (isNaN(testNum) || testNum < 1 || testNum > 7)) {
      reasons.push(
        `Test Number "${testNumRaw}" is not an integer between 1 and 7`
      );
    }

    const diagRegRaw = String(row["Diagnostic/Regular"] || "")
      .trim()
      .toLowerCase();
    const expectedType = !isNaN(testNum)
      ? testType(testNum).toLowerCase()
      : null;
    if (
      row["Diagnostic/Regular"] &&
      diagRegRaw !== "diagnostic" &&
      diagRegRaw !== "regular"
    ) {
      reasons.push(
        `Diagnostic/Regular value "${row["Diagnostic/Regular"]}" must be "Diagnostic" or "Regular"`
      );
    } else if (expectedType && diagRegRaw && diagRegRaw !== expectedType) {
      reasons.push(
        `Test Number ${testNum} should be marked "${testType(testNum)}", not "${
          row["Diagnostic/Regular"]
        }"`
      );
    }

    ["Choice A", "Choice B", "Choice C", "Choice D"].forEach((c) => {
      if (row[c] !== undefined && String(row[c]).trim() === "") {
        reasons.push(`${c} is empty`);
      }
    });

    const correctRaw = String(row["Correct Answer"] || "")
      .trim()
      .toUpperCase();
    if (row["Correct Answer"] && !["A", "B", "C", "D"].includes(correctRaw)) {
      reasons.push(
        `Correct Answer "${row["Correct Answer"]}" is not one of A, B, C, D`
      );
    }

    if (row["Question Text"]) {
      const qText = String(row["Question Text"]);
      const nearDupe = existingTexts.find(
        (t) => bigramSimilarity(t, qText) > 0.85
      );
      if (nearDupe) {
        warnReasons.push(
          `Question text is very similar to an existing question already in the bank — please confirm this isn't a duplicate`
        );
      }
    }

    if (reasons.length > 0) {
      errors.push({ rowIndex: idx + 2, id: qid || "(no ID)", reasons }); // +2: header row + 1-index
      return;
    }
    if (warnReasons.length > 0) {
      warnings.push({ rowIndex: idx + 2, id: qid, reasons: warnReasons });
    }

    validQuestions.push(
      q({
        id: qid,
        section: matchedSection.key,
        testNumber: testNum,
        difficulty: row["Difficulty"] || "Medium",
        topic: row["Topic"] || "General",
        subtopic: row["Subtopic"] || "",
        passageId: row["Passage ID"] || null,
        passageText: row["Passage Text"] || null,
        questionText: row["Question Text"],
        choices: {
          A: row["Choice A"],
          B: row["Choice B"],
          C: row["Choice C"],
          D: row["Choice D"],
        },
        correctAnswer: correctRaw,
        explanation: row["Explanation"] || "",
        competency: row["Competency"] || "",
        skillTag: row["Skill Tag"] || "",
      })
    );
  });

  return { validQuestions, errors, warnings, totalRows: rows.length };
}

async function parseWorkbookFile(file) {
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data, { type: "array" });
  const sheetName =
    workbook.SheetNames.find((n) => n.toLowerCase().includes("question")) ||
    workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  return rows;
}

/* =========================================================================
   SHARED UI ATOMS
   ========================================================================= */

function StatusStamp({ status }) {
  const map = {
    "not-started": {
      label: "Not Started",
      cls: "text-stone-400 border-stone-300",
    },
    "in-progress": {
      label: "In Progress",
      cls: "text-amber-700 border-amber-400",
    },
    completed: {
      label: "Completed",
      cls: "text-emerald-700 border-emerald-500",
    },
    "no-content": {
      label: "No Questions Yet",
      cls: "text-stone-400 border-stone-300 border-dashed",
    },
  };
  const m = map[status] || map["not-started"];
  return (
    <span
      className={cx(
        "inline-block -rotate-2 select-none rounded-sm border-2 px-2 py-0.5 font-mono text-[10px] font-bold uppercase tracking-wider",
        m.cls
      )}
    >
      {m.label}
    </span>
  );
}

// Circular ring countdown used for the per-question diagnostic timer.
function TimerRing({ secondsLeft, secondsTotal, size = 64 }) {
  const pct = Math.max(0, Math.min(1, secondsLeft / secondsTotal));
  const r = (size - 8) / 2;
  const c = 2 * Math.PI * r;
  const dash = c * pct;
  const urgent = secondsLeft <= 10;
  const stroke = urgent ? "#991b1b" : "#7f1d1d";
  return (
    <div
      className="relative flex items-center justify-center"
      style={{ width: size, height: size }}
      role="timer"
      aria-live="polite"
      aria-label={`${secondsLeft} seconds left on this question`}
    >
      <svg width={size} height={size} className="-rotate-90">
        <circle
          cx={size / 2}
          cy={size / 2}
          r={r}
          fill="none"
          stroke="#e7e0d6"
          strokeWidth="5"
        />
        <circle
          cx={size / 2}
          cy={size / 2}
          r={r}
          fill="none"
          stroke={stroke}
          strokeWidth="5"
          strokeDasharray={`${dash} ${c - dash}`}
          strokeLinecap="round"
          style={{ transition: "stroke-dasharray 1s linear, stroke 0.3s" }}
        />
      </svg>
      <span
        className={cx(
          "absolute font-mono text-lg font-bold tabular-nums",
          urgent ? "text-red-800" : "text-stone-800"
        )}
      >
        {secondsLeft}
      </span>
    </div>
  );
}

// Slim ruler-style overall countdown for regular (non-diagnostic) tests.
function OverallCountdownBar({ secondsLeft, secondsTotal }) {
  const pct = Math.max(0, Math.min(1, secondsLeft / secondsTotal));
  const urgent = secondsLeft <= 60;
  const warn = secondsLeft <= 300 && !urgent;
  return (
    <div
      className="flex items-center gap-3 rounded-md border border-stone-300 bg-stone-50 px-3 py-2"
      role="timer"
      aria-live="polite"
      aria-label={`${formatClock(secondsLeft)} remaining in this test`}
    >
      <TimerIcon
        size={16}
        className={cx(urgent ? "text-red-700" : "text-stone-600")}
        aria-hidden="true"
      />
      <div className="relative h-2 w-28 overflow-hidden rounded-full bg-stone-200 sm:w-40">
        <div
          className={cx(
            "absolute inset-y-0 left-0 rounded-full",
            urgent ? "bg-red-700" : warn ? "bg-amber-500" : "bg-red-900"
          )}
          style={{ width: `${pct * 100}%`, transition: "width 1s linear" }}
        />
        {[25, 50, 75].map((tick) => (
          <div
            key={tick}
            className="absolute top-0 h-full w-px bg-stone-300"
            style={{ left: `${tick}%` }}
          />
        ))}
      </div>
      <span
        className={cx(
          "font-mono text-sm font-bold tabular-nums",
          urgent ? "text-red-800" : "text-stone-800"
        )}
      >
        {formatClock(secondsLeft)}
      </span>
    </div>
  );
}

function EmptyState({ icon: Icon = FileWarning, title, body, action }) {
  return (
    <div className="flex flex-col items-center justify-center gap-3 rounded-lg border border-dashed border-stone-300 bg-stone-50/60 px-6 py-10 text-center">
      <Icon size={28} className="text-stone-400" aria-hidden="true" />
      <p className="font-serif text-base font-semibold text-stone-700">
        {title}
      </p>
      {body && <p className="max-w-md text-sm text-stone-500">{body}</p>}
      {action}
    </div>
  );
}

function PrimaryButton({
  children,
  onClick,
  disabled,
  className = "",
  icon: Icon,
}) {
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      className={cx(
        "inline-flex items-center justify-center gap-2 rounded-md bg-red-900 px-4 py-2.5 text-sm font-semibold text-stone-50 shadow-sm transition",
        "hover:bg-red-800 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
        disabled ? "cursor-not-allowed opacity-40 hover:bg-red-900" : "",
        className
      )}
    >
      {Icon && <Icon size={16} aria-hidden="true" />}
      {children}
    </button>
  );
}

function SecondaryButton({ children, onClick, className = "", icon: Icon }) {
  return (
    <button
      onClick={onClick}
      className={cx(
        "inline-flex items-center justify-center gap-2 rounded-md border border-stone-300 bg-white px-4 py-2.5 text-sm font-semibold text-stone-700 shadow-sm transition",
        "hover:bg-stone-50 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
        className
      )}
    >
      {Icon && <Icon size={16} aria-hidden="true" />}
      {children}
    </button>
  );
}

/* =========================================================================
   TOP BAR
   ========================================================================= */

function TopBar({ view, onNavigate }) {
  return (
    <header className="sticky top-0 z-20 border-b border-stone-200 bg-stone-50/95 backdrop-blur">
      <div className="mx-auto flex max-w-5xl items-center justify-between px-4 py-3 sm:px-6">
        <button
          onClick={() => onNavigate({ view: "dashboard" })}
          className="flex items-center gap-2 rounded-sm focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
        >
          <GraduationCap
            size={22}
            className="text-red-900"
            aria-hidden="true"
          />
          <span className="font-serif text-lg font-bold tracking-tight text-stone-900">
            Aralin CET Prep
          </span>
        </button>
        <nav className="flex items-center gap-1">
          <button
            onClick={() => onNavigate({ view: "dashboard" })}
            className={cx(
              "rounded-md px-3 py-1.5 text-sm font-medium transition focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
              view === "dashboard"
                ? "bg-red-900 text-stone-50"
                : "text-stone-600 hover:bg-stone-200"
            )}
          >
            Dashboard
          </button>
          <button
            onClick={() => onNavigate({ view: "import" })}
            className={cx(
              "flex items-center gap-1.5 rounded-md px-3 py-1.5 text-sm font-medium transition focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
              view === "import"
                ? "bg-red-900 text-stone-50"
                : "text-stone-600 hover:bg-stone-200"
            )}
          >
            <FileSpreadsheet size={15} aria-hidden="true" />
            <span className="hidden sm:inline">Import Questions</span>
          </button>
        </nav>
      </div>
    </header>
  );
}

/* =========================================================================
   DASHBOARD VIEW
   ========================================================================= */

function computeSectionSummary(sectionKey, bank, progress) {
  let completed = 0,
    totalWithContent = 0,
    sumScore = 0,
    scoredCount = 0;
  TEST_NUMBERS.forEach((t) => {
    const hasContent = (bank[sectionKey][t] || []).length > 0;
    if (hasContent) totalWithContent += 1;
    const p = progress[sectionKey]?.[t];
    if (p?.status === "completed") {
      completed += 1;
      if (p.bestScore != null) {
        sumScore += p.bestScore;
        scoredCount += 1;
      }
    }
  });
  return {
    completed,
    totalWithContent,
    avgScore:
      scoredCount > 0 ? Math.round((sumScore / scoredCount) * 10) / 10 : null,
  };
}

function computeWeakestTopics(bank, progress, limit = 3) {
  const rows = [];
  SECTIONS.forEach((s) => {
    TEST_NUMBERS.forEach((t) => {
      const p = progress[s.key]?.[t];
      const lastAttempt = p?.attempts?.[p.attempts.length - 1];
      if (lastAttempt?.topicRows) {
        lastAttempt.topicRows.forEach((row) =>
          rows.push({ ...row, section: s.label })
        );
      }
    });
  });
  const byTopic = {};
  rows.forEach((r) => {
    const key = `${r.section} — ${r.topic}`;
    if (!byTopic[key] || r.accuracy < byTopic[key].accuracy) byTopic[key] = r;
  });
  return Object.entries(byTopic)
    .map(([key, v]) => ({ key, ...v }))
    .sort((a, b) => a.accuracy - b.accuracy)
    .slice(0, limit);
}

function findRecommendedTest(bank, progress) {
  // Priority 1: an unattempted diagnostic test that has content.
  for (const s of SECTIONS) {
    for (const t of [1, 2]) {
      const hasContent = (bank[s.key][t] || []).length > 0;
      const status = progress[s.key]?.[t]?.status || "not-started";
      if (hasContent && status === "not-started") {
        return {
          section: s,
          testNumber: t,
          reason: "Start with a diagnostic to establish your baseline.",
        };
      }
    }
  }
  // Priority 2: the test tied to the single weakest topic so far.
  const weakest = computeWeakestTopics(bank, progress, 1)[0];
  if (weakest) {
    for (const s of SECTIONS) {
      for (const t of TEST_NUMBERS) {
        const has = (bank[s.key][t] || []).some(
          (qu) => qu.topic === weakest.topic
        );
        if (has)
          return {
            section: s,
            testNumber: t,
            reason: `Shore up "${weakest.topic}" — your weakest tracked topic (${weakest.accuracy}%).`,
          };
      }
    }
  }
  // Priority 3: any not-started test with content.
  for (const s of SECTIONS) {
    for (const t of TEST_NUMBERS) {
      const hasContent = (bank[s.key][t] || []).length > 0;
      const status = progress[s.key]?.[t]?.status || "not-started";
      if (hasContent && status === "not-started") {
        return {
          section: s,
          testNumber: t,
          reason: "Keep building coverage across every section.",
        };
      }
    }
  }
  return null;
}

function Dashboard({ bank, progress, onNavigate }) {
  const weakest = computeWeakestTopics(bank, progress, 3);
  const recommended = findRecommendedTest(bank, progress);
  const totalTests = SECTIONS.length * TEST_NUMBERS.length;
  const totalCompleted = SECTIONS.reduce(
    (sum, s) => sum + computeSectionSummary(s.key, bank, progress).completed,
    0
  );
  const totalWithContent = SECTIONS.reduce(
    (sum, s) =>
      sum + computeSectionSummary(s.key, bank, progress).totalWithContent,
    0
  );

  return (
    <div className="mx-auto max-w-5xl px-4 py-8 sm:px-6">
      <div className="mb-8 flex flex-col gap-1">
        <p className="font-mono text-xs uppercase tracking-widest text-red-900">
          Preparation Dashboard
        </p>
        <h1 className="font-serif text-2xl font-bold text-stone-900 sm:text-3xl">
          What should you study next?
        </h1>
        <p className="text-sm text-stone-500">
          {totalCompleted} of {totalWithContent} available tests completed ·{" "}
          {totalTests - totalWithContent} test slots are awaiting content
          (import via Excel to unlock).
        </p>
      </div>

      <div className="mb-3 rounded-md border border-amber-300 bg-amber-50 px-4 py-2.5 text-xs text-amber-800">
        <Info size={13} className="mr-1.5 inline -mt-0.5" aria-hidden="true" />
        Progress in this preview is kept in memory for this session only
        (browser storage isn't available in this environment). A production
        build would sync this to an account so it survives a refresh or a new
        device.
      </div>

      {recommended && (
        <button
          onClick={() =>
            onNavigate({
              view: "test-intro",
              section: recommended.section.key,
              testNumber: recommended.testNumber,
            })
          }
          className="mb-6 flex w-full items-center justify-between gap-4 rounded-lg border border-red-900/20 bg-white px-5 py-4 text-left shadow-sm transition hover:shadow-md focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
        >
          <div className="flex items-center gap-3">
            <span className="flex h-10 w-10 flex-shrink-0 items-center justify-center rounded-full bg-red-900 text-stone-50">
              <Target size={18} aria-hidden="true" />
            </span>
            <div>
              <p className="font-mono text-[11px] uppercase tracking-wider text-red-900">
                Recommended next
              </p>
              <p className="font-serif text-base font-semibold text-stone-900">
                {recommended.section.label} · Test {recommended.testNumber} (
                {testType(recommended.testNumber)})
              </p>
              <p className="text-xs text-stone-500">{recommended.reason}</p>
            </div>
          </div>
          <ChevronRight
            size={20}
            className="flex-shrink-0 text-stone-400"
            aria-hidden="true"
          />
        </button>
      )}

      <div className="mb-8 grid grid-cols-1 gap-4 sm:grid-cols-2">
        {SECTIONS.map((s) => {
          const summary = computeSectionSummary(s.key, bank, progress);
          const Icon = s.icon;
          return (
            <button
              key={s.key}
              onClick={() => onNavigate({ view: "section", section: s.key })}
              className="flex items-center justify-between gap-3 rounded-lg border border-stone-200 bg-white px-5 py-4 text-left shadow-sm transition hover:border-red-900/30 hover:shadow-md focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
            >
              <div className="flex items-center gap-3">
                <span className="flex h-10 w-10 items-center justify-center rounded-full bg-red-50 text-red-900">
                  <Icon size={18} aria-hidden="true" />
                </span>
                <div>
                  <p className="font-serif text-base font-semibold text-stone-900">
                    {s.label}
                  </p>
                  <p className="text-xs text-stone-500">
                    {summary.completed}/{summary.totalWithContent || 0} tests
                    completed
                    {summary.avgScore != null
                      ? ` · avg ${summary.avgScore}%`
                      : ""}
                  </p>
                </div>
              </div>
              <ChevronRight
                size={18}
                className="text-stone-400"
                aria-hidden="true"
              />
            </button>
          );
        })}
      </div>

      <div className="grid grid-cols-1 gap-6 sm:grid-cols-2">
        <div className="rounded-lg border border-stone-200 bg-white p-5">
          <h2 className="mb-3 flex items-center gap-2 font-serif text-base font-semibold text-stone-900">
            <TrendingDown
              size={16}
              className="text-red-900"
              aria-hidden="true"
            />{" "}
            Current weakest skills
          </h2>
          {weakest.length === 0 ? (
            <p className="text-sm text-stone-500">
              Complete a test to see your weakest tracked topics here.
            </p>
          ) : (
            <ul className="space-y-2.5">
              {weakest.map((w) => (
                <li
                  key={w.key}
                  className="flex items-center justify-between text-sm"
                >
                  <span className="text-stone-700">{w.key}</span>
                  <span
                    className={cx(
                      "font-mono text-xs font-bold",
                      TIER_COLOR[tierForAccuracy(w.accuracy)].text
                    )}
                  >
                    {w.correct}/{w.total} · {w.accuracy}%
                  </span>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="rounded-lg border border-stone-200 bg-white p-5">
          <h2 className="mb-3 flex items-center gap-2 font-serif text-base font-semibold text-stone-900">
            <ListChecks size={16} className="text-red-900" aria-hidden="true" />{" "}
            Recent attempts
          </h2>
          {(() => {
            const recent = [];
            SECTIONS.forEach((s) =>
              TEST_NUMBERS.forEach((t) => {
                const p = progress[s.key]?.[t];
                p?.attempts?.forEach((a) =>
                  recent.push({ section: s.label, testNumber: t, ...a })
                );
              })
            );
            recent.sort((a, b) => b.timestamp - a.timestamp);
            if (recent.length === 0)
              return (
                <p className="text-sm text-stone-500">
                  No attempts yet — take a test to see history here.
                </p>
              );
            return (
              <ul className="space-y-2.5">
                {recent.slice(0, 4).map((r, i) => (
                  <li
                    key={i}
                    className="flex items-center justify-between text-sm"
                  >
                    <span className="text-stone-700">
                      {r.section} · Test {r.testNumber}
                    </span>
                    <span className="font-mono text-xs font-bold text-stone-600">
                      {r.scorePct}%
                    </span>
                  </li>
                ))}
              </ul>
            );
          })()}
        </div>
      </div>
    </div>
  );
}

/* =========================================================================
   SECTION VIEW — 7 test tiles styled as exam admission tickets
   ========================================================================= */

function SectionView({ sectionKey, bank, progress, onNavigate }) {
  const section = SECTION_BY_KEY[sectionKey];
  const Icon = section.icon;

  return (
    <div className="mx-auto max-w-5xl px-4 py-8 sm:px-6">
      <button
        onClick={() => onNavigate({ view: "dashboard" })}
        className="mb-4 flex items-center gap-1.5 text-sm font-medium text-stone-600 hover:text-red-900 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
      >
        <ArrowLeft size={15} aria-hidden="true" /> Back to dashboard
      </button>

      <div className="mb-6 flex items-center gap-3">
        <span className="flex h-12 w-12 items-center justify-center rounded-full bg-red-50 text-red-900">
          <Icon size={22} aria-hidden="true" />
        </span>
        <div>
          <h1 className="font-serif text-2xl font-bold text-stone-900">
            {section.label}
          </h1>
          <p className="text-xs text-stone-500 font-mono">
            Diagnostics: Tests 1–2 (60s/question) · Regular: Tests 3–7 (
            {section.questionsPerTest} Q · {section.timeLimitMinutes} min)
          </p>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
        {TEST_NUMBERS.map((t) => {
          const qs = bank[sectionKey][t] || [];
          const hasContent = qs.length > 0;
          const p = progress[sectionKey]?.[t];
          const status = !hasContent
            ? "no-content"
            : p?.status || "not-started";
          const type = testType(t);

          return (
            <div
              key={t}
              className={cx(
                "relative flex flex-col justify-between gap-3 rounded-lg border-2 border-dashed p-5",
                hasContent
                  ? "border-stone-300 bg-white"
                  : "border-stone-200 bg-stone-50/50"
              )}
            >
              <div className="absolute -left-1 top-1/2 h-3 w-3 -translate-y-1/2 rounded-full bg-stone-100 ring-1 ring-stone-300" />
              <div className="absolute -right-1 top-1/2 h-3 w-3 -translate-y-1/2 rounded-full bg-stone-100 ring-1 ring-stone-300" />

              <div className="flex items-start justify-between">
                <div>
                  <p className="font-mono text-xs font-bold tracking-wider text-stone-400">
                    {sectionCode(sectionKey)} · T{String(t).padStart(2, "0")}
                  </p>
                  <p className="font-serif text-lg font-semibold text-stone-900">
                    Test {t}
                  </p>
                  <p className="text-xs font-medium uppercase tracking-wide text-stone-500">
                    {type} Test
                  </p>
                </div>
                <StatusStamp status={status} />
              </div>

              {hasContent ? (
                <div className="flex items-center gap-4 text-xs text-stone-500">
                  <span>{qs.length} questions</span>
                  {p?.bestScore != null && (
                    <span className="font-mono font-semibold text-stone-700">
                      Best: {p.bestScore}%
                    </span>
                  )}
                  {p?.latestScore != null && (
                    <span className="font-mono text-stone-600">
                      Latest: {p.latestScore}%
                    </span>
                  )}
                </div>
              ) : (
                <p className="text-xs text-stone-400">
                  Import questions for this test to unlock it.
                </p>
              )}

              <div className="flex items-center gap-2">
                <PrimaryButton
                  disabled={!hasContent}
                  onClick={() =>
                    onNavigate({
                      view: "test-intro",
                      section: sectionKey,
                      testNumber: t,
                    })
                  }
                  className="flex-1"
                >
                  {p?.status === "completed" ? "Retake" : "Start"}
                </PrimaryButton>
                {p?.attempts?.length > 0 && (
                  <SecondaryButton
                    onClick={() =>
                      onNavigate({
                        view: "review",
                        section: sectionKey,
                        testNumber: t,
                        attemptIndex: p.attempts.length - 1,
                      })
                    }
                  >
                    Review
                  </SecondaryButton>
                )}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

/* =========================================================================
   TEST INTRO VIEW — brief pre-test screen explaining the mode's rules
   ========================================================================= */

function TestIntroView({ sectionKey, testNumber, bank, onNavigate, onStart }) {
  const section = SECTION_BY_KEY[sectionKey];
  const qs = bank[sectionKey][testNumber] || [];
  const type = testType(testNumber);
  const isDiagnostic = type === "Diagnostic";

  return (
    <div className="mx-auto max-w-2xl px-4 py-8 sm:px-6">
      <button
        onClick={() => onNavigate({ view: "section", section: sectionKey })}
        className="mb-4 flex items-center gap-1.5 text-sm font-medium text-stone-600 hover:text-red-900 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
      >
        <ArrowLeft size={15} aria-hidden="true" /> Back to {section.label}
      </button>

      <div className="rounded-lg border border-stone-200 bg-white p-6 sm:p-8">
        <p className="font-mono text-xs uppercase tracking-widest text-red-900">
          {section.label} · Test {testNumber}
        </p>
        <h1 className="mt-1 font-serif text-2xl font-bold text-stone-900">
          {type} Test
        </h1>

        {isDiagnostic ? (
          <ul className="mt-4 space-y-2 text-sm text-stone-600">
            <li className="flex items-start gap-2">
              <Clock
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              Every question has its own strict 60-second timer.
            </li>
            <li className="flex items-start gap-2">
              <CheckCircle2
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              You'll see whether you were right immediately after each answer,
              with a short explanation.
            </li>
            <li className="flex items-start gap-2">
              <AlertTriangle
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              If time runs out, the question locks in as unanswered and you move
              on.
            </li>
          </ul>
        ) : (
          <ul className="mt-4 space-y-2 text-sm text-stone-600">
            <li className="flex items-start gap-2">
              <TimerIcon
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              One overall countdown for the whole test:{" "}
              {section.timeLimitMinutes} minutes for {qs.length} questions.
            </li>
            <li className="flex items-start gap-2">
              <Flag
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              Move freely between questions, and mark any for review.
            </li>
            <li className="flex items-start gap-2">
              <AlertTriangle
                size={15}
                className="mt-0.5 flex-shrink-0 text-red-900"
                aria-hidden="true"
              />{" "}
              Feedback and scoring appear only after you submit or time runs
              out.
            </li>
          </ul>
        )}

        <p className="mt-4 rounded-md bg-stone-50 px-3 py-2 text-xs text-stone-500">
          {qs.length} question{qs.length !== 1 ? "s" : ""} loaded for this test.
          Choice order is shuffled each attempt.
        </p>

        <div className="mt-6 flex gap-3">
          <PrimaryButton
            onClick={() => onStart(sectionKey, testNumber)}
            className="flex-1"
          >
            Begin Test
          </PrimaryButton>
          <SecondaryButton
            onClick={() => onNavigate({ view: "section", section: sectionKey })}
          >
            Cancel
          </SecondaryButton>
        </div>
      </div>
    </div>
  );
}

/* =========================================================================
   TEST RUNNER — diagnostic (per-question timer) and regular (overall
   countdown) modes share this component.
   ========================================================================= */

function ChoiceButton({ letter, text, state, onClick, disabled }) {
  // state: 'default' | 'selected' | 'correct' | 'incorrect' | 'correct-unselected'
  const styles = {
    default:
      "border-stone-300 bg-white hover:border-red-900/40 hover:bg-red-50/40",
    selected: "border-red-900 bg-red-50",
    correct: "border-emerald-600 bg-emerald-50",
    incorrect: "border-red-700 bg-red-50",
    "correct-unselected": "border-emerald-600 bg-emerald-50/50",
  };
  const Icon =
    state === "correct" || state === "correct-unselected"
      ? CheckCircle2
      : state === "incorrect"
      ? XCircle
      : null;
  return (
    <button
      onClick={onClick}
      disabled={disabled}
      aria-pressed={
        state === "selected" || state === "correct" || state === "incorrect"
      }
      aria-label={`Choice ${letter}: ${text}`}
      className={cx(
        "flex w-full items-center gap-3 rounded-md border-2 px-4 py-3.5 text-left text-sm text-stone-800 transition min-h-[3.25rem]",
        "focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
        styles[state] || styles.default,
        disabled && state === "default" ? "opacity-60" : ""
      )}
    >
      <span
        className="flex h-7 w-7 flex-shrink-0 items-center justify-center rounded-full border border-current font-mono text-xs font-bold"
        aria-hidden="true"
      >
        {letter}
      </span>
      <span className="flex-1">{text}</span>
      {Icon && (
        <Icon
          size={18}
          className={cx(
            "flex-shrink-0",
            state === "incorrect" ? "text-red-700" : "text-emerald-600"
          )}
          aria-hidden="true"
        />
      )}
    </button>
  );
}

function PassagePanel({ passageText }) {
  if (!passageText) return null;
  return (
    <div className="mb-4 max-h-64 overflow-y-auto rounded-md border border-stone-200 bg-stone-50 p-4 text-sm leading-relaxed text-stone-700 sm:max-h-80">
      {passageText}
    </div>
  );
}

function TestRunner({ sectionKey, testNumber, questions, onExit, onComplete }) {
  const section = SECTION_BY_KEY[sectionKey];
  const mode = testType(testNumber); // 'Diagnostic' | 'Regular'
  const isDiagnostic = mode === "Diagnostic";
  const timeLimitSeconds = section.timeLimitMinutes * 60;

  // Session copy: shuffle choice order once per attempt.
  const sessionQuestions = useMemo(
    () => questions.map((qu) => shuffleChoices(qu)),
    [questions]
  );

  const startTimestampRef = useRef(Date.now());
  const submittedRef = useRef(false);

  const [answers, setAnswers] = useState({});
  const [currentIndex, setCurrentIndex] = useState(0);
  const [marked, setMarked] = useState(() => new Set());
  const [reviewFilter, setReviewFilter] = useState("all");

  // Diagnostic-only state
  const [perQSecondsLeft, setPerQSecondsLeft] = useState(60);
  const [awaitingNext, setAwaitingNext] = useState(false);

  // Regular-only state
  const [overallSecondsLeft, setOverallSecondsLeft] =
    useState(timeLimitSeconds);
  const [confirmingSubmit, setConfirmingSubmit] = useState(false);

  const current = sessionQuestions[currentIndex];
  const totalQuestions = sessionQuestions.length;

  const finalize = useCallback(() => {
    if (submittedRef.current) return;
    submittedRef.current = true;
    const timeUsedSeconds = Math.round(
      (Date.now() - startTimestampRef.current) / 1000
    );
    const result = scoreAttempt(sessionQuestions, answers);
    onComplete({
      ...result,
      timeUsedSeconds,
      answers,
      questions: sessionQuestions,
      marked: Array.from(marked),
      timestamp: Date.now(),
    });
  }, [sessionQuestions, answers, marked, onComplete]);

  // Diagnostic per-question timer
  useEffect(() => {
    if (!isDiagnostic || awaitingNext) return;
    setPerQSecondsLeft(60);
    const start = Date.now();
    const interval = setInterval(() => {
      const left = Math.max(0, 60 - Math.round((Date.now() - start) / 1000));
      setPerQSecondsLeft(left);
      if (left <= 0) {
        clearInterval(interval);
        setAnswers((prev) => ({
          ...prev,
          [current.id]: {
            selected: prev[current.id]?.selected ?? null,
            timedOut: true,
          },
        }));
        setAwaitingNext(true);
      }
    }, 250);
    return () => clearInterval(interval);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isDiagnostic, currentIndex, awaitingNext]);

  // Regular overall timestamp-based countdown.
  // Depends on `finalize` (not just isDiagnostic/timeLimitSeconds) so that if the
  // clock runs out, auto-submit scores the *current* answers/marked state rather
  // than a closure captured at mount. Re-subscribing the interval on every answer
  // is harmless here because the remaining time is computed from a fixed
  // timestamp each tick, not from a running counter.
  useEffect(() => {
    if (isDiagnostic) return;
    const tick = () => {
      const remaining =
        timeLimitSeconds - (Date.now() - startTimestampRef.current) / 1000;
      setOverallSecondsLeft(Math.max(0, remaining));
      if (remaining <= 0) finalize();
    };
    tick();
    const interval = setInterval(tick, 1000);
    return () => clearInterval(interval);
  }, [isDiagnostic, timeLimitSeconds, finalize]);

  const selectDiagnosticAnswer = (letter) => {
    if (awaitingNext) return;
    setAnswers((prev) => ({
      ...prev,
      [current.id]: { selected: letter, timedOut: false },
    }));
    setAwaitingNext(true);
  };

  const selectRegularAnswer = (letter) => {
    setAnswers((prev) => ({
      ...prev,
      [current.id]: { selected: letter, timedOut: false },
    }));
  };

  const goNextDiagnostic = () => {
    if (currentIndex + 1 >= totalQuestions) {
      finalize();
    } else {
      setCurrentIndex((i) => i + 1);
      setAwaitingNext(false);
    }
  };

  const toggleMark = () => {
    setMarked((prev) => {
      const next = new Set(prev);
      if (next.has(current.id)) next.delete(current.id);
      else next.add(current.id);
      return next;
    });
  };

  const answeredCount = Object.values(answers).filter(
    (a) => a?.selected != null
  ).length;
  const unansweredCount = totalQuestions - answeredCount;

  const handleManualSubmit = () => {
    if (unansweredCount > 0 && !confirmingSubmit) {
      setConfirmingSubmit(true);
      return;
    }
    finalize();
  };

  if (!current) return null;

  return (
    <div className="min-h-screen bg-stone-50">
      <div className="sticky top-0 z-20 border-b border-stone-200 bg-stone-50/95 px-4 py-2.5 backdrop-blur sm:px-6">
        <div className="mx-auto flex max-w-4xl items-center justify-between gap-3">
          <div className="min-w-0">
            <button
              onClick={onExit}
              className="mb-0.5 flex items-center gap-1 font-mono text-[11px] uppercase tracking-wider text-stone-500 hover:text-red-900 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
            >
              <ArrowLeft size={11} aria-hidden="true" /> Exit · {section.label}{" "}
              · Test {testNumber} · {mode}
            </button>
            <p className="text-sm font-semibold text-stone-800">
              Question {currentIndex + 1}{" "}
              <span className="text-stone-400">/ {totalQuestions}</span>
            </p>
          </div>
          {isDiagnostic ? (
            <TimerRing
              secondsLeft={perQSecondsLeft}
              secondsTotal={60}
              size={52}
            />
          ) : (
            <OverallCountdownBar
              secondsLeft={overallSecondsLeft}
              secondsTotal={timeLimitSeconds}
            />
          )}
        </div>
      </div>

      <div
        className={cx(
          "mx-auto max-w-4xl px-4 py-6 sm:px-6",
          !isDiagnostic ? "pb-16 lg:pb-6" : ""
        )}
      >
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-[1fr_220px]">
          <div>
            <PassagePanel passageText={current.passageText} />

            <div className="mb-4 flex items-start justify-between gap-3">
              <p className="font-serif text-lg font-medium leading-snug text-stone-900">
                {current.questionText}
              </p>
              {!isDiagnostic && (
                <button
                  onClick={toggleMark}
                  aria-pressed={marked.has(current.id)}
                  className={cx(
                    "flex flex-shrink-0 items-center gap-1 rounded-md border px-2.5 py-1.5 text-xs font-medium transition focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
                    marked.has(current.id)
                      ? "border-amber-500 bg-amber-50 text-amber-700"
                      : "border-stone-300 text-stone-500 hover:bg-stone-100"
                  )}
                >
                  <Flag size={13} aria-hidden="true" />{" "}
                  {marked.has(current.id) ? "Marked" : "Mark"}
                </button>
              )}
            </div>

            <div className="space-y-3" role="group" aria-label="Answer choices">
              {["A", "B", "C", "D"].map((letter) => {
                const chosen = answers[current.id]?.selected;
                let state = "default";
                if (isDiagnostic && awaitingNext) {
                  if (letter === current.correctAnswer)
                    state =
                      chosen === letter ? "correct" : "correct-unselected";
                  else if (letter === chosen) state = "incorrect";
                } else if (!isDiagnostic && chosen === letter) {
                  state = "selected";
                }
                return (
                  <ChoiceButton
                    key={letter}
                    letter={letter}
                    text={current.choices[letter]}
                    state={state}
                    disabled={isDiagnostic && awaitingNext}
                    onClick={() =>
                      isDiagnostic
                        ? selectDiagnosticAnswer(letter)
                        : selectRegularAnswer(letter)
                    }
                  />
                );
              })}
            </div>

            {isDiagnostic && awaitingNext && (
              <div
                className={cx(
                  "mt-4 rounded-md border-l-4 p-4",
                  answers[current.id]?.selected === current.correctAnswer
                    ? "border-emerald-600 bg-emerald-50"
                    : "border-red-700 bg-red-50"
                )}
              >
                <p className="mb-1 flex items-center gap-1.5 text-sm font-semibold text-stone-800">
                  {answers[current.id]?.selected === current.correctAnswer ? (
                    <>
                      <CheckCircle2
                        size={16}
                        className="text-emerald-600"
                        aria-hidden="true"
                      />{" "}
                      Correct
                    </>
                  ) : answers[current.id]?.timedOut ? (
                    <>
                      <AlertTriangle
                        size={16}
                        className="text-red-700"
                        aria-hidden="true"
                      />{" "}
                      Time's up — marked unanswered
                    </>
                  ) : (
                    <>
                      <XCircle
                        size={16}
                        className="text-red-700"
                        aria-hidden="true"
                      />{" "}
                      Not quite
                    </>
                  )}
                </p>
                <p className="text-sm text-stone-600">{current.explanation}</p>
                <PrimaryButton onClick={goNextDiagnostic} className="mt-3">
                  {currentIndex + 1 >= totalQuestions
                    ? "Finish Test"
                    : "Next Question"}
                  <ChevronRight size={16} aria-hidden="true" />
                </PrimaryButton>
              </div>
            )}

            {!isDiagnostic && confirmingSubmit && (
              <div className="mt-6 rounded-md border-l-4 border-amber-500 bg-amber-50 p-4">
                <p className="mb-3 flex items-center gap-1.5 text-sm font-semibold text-amber-800">
                  <AlertTriangle size={16} aria-hidden="true" /> You have{" "}
                  {unansweredCount} unanswered question
                  {unansweredCount !== 1 ? "s" : ""}. Submit anyway?
                </p>
                <div className="flex gap-3">
                  <PrimaryButton onClick={finalize}>
                    Yes, submit test
                  </PrimaryButton>
                  <SecondaryButton onClick={() => setConfirmingSubmit(false)}>
                    Keep answering
                  </SecondaryButton>
                </div>
              </div>
            )}

            {!isDiagnostic && !confirmingSubmit && (
              <div className="mt-6 flex items-center justify-between gap-3">
                <SecondaryButton
                  icon={ChevronLeft}
                  onClick={() => setCurrentIndex((i) => Math.max(0, i - 1))}
                  className={currentIndex === 0 ? "invisible" : ""}
                >
                  Previous
                </SecondaryButton>
                {currentIndex + 1 < totalQuestions ? (
                  <PrimaryButton onClick={() => setCurrentIndex((i) => i + 1)}>
                    Next <ChevronRight size={16} aria-hidden="true" />
                  </PrimaryButton>
                ) : (
                  <PrimaryButton onClick={handleManualSubmit}>
                    Submit Test
                  </PrimaryButton>
                )}
              </div>
            )}
          </div>

          {!isDiagnostic && (
            <div className="hidden lg:block">
              <div className="sticky top-24 rounded-lg border border-stone-200 bg-white p-4">
                <p className="mb-3 text-xs font-semibold uppercase tracking-wide text-stone-500">
                  Question Navigator
                </p>
                <div className="grid grid-cols-5 gap-1.5">
                  {sessionQuestions.map((qu, i) => {
                    const isAnswered = answers[qu.id]?.selected != null;
                    const isMarked = marked.has(qu.id);
                    const isCurrent = i === currentIndex;
                    return (
                      <button
                        key={qu.id}
                        onClick={() => {
                          setCurrentIndex(i);
                          setConfirmingSubmit(false);
                        }}
                        className={cx(
                          "relative h-8 w-8 rounded text-xs font-mono font-semibold transition focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
                          isCurrent
                            ? "bg-red-900 text-white"
                            : isAnswered
                            ? "bg-emerald-100 text-emerald-800"
                            : "bg-stone-100 text-stone-500"
                        )}
                        aria-current={isCurrent ? "true" : undefined}
                      >
                        {i + 1}
                        {isMarked && (
                          <Flag
                            size={9}
                            className="absolute -right-1 -top-1 text-amber-500"
                            aria-hidden="true"
                          />
                        )}
                      </button>
                    );
                  })}
                </div>
                <div className="mt-3 space-y-1 text-[11px] text-stone-500">
                  <p>
                    {answeredCount} answered · {unansweredCount} unanswered
                  </p>
                </div>
                <SecondaryButton
                  onClick={handleManualSubmit}
                  className="mt-3 w-full"
                >
                  Submit Test
                </SecondaryButton>
              </div>
            </div>
          )}
        </div>
      </div>

      {!isDiagnostic && (
        <div className="fixed inset-x-0 bottom-0 z-20 border-t border-stone-200 bg-white px-4 py-2 lg:hidden">
          <div className="mx-auto flex max-w-4xl items-center justify-between text-xs text-stone-500">
            <span>
              {answeredCount}/{totalQuestions} answered
            </span>
            <span>{unansweredCount} remaining</span>
          </div>
        </div>
      )}
    </div>
  );
}

/* =========================================================================
   RESULTS VIEW
   ========================================================================= */

function ResultsView({
  sectionKey,
  testNumber,
  attempt,
  priorAttempts,
  onNavigate,
  onRetake,
}) {
  const section = SECTION_BY_KEY[sectionKey];
  const avgTimePerQ =
    attempt.total > 0 ? Math.round(attempt.timeUsedSeconds / attempt.total) : 0;
  const trend =
    priorAttempts && priorAttempts.length > 1
      ? priorAttempts.map((a, i) => ({
          attempt: `#${i + 1}`,
          score: a.scorePct,
        }))
      : null;

  return (
    <div className="mx-auto max-w-4xl px-4 py-8 sm:px-6">
      <button
        onClick={() => onNavigate({ view: "section", section: sectionKey })}
        className="mb-4 flex items-center gap-1.5 text-sm font-medium text-stone-600 hover:text-red-900 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
      >
        <ArrowLeft size={15} aria-hidden="true" /> Back to {section.label}
      </button>

      <p className="font-mono text-xs uppercase tracking-widest text-red-900">
        {section.label} · Test {testNumber} · Preparation Analytics
      </p>
      <h1 className="mb-1 font-serif text-2xl font-bold text-stone-900">
        Results
      </h1>
      <p className="mb-6 text-xs text-stone-500">
        <Info size={12} className="mr-1 inline -mt-0.5" aria-hidden="true" />
        This score reflects practice performance only — it is not an official
        UPCAT score, percentile, or admission estimate.
      </p>

      <div className="mb-6 grid grid-cols-2 gap-3 sm:grid-cols-4">
        <div className="rounded-lg border border-stone-200 bg-white p-4 text-center">
          <p className="font-serif text-3xl font-bold text-stone-900">
            {attempt.scorePct}%
          </p>
          <p className="text-xs text-stone-500">Overall score</p>
        </div>
        <div className="rounded-lg border border-stone-200 bg-white p-4 text-center">
          <p className="font-serif text-3xl font-bold text-emerald-700">
            {attempt.correct}
          </p>
          <p className="text-xs text-stone-500">Correct</p>
        </div>
        <div className="rounded-lg border border-stone-200 bg-white p-4 text-center">
          <p className="font-serif text-3xl font-bold text-red-700">
            {attempt.incorrect}
          </p>
          <p className="text-xs text-stone-500">Incorrect</p>
        </div>
        <div className="rounded-lg border border-stone-200 bg-white p-4 text-center">
          <p className="font-serif text-3xl font-bold text-stone-400">
            {attempt.unanswered}
          </p>
          <p className="text-xs text-stone-500">Unanswered</p>
        </div>
      </div>

      <div className="mb-6 flex flex-wrap items-center gap-4 rounded-lg border border-stone-200 bg-white px-5 py-3 text-sm text-stone-600">
        <span>
          Time used:{" "}
          <strong className="font-mono">
            {formatClock(attempt.timeUsedSeconds)}
          </strong>
        </span>
        <span>
          Avg / question: <strong className="font-mono">{avgTimePerQ}s</strong>
        </span>
      </div>

      <div className="mb-6 rounded-lg border border-stone-200 bg-white p-5">
        <h2 className="mb-3 font-serif text-base font-semibold text-stone-900">
          Performance by Topic
        </h2>
        <div
          style={{
            width: "100%",
            height: Math.max(160, attempt.topicRows.length * 40),
          }}
        >
          <ResponsiveContainer>
            <BarChart
              data={attempt.topicRows}
              layout="vertical"
              margin={{ left: 8, right: 24, top: 4, bottom: 4 }}
            >
              <CartesianGrid
                strokeDasharray="3 3"
                horizontal={false}
                stroke="#e7e0d6"
              />
              <XAxis
                type="number"
                domain={[0, 100]}
                tick={{ fontSize: 11 }}
                unit="%"
              />
              <YAxis
                type="category"
                dataKey="topic"
                width={150}
                tick={{ fontSize: 11 }}
              />
              <Tooltip
                formatter={(value, name, props) => [
                  `${props.payload.correct}/${props.payload.total} (${value}%)`,
                  "Accuracy",
                ]}
              />
              <Bar dataKey="accuracy" radius={[0, 3, 3, 0]}>
                {attempt.topicRows.map((row, i) => (
                  <Cell
                    key={i}
                    fill={TIER_COLOR[tierForAccuracy(row.accuracy)].bar}
                  />
                ))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="mb-6 grid grid-cols-1 gap-4 sm:grid-cols-3">
        {["Strong", "Needs Improvement", "Least Mastered"].map((tierName) => (
          <div
            key={tierName}
            className={cx(
              "rounded-lg border p-4",
              TIER_COLOR[tierName].bg,
              TIER_COLOR[tierName].ring,
              "ring-1"
            )}
          >
            <p
              className={cx(
                "mb-2 text-xs font-bold uppercase tracking-wide",
                TIER_COLOR[tierName].text
              )}
            >
              {tierName}
            </p>
            {attempt.tiers[tierName].length === 0 ? (
              <p className="text-xs text-stone-400">None</p>
            ) : (
              <ul className="space-y-1 text-sm text-stone-700">
                {attempt.tiers[tierName].map((row) => (
                  <li key={row.topic} className="flex justify-between gap-2">
                    <span className="truncate">{row.topic}</span>
                    <span className="font-mono text-xs flex-shrink-0">
                      {row.correct}/{row.total}
                    </span>
                  </li>
                ))}
              </ul>
            )}
          </div>
        ))}
      </div>

      {attempt.reviewNext && (
        <div className="mb-6 rounded-lg border-l-4 border-red-900 bg-red-50 p-5">
          <p className="mb-1 flex items-center gap-1.5 font-serif text-base font-semibold text-stone-900">
            <Sparkles size={16} className="text-red-900" aria-hidden="true" />{" "}
            Review Next
          </p>
          <p className="text-sm text-stone-700">
            Least Mastered Skill: <strong>{attempt.reviewNext.topic}</strong> —{" "}
            {attempt.reviewNext.accuracy}% accuracy (
            {attempt.reviewNext.correct}/{attempt.reviewNext.total})
          </p>
          <p className="mt-1 text-sm text-stone-600">
            Recommended Review: Revisit{" "}
            <strong>{attempt.reviewNext.topic}</strong> before your next{" "}
            {section.label} test.
          </p>
        </div>
      )}

      {trend && (
        <div className="mb-6 rounded-lg border border-stone-200 bg-white p-5">
          <h2 className="mb-3 flex items-center gap-2 font-serif text-base font-semibold text-stone-900">
            <TrendingUp size={16} className="text-red-900" aria-hidden="true" />{" "}
            Score trend on this test
          </h2>
          <div style={{ width: "100%", height: 140 }}>
            <ResponsiveContainer>
              <BarChart data={trend}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e7e0d6" />
                <XAxis dataKey="attempt" tick={{ fontSize: 11 }} />
                <YAxis domain={[0, 100]} tick={{ fontSize: 11 }} unit="%" />
                <Tooltip />
                <Bar dataKey="score" fill="#7f1d1d" radius={[3, 3, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      )}

      <div className="flex flex-wrap gap-3">
        <PrimaryButton
          icon={ListChecks}
          onClick={() =>
            onNavigate({ view: "review", section: sectionKey, testNumber })
          }
        >
          Review Answers
        </PrimaryButton>
        <SecondaryButton
          icon={RotateCcw}
          onClick={() => onRetake(sectionKey, testNumber)}
        >
          Retake Test
        </SecondaryButton>
        <SecondaryButton
          onClick={() => onNavigate({ view: "section", section: sectionKey })}
        >
          Back to {section.label}
        </SecondaryButton>
      </div>
    </div>
  );
}

/* =========================================================================
   REVIEW VIEW — full question-by-question review with filters
   ========================================================================= */

function ReviewView({ sectionKey, testNumber, attempt, onNavigate }) {
  const section = SECTION_BY_KEY[sectionKey];
  const [filter, setFilter] = useState("all");
  const markedSet = useMemo(
    () => new Set(attempt.marked || []),
    [attempt.marked]
  );

  const rows = attempt.questions.map((qu, i) => {
    const a = attempt.answers[qu.id];
    const status =
      !a || a.selected == null
        ? "unanswered"
        : a.selected === qu.correctAnswer
        ? "correct"
        : "incorrect";
    return {
      qu,
      index: i,
      status,
      isMarked: markedSet.has(qu.id),
      selected: a?.selected ?? null,
    };
  });

  const filtered = rows.filter((r) => {
    if (filter === "all") return true;
    if (filter === "marked") return r.isMarked;
    return r.status === filter;
  });

  const FILTERS = [
    { key: "all", label: "All" },
    { key: "correct", label: "Correct" },
    { key: "incorrect", label: "Incorrect" },
    { key: "unanswered", label: "Unanswered" },
    { key: "marked", label: "Marked" },
  ];

  return (
    <div className="mx-auto max-w-3xl px-4 py-8 sm:px-6">
      <button
        onClick={() => onNavigate({ view: "section", section: sectionKey })}
        className="mb-4 flex items-center gap-1.5 text-sm font-medium text-stone-600 hover:text-red-900 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900"
      >
        <ArrowLeft size={15} aria-hidden="true" /> Back to {section.label}
      </button>

      <p className="font-mono text-xs uppercase tracking-widest text-red-900">
        {section.label} · Test {testNumber}
      </p>
      <h1 className="mb-4 font-serif text-2xl font-bold text-stone-900">
        Question Review
      </h1>

      <div
        className="mb-5 flex flex-wrap gap-2"
        role="tablist"
        aria-label="Filter questions"
      >
        {FILTERS.map((f) => (
          <button
            key={f.key}
            role="tab"
            aria-selected={filter === f.key}
            onClick={() => setFilter(f.key)}
            className={cx(
              "rounded-full border px-3 py-1.5 text-xs font-semibold transition focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-red-900",
              filter === f.key
                ? "border-red-900 bg-red-900 text-white"
                : "border-stone-300 text-stone-600 hover:bg-stone-100"
            )}
          >
            {f.label} (
            {f.key === "all"
              ? rows.length
              : f.key === "marked"
              ? rows.filter((r) => r.isMarked).length
              : rows.filter((r) => r.status === f.key).length}
            )
          </button>
        ))}
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          title="Nothing matches this filter"
          body="Try a different filter above."
        />
      ) : (
        <div className="space-y-4">
          {filtered.map((r) => (
            <div
              key={r.qu.id}
              className="rounded-lg border border-stone-200 bg-white p-5"
            >
              <div className="mb-2 flex items-center justify-between">
                <span className="font-mono text-xs text-stone-400">
                  Q{r.index + 1} · {r.qu.topic} · {r.qu.difficulty}
                </span>
                <span
                  className={cx(
                    "flex items-center gap-1 rounded-full px-2 py-0.5 text-[11px] font-bold uppercase",
                    r.status === "correct"
                      ? "bg-emerald-100 text-emerald-700"
                      : r.status === "incorrect"
                      ? "bg-red-100 text-red-700"
                      : "bg-stone-100 text-stone-500"
                  )}
                >
                  {r.status === "correct" ? (
                    <CheckCircle2 size={12} aria-hidden="true" />
                  ) : r.status === "incorrect" ? (
                    <XCircle size={12} aria-hidden="true" />
                  ) : (
                    <Circle size={12} aria-hidden="true" />
                  )}
                  {r.status}
                </span>
              </div>
              {r.qu.passageText && (
                <details className="mb-2">
                  <summary className="cursor-pointer text-xs font-medium text-stone-500">
                    Show passage
                  </summary>
                  <div className="mt-2 max-h-56 overflow-y-auto rounded bg-stone-50 p-3 text-xs leading-relaxed text-stone-600">
                    {r.qu.passageText}
                  </div>
                </details>
              )}
              <p className="mb-3 font-serif text-sm font-medium text-stone-900">
                {r.qu.questionText}
              </p>
              <div className="space-y-2">
                {["A", "B", "C", "D"].map((letter) => {
                  let state = "default";
                  if (letter === r.qu.correctAnswer)
                    state =
                      letter === r.selected ? "correct" : "correct-unselected";
                  else if (letter === r.selected) state = "incorrect";
                  return (
                    <ChoiceButton
                      key={letter}
                      letter={letter}
                      text={r.qu.choices[letter]}
                      state={state}
                      disabled
                      onClick={() => {}}
                    />
                  );
                })}
              </div>
              <p className="mt-3 rounded-md bg-stone-50 px-3 py-2 text-xs text-stone-600">
                {r.qu.explanation}
              </p>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

/* =========================================================================
   IMPORT VIEW — real client-side .xlsx parsing (SheetJS) + validation
   ========================================================================= */

function ImportView({ bank, onMerge }) {
  const [report, setReport] = useState(null);
  const [fileName, setFileName] = useState("");
  const [busy, setBusy] = useState(false);
  const [browseSection, setBrowseSection] = useState("math");
  const inputRef = useRef(null);

  const handleFile = async (file) => {
    setBusy(true);
    setFileName(file.name);
    try {
      const rows = await parseWorkbookFile(file);
      const result = validateImportRows(rows, bank);
      setReport(result);
    } catch (err) {
      setReport({
        validQuestions: [],
        errors: [
          {
            rowIndex: "-",
            id: "-",
            reasons: [`Could not read this file: ${err.message}`],
          },
        ],
        warnings: [],
        totalRows: 0,
      });
    }
    setBusy(false);
  };

  const confirmMerge = () => {
    if (!report || report.validQuestions.length === 0) return;
    onMerge(report.validQuestions);
    setReport({ ...report, merged: true });
  };

  const bankCounts = SECTIONS.map((s) => ({
    ...s,
    total: TEST_NUMBERS.reduce(
      (sum, t) => sum + (bank[s.key][t] || []).length,
      0
    ),
  }));

  return (
    <div className="mx-auto max-w-3xl px-4 py-8 sm:px-6">
      <p className="font-mono text-xs uppercase tracking-widest text-red-900">
        Question Bank
      </p>
      <h1 className="mb-2 font-serif text-2xl font-bold text-stone-900">
        Import Questions
      </h1>
      <p className="mb-6 text-sm text-stone-500">
        Upload a workbook that follows the master schema (matching column
        headers: Question ID, Section, Test Number, Diagnostic/Regular, Question
        Text, Choice A–D, Correct Answer, and the rest). Rows are parsed and
        validated in your browser — nothing is uploaded anywhere else.
      </p>

      <div className="mb-6 grid grid-cols-2 gap-3 sm:grid-cols-4">
        {bankCounts.map((s) => (
          <div
            key={s.key}
            className="rounded-lg border border-stone-200 bg-white p-3 text-center"
          >
            <p className="font-serif text-xl font-bold text-stone-900">
              {s.total}
            </p>
            <p className="text-[11px] text-stone-500">{s.label} loaded</p>
          </div>
        ))}
      </div>

      <div className="mb-6 rounded-lg border-2 border-dashed border-stone-300 bg-white p-8 text-center">
        <Upload
          size={26}
          className="mx-auto mb-2 text-stone-400"
          aria-hidden="true"
        />
        <p className="mb-3 text-sm text-stone-600">
          Drop a .xlsx file here, or choose one to upload.
        </p>
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls"
          className="hidden"
          onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
        />
        <SecondaryButton
          onClick={() => inputRef.current?.click()}
          icon={FileSpreadsheet}
        >
          {busy ? "Reading file…" : "Choose File"}
        </SecondaryButton>
        {fileName && <p className="mt-2 text-xs text-stone-400">{fileName}</p>}
      </div>

      {report && (
        <div className="mb-8 space-y-4">
          <div className="flex flex-wrap gap-3">
            <div className="rounded-md border border-stone-200 bg-white px-4 py-2 text-sm">
              <strong>{report.totalRows}</strong> rows read
            </div>
            <div className="rounded-md border border-emerald-300 bg-emerald-50 px-4 py-2 text-sm text-emerald-800">
              <strong>{report.validQuestions.length}</strong> valid
            </div>
            <div className="rounded-md border border-red-300 bg-red-50 px-4 py-2 text-sm text-red-800">
              <strong>{report.errors.length}</strong> rejected
            </div>
            <div className="rounded-md border border-amber-300 bg-amber-50 px-4 py-2 text-sm text-amber-800">
              <strong>{report.warnings.length}</strong> flagged for review
            </div>
          </div>

          {report.errors.length > 0 && (
            <div className="rounded-lg border border-red-200 bg-white p-4">
              <p className="mb-2 flex items-center gap-1.5 text-sm font-semibold text-red-800">
                <CircleAlert size={15} aria-hidden="true" /> Rejected rows —
                never silently dropped, fix and re-upload
              </p>
              <ul className="max-h-56 space-y-2 overflow-y-auto text-xs text-stone-600">
                {report.errors.map((e, i) => (
                  <li key={i} className="border-b border-stone-100 pb-2">
                    <span className="font-mono font-semibold text-stone-800">
                      Row {e.rowIndex} ({e.id}):
                    </span>{" "}
                    {e.reasons.join("; ")}
                  </li>
                ))}
              </ul>
            </div>
          )}

          {report.warnings.length > 0 && (
            <div className="rounded-lg border border-amber-200 bg-white p-4">
              <p className="mb-2 flex items-center gap-1.5 text-sm font-semibold text-amber-800">
                <AlertTriangle size={15} aria-hidden="true" /> Flagged as
                possible near-duplicates
              </p>
              <ul className="max-h-40 space-y-2 overflow-y-auto text-xs text-stone-600">
                {report.warnings.map((w, i) => (
                  <li key={i}>
                    <span className="font-mono font-semibold text-stone-800">
                      Row {w.rowIndex} ({w.id}):
                    </span>{" "}
                    {w.reasons.join("; ")}
                  </li>
                ))}
              </ul>
            </div>
          )}

          {report.validQuestions.length > 0 && !report.merged && (
            <PrimaryButton icon={CheckCircle} onClick={confirmMerge}>
              Merge {report.validQuestions.length} valid question(s) into the
              bank
            </PrimaryButton>
          )}
          {report.merged && (
            <p className="flex items-center gap-1.5 text-sm font-semibold text-emerald-700">
              <CheckCircle2 size={16} aria-hidden="true" /> Merged into the
              question bank. Head to the relevant section to see the unlocked
              test.
            </p>
          )}
        </div>
      )}

      <div className="rounded-lg border border-stone-200 bg-white p-5">
        <div className="mb-3 flex items-center justify-between">
          <h2 className="font-serif text-base font-semibold text-stone-900">
            Browse loaded bank
          </h2>
          <select
            value={browseSection}
            onChange={(e) => setBrowseSection(e.target.value)}
            className="rounded-md border border-stone-300 px-2 py-1 text-xs"
          >
            {SECTIONS.map((s) => (
              <option key={s.key} value={s.key}>
                {s.label}
              </option>
            ))}
          </select>
        </div>
        <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
          {TEST_NUMBERS.map((t) => {
            const qs = bank[browseSection][t] || [];
            return (
              <div
                key={t}
                className="flex items-center justify-between rounded-md border border-stone-100 bg-stone-50 px-3 py-2 text-xs text-stone-600"
              >
                <span>
                  Test {t} ({testType(t)})
                </span>
                <span className="font-mono font-semibold">{qs.length} Q</span>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

/* =========================================================================
   APP — top-level state and routing
   ========================================================================= */

function initialProgress() {
  const p = {};
  SECTIONS.forEach((s) => {
    p[s.key] = {};
    TEST_NUMBERS.forEach(
      (t) =>
        (p[s.key][t] = {
          status: "not-started",
          bestScore: null,
          latestScore: null,
          attempts: [],
        })
    );
  });
  return p;
}

export default function App() {
  const [bank, setBank] = useState(() => buildInitialBank(SEED_QUESTIONS));
  const [progress, setProgress] = useState(initialProgress);
  const [route, setRoute] = useState({ view: "dashboard" });
  const [activeTestQuestions, setActiveTestQuestions] = useState(null);
  const [attemptKey, setAttemptKey] = useState(0);

  const handleNavigate = (next) => {
    try {
      window.scrollTo(0, 0);
    } catch (e) {
      /* scrolling isn't essential */
    }
    setRoute(next);
  };

  const handleStartTest = (sectionKey, testNumber) => {
    const qs = bank[sectionKey][testNumber] || [];
    if (qs.length === 0) return;
    setActiveTestQuestions(qs);
    setAttemptKey((k) => k + 1);
    setProgress((prev) => ({
      ...prev,
      [sectionKey]: {
        ...prev[sectionKey],
        [testNumber]: {
          ...prev[sectionKey][testNumber],
          status: "in-progress",
        },
      },
    }));
    setRoute({ view: "test-active", section: sectionKey, testNumber });
  };

  const handleCompleteTest = (sectionKey, testNumber, result) => {
    setProgress((prev) => {
      const existing = prev[sectionKey][testNumber];
      const attempts = [...existing.attempts, result];
      const bestScore =
        existing.bestScore == null
          ? result.scorePct
          : Math.max(existing.bestScore, result.scorePct);
      return {
        ...prev,
        [sectionKey]: {
          ...prev[sectionKey],
          [testNumber]: {
            status: "completed",
            bestScore,
            latestScore: result.scorePct,
            attempts,
          },
        },
      };
    });
    setRoute({ view: "results", section: sectionKey, testNumber });
  };

  const handleMergeQuestions = (newQuestions) => {
    setBank((prev) => {
      const next = { ...prev };
      SECTIONS.forEach((s) => {
        next[s.key] = { ...next[s.key] };
      });
      newQuestions.forEach((qu) => {
        next[qu.section][qu.testNumber] = [
          ...next[qu.section][qu.testNumber],
          qu,
        ];
      });
      return next;
    });
  };

  let body = null;
  if (route.view === "dashboard") {
    body = (
      <Dashboard bank={bank} progress={progress} onNavigate={handleNavigate} />
    );
  } else if (route.view === "section") {
    body = (
      <SectionView
        sectionKey={route.section}
        bank={bank}
        progress={progress}
        onNavigate={handleNavigate}
      />
    );
  } else if (route.view === "test-intro") {
    body = (
      <TestIntroView
        sectionKey={route.section}
        testNumber={route.testNumber}
        bank={bank}
        onNavigate={handleNavigate}
        onStart={handleStartTest}
      />
    );
  } else if (route.view === "test-active") {
    body = (
      <TestRunner
        key={attemptKey}
        sectionKey={route.section}
        testNumber={route.testNumber}
        questions={activeTestQuestions || []}
        onExit={() =>
          handleNavigate({ view: "section", section: route.section })
        }
        onComplete={(result) =>
          handleCompleteTest(route.section, route.testNumber, result)
        }
      />
    );
  } else if (route.view === "results") {
    const p = progress[route.section][route.testNumber];
    const attempt = p.attempts[p.attempts.length - 1];
    body = (
      <ResultsView
        sectionKey={route.section}
        testNumber={route.testNumber}
        attempt={attempt}
        priorAttempts={p.attempts}
        onNavigate={handleNavigate}
        onRetake={(s, t) => handleStartTest(s, t)}
      />
    );
  } else if (route.view === "review") {
    const p = progress[route.section][route.testNumber];
    const idx =
      route.attemptIndex != null ? route.attemptIndex : p.attempts.length - 1;
    const attempt = p.attempts[idx];
    body = attempt ? (
      <ReviewView
        sectionKey={route.section}
        testNumber={route.testNumber}
        attempt={attempt}
        onNavigate={handleNavigate}
      />
    ) : (
      <EmptyState title="No attempt to review yet" />
    );
  } else if (route.view === "import") {
    body = <ImportView bank={bank} onMerge={handleMergeQuestions} />;
  }

  const showTopBar = route.view !== "test-active";

  return (
    <div className="min-h-screen bg-stone-50 font-sans text-stone-900">
      {showTopBar && <TopBar view={route.view} onNavigate={handleNavigate} />}
      {body}
    </div>
  );
}
