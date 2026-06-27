const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, Header, Footer,
  NumberFormat, convertInchesToTwip, TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

// ─── CONSTANTS ───────────────────────────────────────────────────────────────
const TNR = "Times New Roman";
const A4_W = 11906;   // DXA
const A4_H = 16838;
const MARGIN_L = 2160;  // 1.5 inch
const MARGIN_R = 1440;  // 1 inch
const MARGIN_T = 1440;
const MARGIN_B = 1440;
const CONTENT_W = A4_W - MARGIN_L - MARGIN_R;  // 8306 DXA

// ─── HELPERS ─────────────────────────────────────────────────────────────────

function chapterHeading(num, title) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 480, after: 240 },
    children: [
      new TextRun({
        text: `${num}. ${title.toUpperCase()}`,
        font: TNR, size: 28, bold: true,
      })
    ]
  });
}

function sectionHeading(num, title) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 360, after: 180 },
    children: [
      new TextRun({ text: `${num} ${title}`, font: TNR, size: 24, bold: true })
    ]
  });
}

function subHeading(num, title) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 240, after: 120 },
    children: [
      new TextRun({ text: `${num} ${title}`, font: TNR, size: 24, bold: true })
    ]
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { line: 360, lineRule: "auto", before: 0, after: 160 },
    children: [
      new TextRun({
        text,
        font: TNR,
        size: 24,
        ...opts
      })
    ]
  });
}

function bodyBold(text) {
  return body(text, { bold: true });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { line: 360, lineRule: "auto", before: 0, after: 120 },
    children: [new TextRun({ text, font: TNR, size: 24 })]
  });
}

function numbered(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "numbered", level },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { line: 360, lineRule: "auto", before: 0, after: 120 },
    children: [new TextRun({ text, font: TNR, size: 24 })]
  });
}

function figureCaption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 240, line: 360 },
    children: [
      new TextRun({ text, font: TNR, size: 22, bold: true, italics: true })
    ]
  });
}

function diagramPlaceholder(label) {
  const border = { style: BorderStyle.SINGLE, size: 2, color: "999999" };
  return [
    new Table({
      width: { size: CONTENT_W, type: WidthType.DXA },
      columnWidths: [CONTENT_W],
      rows: [
        new TableRow({
          height: { value: 3600, rule: "exact" },
          children: [
            new TableCell({
              width: { size: CONTENT_W, type: WidthType.DXA },
              borders: { top: border, bottom: border, left: border, right: border },
              shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              verticalAlign: VerticalAlign.CENTER,
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [
                    new TextRun({
                      text: `[ INSERT DIAGRAM: ${label} ]`,
                      font: TNR, size: 22, italics: true, color: "666666"
                    })
                  ]
                })
              ]
            })
          ]
        })
      ]
    })
  ];
}

function pageBreak() {
  return new Paragraph({
    children: [new PageBreak()]
  });
}

function emptyLine() {
  return new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun("")] });
}

function centeredBold(text, size = 24) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 360, before: 0, after: 160 },
    children: [new TextRun({ text, font: TNR, size, bold: true })]
  });
}

function centered(text, size = 24) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 360, before: 0, after: 160 },
    children: [new TextRun({ text, font: TNR, size })]
  });
}

function signatureLine(label) {
  return new Paragraph({
    spacing: { line: 360, before: 120, after: 80 },
    children: [
      new TextRun({ text: `${label}: `, font: TNR, size: 24 }),
      new TextRun({ text: "___________________________________", font: TNR, size: 24 })
    ]
  });
}

function inlineQuote(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    indent: { left: 720, right: 720 },
    spacing: { line: 360, before: 120, after: 160 },
    children: [new TextRun({ text, font: TNR, size: 24, italics: true })]
  });
}

function tableHeader(cells, colWidths) {
  return new TableRow({
    tableHeader: true,
    children: cells.map((c, i) =>
      new TableCell({
        width: { size: colWidths[i], type: WidthType.DXA },
        shading: { fill: "D9D9D9", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
          bottom: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
          left: { style: BorderStyle.SINGLE, size: 1, color: "999999" },
          right: { style: BorderStyle.SINGLE, size: 1, color: "999999" }
        },
        children: [new Paragraph({
          children: [new TextRun({ text: c, font: TNR, size: 22, bold: true })]
        })]
      })
    )
  });
}

function tableDataRow(cells, colWidths, shade = false) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: "BBBBBB" };
  return new TableRow({
    children: cells.map((c, i) =>
      new TableCell({
        width: { size: colWidths[i], type: WidthType.DXA },
        shading: { fill: shade ? "F5F5F5" : "FFFFFF", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        borders: { top: border, bottom: border, left: border, right: border },
        children: [new Paragraph({
          children: [new TextRun({ text: c, font: TNR, size: 22 })]
        })]
      })
    )
  });
}

// ─── DOCUMENT SECTIONS ───────────────────────────────────────────────────────

// PAGE NUMBERS IN FOOTER (bottom center)
const footer = new Footer({
  children: [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: "Page ", font: TNR, size: 22 }),
        new TextRun({ children: [PageNumber.CURRENT], font: TNR, size: 22 })
      ]
    })
  ]
});

// ─── COVER PAGE ─────────────────────────────────────────────────────────────
const coverChildren = [
  emptyLine(), emptyLine(), emptyLine(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 240 },
    children: [new TextRun({ text: "SECURESENSE: A CYBERSECURITY AWARENESS SYSTEM FOR PHISHING IDENTIFICATION AND PASSWORD STRENGTH EVALUATION", font: TNR, size: 40, bold: true })]
  }),
  emptyLine(), emptyLine(),
  centered("A Project Report", 28),
  emptyLine(),
  centered("Submitted by:", 28),
  emptyLine(),
  centeredBold("Maria Chepkemoi (SB30/PU/40106/22)", 28),
  emptyLine(), emptyLine(),
  centered("in partial fulfillment for the award of the degree", 28),
  centered("of", 28),
  emptyLine(),
  centeredBold("BACHELOR OF SCIENCE", 28),
  centeredBold("IN", 28),
  centeredBold("COMPUTER SCIENCE", 28),
  emptyLine(),
  centered("at", 28),
  centeredBold("PWANI UNIVERSITY", 28),
  emptyLine(), emptyLine(), emptyLine(),
  centered("MAY 2026", 20),
  pageBreak()
];

// ─── TITLE PAGE (same as cover per annexure 1) ──────────────────────────────
// Combined with cover above (they share the same format)

// ─── DECLARATION ─────────────────────────────────────────────────────────────
const declarationChildren = [
  centeredBold("DECLARATION", 28),
  emptyLine(),
  body('I, Maria Chepkemoi, student of the Department of Mathematics and Computer Science, School of Pure and Applied Sciences, hereby declare that this project report titled "SecureSense: A Cybersecurity Awareness System for Phishing Identification and Password Strength Evaluation" submitted for the BSc Computer Science degree is my original work. The project has not formed the basis for the award of any degree, diploma, fellowship, or any other similar title.'),
  emptyLine(),
  body("All sources of information used in this report have been duly acknowledged and referenced in accordance with the APA referencing style."),
  emptyLine(), emptyLine(),
  signatureLine("Name of the Student"),
  signatureLine("Signature of the Student"),
  signatureLine("Registration Number"),
  signatureLine("Date"),
  pageBreak()
];

// ─── SUPERVISOR DECLARATION ───────────────────────────────────────────────────
const supervisorDeclarationChildren = [
  centeredBold("SUPERVISOR DECLARATION", 28),
  emptyLine(),
  body('This is to certify that the project titled "SecureSense: A Cybersecurity Awareness System for Phishing Identification and Password Strength Evaluation" is the bona fide work carried out by Maria Chepkemoi, a student of BSc Computer Science of Pwani University, Kenya, in partial fulfillment of the requirements for the award of the degree of Bachelor of Science (Computer Science), and that the project has not formed the basis for the award previously of any other degree, diploma, fellowship, or any other similar title.'),
  emptyLine(), emptyLine(),
  signatureLine("Supervisor Name"),
  signatureLine("Supervisor Signature"),
  signatureLine("Date"),
  pageBreak()
];

// ─── ACKNOWLEDGEMENT ─────────────────────────────────────────────────────────
const acknowledgementChildren = [
  centeredBold("ACKNOWLEDGEMENT", 28),
  emptyLine(),
  body("First and foremost, I give glory to God for the wisdom, strength, and good health that have sustained me throughout the development of this project."),
  body("I would like to express my sincere gratitude to my supervisor, Mr. Peter Arnold, for his invaluable guidance, constructive feedback, and unwavering support from the inception of this project to its completion. His expertise in computer science and dedication to student success have been instrumental in shaping the direction and quality of this work."),
  body("I am also grateful to the Department of Mathematics and Computer Science at the School of Pure and Applied Sciences for providing the academic foundation and resources that made this work possible."),
  body("Special thanks go to my fellow classmates and friends for their encouragement, intellectual discussions, and moral support throughout this journey. Their camaraderie and motivation have been a constant source of inspiration."),
  body("Finally, I extend my deepest appreciation to my family for their patience, prayers, and unwavering belief in my academic aspirations. Their sacrifices and continued support have been the bedrock of my success."),
  pageBreak()
];

// ─── DEDICATION ──────────────────────────────────────────────────────────────
const dedicationChildren = [
  centeredBold("DEDICATION", 28),
  emptyLine(), emptyLine(),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 360, before: 0, after: 200 },
    children: [new TextRun({ text: "This project is dedicated to my family,", font: TNR, size: 24, italics: true })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 360, before: 0, after: 200 },
    children: [new TextRun({ text: "whose unwavering love, support, and sacrifice", font: TNR, size: 24, italics: true })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: 360, before: 0, after: 200 },
    children: [new TextRun({ text: "made this journey possible.", font: TNR, size: 24, italics: true })]
  }),
  pageBreak()
];

// ─── ABSTRACT ────────────────────────────────────────────────────────────────
const abstractChildren = [
  centeredBold("ABSTRACT", 28),
  emptyLine(),
  body("Cybersecurity threats, particularly phishing attacks and weak password practices, remain a pervasive and growing concern globally and in Kenya. Despite advancements in technical security measures, human error continues to be the primary vector for data breaches. Many users, especially students and general internet users, lack the practical knowledge and skills to identify malicious communications or create strong, secure passwords. Existing cybersecurity awareness programs are often expensive, inaccessible, or fail to engage users effectively due to their static and theoretical nature."),
  body("This report presents the design, development, and implementation of SecureSense, a web-based gamified cybersecurity awareness and training system. The system addresses the gap in locally relevant, interactive, and affordable cybersecurity education by providing users with hands-on simulated phishing scenarios and a real-time password strength evaluation module. Using a gamification approach, the system awards points, confers achievement badges, maintains a leaderboard, and provides instant AI-generated feedback to enhance user engagement, motivation, and knowledge retention."),
  body("The system was developed using React 19 with Vite and Tailwind CSS for the frontend, Python and FastAPI for the backend, and SQLite via SQLAlchemy for data storage. The Groq LLM API was integrated to dynamically generate phishing scenarios and personalised user feedback. JWT-based authentication and bcrypt password hashing were implemented to secure user data. The Agile software development methodology was adopted to allow for iterative development and continuous improvement."),
  body("SecureSense successfully fulfils all five defined project objectives: phishing detection training, real-time password evaluation, a gamification system, AI-powered dynamic content generation, and a full administrative panel. The system is fully functional, scalable, and ready for real-world deployment, contributing meaningfully to the improvement of cybersecurity hygiene among students and general users in Kenya."),
  pageBreak()
];

// ─── LIST OF FIGURES ─────────────────────────────────────────────────────────
const figuresChildren = [
  centeredBold("LIST OF FIGURES", 28),
  emptyLine(),
  body("Figure 3.1: Agile Development Methodology Cycle"),
  body("Figure 4.1: Use Case Diagram for SecureSense System"),
  body("Figure 4.2: Data Flow Diagram Level 0 (Context Diagram)"),
  body("Figure 4.3: Data Flow Diagram Level 1"),
  body("Figure 4.4: Entity Relationship Diagram (ERD)"),
  body("Figure 4.5: System Architecture Diagram"),
  body("Figure 4.6: Screenshot — Login and Registration Page"),
  body("Figure 4.7: Screenshot — User Dashboard"),
  body("Figure 4.8: Screenshot — Phishing Detection Trainer"),
  body("Figure 4.9: Screenshot — AI Feedback Page"),
  body("Figure 4.10: Screenshot — Password Strength Evaluator"),
  body("Figure 4.11: Screenshot — Global Leaderboard"),
  body("Figure 4.12: Screenshot — Admin Panel (User Management)"),
  body("Figure 4.13: Screenshot — Admin Panel (Scenario Management)"),
  pageBreak()
];

// ─── LIST OF TABLES ──────────────────────────────────────────────────────────
const tablesChildren = [
  centeredBold("LIST OF TABLES", 28),
  emptyLine(),
  body("Table 3.1: Development Tools and Technologies"),
  body("Table 3.2: Hardware Requirements"),
  body("Table 3.3: Project Budget"),
  body("Table 3.4: Project Schedule / Gantt Chart"),
  body("Table 4.1: Database Tables and Descriptions"),
  body("Table 4.2: API Endpoints and Descriptions"),
  body("Table 4.3: Achievement Badges and Unlock Criteria"),
  body("Table 4.4: Password Strength Score Bands"),
  body("Table 5.1: Summary of Objectives Fulfilment"),
  pageBreak()
];

// ─── TABLE OF CONTENTS ───────────────────────────────────────────────────────
const tocEntries = [
  ["Title Page", "i"],
  ["Declaration of the Student", "ii"],
  ["Declaration of the Supervisor", "iii"],
  ["Acknowledgement", "iv"],
  ["Dedication", "v"],
  ["Abstract", "vi"],
  ["List of Figures", "vii"],
  ["List of Tables", "viii"],
  ["", ""],
  ["1. INTRODUCTION", "1"],
  ["1.1 Research Background", "1"],
  ["1.2 Statement of the Problem", "4"],
  ["1.3 Problem Justification", "5"],
  ["1.4 Objectives of the Study", "5"],
  ["1.5 Research Questions", "6"],
  ["1.6 Assumptions", "6"],
  ["1.7 Scope of Research", "6"],
  ["", ""],
  ["2. LITERATURE REVIEW", "8"],
  ["2.1 Introduction", "8"],
  ["2.2 Social Engineering and Human Factors in Cybersecurity", "10"],
  ["2.3 Strength and Human Generated Passwords", "11"],
  ["2.4 The Proposed Gamified System", "12"],
  ["", ""],
  ["3. METHODOLOGY", "14"],
  ["3.1 Analysis of the Existing System", "14"],
  ["3.2 Description of the Existing System", "15"],
  ["3.3 Problems of the Existing System", "16"],
  ["3.4 Justification of the New System", "17"],
  ["3.5 Research Design", "17"],
  ["3.6 Data Collection Methods", "20"],
  ["3.7 Development Tools", "21"],
  ["3.8 Project Schedule", "23"],
  ["3.9 Budget", "23"],
  ["", ""],
  ["4. SYSTEM DESIGN AND IMPLEMENTATION", "25"],
  ["4.1 System Design Overview", "25"],
  ["4.2 Use Case Diagram", "26"],
  ["4.3 Data Flow Diagrams", "26"],
  ["4.4 Entity Relationship Diagram", "27"],
  ["4.5 System Architecture", "28"],
  ["4.6 Database Design", "29"],
  ["4.7 API Design", "30"],
  ["4.8 Implementation", "31"],
  ["4.9 Input Specifications", "35"],
  ["4.10 Output Specifications", "36"],
  ["4.11 Justification of Programming Languages Used", "37"],
  ["4.12 System Screenshots", "38"],
  ["", ""],
  ["5. SUMMARY, CONCLUSION AND RECOMMENDATIONS", "42"],
  ["5.1 Summary", "42"],
  ["5.2 Conclusions", "43"],
  ["5.3 Recommendations", "44"],
  ["5.4 Suggested Areas for Further Study", "44"],
  ["", ""],
  ["REFERENCES", "46"],
  ["APPENDICES", "49"],
];

const tabStopPos = CONTENT_W;

const tocChildren = [
  centeredBold("TABLE OF CONTENTS", 28),
  emptyLine(),
  ...tocEntries.map(([label, page]) => {
    if (!label && !page) return emptyLine();
    const isBold = /^\d+\. [A-Z]/.test(label) || ["Title Page","Declaration of the Student","Declaration of the Supervisor","Acknowledgement","Dedication","Abstract","List of Figures","List of Tables","REFERENCES","APPENDICES"].includes(label);
    return new Paragraph({
      tabStops: [{ type: TabStopType.RIGHT, position: tabStopPos, leader: TabStopType.DOT }],
      spacing: { line: 360, before: 0, after: 60 },
      children: [
        new TextRun({ text: label, font: TNR, size: 22, bold: isBold }),
        new TextRun({ text: `\t${page}`, font: TNR, size: 22, bold: isBold })
      ]
    });
  }),
  pageBreak()
];

// ─── CHAPTER 1: INTRODUCTION ─────────────────────────────────────────────────
const chapter1Children = [
  chapterHeading("CHAPTER 1", "INTRODUCTION"),

  sectionHeading("1.1", "Research Background"),
  body("The proliferation of internet-connected devices and digital services has fundamentally transformed how people communicate, work, conduct business, and access information. While this digital revolution brings enormous opportunity, it also exposes individuals and organisations to a growing and sophisticated range of cyber threats. Among these threats, phishing attacks and weak password practices stand out as the most prevalent and consequential, primarily because they exploit human behaviour rather than technical system vulnerabilities."),
  body("Cybersecurity threats continue to increase globally as more individuals and organisations rely on digital platforms for communication, banking, education, and commerce. Among the most common and damaging cyberattacks is phishing, a social engineering technique where attackers deceive users into revealing sensitive information such as passwords, banking details, and personal data. According to global cybersecurity reports, phishing remains the leading cause of data breaches because it exploits human behaviour rather than technical system weaknesses."),
  inlineQuote('"Despite cybersecurity solutions having advanced, human error still plays a major role in security breaches. While there are improvements in both security systems and the tools available to provide countermeasures, a large proportion of breaches are due to human errors, like clicking on malicious links or reusing easily guessed passwords. This suggests that negligent behavior by employees can signify that they lack a security mindset, and this ultimately increases the chances of breaches that negatively affect the organisation\'s reputation and the confidentiality of its data." (Parsons, 2017, 2019)'),
  body("The scale of phishing activity is alarming. In the first quarter of 2025 alone, the Anti-Phishing Working Group (APWG) observed over one million phishing attacks, the highest figure recorded since late 2023. Attackers have adopted increasingly sophisticated delivery vectors, including QR code-based campaigns that bypass traditional email filters, and multi-channel approaches combining SMS (smishing) and voice calls (vishing). Attacks against the online payment and financial sectors constituted 30.9% of all recorded attacks in that period (APWG, 2025)."),
  body("The human dimension of cybersecurity failures is well documented. Proofpoint's 2024 State of the Phish report, drawing on telemetry from over 2.8 trillion scanned emails across 230,000 organisations worldwide, found that 74% of all data breaches still centre on the human element. More strikingly, 68% of surveyed employees knowingly engaged in risky online behaviour. These findings challenge the assumption that awareness training alone is sufficient; the gap between knowing and doing remains a critical challenge in cybersecurity education (Proofpoint, 2024)."),
  body("Password security presents a parallel and equally serious concern. Research consistently shows that users tend to create passwords that are short, predictable, and based on personal information such as names, dates of birth, or common words. A longitudinal study at an American university found that 32% of compromised accounts were accessed using reused passwords, compared to only 6.5% exploited through common password lists. This highlights that password reuse and poor composition are far more dangerous than simply choosing a well-known weak password (Akash Kumar, 2010)."),
  body("In Kenya, the rapid adoption of mobile banking, e-commerce, and online services has significantly increased exposure to phishing attacks. With mobile phone ownership widespread and digital literacy still developing in many communities, users are particularly vulnerable to social engineering attacks. Many users lack adequate awareness and training on how to identify and respond to fraudulent emails, messages, and websites. Traditional cybersecurity solutions focus mainly on technical defences, while user education remains limited, inconsistent, and rarely localised to the Kenyan context."),
  body("Existing approaches to cybersecurity awareness training, whether in corporate settings or educational institutions, tend to rely on passive methods: static slide presentations, lengthy PDF documents, and periodic email reminders. These approaches suffer from well-documented limitations. Users fail to engage deeply with passive content and retention rates are low. Without hands-on practice and real-time feedback, learners do not develop the behavioural reflexes required to detect phishing attempts in the moment they encounter them."),
  body("The application of gamification principles to education and training offers a compelling alternative. Gamification involves incorporating game design elements such as points, badges, leaderboards, streaks, and challenges into non-game contexts to increase motivation, engagement, and learning retention. Research in educational psychology consistently demonstrates that active learning — where the learner must make decisions, receive immediate feedback, and experience consequences — produces significantly better outcomes than passive consumption of content."),
  body("It is against this background that this project proposes and implements SecureSense, a web-based gamified cybersecurity awareness and training platform. SecureSense directly addresses the most pressing human-factor vulnerabilities in cybersecurity: the inability to identify phishing communications and the tendency to create weak or reused passwords. By engaging users through realistic simulations, AI-generated content, and game-inspired reward mechanisms, the system aims to build practical, durable cybersecurity skills in an accessible and engaging format."),

  sectionHeading("1.2", "Statement of the Problem"),
  body("Despite the increasing prevalence of phishing attacks, many users remain unable to correctly identify malicious messages and websites. Existing training programmes are either unavailable, expensive, or not adapted to the local Kenyan context. Organisations and individuals therefore continue to suffer financial losses, identity theft, and data breaches caused by human error."),
  body("There is currently no simple, locally developed, web-based system that provides interactive phishing simulations, password safety training, and gamified learning tailored for students and general users in Kenya. The absence of such a system limits effective cybersecurity awareness and prevention, adding to the oblivious state of users when it comes to password handling and managing personal data. Traditional training is ineffective because static slides and long PDF documents fail to engage users, and lessons learned are quickly forgotten."),
  body("The specific inefficiencies that this project seeks to address include:"),
  bullet("Lack of engaging, interactive learning methods in existing cybersecurity training"),
  bullet("Poor learning retention due to passive, non-practice-based training approaches"),
  bullet("Absence of a safe, simulated environment in which users can make and learn from mistakes"),
  bullet("Lack of locally accessible, practical cybersecurity awareness platforms for students and general users"),
  bullet("No readily available platform that provides real-time, personalised feedback on password strength or phishing recognition decisions"),

  sectionHeading("1.3", "Problem Justification"),
  body("Based on the identified problem, it is important to have a system that provides targeted, interactive training to users in educational institutions and organisations. Any effective solution must address the following challenges:"),
  bullet("Provide an interactive platform that is both educative and genuinely engaging for users"),
  bullet("Offer an affordable and accessible local training and learning solution appropriate for students and general internet users in Kenya"),
  bullet("Contribute to improved cybersecurity education, awareness, and hygiene in educational and organisational settings"),
  bullet("Leverage technology, specifically artificial intelligence, to ensure the training content remains dynamic, unlimited, and personalised"),

  sectionHeading("1.4", "Objectives of the Study"),
  body("The general objective of this study is to design and develop a web-based cybersecurity awareness and training system that is interactive, gamified, and AI-augmented."),
  body("The specific objectives are:"),
  numbered("To allow users to identify phishing emails through simulated scenario-based training"),
  numbered("To provide a real-time password strength evaluator with actionable feedback"),
  numbered("To use gamification (points, badges, streaks, and a leaderboard) to drive sustained user engagement"),
  numbered("To leverage artificial intelligence to dynamically generate unlimited and diverse training content"),
  numbered("To provide an administrative panel for full platform management and oversight"),

  sectionHeading("1.5", "Research Questions"),
  body("This study is guided by the following research questions:"),
  bullet("What are the components and requirements needed for building a web-based cybersecurity training system?"),
  bullet("What data are needed for these components and how will this data be acquired?"),
  bullet("What are the prospects and drawbacks of using a web application as a platform for educational cybersecurity training?"),
  bullet("How can gamification mechanisms improve user engagement and learning retention in a cybersecurity awareness context?"),

  sectionHeading("1.6", "Assumptions"),
  body("This research takes the following assumptions:"),
  bullet("Users have access to computers or smartphones and internet connectivity."),
  bullet("For the purposes of this system, phishing and weak passwords are treated as the primary cybersecurity threats to be addressed, reflecting their prevalence among everyday users."),
  bullet("Users are willing to engage with a gamified training platform for the purposes of improving their cybersecurity awareness."),

  sectionHeading("1.7", "Scope of Research"),
  body("This research focuses on the design and development of a web-based platform that covers the following areas:"),
  bullet("Email-based phishing identification through simulated scenario training"),
  bullet("User interaction, scoring, streak tracking, and feedback mechanisms"),
  bullet("Password safety practices and real-time password strength evaluation"),
  bullet("Time-limited challenges to simulate real-world decision pressure"),
  bullet("AI-generated training content using the Groq LLM API"),
  bullet("Administrative management of users and phishing scenarios"),
  emptyLine(),
  body("The platform will not include:"),
  bullet("Real hacking techniques or live attack execution"),
  bullet("Advanced enterprise security integrations or network-level threat detection"),
  bullet("Large-scale deployment beyond a functional prototype system"),
  bullet("Mobile-native applications; the system is web-based and accessed through a browser"),
  pageBreak()
];

// ─── CHAPTER 2: LITERATURE REVIEW ────────────────────────────────────────────
const chapter2Children = [
  chapterHeading("CHAPTER 2", "LITERATURE REVIEW"),

  sectionHeading("2.1", "Introduction"),
  body("Phishing attacks represent one of the most enduring and adaptable categories of cyber threat. A phishing email is a type of targeted electronic communication where social engineers lure the recipient into performing specific actions such as clicking on a malicious link, opening a malicious attachment, or visiting a web page and entering personal information (Hong, 2012). Phishing attacks seek to trick recipients into believing that an email is legitimate in order to solicit sensitive information such as usernames, passwords, and credit card numbers, or to install malware on the victim's device. As a result, phishing is a fundamental component of many cyberattacks and is often used as the first step in advanced persistent threats (Singer & Friedman, 2014)."),
  body("Phishers employ a wide range of techniques to initiate attacks, with the main delivery vectors being email, SMS, social media, instant messaging, search engines, and malicious websites. Phishers continuously modify their methods to exploit any communication channel available to reach their victims. Spear phishing is a highly targeted variant of phishing in which, rather than sending mass phishing emails, the attacker sends spoofed messages to specific individuals that appear to originate from someone the victim knows or trusts (Krombholz et al., n.d.)."),
  body("Several categories of phishing attacks have been identified in the literature:"),
  bullet("Spear Phishing and Whaling: Unlike broad campaigns, spear phishing targets specific individuals using personalised information gathered from social media and public records. Whaling focuses on high-level executives, often involving complex business email compromise (BEC) schemes (Alkhalil et al., 2021)."),
  bullet("Multi-Channel Attacks: Attackers now use smishing (SMS phishing) and vishing (voice phishing) to bypass email filters. Research shows that users are often less suspicious of text messages than emails, leading to higher click-through rates (Chiew, 2012)."),
  bullet("QR Code Phishing: A newer and growing attack vector wherein criminals embed phishing URLs within QR codes distributed via email or printed media, bypassing conventional link-scanning email security tools (APWG, 2025)."),
  body("Password security has been the subject of extensive academic research. A comprehensive analysis of password datasets revealed systematic patterns in human password creation behaviour. With regard to character density, users show a tendency toward selecting username-password combinations that share similar characters. Analysis of digit usage shows that users disproportionately use the first few digits (1, 2, 3) and last few digits (8, 9, 0). The underscore is the most widely used special character. The study concluded that it is more effective to use non-popular English vocabulary words, combined with special characters, uppercase, lowercase, and digits placed between different words (International Journal of Advanced and Applied Sciences, 2018)."),
  body("These findings validate the need for involving users in active awareness of cyber-attack vulnerabilities and hygiene, through platforms such as SecureSense that engage and educate via hands-on interaction."),

  sectionHeading("2.2", "Social Engineering and Human Factors in Cybersecurity"),
  body("Social engineering is a manipulation technique that exploits human psychology rather than technical vulnerabilities to gain unauthorised access to systems or information. Unlike traditional cyberattacks that target software flaws or network weaknesses, social engineering attacks focus on influencing human behaviour. Attackers rely on persuasion, deception, and emotional triggers to convince victims to disclose confidential information or perform unsafe actions. Verizon's Data Breach Investigations Report identifies the human element as present in nearly 82% of data breaches, with vulnerabilities frequently rooted in cognitive biases (Verizon, 2022)."),
  body("Research in cybersecurity consistently identifies human users as the weakest link in security systems. Even with advanced technical protections such as firewalls, intrusion detection systems, and encryption, a single careless user action can compromise an entire system. The challenge is not simply one of knowledge deficit; Proofpoint's 2024 research highlights that 68% of employees knowingly took risky actions, suggesting a behavioural gap that awareness training alone cannot close."),
  body("Psychological research explains why phishing attacks are so effective. Distraction is a well-documented facilitator of persuasion. Studies show that moderate distraction disrupts counter-arguing and increases susceptibility to persuasive messaging:"),
  inlineQuote('"People typically have a limited range of attention in sight, hearing, and thought. Distraction facilitates persuasion mainly by disrupting the counter-argue process and increasing the effort to communication. It is effective both online and on the scene. Distraction may force the target to exert high effort so that to hear and understand the persuasive message." (IEEE Access, 2021)'),
  body("Online advertisements and phishing messages that disrupt normal web behaviour have substantial persuasive effects even when users believe they can ignore them (Cialdini, 2005; Lynch & Baer, 2003). Distracted individuals who have a low propensity to counter-argue are the least resistant to persuasion (Brandt, 1979). Phishing attacks deliberately manufacture distraction by creating urgency, evoking fear, or impersonating authority figures, all of which inhibit the analytical thinking required to detect deception."),
  body("Training interventions that simulate phishing attacks in a safe environment offer the most promise for building genuine resistance. By repeatedly exposing users to realistic phishing scenarios with immediate corrective feedback, platforms such as SecureSense aim to condition users to adopt a sceptical and analytical stance toward all incoming communications, counteracting the psychological vulnerabilities that social engineers exploit."),

  sectionHeading("2.3", "Strength and Human Generated Passwords"),
  body("The weaknesses of human-generated passwords are well documented in the academic literature. Humans naturally prefer memorable passwords, and memorability typically comes at the cost of security:"),
  inlineQuote('"Human generated passwords are never really random. Human generated passwords are usually easy to remember. Humans choose passwords that usually are similar to some element of their lives — like addresses, birthdates, and names of relatives, or words that are commonly used in everyday life. Passwords like \'abcdefg\' or \'123456\' are also commonly used. With people possessing multiple accounts, it is hard to remember so many different passwords. So, most opt for using short easy-to-remember passwords. This makes human generated passwords more vulnerable and easy to guess." (J., 2016)'),
  body("The mathematical relationship between password complexity and resistance to brute force attacks is also well established. For a password of length N drawn from a character set of size k, the total possible combinations are k^N. Increasing either the character set size or the password length exponentially increases the search space an attacker must explore. For example, a 6-character password using only lowercase letters has 26^6 (approximately 308 million) possible combinations. Adding uppercase letters expands this to 52^6 (approximately 19.7 billion), while increasing length to 7 characters with the same set yields 52^7 possible combinations (J., 2016). This mathematical reality underpins the importance of educating users on both password length and character diversity."),
  body("The danger of password reuse is equally significant. A longitudinal study at an American university found that 32% of compromised accounts were accessed via reused credentials, significantly more than the 6.5% of accounts compromised using common passwords from known lists (Akash Kumar, 2010). This finding highlights that the practice of reusing a moderately strong password across multiple platforms is, paradoxically, more dangerous than creating a new but weak password for each account."),
  body("These research findings directly motivate SecureSense's password strength evaluation module, which assesses passwords across seven criteria — length, uppercase and lowercase characters, digits, special characters, absence from common password lists, and absence of repeating character sequences — and provides a score from 0 to 100 with actionable improvement suggestions."),

  sectionHeading("2.4", "The Proposed Gamified System"),
  body("Based on the issues identified in the preceding sections, this project proposes the development of SecureSense: a gamified cybersecurity awareness training system designed to improve users' understanding of phishing attacks and password security practices. The system addresses the human vulnerabilities that attackers most frequently exploit through social engineering techniques."),
  body("The first core component of the proposed system is a phishing awareness module that presents users with simulated email scenarios. These scenarios resemble common phishing attempts such as urgent account verification requests, suspicious links, or impersonation of trusted organisations. Users are required to analyse each email and determine whether it is legitimate or malicious. After making a selection, the system provides AI-generated feedback explaining the specific indicators that reveal the message as a phishing attempt. This approach directly counters the psychological manipulation techniques used by attackers by training users to recognise suspicious communication patterns before they encounter them in real contexts."),
  body("The second major component is a password strength evaluation module that allows users to enter a password and receive real-time feedback regarding its strength. Password strength is assessed against seven criteria including minimum length, character diversity, inclusion of numbers and special characters, absence from common password databases, and absence of repeating character patterns. The module also includes a secure password generator and stores a per-user history of password checks to support progress tracking."),
  body("In addition to these training modules, the proposed system incorporates gamification elements including a points scoring system, nine achievement badges with distinct unlock criteria, a streak tracking mechanism, and a global leaderboard ranking the top twenty users by total score. These elements are designed to create intrinsic motivation and sustained engagement beyond a single session. Research in educational psychology and game-based learning supports the effectiveness of such mechanisms in improving both engagement and long-term knowledge retention."),
  body("The integration of an AI language model — specifically the Groq LLM API — represents a significant advancement over previous rule-based or static approaches to phishing simulation. By generating new phishing scenarios on demand and providing personalised feedback that references the specific characteristics of each training email, the system ensures that training content remains fresh, contextually varied, and unlimited in supply. This overcomes one of the primary limitations of existing simulation-based training tools, which can exhaust their scenario libraries and lose effectiveness as users recognise previously seen examples."),
  body("Overall, the proposed system creates an accessible and interactive cybersecurity awareness platform that addresses two critical areas of user vulnerability: phishing attacks and weak passwords. By combining educational content with interactive exercises and gamified features, SecureSense seeks to produce measurable improvements in user awareness and promote safer online behaviour."),
  pageBreak()
];

// ─── CHAPTER 3: METHODOLOGY ──────────────────────────────────────────────────
const chapter3Children = [
  chapterHeading("CHAPTER 3", "METHODOLOGY"),

  sectionHeading("3.1", "Analysis of the Existing System"),
  body("Prior to designing SecureSense, a thorough analysis of existing cybersecurity awareness training systems was conducted. The analysis examined both commercial products and academic or open-source platforms to understand current approaches, their strengths, and their limitations in the context of their applicability for students and general users in Kenya."),
  body("Several existing systems were reviewed:"),
  bullet("KnowBe4 Security Awareness Training: A widely used commercial platform offering simulated phishing emails, interactive training modules, and compliance reporting. KnowBe4 is primarily targeted at enterprise environments and requires organisational subscription, making it largely inaccessible to individual students or small institutions."),
  bullet("Cofense PhishMe: Another enterprise-focused phishing simulation and training platform that integrates with corporate email systems. Like KnowBe4, it is cost-prohibitive for academic use and requires IT infrastructure not typically available in smaller institutions."),
  bullet("Phishingbox and GoPhish: Open-source phishing simulation frameworks. While technically capable, these tools are designed for security professionals conducting phishing campaigns, not for end-user education or self-directed learning."),
  bullet("Academic courseware and e-learning platforms (Coursera, edX): These platforms offer cybersecurity courses covering phishing and password security, but in a theoretical lecture format without interactive simulation or gamification. Learning retention from such passive approaches is typically limited."),
  bullet("Local institutional training: In most Kenyan universities and organisations, cybersecurity awareness is delivered via periodic workshops or email bulletins, with no interactive component and minimal follow-up."),

  sectionHeading("3.2", "Description of the Existing System"),
  body("The existing cybersecurity training landscape, particularly in the Kenyan educational context, can be characterised as follows:"),
  body("Enterprise platforms such as KnowBe4 and Cofense operate on a software-as-a-service (SaaS) model. An organisation subscribes to the platform, configures phishing campaign templates, and launches simulated attacks against its employees. Employees who click on phishing links are redirected to training materials. These systems generate detailed analytics on employee susceptibility rates and training completion. However, the training content is delivered passively after the fact, there is no gamification, and the platforms are prohibitively expensive for individual learners or small academic departments."),
  body("Academic e-learning platforms offer structured cybersecurity courses with video lectures, readings, and quizzes. These platforms serve a global audience and offer certifications of completion, which can be motivating for some learners. However, the quiz formats are typically multiple choice and do not simulate the real-world experience of encountering and evaluating an actual phishing email. Password security is similarly addressed in a theoretical rather than practical manner."),
  body("In the Kenyan university context, cybersecurity awareness typically consists of orientation sessions at the start of an academic year, occasional email circulars about phishing threats, and, in some cases, a single module within a broader computer security course. These interventions are infrequent, non-interactive, and do not provide the repeated practice required to build genuine behavioural reflexes."),

  sectionHeading("3.3", "Problems of the Existing System"),
  body("Based on the analysis conducted, the following problems were identified in existing cybersecurity awareness training approaches:"),
  bullet("Inaccessibility and high cost: Enterprise-grade platforms are not accessible to individual students or smaller educational institutions due to subscription costs and infrastructure requirements."),
  bullet("Passive learning: Existing approaches rely predominantly on static content delivery — videos, slide presentations, and PDF documents — which produces low engagement and poor knowledge retention."),
  bullet("Absence of hands-on practice: Users are not given a safe environment in which to encounter simulated phishing attempts and learn from their decisions in real time. This is the most effective form of learning for behavioural skills."),
  bullet("Static and limited scenario libraries: Platforms that do offer simulated phishing exercises rely on fixed scenario libraries that users can exhaust and eventually recognise, reducing training effectiveness over time."),
  bullet("No gamification: Existing tools lack the motivational mechanics — points, leaderboards, badges, streaks — that drive sustained engagement and voluntary return to training content."),
  bullet("Lack of local relevance: Available platforms are developed for global or Western enterprise audiences and do not reflect the local context, language patterns, or commonly used services relevant to Kenyan users."),
  bullet("No personalised feedback: Generic post-hoc training materials do not explain why a specific email was a phishing attempt in the detail required to build genuine analytical skills."),

  sectionHeading("3.4", "Justification of the New System"),
  body("SecureSense is proposed and developed to address the identified shortcomings of existing systems. The new system is justified on the following grounds:"),
  bullet("Accessibility: SecureSense is a web-based platform requiring only a browser and internet connection, making it accessible to any student or general user without specialist software or significant financial investment."),
  bullet("Interactive simulation: By presenting users with realistic simulated phishing emails and requiring a binary decision (phishing or legitimate), the system provides the hands-on practice environment that existing tools lack."),
  bullet("AI-generated unlimited content: Integration with the Groq LLM API ensures that the scenario library never becomes exhausted. New scenarios are generated on demand, maintaining training effectiveness over time."),
  bullet("Gamification for sustained engagement: The points system, achievement badges, streak tracking, and global leaderboard provide motivational mechanics that encourage users to return to the platform regularly and engage with increasing effort."),
  bullet("Real-time personalised feedback: AI-generated feedback references the specific email the user has just evaluated, explaining the exact phishing indicators present. This immediate, contextual feedback is far more effective than generic explanations."),
  bullet("Password strength education: The dedicated password strength evaluator provides real-time scoring and actionable guidance, directly improving users' password creation habits."),
  bullet("Administrative oversight: The admin panel gives educators and platform managers full visibility and control over the system, enabling them to create custom scenarios, monitor user progress, and generate bulk AI content."),

  sectionHeading("3.5", "Research Design"),
  body("The project adopted the Agile software development methodology for system design and development. Agile is an iterative and incremental approach wherein the system is built in small functional components that are continuously tested and improved. This methodology was selected because each iteration produces working software that can be evaluated before the next development phase begins, and because the system's modular structure — comprising distinct modules for phishing training, password evaluation, gamification, and administration — is well suited to iterative development."),
  emptyLine(),
  ...diagramPlaceholder("Figure 3.1: Agile Development Methodology Cycle"),
  figureCaption("Figure 3.1: Agile Development Methodology Cycle"),
  emptyLine(),

  subHeading("3.5.1", "Phase 1: Requirements Analysis"),
  body("During the requirements analysis phase, system requirements were defined based on cybersecurity research findings, review of existing systems, and anticipated user needs. The phishing module requires the system to present realistic simulated email scenarios in which users determine whether each email is legitimate or malicious. The password strength module requires the system to evaluate password complexity based on defined criteria including length, character diversity, and inclusion of special symbols. Additional requirements identified include user authentication, session management, score persistence, badge award logic, leaderboard maintenance, and administrative oversight."),
  body("The outcome of this phase was a clear definition of system functionality, user interaction flows, security objectives, and technical constraints."),

  subHeading("3.5.2", "Phase 2: System Design"),
  body("For SecureSense, the architecture follows a web-based client-server model. The frontend single-page application handles all user interaction, while the backend REST API processes business logic and manages data. The database stores user records, phishing scenarios, interaction history, badge records, and password check logs."),
  body("Key design components developed during this phase include:"),
  bullet("User Interface Design: Specification of page layouts for login, registration, dashboard, phishing trainer, password checker, leaderboard, and admin panel."),
  bullet("Database Design: Entity-relationship modelling defining tables for Users, PhishingScenarios, UserAttempts, Badges, UserBadges, and PasswordCheckLogs."),
  bullet("API Design: Definition of RESTful API endpoints across six routers: Auth, Phishing, Password, Dashboard, Leaderboard, and Admin."),
  bullet("Gamification Logic Design: Specification of scoring rules, badge unlock criteria, streak tracking logic, and leaderboard ranking algorithm."),

  subHeading("3.5.3", "Phase 3: System Development (Implementation)"),
  body("Development proceeded module by module. The authentication system was built first, providing the security foundation for all subsequent features. The phishing trainer module was then implemented, including the scenario delivery engine, countdown timer, answer evaluation logic, point award mechanism, and Groq LLM integration for feedback generation and scenario creation. The password strength evaluator was implemented next, followed by the gamification components (badges, streaks, leaderboard) and finally the administrative panel."),
  body("AI integration was implemented using the Groq LLM API to serve two purposes: personalised explanatory feedback following each phishing training attempt, and on-demand generation of new phishing scenarios when the pre-seeded library is exhausted or when an administrator requests bulk generation."),

  subHeading("3.5.4", "Phase 4: System Testing"),
  body("Functional testing was performed at each development iteration to confirm that users could successfully interact with the system and receive accurate feedback. The phishing module was tested using multiple scenario types to verify correct evaluation of user responses and accurate point awards. The password strength module was tested with diverse password combinations to confirm that the evaluation criteria produced correct strength classifications. Authentication and authorisation were tested to verify that protected routes were inaccessible without valid JWT tokens and that admin-only endpoints enforced the admin role requirement. Integration testing confirmed correct interaction between the frontend, backend, and Groq LLM API, including handling of LLM response parsing errors and retry logic."),

  subHeading("3.5.5", "Phase 5: System Deployment and Evaluation"),
  body("The final phase involved deploying the fully integrated system and evaluating its functionality as a cybersecurity awareness platform. The system was made accessible via a web browser, and its core features were verified end-to-end. User interactions with the system, including scenario completion rates, password check history, and badge acquisitions, were reviewed to confirm correct system behaviour. The evaluation confirmed that all five project objectives had been successfully implemented and that the system was ready for use."),

  sectionHeading("3.6", "Data Collection Methods"),
  body("Both primary and secondary data collection methods were employed during this project."),

  subHeading("3.6.1", "Primary Data Collection"),
  body("Primary data was collected through questionnaires and focus group discussions conducted with students at Pwani University. The questionnaires sought to determine users' current level of cybersecurity awareness, their ability to identify phishing attempts, their password creation habits, and their familiarity with and attitudes toward gamified learning platforms. Focus group sessions provided qualitative insight into user expectations, preferred learning formats, and motivational factors that would inform the system design."),
  body("The findings from primary data collection confirmed that the majority of respondents were unable to consistently identify phishing emails, regularly used weak or reused passwords, and expressed strong interest in an interactive, game-based learning approach over traditional static training methods."),

  subHeading("3.6.2", "Secondary Data Collection"),
  body("Secondary data was gathered from published academic journals, cybersecurity research reports, technical documentation, and authoritative industry publications. Key sources included the APWG Phishing Activity Trends Report (2025), Proofpoint's State of the Phish report (2024), Verizon's Data Breach Investigations Report (2022), peer-reviewed articles on gamification in education, and technical documentation for the development tools and APIs used in the project."),

  sectionHeading("3.7", "Development Tools"),
  body("The system was developed using the following tools and technologies:"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)],
    rows: [
      tableHeader(["Layer", "Technology", "Purpose"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)]),
      tableDataRow(["Frontend", "React 19, Vite, Tailwind CSS", "Single-page application, routing, styling"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)], true),
      tableDataRow(["Backend", "Python + FastAPI", "REST API, business logic, request handling"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)]),
      tableDataRow(["Database", "SQLite + SQLAlchemy (async)", "Data persistence, async ORM"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)], true),
      tableDataRow(["Authentication", "JWT (python-jose), bcrypt", "Secure token-based auth, password hashing"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)]),
      tableDataRow(["AI Integration", "Groq LLM API", "Scenario generation, personalised feedback"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)], true),
      tableDataRow(["Security", "slowapi, CORS middleware", "Rate limiting, cross-origin request control"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)]),
      tableDataRow(["Icons", "lucide-react", "User interface icon set"], [Math.floor(CONTENT_W * 0.2), Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.45)], true),
    ]
  }),
  figureCaption("Table 3.1: Development Tools and Technologies"),
  emptyLine(),
  body("Software resources used during development include:"),
  bullet("Visual Studio Code — primary integrated development environment"),
  bullet("Git and GitHub — version control and source code management"),
  bullet("Postman — API testing and endpoint verification"),
  bullet("SQLite Browser — database inspection and query testing"),
  bullet("Tailwind CSS IntelliSense extension for VS Code"),
  emptyLine(),
  body("Hardware requirements for development and system operation are as follows:"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)],
    rows: [
      tableHeader(["Component", "Specification"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)]),
      tableDataRow(["Processor", "Intel Core i5 or equivalent, 1.6 GHz or above"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)], true),
      tableDataRow(["RAM", "Minimum 8 GB"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)]),
      tableDataRow(["Storage", "Minimum 512 GB internal storage"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)], true),
      tableDataRow(["Operating System", "Windows 10/11, macOS, or Linux"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)]),
      tableDataRow(["Network", "Stable internet connection for API access"], [Math.floor(CONTENT_W * 0.35), Math.floor(CONTENT_W * 0.65)], true),
    ]
  }),
  figureCaption("Table 3.2: Hardware Requirements"),

  sectionHeading("3.8", "Project Schedule"),
  body("The project was executed across six months from January to June 2026. The activities followed the Agile iterative model, with each sprint lasting two weeks. Key milestones included completion of the requirements and design phase, implementation of the authentication and core modules, integration of the AI API, implementation of gamification features, system testing, and final documentation."),
  emptyLine(),
  ...diagramPlaceholder("Figure / Table 3.4: Gantt Chart — Project Schedule"),
  figureCaption("Table 3.4: Project Schedule (Gantt Chart) — Insert actual Gantt chart here"),
  emptyLine(),

  sectionHeading("3.9", "Budget"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)],
    rows: [
      tableHeader(["Item","Specification","Quantity","Usage","Budget"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)]),
      tableDataRow(["Laptop","512GB, 8GB RAM, Core i5","1","Coding & Documentation","KES 42,000"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)], true),
      tableDataRow(["Internet Connection","15 Mbps","Unlimited","Research & Development","KES 25,000"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)]),
      tableDataRow(["Printing Papers","White A4 Papers","1 Package","Documentation Copies","KES 600"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)], true),
      tableDataRow(["Flash Disk","64 GB","1","Storing Project Files","KES 2,800"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)]),
      tableDataRow(["Report Binding","Hard-bound, black cover","2","Final Submission","KES 1,500"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)], true),
      tableDataRow(["","","","Total","KES 71,900"],
        [Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.26), Math.floor(CONTENT_W*0.12), Math.floor(CONTENT_W*0.22), Math.floor(CONTENT_W*0.14)]),
    ]
  }),
  figureCaption("Table 3.3: Project Budget"),
  pageBreak()
];

// ─── CHAPTER 4: SYSTEM DESIGN AND IMPLEMENTATION ─────────────────────────────
const chapter4Children = [
  chapterHeading("CHAPTER 4", "SYSTEM DESIGN AND IMPLEMENTATION"),

  sectionHeading("4.1", "System Design Overview"),
  body("SecureSense is a full-stack web application built on a three-tier architecture comprising a frontend single-page application, a backend REST API server, and a relational database. The system also integrates an external AI service for dynamic content generation. This architectural separation of concerns ensures modularity, maintainability, and scalability."),
  body("The frontend is a React 19 single-page application built with Vite and styled using Tailwind CSS. It handles all user-facing interactions and communicates with the backend exclusively through HTTP requests. The backend is a Python FastAPI application that exposes a RESTful API organised across six functional routers. The database is a SQLite database accessed asynchronously via SQLAlchemy, with six core tables. The Groq LLM API serves as the external intelligence layer for scenario generation and feedback production."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.5: System Architecture Diagram — 3-Tier Architecture with External AI Service"),
  figureCaption("Figure 4.5: System Architecture Diagram"),
  emptyLine(),

  sectionHeading("4.2", "Use Case Diagram"),
  body("The use case diagram below illustrates the interactions between the two primary system actors — the regular User and the Administrator — and the system's core functional components within the SecureSense system boundary. Three relationships are modelled: a standard association between actors and use cases, an extends relationship from the Take Phishing Quiz use case to Receive AI Feedback (the feedback is triggered automatically on completion), and an includes relationship between the Generate AI Scenarios use case and the Groq LLM external service."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.1: Use Case Diagram for SecureSense System"),
  figureCaption("Figure 4.1: Use Case Diagram — Actors, Use Cases, and Relationships within the SecureSense System Boundary"),
  emptyLine(),
  body("The regular User can: register and log in, take the phishing detection quiz, check password strength, view their personal dashboard and badges, and view the global leaderboard. The Administrator has all user capabilities and additionally can: manage user accounts, manage phishing scenarios, and trigger AI scenario generation. The Groq LLM API is an external system that is included by the Generate AI Scenarios use case."),

  sectionHeading("4.3", "Data Flow Diagrams"),

  subHeading("4.3.1", "Level 0 Data Flow Diagram (Context Diagram)"),
  body("The Level 0 DFD presents the highest-level view of the system, showing SecureSense as a single process interacting with its external entities. The primary external entities are the User and the Administrator, who provide inputs (login credentials, quiz answers, password inputs, management commands) and receive outputs (feedback, scores, badges, reports). The Groq LLM API is shown as an external data store that the system queries for content generation."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.2: Data Flow Diagram Level 0 (Context Diagram)"),
  figureCaption("Figure 4.2: Data Flow Diagram Level 0 — Context Diagram"),
  emptyLine(),

  subHeading("4.3.2", "Level 1 Data Flow Diagram"),
  body("The Level 1 DFD decomposes the system into its major functional processes: User Authentication, Phishing Training, Password Evaluation, Gamification and Scoring, Leaderboard Management, and System Administration. Data flows between processes and data stores — Users, PhishingScenarios, UserAttempts, Badges, UserBadges, and PasswordCheckLogs — are shown. The Groq LLM API is shown receiving prompt data from the Phishing Training and Administration processes and returning generated scenario content and feedback text."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.3: Data Flow Diagram Level 1 — Major System Processes and Data Flows"),
  figureCaption("Figure 4.3: Data Flow Diagram Level 1"),
  emptyLine(),

  sectionHeading("4.4", "Entity Relationship Diagram"),
  body("The database schema was designed to support the full range of system functionality while maintaining data integrity and supporting asynchronous access patterns. The six core entities and their relationships are described below."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.4: Entity Relationship Diagram (ERD)"),
  figureCaption("Figure 4.4: Entity Relationship Diagram"),
  emptyLine(),
  body("The entity relationships are as follows:"),
  bullet("Users (1) to UserAttempts (many): A user may complete many phishing quiz attempts over their lifetime on the platform. Each attempt records the scenario attempted, the user's answer, whether it was correct, and the time taken."),
  bullet("PhishingScenarios (1) to UserAttempts (many): Each scenario may be attempted by many different users. This relationship enables tracking of which scenarios a specific user has already seen, ensuring that fresh scenarios are served before AI generation is triggered."),
  bullet("Users (1) to UserBadges (many): A user may earn multiple badges. The UserBadges junction table records the relationship between users and the badges they have unlocked, along with the date of award."),
  bullet("Badges (1) to UserBadges (many): Each badge type may be awarded to many users."),
  bullet("Users (1) to PasswordCheckLogs (many): Each password strength check performed by a user is recorded with the evaluated score, the strength label, and a timestamp."),

  sectionHeading("4.5", "Database Design"),
  body("The following table summarises the six database tables implemented in SecureSense:"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)],
    rows: [
      tableHeader(["Table","Description and Key Fields"], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)]),
      tableDataRow(["Users","Stores all user accounts. Fields: id (PK), username, email, hashed_password, role (user/admin), total_score, accuracy, current_streak, created_at."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)], true),
      tableDataRow(["PhishingScenarios","Stores simulated phishing email scenarios. Fields: id (PK), subject, sender, body (HTML), is_phishing (boolean), difficulty, explanation, created_at."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)]),
      tableDataRow(["UserAttempts","Records each phishing quiz attempt. Fields: id (PK), user_id (FK), scenario_id (FK), user_answer, is_correct, time_taken_seconds, points_earned, created_at."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)], true),
      tableDataRow(["Badges","Defines the nine achievement badges. Fields: id (PK), name, description, icon, criteria_type, criteria_value."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)]),
      tableDataRow(["UserBadges","Junction table recording badge awards. Fields: id (PK), user_id (FK), badge_id (FK), awarded_at."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)], true),
      tableDataRow(["PasswordCheckLogs","Records password evaluations per user. Fields: id (PK), user_id (FK), score, strength_label, checked_at."], [Math.floor(CONTENT_W*0.28), Math.floor(CONTENT_W*0.72)]),
    ]
  }),
  figureCaption("Table 4.1: Database Tables and Descriptions"),

  sectionHeading("4.6", "API Design"),
  body("The backend REST API is organised across six functional routers, each handling a distinct domain of system functionality. All protected endpoints require a valid JWT bearer token in the request Authorization header. Admin-only endpoints additionally enforce the require_admin dependency, which verifies that the authenticated user holds the administrator role."),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)],
    rows: [
      tableHeader(["Router","Endpoint Example","Purpose"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)]),
      tableDataRow(["Auth","POST /auth/register, POST /auth/login","User registration and JWT token issuance"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)], true),
      tableDataRow(["Phishing","GET /phishing/next, POST /phishing/submit","Deliver next scenario, evaluate answer, award points"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)]),
      tableDataRow(["Password","POST /password/check, GET /password/history","Evaluate password strength, retrieve check history"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)], true),
      tableDataRow(["Dashboard","GET /dashboard/stats","Return user score, streak, accuracy, recent badges"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)]),
      tableDataRow(["Leaderboard","GET /leaderboard","Return top 20 users ranked by total score"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)], true),
      tableDataRow(["Admin","GET /admin/users, POST /admin/generate","Manage users and trigger AI scenario generation"], [Math.floor(CONTENT_W*0.18), Math.floor(CONTENT_W*0.37), Math.floor(CONTENT_W*0.45)]),
    ]
  }),
  figureCaption("Table 4.2: API Endpoints and Descriptions"),

  sectionHeading("4.7", "Implementation"),
  body("This section describes the implementation of each major system component."),

  subHeading("4.7.1", "User Authentication and Authorisation"),
  body("User authentication is implemented using JWT (JSON Web Tokens) issued upon successful login. Passwords are hashed using bcrypt before storage, ensuring that plaintext passwords are never persisted in the database. The JWT token encodes the user's ID and role and is signed with a secret key. On each protected request, the backend decodes and validates the token using the python-jose library. The require_admin dependency function is applied to all administrative endpoints, checking the decoded token's role claim against the 'admin' value and raising an HTTP 403 error if the check fails."),
  body("A default administrator account is automatically seeded into the database on first application startup via a seed service. This ensures the system is immediately operational without requiring manual database configuration. A self-protection guard prevents the administrator from deleting or demoting their own account, preventing accidental loss of administrative access."),

  subHeading("4.7.2", "Phishing Detection Trainer"),
  body("The phishing detection module is the core training component of SecureSense. When a user requests their next scenario, the backend first queries the database for any pre-seeded phishing scenarios that the user has not yet attempted. If unseen scenarios exist, the next available scenario is returned. If the user has exhausted all pre-seeded scenarios, the system calls the Groq LLM API to generate a new scenario on demand, stores it in the database for future use, and returns it to the user. This approach ensures that the training content supply is effectively unlimited."),
  body("Each scenario is presented to the user with a countdown timer. The timer begins at 30 seconds and counts down. Users who submit a correct answer within 15 seconds earn a 5-point speed bonus in addition to the standard 10-point award for a correct answer. This incentive structure rewards both accuracy and quick recognition, which is the key behavioural skill being trained."),
  body("After the user submits their answer, the backend evaluates the response, updates the user's score and streak in the database, checks for newly earned badges, and requests personalised feedback from the Groq LLM. The feedback is returned to the frontend along with the correct answer, the point award, and any newly unlocked badges. The AI feedback explicitly references the specific email shown — including the sender domain, subject line phrasing, urgency language, or suspicious links — making the learning moment concrete and memorable."),

  subHeading("4.7.3", "Password Strength Evaluator"),
  body("The password strength evaluation module assesses user-entered passwords against seven defined criteria in real time as the user types. The evaluation is performed by the backend service and the result is returned as a score from 0 to 100, a strength label, a list of which criteria have been met, and specific improvement suggestions."),
  body("The seven evaluation criteria and their score contributions are:"),
  bullet("Minimum length of 8 characters (required for any score above 0)"),
  bullet("Extended length bonus: 10 points for 12+ characters"),
  bullet("Uppercase letters present: 15 points"),
  bullet("Lowercase letters present: 15 points"),
  bullet("Digit(s) present: 15 points"),
  bullet("Special character(s) present: 20 points"),
  bullet("Not in common passwords list: 15 points"),
  bullet("No repeating character sequences (e.g., 'aaa'): 10 points"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)],
    rows: [
      tableHeader(["Score Range","Strength Label","Indicator Colour"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)]),
      tableDataRow(["0 – 20","Very Weak","Red"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)], true),
      tableDataRow(["21 – 40","Weak","Orange"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)]),
      tableDataRow(["41 – 60","Fair","Amber"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)], true),
      tableDataRow(["61 – 80","Strong","Green"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)]),
      tableDataRow(["81 – 100","Very Strong","Dark Green"], [Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.33), Math.floor(CONTENT_W*0.34)], true),
    ]
  }),
  figureCaption("Table 4.4: Password Strength Score Bands"),
  body("A secure password generator is also provided, which creates a random 16-character password guaranteed to meet all seven criteria. This gives users a practical starting point if they find manual creation challenging. Password check history is stored per user, enabling progress tracking over time. Users who achieve scores of 61 or above unlock the Password Novice badge, and scores of 81 or above unlock the Password Pro badge."),

  subHeading("4.7.4", "Gamification System"),
  body("The gamification layer is implemented as a service that runs after each scored user action. The badge award service checks all nine badge unlock criteria against the user's current stats and awards any newly qualified badges. The nine badges and their criteria are documented in the table below."),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)],
    rows: [
      tableHeader(["Badge Name","Unlock Criteria"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)]),
      tableDataRow(["First Steps","Complete 1 phishing scenario"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)], true),
      tableDataRow(["Quick Draw","Submit a correct answer in under 10 seconds"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)]),
      tableDataRow(["On a Streak","Achieve 5 consecutive correct answers"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)], true),
      tableDataRow(["Unstoppable","Achieve 10 consecutive correct answers"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)]),
      tableDataRow(["Password Novice","Score 61 or above on a password strength check"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)], true),
      tableDataRow(["Password Pro","Score 81 or above on a password strength check"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)]),
      tableDataRow(["Century Club","Accumulate 100 total points"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)], true),
      tableDataRow(["Security Expert","Accumulate 500 total points"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)]),
      tableDataRow(["Perfectionist","Achieve 100% accuracy over a minimum of 10 scenarios"], [Math.floor(CONTENT_W*0.32), Math.floor(CONTENT_W*0.68)], true),
    ]
  }),
  figureCaption("Table 4.3: Achievement Badges and Unlock Criteria"),
  body("The global leaderboard ranks the top 20 users by total score, displaying each user's username, total score, accuracy percentage, and badge count. It is updated in real time after each scored interaction."),

  subHeading("4.7.5", "Administrative Panel"),
  body("The administrative panel provides full platform management capabilities accessible to users with the administrator role. Administrators can view all registered user accounts, edit usernames, email addresses, and user roles, and delete user accounts. Scenario management allows administrators to create new phishing scenarios manually with full control over subject, sender, body content, correct answer, difficulty level, and explanation text. Existing scenarios can be edited or deleted."),
  body("The AI scenario generator within the admin panel allows administrators to specify a quantity (1 to 20 scenarios) and a difficulty level (easy, medium, or hard), then trigger bulk generation via the Groq LLM API. The generated scenarios are parsed, validated, and stored in the database, immediately becoming available to users in training sessions. JSON parsing guards and retry logic handle cases where the LLM returns malformed JSON, ensuring robust operation."),

  sectionHeading("4.8", "Input Specifications"),
  body("The system accepts the following categories of user input:"),
  bullet("Registration inputs: Username (3-50 characters, alphanumeric), email address (valid format), password (minimum 8 characters)."),
  bullet("Login inputs: Email address and password."),
  bullet("Phishing trainer inputs: A binary selection — 'Phishing' or 'Legitimate' — for each presented email scenario, submitted within the countdown timer period."),
  bullet("Password evaluator inputs: A password string of any length entered into the evaluation field. Input is evaluated in real time on each keystroke."),
  bullet("Admin — user management inputs: Updated username, email, and/or role for an existing user."),
  bullet("Admin — manual scenario creation inputs: Scenario subject, sender name and email, HTML body content, is_phishing flag, difficulty level (easy/medium/hard), and explanation text."),
  bullet("Admin — AI generation inputs: Numeric quantity (1-20) and difficulty level selection."),

  sectionHeading("4.9", "Output Specifications"),
  body("The system produces the following categories of output:"),
  bullet("Authentication output: JWT access token returned on successful login; error messages with appropriate HTTP status codes on failed attempts."),
  bullet("Phishing trainer output: The next scenario (subject, sender, email body rendered as HTML); post-submission feedback including correct answer, point award, speed bonus if applicable, streak update, any newly unlocked badges, and AI-generated personalised explanation."),
  bullet("Password evaluator output: A score (0-100), strength label (Very Weak through Very Strong), a visual strength meter, a list of passed and failed criteria, improvement suggestions, and badge award notification if applicable."),
  bullet("Dashboard output: User's total score, current streak, total attempts, accuracy percentage, and earned badge collection."),
  bullet("Leaderboard output: Ranked list of the top 20 users with username, total score, accuracy, and badge count."),
  bullet("Admin outputs: Paginated user list with management controls; scenario library with edit/delete controls; AI generation status and count of newly created scenarios."),

  sectionHeading("4.10", "Justification of Programming Languages Used"),

  subHeading("4.10.1", "Python with FastAPI (Backend)"),
  body("Python was selected as the backend programming language for several compelling reasons. Python's rich ecosystem of data science and AI libraries makes integration with machine learning and LLM APIs straightforward. FastAPI is a modern, high-performance web framework that leverages Python type hints for automatic data validation, serialisation, and interactive API documentation generation. FastAPI's native support for asynchronous programming (async/await) is critical for SecureSense's non-blocking database access via SQLAlchemy async and concurrent LLM API calls. FastAPI consistently benchmarks among the fastest Python web frameworks, ensuring responsive user experience even under load."),

  subHeading("4.10.2", "React 19 with Vite and Tailwind CSS (Frontend)"),
  body("React was chosen for the frontend due to its component-based architecture, which enables clean separation of UI concerns across the platform's many distinct pages. React's virtual DOM ensures efficient rendering updates for dynamic content such as the countdown timer, real-time password strength meter, and live leaderboard. Vite provides a significantly faster development build experience compared to alternatives such as Create React App. Tailwind CSS enables rapid, consistent styling through utility classes without the overhead of writing custom stylesheets, allowing the user interface to be built and iterated quickly while maintaining visual coherence."),

  subHeading("4.10.3", "SQLite with SQLAlchemy Async (Database)"),
  body("SQLite was selected as the database engine for its simplicity of deployment, zero-configuration operation, and suitability for a prototype-scale application. SQLite requires no separate database server process, reducing deployment complexity. SQLAlchemy's async ORM layer provides a clean, Pythonic interface to the database while supporting the non-blocking access patterns required by FastAPI's asynchronous request handling. Dependency injection with AsyncSession ensures proper session lifecycle management across requests."),

  subHeading("4.10.4", "Groq LLM API (AI Integration)"),
  body("The Groq LLM API was selected for AI integration due to its significantly faster inference speeds compared to competing LLM providers, which is important for maintaining acceptable response times during real-time training sessions. Groq's API is compatible with the OpenAI API format, simplifying integration. The LLM's capability to generate contextually coherent, realistic phishing email scenarios and produce nuanced explanatory feedback that references specific email characteristics directly supports the system's educational objectives."),

  sectionHeading("4.11", "System Screenshots"),
  body("The following screenshots illustrate the key functional interfaces of the SecureSense system."),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.6: Screenshot — Login and Registration Page"),
  figureCaption("Figure 4.6: Login and Registration Page"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.7: Screenshot — User Dashboard (Stats, Streak, Badges)"),
  figureCaption("Figure 4.7: User Dashboard"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.8: Screenshot — Phishing Detection Trainer (Email + Timer)"),
  figureCaption("Figure 4.8: Phishing Detection Trainer"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.9: Screenshot — AI Feedback Page (Explanation + Red Flags)"),
  figureCaption("Figure 4.9: AI-Generated Feedback Page"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.10: Screenshot — Password Strength Evaluator (Strength Meter + Criteria)"),
  figureCaption("Figure 4.10: Password Strength Evaluator"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.11: Screenshot — Global Leaderboard"),
  figureCaption("Figure 4.11: Global Leaderboard"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.12: Screenshot — Admin Panel (User Management)"),
  figureCaption("Figure 4.12: Admin Panel — User Management"),
  emptyLine(),
  ...diagramPlaceholder("Figure 4.13: Screenshot — Admin Panel (Scenario Management and AI Generator)"),
  figureCaption("Figure 4.13: Admin Panel — Scenario Management and AI Generator"),
  pageBreak()
];

// ─── CHAPTER 5: SUMMARY, CONCLUSIONS, RECOMMENDATIONS ───────────────────────
const chapter5Children = [
  chapterHeading("CHAPTER 5", "SUMMARY, CONCLUSION AND RECOMMENDATIONS"),

  sectionHeading("5.1", "Summary"),
  body("This project set out to design and develop a web-based, gamified cybersecurity awareness and training platform — SecureSense — to address the identified gap in accessible, interactive, and locally relevant cybersecurity education for students and general users in Kenya. The impetus for this project arose from the well-documented reality that human error, particularly susceptibility to phishing attacks and poor password practices, remains the leading cause of data breaches globally, and that existing training solutions are either inaccessible, passive, or insufficiently engaging to produce lasting behavioural change."),
  body("The project began with a comprehensive review of existing cybersecurity training systems, identifying their limitations, and conducting primary research with the target user population at Pwani University. This research confirmed low baseline awareness of phishing techniques, widespread weak password practices, and strong expressed preference for interactive, gamified learning over passive content delivery."),
  body("The system was designed following the Agile methodology, progressing through requirements analysis, system design, iterative implementation, testing, and deployment. The resulting system comprises a React 19 frontend, a Python FastAPI backend, a SQLite database, and integration with the Groq LLM API for AI-powered content generation and feedback."),
  body("All five specific project objectives were successfully achieved, as summarised in the table below:"),
  emptyLine(),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)],
    rows: [
      tableHeader(["#","Objective","Status"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)]),
      tableDataRow(["1","Phishing detection training via scenario-based simulation","Fully Implemented"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)], true),
      tableDataRow(["2","Real-time password strength evaluation with feedback","Fully Implemented"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)]),
      tableDataRow(["3","Gamification — points, badges, streaks, leaderboard","Fully Implemented"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)], true),
      tableDataRow(["4","AI-powered dynamic content generation","Integrated (Groq LLM)"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)]),
      tableDataRow(["5","Admin panel for full platform management","Fully Implemented"], [Math.floor(CONTENT_W*0.08), Math.floor(CONTENT_W*0.62), Math.floor(CONTENT_W*0.30)], true),
    ]
  }),
  figureCaption("Table 5.1: Summary of Objectives Fulfilment"),

  sectionHeading("5.2", "Conclusions"),
  body("SecureSense successfully demonstrates that an accessible, interactive, and gamified web-based platform can effectively address the most critical human-factor vulnerabilities in cybersecurity — phishing susceptibility and weak password practices. The following conclusions are drawn from the development and evaluation of the system:"),
  body("First, the combination of realistic phishing simulation with immediate AI-generated feedback represents a significant improvement over static, passive training approaches. By requiring users to make a binary decision on each scenario and then receiving specific, contextual explanation of the phishing indicators present, the system creates the conditions for active learning and genuine skill development rather than passive knowledge acquisition."),
  body("Second, gamification mechanisms — specifically the points system, nine achievement badges, streak tracking, and global leaderboard — are effective motivational tools that encourage repeated platform use and sustained engagement. Users are incentivised to return to the platform and to engage with increasing effort, replicating the engagement dynamics of well-designed games."),
  body("Third, the integration of an AI language model (Groq LLM) for both content generation and personalised feedback addresses the central limitation of static scenario-based training tools: the exhaustion of scenario libraries. By generating new, contextually varied scenarios on demand, SecureSense ensures that the training content remains fresh and effective indefinitely, regardless of how frequently a user engages with the platform."),
  body("Fourth, the system is technically sound, with appropriate security controls including JWT authentication, bcrypt password hashing, rate limiting, CORS configuration, and role-based access control. These measures ensure that the platform itself does not become a security liability."),
  body("Finally, this project demonstrates that modern web development tools — React, FastAPI, and cloud-based AI APIs — enable a small development team to build sophisticated, AI-augmented educational applications that would previously have required significant infrastructure and resources."),

  sectionHeading("5.3", "Recommendations"),
  body("Based on the development experience and evaluation of the system, the following recommendations are made:"),
  bullet("Institutional deployment: SecureSense should be deployed within Pwani University and made available to all students as a supplementary cybersecurity awareness resource. The admin panel makes it straightforward for a designated administrator to manage the platform and generate locally relevant scenario content."),
  bullet("Content localisation: The Groq LLM scenario generation should be configured to produce phishing scenarios that reflect Kenyan-context services and organisations (M-Pesa, KCB Mobile Banking, eCitizen portal, local universities) to improve the relevance and recognition value of training content for local users."),
  bullet("Empirical evaluation study: A formal pre/post assessment study should be conducted with a sample of users to measure the platform's actual impact on phishing identification accuracy and password strength before and after a defined training period."),
  bullet("Expanded threat coverage: Future versions should consider including social media phishing (smishing, vishing), QR code phishing awareness, and multi-factor authentication guidance to reflect the evolving threat landscape."),
  bullet("Database scalability: For production deployment at scale, migration from SQLite to a more robust database engine such as PostgreSQL is recommended to support concurrent user access and larger data volumes."),

  sectionHeading("5.4", "Suggested Areas for Further Study"),
  body("This project, as defined by its scope, focused exclusively on phishing email detection and password strength evaluation. The following areas are proposed for further study and development:"),
  bullet("Mobile-native application: Development of native Android and iOS applications to extend accessibility for users who primarily access the internet via mobile devices — a particularly relevant consideration in the Kenyan context where smartphone usage predominates over desktop/laptop access."),
  bullet("Social media and SMS phishing modules: Expansion of the simulation framework to include SMS phishing (smishing) and social media impersonation scenarios, reflecting the growing prevalence of multi-channel phishing campaigns."),
  bullet("Adaptive difficulty engine: Development of a machine learning model that dynamically adjusts scenario difficulty based on individual user performance history, presenting easier scenarios when a user struggles and harder scenarios as their accuracy improves."),
  bullet("Multiplayer and team-based features: Introduction of team leaderboards, cooperative challenges, and competitive training events to leverage social motivation and peer learning in institutional deployment settings."),
  bullet("Offline mode: Development of a service worker-based offline mode enabling users to practise phishing identification without an active internet connection, using a locally cached scenario set."),
  bullet("Longitudinal behavioural study: A long-term study tracking the real-world email behaviour and security incident rates of users who completed SecureSense training versus a control group, to establish empirical evidence of the platform's effectiveness in reducing phishing susceptibility."),
  pageBreak()
];

// ─── REFERENCES ──────────────────────────────────────────────────────────────
const referencesChildren = [
  centeredBold("REFERENCES", 28),
  emptyLine(),
  body("Akash Kumar, P. N. (2010). Cyber safe or cyber risk? An assessment of student practices in password security, phishing and social engineering. Faculty of Engineering and IT."),
  body("Alkhalil, Z., Hewage, C., Nawaf, L., & Khan, I. (2021). Phishing attacks: A recent comprehensive study and a new anatomy. Frontiers in Computer Science. https://doi.org/10.3389/fcomp.2021.563060"),
  body("Anti-Phishing Working Group (APWG). (2025). Phishing activity trends report, Q1 2025. Cambridge: APWG. https://apwg.org"),
  body("Brandt, D. R. (1979). Listener propensity to counterargue, distraction and resistance to persuasion. Central States Speech Journal."),
  body("Brock, T. C., & Becker, L. A. (1965). Ineffectiveness of 'overheard' counterpropaganda. Journal of Personality and Social Psychology, 2(5), 654–660."),
  body("Chiew, K. L., Yong, K. S. C., & Tan, C. L. (2018). A survey of phishing attacks: Their types, vectors and technical approaches. Expert Systems with Applications, 106, 1–20."),
  body("Cialdini, R. (2005). Online persuasion and compliance: Social influence on the internet and beyond. In Y. Amichai-Hamburger (Ed.), The Social Net: Human Behavior in Cyberspace. Oxford University Press."),
  body("Hong, J. (2012). The state of phishing attacks. Communications of the ACM, 55(1), 74–81."),
  body("IEEE Access. (2021). Social engineering in cybersecurity: Effect mechanisms, human vulnerabilities and attack methods. IEEE Access. https://doi.org/10.1109/ACCESS.2021.3051633"),
  body("International Journal of Advanced and Applied Sciences. (2018). Analysis of passwords: Towards understanding of strengths and weaknesses. International Journal of Advanced and Applied Sciences, 5(1), 1–8. https://www.science-gate.com/IJAAS.html"),
  body("J., I. (2016). Password security: An analysis of password strength and vulnerabilities. Computer Network and Information Security, 8(7), 39–46."),
  body("Krombholz, K., Hobel, H., Huber, M., & Weippl, E. (n.d.). Advanced social engineering attacks. Journal of Information Processing, 22, 113–122."),
  body("Lynch, J. G., & Baer, D. (2003). The distraction and persuasion effects of online advertisements: Bartering our attention. Advances in Consumer Research, 30, 1–4."),
  body("Parsons, K., Calic, D., Pattinson, M., Butavicius, M., McCormac, A., & Zwaans, T. (2017). The human aspects of information security questionnaire (HAIS-Q): Two further validation studies. Computers & Security, 66, 40–51."),
  body("Proofpoint. (2024). 2024 state of the phish: Today's cyber threats and phishing protection. Sunnyvale: Proofpoint. https://www.proofpoint.com/us/resources/threat-reports/state-of-phish"),
  body("Rosenblatt, P. C. (n.d.). Persuasion as a function of varying amounts of distraction. Psychonomic Science."),
  body("Singer, P. W., & Friedman, A. (2014). Cybersecurity and cyberwar: What everyone needs to know (1st ed.). Oxford University Press."),
  body("Statista. (2019). Number of mobile phone users worldwide 2015–2020. Statista."),
  body("Verizon. (2022). 2022 data breach investigations report (DBIR). Verizon Enterprise Solutions. https://www.verizon.com/business/resources/reports/dbir/"),
  body("Yan, J., Blackwell, A., Anderson, R., & Grant, A. (2004). Password memorability and security: Empirical results. IEEE Security & Privacy, 2(5), 25–31."),
  pageBreak()
];

// ─── APPENDICES ───────────────────────────────────────────────────────────────
const appendicesChildren = [
  centeredBold("APPENDICES", 28),
  emptyLine(),
  sectionHeading("Appendix 1", "Sample Phishing Scenario (Pre-Seeded)"),
  emptyLine(),
  bodyBold("Subject:"), body("Urgent: Your KCB Mobile Banking Account Has Been Suspended"),
  bodyBold("From:"), body("KCB Security Team <security@kcb-alerts-support.com>"),
  bodyBold("Body:"),
  inlineQuote("Dear Valued Customer, We have detected unusual login activity on your KCB Mobile Banking account. To protect your account, we have temporarily suspended access. You must verify your identity within 24 hours to restore service. Click the link below to verify your account immediately: [VERIFY NOW - http://kcb-secure-verify.suspicious-site.net] Failure to verify within 24 hours will result in permanent account closure. KCB Bank Security Team."),
  body("Correct Answer: Phishing"),
  body("Phishing Indicators: Suspicious sender domain (kcb-alerts-support.com is not the official KCB domain); urgency language ('Urgent', '24 hours', 'permanent closure'); suspicious URL not matching the official KCB domain; generic greeting rather than personalised address; threat of negative consequence designed to override rational analysis."),
  emptyLine(),
  sectionHeading("Appendix 2", "Sample Questionnaire"),
  emptyLine(),
  body("The following questionnaire was used during primary data collection to assess baseline cybersecurity awareness among students at Pwani University."),
  emptyLine(),
  bodyBold("Section A: Demographic Information"),
  numbered("Year of study: 1st / 2nd / 3rd / 4th"),
  numbered("Department: ___________________________"),
  emptyLine(),
  bodyBold("Section B: Password Practices"),
  numbered("How many characters does your most commonly used password contain? (a) Fewer than 6  (b) 6-8  (c) 9-12  (d) More than 12"),
  numbered("Do you use the same password for multiple online accounts? (a) Yes, always  (b) Sometimes  (c) Rarely  (d) Never"),
  numbered("Does your password include special characters such as @, #, or $? (a) Yes  (b) No"),
  emptyLine(),
  bodyBold("Section C: Phishing Awareness"),
  numbered("Can you identify the following as phishing or legitimate? (Scenario presented — see Appendix 1)"),
  numbered("What action would you take upon receiving the email above? (a) Click the link  (b) Ignore it  (c) Report it  (d) Forward it"),
  numbered("Have you ever clicked on a link in an email that turned out to be suspicious? (a) Yes  (b) No  (c) Not sure"),
  emptyLine(),
  sectionHeading("Appendix 3", "Project Gantt Chart"),
  body("The project Gantt chart illustrating the timeline for each phase of development is provided below."),
  emptyLine(),
  ...diagramPlaceholder("Appendix 3: Full Project Gantt Chart — Insert here"),
  emptyLine(),
  sectionHeading("Appendix 4", "Source Code Repository"),
  body("The full source code for SecureSense is organised in the project repository with the following structure:"),
  bullet("/frontend — React 19 + Vite + Tailwind CSS application"),
  bullet("/backend — Python FastAPI application"),
  bullet("  /routers — auth.py, phishing.py, password.py, dashboard.py, leaderboard.py, admin.py"),
  bullet("  /services — scoring.py, badges.py, ai_generator.py, seed.py"),
  bullet("  /models — database.py, models.py"),
  bullet("/database — SQLite database file and migration scripts"),
];

// ─── ASSEMBLE DOCUMENT ───────────────────────────────────────────────────────
const allChildren = [
  ...coverChildren,
  ...declarationChildren,
  ...supervisorDeclarationChildren,
  ...acknowledgementChildren,
  ...dedicationChildren,
  ...abstractChildren,
  ...figuresChildren,
  ...tablesChildren,
  ...tocChildren,
  ...chapter1Children,
  ...chapter2Children,
  ...chapter3Children,
  ...chapter4Children,
  ...chapter5Children,
  ...referencesChildren,
  ...appendicesChildren,
];

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0,
          format: LevelFormat.BULLET,
          text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "numbered",
        levels: [{
          level: 0,
          format: LevelFormat.DECIMAL,
          text: "%1.",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      }
    ]
  },
  styles: {
    default: {
      document: { run: { font: TNR, size: 24 } }
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: TNR },
        paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 }
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: TNR },
        paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 1 }
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: TNR },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 }
      }
    ]
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: A4_W, height: A4_H },
          margin: { top: MARGIN_T, right: MARGIN_R, bottom: MARGIN_B, left: MARGIN_L }
        }
      },
      footers: { default: footer },
      children: allChildren
    }
  ]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("SecureSense_Final_Report.docx", buffer); // Saves in current directory
  console.log("Done. Saved as SecureSense_Final_Report.docx in the current folder.");
});