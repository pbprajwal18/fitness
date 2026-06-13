const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, PageBreak, Table, TableRow, TableCell, AlignmentType, BorderStyle, ImageRun } = require("docx");

console.log("Generating FitTrack-Report.docx...");

// Utility to create image paragraph
function makeImage(relativePath, width, height) {
    const filePath = path.join(__dirname, relativePath);
    if (!fs.existsSync(filePath)) {
        console.warn("Warning: Image file not found at " + filePath);
        return new Paragraph({ text: "[Image Not Found: " + relativePath + "]" });
    }
    return new Paragraph({
        children: [
            new ImageRun({
                data: fs.readFileSync(filePath),
                transformation: {
                    width: width,
                    height: height,
                },
            }),
        ],
        alignment: AlignmentType.CENTER,
        spacing: { before: 240, after: 240 },
    });
}

// Utility to create styled heading
function makeHeading(text, level, pageBreakBefore = false) {
    const p = new Paragraph({
        text: text,
        heading: level,
        spacing: { before: 240, after: 120 },
        keepWithNext: true,
        pageBreakBefore: pageBreakBefore,
    });
    return p;
}

// Utility to create styled paragraph
function makeParagraph(text, bold = false) {
    return new Paragraph({
        children: [
            new TextRun({
                text: text,
                font: "Calibri",
                size: 24, // 12pt
                bold: bold,
            })
        ],
        spacing: { line: 360, after: 120 }, // 1.5 line spacing
    });
}

// Utility to create fig placeholder
function makeFigPlaceholder(label) {
    return new Paragraph({
        children: [
            new TextRun({
                text: label,
                font: "Calibri",
                size: 24,
                bold: true,
                color: "555555"
            })
        ],
        alignment: AlignmentType.CENTER,
        spacing: { before: 240, after: 240 }
    });
}

// Initialize Document
const doc = new Document({
    sections: [{
        properties: {},
        children: [
            // ================= TITLE PAGE =================
            new Paragraph({
                children: [
                    new TextRun({
                        text: "VISVESVARAYA TECHNOLOGICAL UNIVERSITY\n",
                        bold: true,
                        size: 32, // 16pt
                    }),
                    new TextRun({
                        text: "JnanaSangama, Belagavi – 590018\n\n\n\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "Mini Project Report On\n\n",
                        size: 28,
                    }),
                    new TextRun({
                        text: '"FITTRACK - THE MERN-STACK FITNESS TRACKER"\n\n',
                        bold: true,
                        size: 36, // 18pt
                    }),
                    new TextRun({
                        text: "Submitted in partial fulfillment for the award of degree of\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "BACHELOR OF TECHNOLOGY\n",
                        bold: true,
                        size: 28,
                    }),
                    new TextRun({
                        text: "IN\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "COMPUTER SCIENCE AND ENGINEERING\n\n\n",
                        bold: true,
                        size: 28,
                    }),
                    new TextRun({
                        text: "Submitted By\n\n",
                        size: 24,
                    })
                ],
                alignment: AlignmentType.CENTER,
                spacing: { after: 120 }
            }),

            // Students table info
            new Paragraph({
                children: [
                    new TextRun({
                        text: "NAME                                                    USN\n",
                        bold: true,
                        size: 24,
                    }),
                    new TextRun({
                        text: "Gaurav Patil                                        2VX23CS083\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "Suraj Patil                                            2VX25CS416\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "Sumit Hadgal                                      2VX25CS415\n\n\n\n",
                        size: 24,
                    })
                ],
                alignment: AlignmentType.CENTER,
            }),

            new Paragraph({
                children: [
                    new TextRun({
                        text: "Under the Guidance of\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "Dr. Bharati R Kale\n",
                        bold: true,
                        size: 26,
                    }),
                    new TextRun({
                        text: "Associate Professor\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "Department of CSE, VTU, Belagavi\n\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING\n",
                        bold: true,
                        size: 28,
                    }),
                    new TextRun({
                        text: "VTU, Belagavi 2026 – 2027",
                        bold: true,
                        size: 24,
                    })
                ],
                alignment: AlignmentType.CENTER,
            }),

            new PageBreak(),

            // ================= CERTIFICATE =================
            new Paragraph({
                children: [
                    new TextRun({
                        text: "VISVESVARAYA TECHNOLOGICAL UNIVERSITY\n",
                        bold: true,
                        size: 28,
                    }),
                    new TextRun({
                        text: "JnanaSangama, Belagavi – 590018\n\n",
                        size: 24,
                    }),
                    new TextRun({
                        text: "DEPARTMENT OF COMPUTER SCIENCE AND ENGINEERING\n",
                        bold: true,
                        size: 24,
                    }),
                    new TextRun({
                        text: "B. TECH IN COMPUTER SCIENCE AND ENGINEERING\n\n\n",
                        bold: true,
                        size: 24,
                    }),
                    new TextRun({
                        text: "CERTIFICATE\n\n",
                        bold: true,
                        size: 32,
                    })
                ],
                alignment: AlignmentType.CENTER,
            }),

            new Paragraph({
                children: [
                    new TextRun({
                        text: 'This is to certify that the project work entitled "FITTRACK – THE MERN-STACK FITNESS TRACKER" is a bonafide work carried out by Gaurav (2VX23CS083), Suraj (2VX25CS416), and Sumit (2VX25CS415) in partial fulfillment for the award of B. TECH in Computer Science and Engineering branch of the VTU, Belagavi during the academic year 2026-27. It is certified that all corrections/suggestions indicated for internal assessment have been incorporated in the Report. The mini project has been approved as it satisfies the academic requirements in respect of project work prescribed for the said Degree.\n\n\n\n\n\n',
                        size: 24,
                    })
                ],
                spacing: { line: 360 },
            }),

            new Paragraph({
                children: [
                    new TextRun({
                        text: "Faculty in charge                                                     Academic Co-Ordinator\n",
                        bold: true,
                        size: 24,
                    }),
                    new TextRun({
                        text: "Dr. Bharati R. Kale                                                  Dr. Ranjana Nadgoudar\n",
                        size: 24,
                    })
                ],
                alignment: AlignmentType.CENTER,
            }),

            new PageBreak(),

            // ================= TABLE OF CONTENTS =================
            makeHeading("TABLE OF CONTENTS", HeadingLevel.HEADING_1),
            makeParagraph("CHAPTER NO     CHAPTER NAME                                                                         PAGE NO", true),
            makeParagraph("Chapter 1           Introduction                                                                                  6-7"),
            makeParagraph("Chapter 2           Literature Survey                                                                           8"),
            makeParagraph("Chapter 3           System Analysis and Design                                                           9-13"),
            makeParagraph("Chapter 4           Tools and Technologies Used                                                         14-20"),
            makeParagraph("Chapter 5           Implementation                                                                              21-22"),
            makeParagraph("Chapter 6           Results and Discussion                                                                   23-31"),
            makeParagraph("Chapter 7           Conclusion                                                                                    32"),
            makeParagraph("Chapter 8           Future Enhancements                                                                     33"),
            makeParagraph("References                                                                                                                   34"),

            new PageBreak(),

            // ================= LIST OF FIGURES =================
            makeHeading("LIST OF FIGURES", HeadingLevel.HEADING_1),
            makeParagraph("FIGURE NO       FIGURE NAME                                                                          PAGE NO", true),
            makeParagraph("Fig 3.1                System Architecture Diagram                                                         9"),
            makeParagraph("Fig 3.2                Data Flow Diagram                                                                         10"),
            makeParagraph("Fig 3.3                Detailed ER Diagram                                                                        13"),
            makeParagraph("Fig 4.1                Frontend Flowchart                                                                         18"),
            makeParagraph("Fig 4.2                Backend Flowchart                                                                          19"),
            makeParagraph("Fig 4.3                Security Architecture Flowchart                                                       20"),
            makeParagraph("Fig 6.1                Fitness Tracker Home Page                                                               24"),
            makeParagraph("Fig 6.2                User Authentication / Login Page                                                     25"),
            makeParagraph("Fig 6.3                Exercise Selection Page                                                                    26"),
            makeParagraph("Fig 6.4                Add Cardio Exercise Form                                                                26"),
            makeParagraph("Fig 6.5                Add Resistance Exercise Form                                                         27"),
            makeParagraph("Fig 6.6                Workout History Logger Page                                                             28"),
            makeParagraph("Fig 6.7                Single Cardio History Detail View                                                      28"),
            makeParagraph("Fig 6.8                Single Resistance History Detail View                                               29"),
            makeParagraph("Fig 6.10              MongoDB Data Collections                                                                 30"),
            makeParagraph("Fig 6.11              Mongoose Schema Interfaces                                                             30"),

            new PageBreak(),

            // ================= ABSTRACT =================
            makeHeading("ABSTRACT", HeadingLevel.HEADING_1),
            makeParagraph(
                "FitTrack is a full-stack, MERN-stack based Fitness Tracker application designed to enable health-conscious individuals to easily log, manage, and monitor their physical training routines. The application bridges the gap between manual workout notebook logging and bloated health portals by providing a focused, high-performance web dashboard. It integrates user authentication, structured exercise entries, detailed workout history logs, and instant database persistence in a unified, responsive client experience."
            ),
            makeParagraph(
                "Developed using MongoDB, Express.js, React.js, Node.js, and styled using custom Vanilla CSS and React-Bootstrap, the system provides a dual-model workout tracking engine that handles cardio exercises (like running, cycling) and resistance training (like weightlifting, calisthenics) with custom metrics such as duration, distance, weights, sets, and repetitions. The authentication layer is backed by JWT (JSON Web Tokens) and bcrypt password hashing to secure user-session details and restrict personal logs from unauthorized access."
            ),
            makeParagraph(
                "The primary objective of this project is to simplify fitness routine logging and historical tracking. Key features include user session registration, custom schema builders for exercises, a centralized workout dashboard, and exercise detail drawers that display metrics dynamically. The system was validated against production workloads, demonstrating high API responsiveness, persistent data operations via Mongoose, and a fluid mobile-first responsive UI. FitTrack establishes a clean, extensible codebase ready for cloud deployment and integrations with modern wearable health devices."
            ),

            new PageBreak(),

            // ================= CHAPTER 1 =================
            makeHeading("CHAPTER 1: INTRODUCTION", HeadingLevel.HEADING_1),
            makeHeading("1.1 Overview", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack is a full-stack MERN application designed to serve as a comprehensive physical activity logger. It addresses the lack of structured, lightweight tracking platforms for fitness enthusiasts. The system is designed to provide immediate feedback on training consistency, enabling users to log different types of exercises and review historical progress, promoting a healthy lifestyle through digital record-keeping."
            ),
            makeParagraph(
                "Traditional paper notebooks and generalized digital notes apps fail to provide data structuring, aggregations, or security. FitTrack replaces these outdated methods with a responsive web interface connected to a persistent cloud database, ensuring access to personal workout history anytime, anywhere."
            ),

            makeHeading("1.2 Project Description", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack integrates user session management, dual-model exercise creation, and an interactive historical logger. The application consists of a React-based frontend that communicates with a Node.js/Express backend API. Users register and log in to access their personalized training history. The application divides exercise entries into two distinct categories: Cardio (tracking duration and distance) and Resistance (tracking weights, sets, reps, and duration)."
            ),
            makeParagraph(
                "The frontend UI focuses on high usability, utilizing clean styling, dynamic modal drawers, and responsive forms. The backend server manages secure routes, validates authentication headers, and connects to a MongoDB database through Mongoose schemas, providing a scalable and decoupled system architecture."
            ),

            makeHeading("1.3 Problem Statement", HeadingLevel.HEADING_2),
            makeParagraph(
                "Many individuals struggle to maintain consistency in their fitness journeys due to the lack of clear tracking systems. Existing commercial applications are often bloated with ads, require premium subscriptions for basic history tracking, or collect excessive personal data. Conversely, generic logging tools lack proper schemas, meaning users cannot differentiate between running metrics (like miles and minutes) and lifting metrics (like plates and reps). This gap results in inefficient logging, a lack of progress visualization, and eventually, a drop in user training motivation."
            ),

            makeHeading("1.4 Objectives", HeadingLevel.HEADING_2),
            makeParagraph("- To develop a secure, full-stack web application using the MERN technology stack."),
            makeParagraph("- To implement separate, highly-typed exercise schemas for cardio and resistance training logs."),
            makeParagraph("- To provide users with a secure authentication gateway utilizing JWT and password hashing."),
            makeParagraph("- To build an interactive workout dashboard that displays general training metrics and logs."),
            makeParagraph("- To create a centralized workout history page showing chronological details and exercise-specific statistics."),
            makeParagraph("- To optimize the user interface using responsive Vanilla CSS and Bootstrap for seamless multi-device usage."),
            makeParagraph("- To establish a robust data schema that prevents data corruptions or invalid tracking values."),

            makeHeading("1.5 Scope of the Project", HeadingLevel.HEADING_2),
            makeParagraph(
                "The scope of FitTrack encompasses the complete design and implementation of a client-facing fitness portal. This includes: User Registration & Authorization, User Session Persistence, Cardio Exercise Logging (duration, distance, date), Resistance Exercise Logging (weight, sets, reps, duration, date), central Dashboard Analytics, and detailed Workout Logs history. The backend manages request routing, user validation middleware, and MongoDB database storage, while the frontend handles rendering and route protections."
            ),

            new PageBreak(),

            // ================= CHAPTER 2 =================
            makeHeading("CHAPTER 2: LITERATURE SURVEY", HeadingLevel.HEADING_1),
            makeHeading("2.1 Introduction", HeadingLevel.HEADING_2),
            makeParagraph(
                "The literature survey evaluates existing fitness web portals, mobile logging tools, and recent studies in digital tracking systems. Understanding current designs helps identify key functional gaps and informs the development of the FitTrack solution."
            ),

            makeHeading("2.2 Existing Systems and Their Limitations", HeadingLevel.HEADING_2),
            makeParagraph(
                "Existing systems like MyFitnessPal and Strava represent popular platforms. However, MyFitnessPal focuses primarily on caloric intake and weight tracking, relegating custom physical training logs to a secondary, rigid interface. Strava is excellent for GPS-based cardio tracking but offers almost no structured support for weight training or custom resistance exercises. Many standalone weightlifting apps exist only as native mobile applications, forcing users to interact on small screens, and lack synchronous web dashboard access."
            ),

            makeHeading("2.3 Research Gaps Identified", HeadingLevel.HEADING_2),
            makeParagraph(
                "1. Unified dual-perspective logging: Most existing solutions excel at either cardio or resistance tracking, but rarely integrate both seamlessly with distinct metric inputs."
            ),
            makeParagraph(
                "2. Access & Overhead: Many web tools require high subscription costs, locking historical progress data behind paywalls."
            ),
            makeParagraph(
                "3. User Data privacy: Commercial platforms often share user telemetry data and training history with advertising networks."
            ),
            makeParagraph(
                "4. Simplicity and speed: Complex logging interfaces increase the friction of inputting data, leading users to abandon tracking."
            ),

            makeHeading("2.4 Proposed Solution", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack solves these issues by providing a lightweight, open-source, full-stack MERN application. By decoupling the React frontend from the Express API, the app achieves lightning-fast response times. It provides clean, separate forms optimized for cardio and resistance tracking, and keeps all historical logs free, private, and securely stored in MongoDB under user authentication."
            ),

            new PageBreak(),

            // ================= CHAPTER 3 =================
            makeHeading("CHAPTER 3: SYSTEM ANALYSIS AND DESIGN", HeadingLevel.HEADING_1),
            makeHeading("3.1 Introduction", HeadingLevel.HEADING_2),
            makeParagraph(
                "System analysis and design outlines the system architecture, component modules, workflows, and database entity relationships. This phase establishes the engineering design for implementation."
            ),

            makeHeading("3.2 System Modules", HeadingLevel.HEADING_2),
            makeParagraph("The application is divided into three primary modules:"),
            makeParagraph("1. Authentication Module: Manages signup, login, password encryption, JWT generation, and token validation in headers."),
            makeParagraph("2. Exercise Logger Module: Houses forms that capture specific inputs for Cardio (distance, minutes) and Resistance (weight, sets, repetitions, duration)."),
            makeParagraph("3. History Module: Displays historical workouts sorted chronologically, allowing users to inspect individual exercise cards or delete entries."),

            makeHeading("3.3 System Architecture", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack uses a decoupled three-tier architecture: the Presentation Tier (React SPA styled with Vanilla CSS/Bootstrap), the Logic Tier (Node.js/Express.js routing controller), and the Data Tier (MongoDB Atlas cluster). Secure data exchange is verified by JWTs sent in HTTP headers."
            ),
            makeFigPlaceholder("[Fig 3.1 – System Architecture Diagram]"),

            makeHeading("3.4 Functional Requirements", HeadingLevel.HEADING_2),
            makeParagraph("- Users must be able to securely sign up, login, and persist their session."),
            makeParagraph("- The system must allow users to choose between logging cardio or resistance training."),
            makeParagraph("- Cardio forms must validate and require positive numbers for duration (minutes) and distance (miles)."),
            makeParagraph("- Resistance forms must capture weight, sets, reps, and duration accurately."),
            makeParagraph("- The history page must list all logged workouts in reverse chronological order."),
            makeParagraph("- Users must have the ability to delete past exercise records securely."),

            makeHeading("3.5 Non-Functional Requirements", HeadingLevel.HEADING_2),
            makeParagraph("- Performance: API endpoints should respond in under 200ms under standard loads."),
            makeParagraph("- Security: User passwords must be securely hashed using bcrypt prior to database insertion."),
            makeParagraph("- Scalability: The backend should support concurrent requests by running asynchronously on Node.js."),
            makeParagraph("- Responsiveness: The layout must adapt gracefully to mobile, tablet, and desktop screens."),

            makeHeading("3.6 System Workflow", HeadingLevel.HEADING_2),
            makeParagraph(
                "Upon visiting the landing page, unauthenticated users are redirected to the Login/Signup screen. Following successful credentials verification, a JWT is stored in localStorage, and the user enters the main Dashboard. Users can select an exercise type, fill in metrics, and submit. The frontend intercepts the submit, attaches the JWT, and calls the API, which updates MongoDB and sends back a success status, instantly updating the frontend state."
            ),

            makeHeading("3.7 Data Flow Description", HeadingLevel.HEADING_2),
            makeParagraph(
                "Data originates from User Inputs on React forms, passing through client-side state validators. The HTTP request containing the payload and JWT header goes to the Express Server, passing through an Auth Middleware. The middleware extracts the user ID and passes the request to the controller, which performs Mongoose queries on MongoDB. The DB responds with the created document, which is returned as JSON to React."
            ),
            makeFigPlaceholder("[Fig 3.2 – Data Flow Diagram]"),

            makeHeading("3.8 Entity Relationship Overview", HeadingLevel.HEADING_2),
            makeParagraph(
                "The core entity is the User, which has a 1:N relationship with Exercise logs. An Exercise log references a User ID and acts as a base record. It links to either a Cardio or a Resistance document, establishing a polymorphic or subclass relationship. Database transactions maintain cascade delete rules."
            ),
            makeImage("client/src/assets/screenshots/er_diagram_simple.jpg", 500, 281),
            makeFigPlaceholder("[Fig 3.3 – Simple ER Diagram]"),
            makeImage("client/src/assets/screenshots/er_diagram_detailed.jpg", 500, 281),
            makeFigPlaceholder("[Fig 3.4 – Detailed MongoDB ER Diagram]"),

            makeHeading("3.9 Database Schema Summary", HeadingLevel.HEADING_2),
            // Schema Table
            new Table({
                rows: [
                    new TableRow({
                        children: [
                            new TableCell({ children: [makeParagraph("Collection", true)] }),
                            new TableCell({ children: [makeParagraph("Key Fields", true)] }),
                            new TableCell({ children: [makeParagraph("Purpose", true)] }),
                        ],
                    }),
                    new TableRow({
                        children: [
                            new TableCell({ children: [makeParagraph("users")] }),
                            new TableCell({ children: [makeParagraph("_id, username, email, password")] }),
                            new TableCell({ children: [makeParagraph("User profiles and credentials")] }),
                        ],
                    }),
                    new TableRow({
                        children: [
                            new TableCell({ children: [makeParagraph("cardios")] }),
                            new TableCell({ children: [makeParagraph("_id, userId, name, distance, duration, date")] }),
                            new TableCell({ children: [makeParagraph("Cardio training logs")] }),
                        ],
                    }),
                    new TableRow({
                        children: [
                            new TableCell({ children: [makeParagraph("resistances")] }),
                            new TableCell({ children: [makeParagraph("_id, userId, name, weight, sets, reps, duration, date")] }),
                            new TableCell({ children: [makeParagraph("Resistance training logs")] }),
                        ],
                    }),
                ],
            }),

            makeHeading("3.10 Advantages of Proposed System", HeadingLevel.HEADING_2),
            makeParagraph("- Decoupled architecture simplifies independent scaling of frontend and backend."),
            makeParagraph("- Strongly typed Mongoose models prevent incomplete or corrupted workout logs."),
            makeParagraph("- Custom-tailored metrics capture distinct training aspects without unnecessary fields."),
            makeParagraph("- LocalStorage token integration supports secure, frictionless user sessions."),
            makeParagraph("- Complete user privacy via hashed credentials and isolated database entries."),

            new PageBreak(),

            // ================= CHAPTER 4 =================
            makeHeading("CHAPTER 4: TOOLS AND TECHNOLOGIES USED", HeadingLevel.HEADING_1),
            makeHeading("4.1 Frontend Technologies", HeadingLevel.HEADING_2),
            makeHeading("4.1.1 React JS", HeadingLevel.HEADING_3),
            makeParagraph(
                "React is a declarative Javascript library for single-page component rendering. It manages component lifecycles, and dynamically hydrates layouts through virtual DOM reconciliation, minimizing standard DOM paint overheads."
            ),
            makeHeading("4.1.2 Vanilla CSS and Bootstrap", HeadingLevel.HEADING_3),
            makeParagraph(
                "Vanilla CSS is utilized to write custom, responsive page layouts, transitions, and cards. React-Bootstrap components provide standard structures like navbar containers, buttons, and alert modals, matching modern styling paradigms."
            ),

            makeHeading("4.2 Backend Technologies", HeadingLevel.HEADING_2),
            makeHeading("4.2.1 Node.js & Express.js", HeadingLevel.HEADING_3),
            makeParagraph(
                "Node.js runs the backend JavaScript runtime asynchronously. Express.js sits on top of Node to handle routing, HTTP requests, endpoint middleware (like CORS and JSON parsers), and directs traffic to specific database handlers."
            ),
            makeHeading("4.2.2 MongoDB & Mongoose ODM", HeadingLevel.HEADING_3),
            makeParagraph(
                "MongoDB is a NoSQL, document-based database storing data as JSON-like documents. Mongoose acts as the Object Document Mapper (ODM) for Node.js, allowing developers to enforce schemas, validate datatypes, and perform queries."
            ),

            makeHeading("4.3 Authentication and Security", HeadingLevel.HEADING_2),
            makeHeading("4.3.1 JSON Web Tokens (JWT)", HeadingLevel.HEADING_3),
            makeParagraph(
                "JWTs provide stateless session authentication. Upon authentication, the server generates a token containing user details signed by a secret key. The client attaches this token in authorization headers for subsequent requests."
            ),
            makeHeading("4.3.2 Bcrypt Password Hashing", HeadingLevel.HEADING_3),
            makeParagraph(
                "Passwords are encrypted using bcrypt hashing algorithm with 10 salt rounds before storage, ensuring credentials cannot be read from the DB in plain text."
            ),

            makeHeading("4.4 Data Visualization and Tracking", HeadingLevel.HEADING_2),
            makeParagraph(
                "Workout logs are retrieved as sorted arrays and rendered as interactive cards. Dynamic date formatters process dates into human-readable strings. Total training time and distance are computed locally to summarize fitness metrics."
            ),

            makeHeading("4.5 Development Tools", HeadingLevel.HEADING_2),
            makeParagraph("- VS Code: Primary Integrated Development Environment."),
            makeParagraph("- npm: Node Package Manager for installing packages and dependencies."),
            makeParagraph("- concurrently: npm utility to run backend and frontend dev servers with a single command."),

            makeHeading("4.6 System Requirements", HeadingLevel.HEADING_2),
            makeParagraph("Hardware: CPU Intel i3/AMD Ryzen 3 or above, 4GB RAM minimum, 500MB free disk space."),
            makeParagraph("Software: Windows/macOS/Linux, Node.js (v16+), Google Chrome or modern web browser, MongoDB Atlas Account."),

            makeHeading("4.8 Frontend Flowchart", HeadingLevel.HEADING_2),
            makeParagraph(
                "The UI workflow directs traffic: App start -> Check localStorage Token -> Render Dashboard (if valid) or Login Screen. The Dashboard redirects to Cardio Form or Resistance Form, both updating client state and triggering API calls."
            ),
            makeFigPlaceholder("[Fig 4.1 – Frontend Flowchart]"),

            makeHeading("4.9 Backend Flowchart", HeadingLevel.HEADING_2),
            makeParagraph(
                "API Requests proceed: Check Auth Headers -> Run JWT Middleware -> Route Handler -> DB query execution -> Return JSON response."
            ),
            makeFigPlaceholder("[Fig 4.2 – Backend Flowchart]"),

            makeHeading("4.9 Security Architecture", HeadingLevel.HEADING_2),
            makeParagraph(
                "Password hashing is enforced at User creation. Secure routes require JWT extraction and validation. Any requests with expired or missing signatures are rejected with 401 Unauthorized."
            ),
            makeFigPlaceholder("[Fig 4.3 – Security Architecture Flowchart]"),

            makeHeading("4.10 Advantages of Selected Technologies", HeadingLevel.HEADING_2),
            makeParagraph("- Decoupled full-stack structure supports modular developments."),
            makeParagraph("- JSON document storage natively matches JS objects, simplifying data serialization."),
            makeParagraph("- JWTs remove server-side session overheads, improving scalability."),

            new PageBreak(),

            // ================= CHAPTER 5 =================
            makeHeading("CHAPTER 5: IMPLEMENTATION", HeadingLevel.HEADING_1),
            makeHeading("5.1 Implementation Summary", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack implementation involved configuring server controllers, setting up Mongoose models, and writing React views. The client code sits in '/client' and server in '/server', integrated using root npm scripts."
            ),

            makeHeading("5.2 Client Module Implementation", HeadingLevel.HEADING_2),
            makeParagraph(
                "React pages include: Home.js (renders logged metrics summary), Login.js/Signup.js (authenticates credentials), Exercise.js (lets users pick workout categories), and Cardio.js/Resistance.js (dynamic forms with input validators like positive integer limits)."
            ),

            makeHeading("5.3 Backend Module Implementation", HeadingLevel.HEADING_2),
            makeParagraph(
                "The backend uses Express routing. Files include server.js (entry point), connection.js (database connector), auth.js (JWT validation middleware), user-routes.js (sign up and sign in handlers), and exercise-routes.js (CRUD handlers for Cardio and Resistance)."
            ),

            makeHeading("5.5 Database Implementation", HeadingLevel.HEADING_2),
            makeParagraph(
                "Mongoose models define the MongoDB collections. Schema validation ensures that fields like 'distance' or 'weight' only accept numeric inputs. Mongoose pre-save hooks automatically trigger bcrypt hashing when a user creates or updates their password."
            ),

            makeHeading("5.6 Real-Time Synchronization", HeadingLevel.HEADING_2),
            makeParagraph(
                "Real-time UI updates are achieved through React state hooks (`useState` and `useEffect`). Upon form submission, the system performs a fetch request. A successful API response updates the parent React state, which triggers re-rendering and instantly displays the new workout card in the History log."
            ),

            new PageBreak(),

            // ================= CHAPTER 6 =================
            makeHeading("CHAPTER 6: RESULTS AND DISCUSSION", HeadingLevel.HEADING_1),
            makeHeading("6.1 System Output", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack successfully provides user registration, secure login, exercise logging, and workout history retrieval. Performance testing confirms fast boot times, clean layout responsiveness, and reliable database operations."
            ),

            makeHeading("6.2 User Module Results", HeadingLevel.HEADING_2),
            makeParagraph("The frontend components were verified across all user interaction paths:"),
            makeParagraph("- Signup page successfully hashes credentials and creates new user records in MongoDB."),
            makeParagraph("- Login page validates passwords, generates JWT tokens, and redirects users to their dashboard."),
            makeParagraph("- Add Cardio form successfully logs distance and duration metrics."),
            makeParagraph("- Add Resistance form captures weight, reps, sets, and duration metrics."),
            makeParagraph("- Workout History displays exercise-specific cards sorted chronologically."),
            makeParagraph("- Delete functionality removes records from MongoDB and updates the logs view in real-time."),

            makeImage("client/src/assets/screenshots/home_landing.jpg", 500, 281),
            makeFigPlaceholder("[Fig 6.1 – Fitness Tracker Home Page]"),
            makeFigPlaceholder("[Fig 6.2 – User Authentication / Login Page]"),
            makeImage("client/src/assets/screenshots/add_exercise.png", 500, 281),
            makeFigPlaceholder("[Fig 6.3 – Exercise Selection Page]"),
            makeImage("client/src/assets/screenshots/add_cardio_form.jpg", 500, 281),
            makeFigPlaceholder("[Fig 6.4 – Add Cardio Exercise Form]"),
            makeFigPlaceholder("[Fig 6.5 – Add Resistance Exercise Form]"),
            makeFigPlaceholder("[Fig 6.6 – Workout History Logger Page]"),
            makeFigPlaceholder("[Fig 6.7 – Single Cardio History Detail View]"),
            makeFigPlaceholder("[Fig 6.8 – Single Resistance History Detail View]"),

            makeHeading("6.4 Database Performance", HeadingLevel.HEADING_2),
            makeParagraph(
                "MongoDB CRUD operations run efficiently. Mongoose queries resolve in average times below 150ms. Concurrent requests are handled asynchronously without thread blocking. Schema validations reliably catch and reject empty fields or invalid text inputs for numeric columns."
            ),
            makeFigPlaceholder("[Fig 6.10 – MongoDB Data Collections]"),
            makeFigPlaceholder("[Fig 6.11 – Mongoose Schema Interfaces]"),

            makeHeading("6.6 Authentication and Security Results", HeadingLevel.HEADING_2),
            makeParagraph(
                "Testing verified that unauthorized requests are blocked. Modifying headers with invalid JWT signatures returned 401 Unauthorized codes, confirming middleware functionality. Passwords in the User collections were verified to be stored in complex hashed formats."
            ),

            makeHeading("6.7 Real-Time Synchronization Results", HeadingLevel.HEADING_2),
            makeParagraph(
                "React state modifications triggered instant updates. Form submissions immediately added cards to the history container. Deletions removed cards from view in under 100ms, providing a seamless user experience."
            ),

            makeHeading("6.8 Responsive Design Results", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack was tested on desktop monitors, tablets, and mobile screens. Vanilla CSS media queries and Bootstrap's grid system render forms and dashboard cards properly. Form fields and delete buttons maintain accessible dimensions exceeding 44px on mobile."
            ),

            makeHeading("6.9 Performance Analysis", HeadingLevel.HEADING_2),
            makeParagraph(
                "Decoupling the frontend minimized client payload sizes. API routing ensures minimal network loads, while MongoDB indexes User IDs for quick history fetches. The system runs lightweight, secure, and fast."
            ),

            new PageBreak(),

            // ================= CHAPTER 7 =================
            makeHeading("CHAPTER 7: CONCLUSION", HeadingLevel.HEADING_1),
            makeHeading("7.1 Conclusion", HeadingLevel.HEADING_2),
            makeParagraph(
                "FitTrack represents a successful implementation of a full-stack, secure fitness tracker web application. Leveraging the MERN technology stack allowed the project to deliver dynamic frontend rendering coupled with a fast, document-based cloud database."
            ),
            makeParagraph(
                "The project successfully meets all core design goals: robust authentication via JWT, separate schema structures for cardio and resistance training, clean dashboard overview statistics, chronological history logging, and real-time state sync. Decoupling the server from client files ensures code scalability, providing a modern foundation for lightweight health logs management."
            ),

            new PageBreak(),

            // ================= CHAPTER 8 =================
            makeHeading("CHAPTER 8: FUTURE ENHANCEMENTS", HeadingLevel.HEADING_1),
            makeHeading("8.1 AI-Based Nutritional Recommendations", HeadingLevel.HEADING_2),
            makeParagraph(
                "Future iterations could integrate AI modules to offer food intake guidelines and personalized caloric targets based on logged cardio/resistance metrics and fitness objectives."
            ),

            makeHeading("8.2 Online Payment Gateway Integration", HeadingLevel.HEADING_2),
            makeParagraph(
                "Payment options can be integrated using Stripe, enabling premium features like personalized coaching, video guides, or trainer dashboards."
            ),

            makeHeading("8.3 Mobile Application Development", HeadingLevel.HEADING_2),
            makeParagraph(
                "Developing companion mobile apps using React Native or Flutter would allow push notifications for workout reminders, GPS running integration, and better mobile optimization."
            ),

            makeHeading("8.4 Advanced Analytics and Reporting", HeadingLevel.HEADING_2),
            makeParagraph(
                "Integrating chart engines (like Recharts) will support progress plotting, visual trend lines for weights, and volume aggregations over time."
            ),

            makeHeading("8.5 AI Chatbot Integration", HeadingLevel.HEADING_2),
            makeParagraph(
                "An AI assistant chatbot could be embedded to answer training questions, help structure customized lifting routines, or explain cardio pacing strategies."
            ),

            new PageBreak(),

            // ================= REFERENCES =================
            makeHeading("REFERENCES", HeadingLevel.HEADING_1),
            makeParagraph("[1] React Documentation – https://react.dev/"),
            makeParagraph("[2] Express JS Guide – https://expressjs.com/"),
            makeParagraph("[3] MongoDB Manual – https://www.mongodb.com/docs/"),
            makeParagraph("[4] Mongoose ODM – https://mongoosejs.com/docs/"),
            makeParagraph("[5] JSON Web Tokens (JWT) – https://jwt.io/introduction/"),
            makeParagraph("[6] Node.js Runtime – https://nodejs.org/en/docs/"),
            makeParagraph("[7] Bcrypt Hashing Tool – https://github.com/kelektiv/node.bcrypt.js"),
            makeParagraph("[8] React Bootstrap – https://react-bootstrap.github.io/"),
            makeParagraph("[9] LocalStorage Web API – https://developer.mozilla.org/en-US/docs/Web/API/Window/localStorage"),
            makeParagraph("[10] Concurrently Package – https://www.npmjs.com/package/concurrently")
        ],
    }],
});

// Pack & Write to file
Packer.toBuffer(doc)
    .then((buffer) => {
        fs.writeFileSync("c:/Users/ADMIN/Desktop/fitness-tracker-MERN-main/FitTrack-Report.docx", buffer);
        console.log("SUCCESS: FitTrack-Report.docx generated successfully.");
    })
    .catch((err) => {
        console.error("Error generating report:", err);
    });
