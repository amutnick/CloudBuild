/**
 * Data Generator Module
 * Generates pseudo-data for Excel sheets with dynamic header awareness
 */

const DataGenerator = {
  // Data pools for generating realistic pseudo-data
  firstNames: [
    "James", "Mary", "John", "Patricia", "Robert", "Jennifer", "Michael", "Linda",
    "William", "Elizabeth", "David", "Barbara", "Richard", "Susan", "Joseph",
    "Jessica", "Thomas", "Sarah", "Charles", "Karen", "Christopher", "Lisa",
    "Daniel", "Nancy", "Matthew", "Betty", "Anthony", "Margaret", "Mark", "Sandra",
    "Donald", "Ashley", "Steven", "Kimberly", "Paul", "Emily", "Andrew", "Donna",
    "Joshua", "Michelle", "Kenneth", "Dorothy", "Kevin", "Carol", "Brian", "Amanda",
    "George", "Melissa", "Timothy", "Deborah", "Ronald", "Stephanie", "Edward",
    "Rebecca", "Jason", "Sharon", "Jeffrey", "Laura", "Ryan", "Cynthia", "Jacob",
    "Kathleen", "Gary", "Amy", "Nicholas", "Angela", "Eric", "Shirley", "Jonathan",
    "Anna", "Stephen", "Brenda", "Larry", "Pamela", "Justin", "Emma", "Scott",
    "Nicole", "Brandon", "Helen", "Ripley", "Deckard", "Leela", "Archer", "Nyota",
    "Data", "Soren", "Jadzia", "Gaius", "Seven", "Kaylee", "Zoe", "Mando", "Rey",
    "Finn", "Casper", "River", "Malcolm", "Aeryn", "Kara", "Tuvok", "Baltar",
    "Korben", "Leeloo"
  ],

  lastNames: [
    "Smith", "Johnson", "Williams", "Brown", "Jones", "Garcia", "Miller", "Davis",
    "Rodriguez", "Martinez", "Hernandez", "Lopez", "Gonzalez", "Wilson", "Anderson",
    "Thomas", "Taylor", "Moore", "Jackson", "Martin", "Lee", "Perez", "Thompson",
    "White", "Harris", "Sanchez", "Clark", "Ramirez", "Lewis", "Robinson", "Walker",
    "Young", "Allen", "King", "Wright", "Scott", "Torres", "Nguyen", "Hill", "Flores",
    "Green", "Adams", "Nelson", "Baker", "Hall", "Rivera", "Campbell", "Mitchell",
    "Carter", "Roberts", "Gomez", "Phillips", "Evans", "Turner", "Diaz", "Parker",
    "Cruz", "Edwards", "Collins", "Reyes", "Stewart", "Morris", "Morales", "Murphy",
    "Skywalker", "Kenobi", "Solo", "Organa", "Tennant", "Summers", "Spock", "Picard",
    "Riker", "Data", "Kirk", "Sato", "Yar", "Tuvok", "Ripley", "Hicks", "Connor",
    "Reyes", "Anders", "Thrace", "Valerian", "Mordin", "Shepard", "Janeway"
  ],

  institutions: [
    "Harvard University", "Stanford University", "MIT", "Yale University",
    "Princeton University", "Columbia University", "University of Chicago",
    "University of Pennsylvania", "Cornell University", "Duke University",
    "Northwestern University", "Johns Hopkins University", "UC Berkeley", "UCLA",
    "University of Michigan", "Carnegie Mellon University", "New York University",
    "London School of Economics", "Oxford University", "Cambridge University",
    "ETH Zurich", "University of Toronto", "McGill University", "University of Melbourne",
    "National University of Singapore", "Tsinghua University", "University of Tokyo",
    "Seoul National University", "Technical University of Munich", "Sorbonne University",
    "Galactic Federation", "Weyland-Yutani Corporation", "Nuka-Cola R&D Labs",
    "Starfleet Command", "Tyrell Corporation", "Cyberdyne Systems", "The Citadel Council",
    "Red Planet Mining Co.", "United Earth Space Agency", "Zion Tech Collective",
    "Blue Sun Corporation", "Terraform Industries", "Interstellar Alliance",
    "Blade Runner Unit 9", "Nova Robotics", "Starkiller Research Wing",
    "Arcadia Deep Space Institute", "Outer Rim Security Force", "Solaris Exploration Group",
    "Sentinel AI Division", "Quantum Slipstream Labs", "Galaxion Transport Authority",
    "Nebula BioSystems", "Starforge Shipyards"
  ],

  states: ["AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA", "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ", "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY"],
  countries: ["United States", "Canada", "United Kingdom", "Germany", "France", "Australia", "Japan", "China", "India", "Brazil", "Mexico", "Spain", "Italy", "Netherlands", "Sweden", "Switzerland", "South Korea", "Singapore"],
  cities: ["New York", "Los Angeles", "Chicago", "Houston", "Phoenix", "Philadelphia", "San Antonio", "San Diego", "Dallas", "San Jose", "Austin", "Jacksonville", "Fort Worth", "Columbus", "Charlotte", "Seattle", "Denver", "Boston", "Toronto", "London", "Paris", "Berlin", "Tokyo", "Sydney", "Mumbai"],
  streets: ["Main Street", "Oak Avenue", "Maple Drive", "Washington Boulevard", "Park Lane", "Church Street", "High Street", "Mill Road", "Lake Drive", "Hill Avenue", "River Road", "Forest Lane", "Cedar Street", "Pine Avenue", "Elm Street", "Sunset Boulevard"],

  getRandomItem(arr) {
    return arr[Math.floor(Math.random() * arr.length)];
  },

  generateFirstName() {
    return this.getRandomItem(this.firstNames);
  },

  generateLastName() {
    return this.getRandomItem(this.lastNames);
  },

  /**
   * Generate a random email address
   * @param {string} firstName
   * @param {string} lastName
   * @param {string} domain - Target domain if replace-all
   * @param {string} emailMode - "replace-all" or "preserve-domain"
   * @param {string} originalEmail - The cell's existing value to parse domain from
   */
   generateEmail(firstName, lastName, domain = "example.com", emailMode = "replace-all", originalEmail = "") {
     const fName = firstName || this.generateFirstName();
     const lName = lastName || this.generateLastName();
     const format = `${fName.toLowerCase()}.${lName.toLowerCase()}`;
 
     if (emailMode === "preserve-domain") {
       if (originalEmail && typeof originalEmail === "string" && originalEmail.includes("@") && !originalEmail.startsWith("=")) {
         const parts = originalEmail.split("@");
         if (parts.length > 1 && parts[1].trim().length > 0) {
           const extractedDomain = parts[1].trim();
           // Avoid returning broken formula or ref strings if cell contained error
           if (!extractedDomain.includes("!") && !extractedDomain.includes("#")) {
             return `${format}@${extractedDomain}`;
           }
         }
       }
       const fallbackDomain = (domain || "example.com").replace(/^@/, '');
       return `${format}@${fallbackDomain}`;
     }
 
     const cleanDomain = (domain || "example.com").replace(/^@/, '');
     return `${format}@${cleanDomain}`;
   },

  generateInstitution() {
    return this.getRandomItem(this.institutions);
  },

  generateDate(startDate, endDate) {
    const start = startDate || new Date(Date.now() - 5 * 365 * 24 * 60 * 60 * 1000);
    const end = endDate || new Date();
    const timestamp = start.getTime() + Math.random() * (end.getTime() - start.getTime());
    const date = new Date(timestamp);

    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, "0");
    const day = String(date.getDate()).padStart(2, "0");

    return `${year}-${month}-${day}`;
  },

  generateBoolean() {
    return Math.random() > 0.5;
  },

  generatePhone() {
    const areaCode = Math.floor(Math.random() * 800) + 200;
    const prefix = Math.floor(Math.random() * 800) + 200;
    const line = Math.floor(Math.random() * 9000) + 1000;
    return `(${areaCode}) ${prefix}-${line}`;
  },

  generateAddress() {
    const streetNum = Math.floor(Math.random() * 9999) + 1;
    const street = this.getRandomItem(this.streets);
    const city = this.getRandomItem(this.cities);
    const state = this.getRandomItem(this.states);
    const zip = Math.floor(Math.random() * 89999) + 10000;

    return `${streetNum} ${street}, ${city}, ${state} ${zip}`;
  },

  generateCustomID() {
    const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";
    let result = "";
    for (let i = 0; i < 8; i++) {
      result += chars.charAt(Math.floor(Math.random() * chars.length));
    }
    return result;
  },

  generateCustomNumber(min = 1000, max = 99999) {
    return Math.floor(Math.random() * (max - min + 1)) + min;
  },

  generateCustomText(headerName) {
    const descriptors = ["Alpha", "Beta", "Gamma", "Delta", "Primary", "Secondary", "Standard", "Core", "Global", "Nexus"];
    return `${this.getRandomItem(descriptors)} ${this.normalizeHeader(headerName) || 'Val'}`;
  },

  generateEmptySheet(cols, rows, headers = null) {
    const data = [];

    if (headers && headers.length > 0) {
      data.push(headers.slice(0, cols));
      for (let i = 1; i <= rows; i++) {
        const row = new Array(Math.min(cols, headers.length)).fill("");
        data.push(row);
      }
    } else {
      const defaultHeaders = [];
      for (let i = 0; i < cols; i++) {
        defaultHeaders.push(this.columnIndexToLetter(i + 1));
      }
      data.push(defaultHeaders);

      for (let i = 0; i < rows; i++) {
        data.push(new Array(cols).fill(""));
      }
    }

    return data;
  },

  columnIndexToLetter(index) {
    let letter = "";
    while (index > 0) {
      let rem = (index - 1) % 26;
      letter = String.fromCharCode(65 + rem) + letter;
      index = Math.floor((index - 1) / 26);
    }
    return letter;
  },

  normalizeHeader(str) {
    if (!str) return "";
    return String(str)
      .toLowerCase()
      .trim()
      .replace(/[^a-z0-9]/g, "");
  },

  headersMatch(header1, header2) {
    if (!header1 || !header2) return false;
    const h1 = String(header1).trim().toLowerCase();
    const h2 = String(header2).trim().toLowerCase();
    if (h1 === h2) return true;

    const norm1 = this.normalizeHeader(header1);
    const norm2 = this.normalizeHeader(header2);
    if (!norm1 || !norm2) return false;
    if (norm1 === norm2) return true;

    if (norm1.length >= 4 && norm2.length >= 4) {
      if (norm1.includes(norm2) || norm2.includes(norm1)) return true;
    }

    return false;
  },

  detectFieldType(header) {
    if (!header) return "custom";
    const norm = this.normalizeHeader(header);
    const raw = String(header).toLowerCase();

    if (norm.includes("email") || norm.includes("mail")) return "email";
    if (norm.includes("firstname") || norm.includes("fname") || raw.includes("first name") || norm.includes("givenname")) return "firstName";
    if (norm.includes("lastname") || norm.includes("lname") || raw.includes("last name") || norm.includes("surname") || norm.includes("familyname")) return "lastName";
    if (norm.includes("name") && !norm.includes("first") && !norm.includes("last")) return "name";
    if (norm.includes("institution") || norm.includes("company") || norm.includes("agency") || norm.includes("organization") || norm.includes("org") || norm.includes("school") || norm.includes("university") || norm.includes("employer") || norm.includes("department") || norm.includes("dept")) return "institution";
    if (norm.includes("date") || norm.includes("timestamp") || norm.includes("dob") || norm.includes("time") || norm.includes("created") || norm.includes("updated") || norm.includes("hire")) return "date";
    if (norm.includes("active") || norm.includes("bool") || norm.includes("flag") || norm.includes("enabled") || norm.includes("status")) return "boolean";
    if (norm.includes("phone") || norm.includes("tel") || norm.includes("mobile") || norm.includes("cell")) return "phone";
    if (norm.includes("address") || norm.includes("street") || norm.includes("city") || norm.includes("state") || norm.includes("zip") || norm.includes("location")) return "address";
    if (norm.includes("id") || norm.includes("code") || norm.includes("uuid") || norm.includes("key") || norm.includes("ssn") || norm.includes("identifier") || norm.includes("jobid")) return "id";
    if (norm.includes("amount") || norm.includes("salary") || norm.includes("price") || norm.includes("score") || norm.includes("total") || norm.includes("qty") || norm.includes("quantity") || norm.includes("num") || norm.includes("count")) return "number";

    return "custom";
  },

    generateFromHeaders(headers, rowCount = 100, options = {}) {
     const {
       selectedCols = [],
       currentData = [],
       emailDomain = "example.com",
       emailMode = "replace-all",
       preserveDomain = false,
     } = options;

     const data = [headers];
     const fieldTypes = headers.map((h) => this.detectFieldType(h));

     const existingRows = currentData.length > 1 ? currentData.length - 1 : 0;
     const numRows = Math.max(rowCount, existingRows);

     for (let rowIdx = 1; rowIdx <= numRows; rowIdx++) {
       const origRow = (currentData && currentData[rowIdx]) ? currentData[rowIdx] : [];
       const newRow = [];

       let fName = "", lName = "";

       headers.forEach((h, colIdx) => {
         if (selectedCols.includes(colIdx)) {
           const type = fieldTypes[colIdx];
           if (type === "firstName" && !fName) fName = this.generateFirstName();
           if (type === "lastName" && !lName) lName = this.generateLastName();
         }
       });

       headers.forEach((header, colIdx) => {
         if (!selectedCols.includes(colIdx)) {
           newRow.push(origRow[colIdx] !== undefined ? origRow[colIdx] : "");
           return;
         }

         const fieldType = fieldTypes[colIdx];
         const origVal = origRow[colIdx] !== undefined ? String(origRow[colIdx]) : "";

         switch (fieldType) {
           case "firstName":
             if (!fName) fName = this.generateFirstName();
             newRow.push(fName);
             break;
           case "lastName":
             if (!lName) lName = this.generateLastName();
             newRow.push(lName);
             break;
           case "name":
             const fullName = `${fName || this.generateFirstName()} ${lName || this.generateLastName()}`;
             newRow.push(fullName);
             break;
           case "email":
             const eFName = fName || this.generateFirstName();
             const eLName = lName || this.generateLastName();
             const mode = preserveDomain ? "preserve-domain" : emailMode;
             newRow.push(this.generateEmail(eFName, eLName, emailDomain, mode, origVal));
             break;
           case "institution":
             newRow.push(this.generateInstitution());
             break;
           case "date":
             newRow.push(this.generateDate());
             break;
           case "boolean":
             newRow.push(this.generateBoolean());
             break;
           case "phone":
             newRow.push(this.generatePhone());
             break;
           case "address":
             newRow.push(this.generateAddress());
             break;
           case "id":
             newRow.push(this.generateCustomID());
             break;
           case "number":
             newRow.push(this.generateCustomNumber());
             break;
           default:
             newRow.push(this.generateCustomText(header));
             break;
         }
       });

       data.push(newRow);
     }

     return data;
   },

   /**
    * Deterministic hash function for seeding pseudo generation
    * @param {string} str - Input string to hash
    * @returns {number} - Hash value
    */
   hashString(str) {
     if (!str) return 0;
     let hash = 0;
     const s = String(str);
     for (let i = 0; i < s.length; i++) {
       const char = s.charCodeAt(i);
       hash = ((hash << 5) - hash) + char;
       hash = hash & hash; // Convert to 32-bit integer
     }
     return Math.abs(hash);
   },

   /**
    * Seeded pseudo-random number generator (mulberry32)
    * @param {number} seed - Seed value
    * @returns {function} - Random function returning [0, 1)
    */
   seededRandom(seed) {
     let s = seed | 0;
     return function() {
       s |= 0;
       s = s + 0x6D2B79F5 | 0;
       let t = Math.imul(s ^ s >>> 15, 1 | s);
       t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
       return ((t ^ t >>> 14) >>> 0) / 4294967296;
     };
   },

   /**
    * Generate pseudo values for a single individual deterministically
    * @param {string} individualKey - Unique identifier for the individual
    * @param {object} columnSelections - Column selection map {colIndex: true/false, emailMode_N: 'replace-all'|'preserve-domain'}
    * @param {object} options - Additional options (masterSheet, sheetData)
    * @returns {object} - Pseudo object with pseudoKey, pseudoFirstName, pseudoLastName, pseudoEmail, pseudoUsername, etc.
    */
   generatePseudoForIndividual(individualKey, columnSelections, options = {}) {
     const seed = this.hashString(individualKey);
     const rng = this.seededRandom(seed);

     const pseudo = {};
     pseudo.pseudoKey = `PSEUDO-${String(seed).padStart(8, '0')}`;

     // Generate pseudo first/last name using seeded RNG
     const fName = this.firstNames[Math.floor(rng() * this.firstNames.length)];
     const lName = this.lastNames[Math.floor(rng() * this.lastNames.length)];
     pseudo.pseudoFirstName = fName;
     pseudo.pseudoLastName = lName;

     // Generate pseudo email
     const emailMode = options.emailMode || 'replace-all';
     const emailDomain = options.emailDomain || 'example.com';
     const preserveDomain = emailMode === 'preserve-domain';

     if (preserveDomain && options.originalEmail) {
       const origEmail = String(options.originalEmail);
       if (origEmail.includes('@') && !origEmail.startsWith('=')) {
         const parts = origEmail.split('@');
         if (parts.length > 1 && parts[1].trim().length > 0) {
           const domain = parts[1].trim();
           if (!domain.includes('!') && !domain.includes('#')) {
             pseudo.pseudoEmail = `${fName.toLowerCase()}.${lName.toLowerCase()}@${domain}`;
           }
         }
       }
       if (!pseudo.pseudoEmail) {
         pseudo.pseudoEmail = `${fName.toLowerCase()}.${lName.toLowerCase()}@${emailDomain.replace(/^@/, '')}`;
       }
     } else {
       pseudo.pseudoEmail = `${fName.toLowerCase()}.${lName.toLowerCase()}@${emailDomain.replace(/^@/, '')}`;
     }

     // Generate pseudo username
     const usernameChars = "abcdefghijklmnopqrstuvwxyz0123456789";
     let username = '';
     for (let i = 0; i < 8; i++) {
       username += usernameChars[Math.floor(rng() * usernameChars.length)];
     }
     pseudo.pseudoUsername = username;

     return pseudo;
   },

   /**
    * Generate pseudo identities for all sampled individuals deterministically
    * @param {Array} individuals - Array of individual objects with key values
    * @param {string} keyColumn - The key column name
    * @param {object} columnSelections - Column selection map
    * @param {object} options - Additional options
    * @returns {Map} - Map of individual key to pseudo object
    */
    generateAllPseudoIdentities(individuals, keyColumn, columnSelections, options = {}) {
      const pseudoMap = new Map();

      individuals.forEach(ind => {
        const key = String(ind._key || ind[keyColumn] || '');
        if (!key) return;

        // Determine email mode for this individual's email column
        const emailMode = columnSelections?.[`emailMode_email`] || 'replace-all';
        const emailDomain = options.emailDomain || 'example.com';

        const pseudo = this.generatePseudoForIndividual(key, columnSelections, {
          emailMode,
          emailDomain,
          originalEmail: ind['E-Mail'] || ind['Email'] || ''
        });

        pseudoMap.set(key, pseudo);
      });

      return pseudoMap;
    }
};

if (typeof module !== "undefined" && module.exports) {
  module.exports = DataGenerator;
}