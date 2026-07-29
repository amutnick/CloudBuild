/**
 * Data Generator Module
 * Generates pseudo-data for Excel sheets
 */

const DataGenerator = {
    // Data pools for generating realistic pseudo-data
    firstNames: [
        'James', 'Mary', 'John', 'Patricia', 'Robert', 'Jennifer', 'Michael', 'Linda',
        'William', 'Elizabeth', 'David', 'Barbara', 'Richard', 'Susan', 'Joseph', 'Jessica',
        'Thomas', 'Sarah', 'Charles', 'Karen', 'Christopher', 'Lisa', 'Daniel', 'Nancy',
        'Matthew', 'Betty', 'Anthony', 'Margaret', 'Mark', 'Sandra', 'Donald', 'Ashley',
        'Steven', 'Kimberly', 'Paul', 'Emily', 'Andrew', 'Donna', 'Joshua', 'Michelle',
        'Kenneth', 'Dorothy', 'Kevin', 'Carol', 'Brian', 'Amanda', 'George', 'Melissa',
        'Timothy', 'Deborah', 'Ronald', 'Stephanie', 'Edward', 'Rebecca', 'Jason', 'Sharon',
        'Jeffrey', 'Laura', 'Ryan', 'Cynthia', 'Jacob', 'Kathleen', 'Gary', 'Amy',
        'Nicholas', 'Angela', 'Eric', 'Shirley', 'Jonathan', 'Anna', 'Stephen', 'Brenda',
        'Larry', 'Pamela', 'Justin', 'Emma', 'Scott', 'Nicole', 'Brandon', 'Helen'
    ],

    lastNames: [
        'Smith', 'Johnson', 'Williams', 'Brown', 'Jones', 'Garcia', 'Miller', 'Davis',
        'Rodriguez', 'Martinez', 'Hernandez', 'Lopez', 'Gonzalez', 'Wilson', 'Anderson',
        'Thomas', 'Taylor', 'Moore', 'Jackson', 'Martin', 'Lee', 'Perez', 'Thompson',
        'White', 'Harris', 'Sanchez', 'Clark', 'Ramirez', 'Lewis', 'Robinson', 'Walker',
        'Young', 'Allen', 'King', 'Wright', 'Scott', 'Torres', 'Nguyen', 'Hill', 'Flores',
        'Green', 'Adams', 'Nelson', 'Baker', 'Hall', 'Rivera', 'Campbell', 'Mitchell',
        'Carter', 'Roberts', 'Gomez', 'Phillips', 'Evans', 'Turner', 'Diaz', 'Parker',
        'Cruz', 'Edwards', 'Collins', 'Reyes', 'Stewart', 'Morris', 'Morales', 'Murphy'
    ],

    institutions: [
        'Harvard University', 'Stanford University', 'MIT', 'Yale University',
        'Princeton University', 'Columbia University', 'University of Chicago',
        'University of Pennsylvania', 'Cornell University', 'Duke University',
        'Northwestern University', 'Johns Hopkins University', 'UC Berkeley',
        'UCLA', 'University of Michigan', 'Carnegie Mellon University',
        'New York University', 'London School of Economics', 'Oxford University',
        'Cambridge University', 'ETH Zurich', 'University of Toronto',
        'McGill University', 'University of Melbourne', 'National University of Singapore',
        'Tsinghua University', 'University of Tokyo', 'Seoul National University',
        'Technical University of Munich', 'Sorbonne University'
    ],

    countries: [
        'United States', 'Canada', 'United Kingdom', 'Germany', 'France',
        'Australia', 'Japan', 'China', 'India', 'Brazil', 'Mexico', 'Spain',
        'Italy', 'Netherlands', 'Sweden', 'Switzerland', 'South Korea', 'Singapore'
    ],

    cities: [
        'New York', 'Los Angeles', 'Chicago', 'Houston', 'Phoenix', 'Philadelphia',
        'San Antonio', 'San Diego', 'Dallas', 'San Jose', 'Austin', 'Jacksonville',
        'Fort Worth', 'Columbus', 'Charlotte', 'Seattle', 'Denver', 'Boston',
        'Toronto', 'London', 'Paris', 'Berlin', 'Tokyo', 'Sydney', 'Mumbai'
    ],

    streets: [
        'Main Street', 'Oak Avenue', 'Maple Drive', 'Washington Boulevard',
        'Park Lane', 'Church Street', 'High Street', 'Mill Road',
        'Lake Drive', 'Hill Avenue', 'River Road', 'Forest Lane',
        'Cedar Street', 'Pine Avenue', 'Elm Street', 'Sunset Boulevard'
    ],

    /**
     * Get a random item from an array
     */
    getRandomItem(arr) {
        return arr[Math.floor(Math.random() * arr.length)];
    },

    /**
     * Generate a random first name
     */
    generateFirstName() {
        return this.getRandomItem(this.firstNames);
    },

    /**
     * Generate a random last name
     */
    generateLastName() {
        return this.getRandomItem(this.lastNames);
    },

    /**
     * Generate a random email address
     * @param {string} firstName - First name
     * @param {string} lastName - Last name
     * @param {string} domain - Email domain
     */
    generateEmail(firstName, lastName, domain) {
        const formats = [
            `${firstName.toLowerCase()}.${lastName.toLowerCase()}`,
            `${firstName.toLowerCase()}${lastName.toLowerCase()}`,
            `${firstName.toLowerCase().charAt(0)}${lastName.toLowerCase()}`,
            `${firstName.toLowerCase()}.${lastName.toLowerCase()}${Math.floor(Math.random() * 100)}`
        ];
        const format = this.getRandomItem(formats);
        return `${format}@${domain}`;
    },

    /**
     * Generate a random institution
     */
    generateInstitution() {
        return this.getRandomItem(this.institutions);
    },

    /**
     * Generate a random date
     * @param {Date} startDate - Start date (default: 5 years ago)
     * @param {Date} endDate - End date (default: today)
     */
    generateDate(startDate, endDate) {
        const start = startDate || new Date(Date.now() - 5 * 365 * 24 * 60 * 60 * 1000);
        const end = endDate || new Date();
        const timestamp = start.getTime() + Math.random() * (end.getTime() - start.getTime());
        const date = new Date(timestamp);
        
        // Format as YYYY-MM-DD
        const year = date.getFullYear();
        const month = String(date.getMonth() + 1).padStart(2, '0');
        const day = String(date.getDate()).padStart(2, '0');
        
        return `${year}-${month}-${day}`;
    },

    /**
     * Generate a random boolean value
     */
    generateBoolean() {
        return Math.random() > 0.5;
    },

    /**
     * Generate a random phone number
     */
    generatePhone() {
        const areaCode = Math.floor(Math.random() * 800) + 200;
        const prefix = Math.floor(Math.random() * 800) + 200;
        const line = Math.floor(Math.random() * 9000) + 1000;
        return `(${areaCode}) ${prefix}-${line}`;
    },

    /**
     * Generate a random address
     */
    generateAddress() {
        const streetNum = Math.floor(Math.random() * 9999) + 1;
        const street = this.getRandomItem(this.streets);
        const city = this.getRandomItem(this.cities);
        const state = this.getRandomItem(this.countries);
        const zip = Math.floor(Math.random() * 89999) + 10000;
        
        return `${streetNum} ${street}, ${city}, ${state} ${zip}`;
    },

    /**
     * Generate pseudo-data rows
     * @param {number} count - Number of rows to generate
     * @param {Object} options - Options for which fields to include
     * @returns {Array<Array>} 2D array of data with headers
     */
    generateData(count, options = {}) {
        const {
            firstName = true,
            lastName = true,
            email = true,
            emailDomain = 'example.com',
            institution = true,
            dates = true,
            boolean = false,
            phone = false,
            address = false
        } = options;

        const headers = [];
        if (firstName) headers.push('First Name');
        if (lastName) headers.push('Last Name');
        if (email) headers.push('E-Mail');
        if (institution) headers.push('Institution');
        if (dates) headers.push('Date');
        if (boolean) headers.push('Active');
        if (phone) headers.push('Phone');
        if (address) headers.push('Address');

        const data = [headers];

        for (let i = 0; i < count; i++) {
            const row = [];
            const fName = firstName ? this.generateFirstName() : '';
            const lName = lastName ? this.generateLastName() : '';

            if (firstName) row.push(fName);
            if (lastName) row.push(lName);
            if (email) row.push(this.generateEmail(fName, lName, emailDomain));
            if (institution) row.push(this.generateInstitution());
            if (dates) row.push(this.generateDate());
            if (boolean) row.push(this.generateBoolean());
            if (phone) row.push(this.generatePhone());
            if (address) row.push(this.generateAddress());

            data.push(row);
        }

        return data;
    },

    /**
     * Generate empty sheet structure
     * @param {number} cols - Number of columns
     * @param {number} rows - Number of rows
     * @param {Array<string>} headers - Optional custom headers
     * @returns {Array<Array>} 2D array with headers and empty cells
     */
    generateEmptySheet(cols, rows, headers = null) {
        const data = [];
        
        if (headers && headers.length > 0) {
            data.push(headers.slice(0, cols));
            for (let i = 1; i <= rows; i++) {
                const row = new Array(Math.min(cols, headers.length)).fill('');
                data.push(row);
            }
        } else {
            // Generate default column headers (A, B, C, ...)
            const defaultHeaders = [];
            for (let i = 0; i < cols; i++) {
                defaultHeaders.push(String.fromCharCode(65 + (i % 26)) + (i >= 26 ? Math.floor(i / 26) : ''));
            }
            data.push(defaultHeaders);
            
            for (let i = 0; i < rows; i++) {
                data.push(new Array(cols).fill(''));
            }
        }

        return data;
    }
};

// Export for use in other modules
if (typeof module !== 'undefined' && module.exports) {
    module.exports = DataGenerator;
}
