/**
 * Data Generator Module
 * Generates pseudo-data for Excel sheets with various options
 */

const DataGenerator = {
    // Data pools for generating realistic pseudo-data
    firstNames: [
        'James', 'Mary', 'John', 'Patricia', 'Robert', 'Jennifer', 'Michael', 'Linda',
        'William', 'Elizabeth', 'David', 'Barbara', 'Richard', 'Susan', 'Joseph', 'Jessica',
        'Thomas', 'Sarah', 'Charles', 'Karen', 'Christopher', 'Lisa', 'Daniel', 'Nancy',
        'Matthew', 'Betty', 'Anthony', 'Margaret', 'Donald', 'Sandra', 'Mark', 'Ashley',
        'Paul', 'Kimberly', 'Steven', 'Emily', 'Andrew', 'Donna', 'Kenneth', 'Michelle',
        'Joshua', 'Dorothy', 'Kevin', 'Carol', 'Brian', 'Amanda', 'George', 'Melissa',
        'Edward', 'Deborah', 'Ronald', 'Stephanie', 'Timothy', 'Rebecca', 'Jason', 'Sharon',
        'Jeffrey', 'Laura', 'Ryan', 'Cynthia', 'Jacob', 'Kathleen', 'Gary', 'Amy',
        'Nicholas', 'Angela', 'Eric', 'Shirley', 'Jonathan', 'Anna', 'Stephen', 'Brenda'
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
        'Harvard University', 'Stanford University', 'MIT', 'Yale University', 'Princeton University',
        'Columbia University', 'University of Chicago', 'University of Pennsylvania', 'Caltech',
        'Duke University', 'Northwestern University', 'Johns Hopkins University', 'UC Berkeley',
        'UCLA', 'Cornell University', 'University of Michigan', 'Carnegie Mellon University',
        'NYU', 'Oxford University', 'Cambridge University', 'ETH Zurich', 'University of Toronto',
        'McGill University', 'University of Melbourne', 'National University of Singapore',
        'Tsinghua University', 'University of Tokyo', 'Seoul National University', 'LMU Munich',
        'Sorbonne University', 'Technical University of Munich', 'Delft University of Technology'
    ],
    
    cities: [
        'New York', 'Los Angeles', 'Chicago', 'Houston', 'Phoenix', 'Philadelphia', 'San Antonio',
        'San Diego', 'Dallas', 'San Jose', 'Austin', 'Jacksonville', 'Fort Worth', 'Columbus',
        'Charlotte', 'San Francisco', 'Indianapolis', 'Seattle', 'Denver', 'Boston', 'Portland',
        'Las Vegas', 'Detroit', 'Nashville', 'Memphis', 'Louisville', 'Baltimore', 'Milwaukee'
    ],
    
    streets: [
        'Main St', 'Oak Ave', 'Maple Dr', 'Cedar Ln', 'Washington Blvd', 'Park Ave', 'Lake Rd',
        'Hill St', 'Church St', 'High St', 'Mill Rd', 'Union St', 'Market St', 'Spring St',
        'Center St', 'School St', 'Court St', 'Pearl St', 'Monument Sq', 'Broadway'
    ],
    
    domains: ['gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'icloud.com', 'protonmail.com'],
    
    /**
     * Generate random integer between min and max (inclusive)
     */
    randomInt(min, max) {
        return Math.floor(Math.random() * (max - min + 1)) + min;
    },
    
    /**
     * Get random item from array
     */
    randomItem(arr) {
        return arr[Math.floor(Math.random() * arr.length)];
    },
    
    /**
     * Generate random date between two dates
     */
    randomDate(start, end) {
        const date = new Date(start.getTime() + Math.random() * (end.getTime() - start.getTime()));
        return date.toISOString().split('T')[0];
    },
    
    /**
     * Generate random phone number
     */
    generatePhone() {
        const area = this.randomInt(200, 999);
        const prefix = this.randomInt(200, 999);
        const line = this.randomInt(1000, 9999);
        return `(${area}) ${prefix}-${line}`;
    },
    
    /**
     * Generate random address
     */
    generateAddress() {
        const streetNum = this.randomInt(100, 9999);
        const street = this.randomItem(this.streets);
        const city = this.randomItem(this.cities);
        const state = this.randomItem(['CA', 'TX', 'FL', 'NY', 'PA', 'IL', 'OH', 'GA', 'NC', 'MI']);
        const zip = this.randomInt(10000, 99999);
        return `${streetNum} ${street}, ${city}, ${state} ${zip}`;
    },
    
    /**
     * Generate email from first and last name
     */
    generateEmail(firstName, lastName, domain, mode = 'full') {
        const cleanFirst = firstName.toLowerCase();
        const cleanLast = lastName.toLowerCase();
        
        if (mode === 'nameonly') {
            // Keep existing domain, only replace name portion
            const formats = [
                `${cleanFirst}.${cleanLast}`,
                `${cleanFirst}${cleanLast}`,
                `${cleanFirst[0]}${cleanLast}`,
                `${cleanFirst}${cleanLast[0]}`,
                `${cleanFirst}_${cleanLast}`
            ];
            return `${this.randomItem(formats)}@${domain}`;
        } else {
            // Full email generation
            const formats = [
                `${cleanFirst}.${cleanLast}@${domain}`,
                `${cleanFirst}${cleanLast}@${domain}`,
                `${cleanFirst[0]}${cleanLast}@${domain}`,
                `${cleanFirst}${cleanLast[0]}@${domain}`,
                `${cleanFirst}_${cleanLast}@${domain}`,
                `${cleanFirst}.${this.randomInt(1, 99)}@${domain}`
            ];
            return this.randomItem(formats);
        }
    },
    
    /**
     * Generate empty sheet structure
     */
    generateEmptySheet(cols, rows) {
        const headers = [];
        for (let i = 0; i < cols; i++) {
            headers.push(`Column ${String.fromCharCode(65 + (i % 26))}${i >= 26 ? Math.floor(i / 26) : ''}`);
        }
        
        const data = [headers];
        for (let i = 0; i < rows; i++) {
            const row = [];
            for (let j = 0; j < cols; j++) {
                row.push('');
            }
            data.push(row);
        }
        return data;
    },
    
    /**
     * Generate data with specified options
     */
    generateData(rowCount, options) {
        const headers = [];
        const data = [];
        
        // Build headers based on options
        if (options.firstName) headers.push('First Name');
        if (options.lastName) headers.push('Last Name');
        if (options.email) headers.push('E-Mail');
        if (options.institution) headers.push('Institution');
        if (options.dates) headers.push('Date');
        if (options.boolean) headers.push('Active');
        if (options.phone) headers.push('Phone Number');
        if (options.address) headers.push('Address');
        
        data.push(headers);
        
        // Generate rows
        for (let i = 0; i < rowCount; i++) {
            const row = [];
            const firstName = options.firstName ? this.randomItem(this.firstNames) : null;
            const lastName = options.lastName ? this.randomItem(this.lastNames) : null;
            
            if (options.firstName) row.push(firstName);
            if (options.lastName) row.push(lastName);
            
            if (options.email && firstName && lastName) {
                const emailMode = options.emailMode || 'full';
                row.push(this.generateEmail(firstName, lastName, options.emailDomain || 'example.com', emailMode));
            } else if (options.email) {
                // If no names, generate standalone email
                const randomFirst = this.randomItem(this.firstNames);
                const randomLast = this.randomItem(this.lastNames);
                row.push(this.generateEmail(randomFirst, randomLast, options.emailDomain || 'example.com', options.emailMode || 'full'));
            }
            
            if (options.institution) row.push(this.randomItem(this.institutions));
            if (options.dates) row.push(this.randomDate(new Date(2020, 0, 1), new Date()));
            if (options.boolean) row.push(Math.random() > 0.5);
            if (options.phone) row.push(this.generatePhone());
            if (options.address) row.push(this.generateAddress());
            
            data.push(row);
        }
        
        return data;
    },
    
    /**
     * Generate data from existing columns (for crosswalk/source data mapping)
     */
    generateFromColumns(columns, rowCount, options = {}) {
        const headers = Object.keys(columns);
        const data = [headers];
        
        for (let i = 0; i < rowCount; i++) {
            const row = [];
            for (const header of headers) {
                const colType = columns[header];
                switch (colType) {
                    case 'firstName':
                        row.push(this.randomItem(this.firstNames));
                        break;
                    case 'lastName':
                        row.push(this.randomItem(this.lastNames));
                        break;
                    case 'email':
                        const fn = this.randomItem(this.firstNames);
                        const ln = this.randomItem(this.lastNames);
                        row.push(this.generateEmail(fn, ln, options.emailDomain || 'example.com', options.emailMode || 'full'));
                        break;
                    case 'institution':
                        row.push(this.randomItem(this.institutions));
                        break;
                    case 'date':
                        row.push(this.randomDate(new Date(2020, 0, 1), new Date()));
                        break;
                    case 'boolean':
                        row.push(Math.random() > 0.5);
                        break;
                    case 'phone':
                        row.push(this.generatePhone());
                        break;
                    case 'address':
                        row.push(this.generateAddress());
                        break;
                    default:
                        row.push(`Value ${i + 1}`);
                }
            }
            data.push(row);
        }
        
        return data;
    }
};
