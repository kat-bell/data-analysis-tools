import sqlite3
import datetime

# Create database connection
conn = sqlite3.connect('leads.db')
cursor = conn.cursor()

# Create leads table
cursor.execute('''
CREATE TABLE IF NOT EXISTS leads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email TEXT UNIQUE NOT NULL,
    first_name TEXT,
    last_name TEXT,
    company TEXT,
    title TEXT,
    phone TEXT,
    linkedin_url TEXT,
    website TEXT,
    source TEXT,
    lead_score INTEGER DEFAULT 0,
    status TEXT DEFAULT 'new',
    notes TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    airtable_id TEXT
)
''')

# Create email interactions table
cursor.execute('''
CREATE TABLE IF NOT EXISTS email_interactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER,
    email_id TEXT,
    subject TEXT,
    sent_date TIMESTAMP,
    from_email TEXT,
    to_email TEXT,
    cc_emails TEXT,
    body_preview TEXT,
    full_body TEXT,
    has_attachment BOOLEAN DEFAULT 0,
    sentiment_score REAL,
    is_reply BOOLEAN DEFAULT 0,
    thread_id TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (lead_id) REFERENCES leads(id)
)
''')

# Create lead_tags table for categorization
cursor.execute('''
CREATE TABLE IF NOT EXISTS lead_tags (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER,
    tag TEXT NOT NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (lead_id) REFERENCES leads(id)
)
''')

# Create automation_queue table
cursor.execute('''
CREATE TABLE IF NOT EXISTS automation_queue (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id INTEGER,
    action_type TEXT NOT NULL,
    action_data TEXT,
    status TEXT DEFAULT 'pending',
    scheduled_for TIMESTAMP,
    completed_at TIMESTAMP,
    error_message TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (lead_id) REFERENCES leads(id)
)
''')

# Create indexes for performance
cursor.execute('CREATE INDEX IF NOT EXISTS idx_leads_email ON leads(email)')
cursor.execute('CREATE INDEX IF NOT EXISTS idx_leads_status ON leads(status)')
cursor.execute('CREATE INDEX IF NOT EXISTS idx_leads_score ON leads(lead_score DESC)')
cursor.execute('CREATE INDEX IF NOT EXISTS idx_interactions_lead ON email_interactions(lead_id)')
cursor.execute('CREATE INDEX IF NOT EXISTS idx_queue_status ON automation_queue(status)')

# Insert sample lead for testing
cursor.execute('''
INSERT OR IGNORE INTO leads (email, first_name, last_name, company, title, lead_score, status, source)
VALUES (?, ?, ?, ?, ?, ?, ?, ?)
''', ('test@example.com', 'Test', 'Lead', 'Example Corp', 'Manager', 75, 'qualified', 'manual_entry'))

conn.commit()
print("Lead database created successfully!")
print("\nTables created:")
print("- leads: Store lead contact information")
print("- email_interactions: Track email communications")
print("- lead_tags: Categorize leads with tags")
print("- automation_queue: Queue for automated actions")
print("\nDatabase ready at: C:\\Users\\Katherine Bell\\leads.db")

conn.close()