from db_config import get_db_connection

db = get_db_connection()
cursor = db.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS conversations (
    conversation_id INT PRIMARY KEY AUTO_INCREMENT,
    agent_name VARCHAR(100),
    customer_id VARCHAR(100),
    start_time DATETIME,
    end_time DATETIME,
    summary TEXT
);
""")

print("Tables created successfully in airline_support.")
