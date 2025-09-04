import logging
from mysql.connector import Error
from mysql.connector.pooling import MySQLConnectionPool
from werkzeug.security import generate_password_hash

# Configure logging
logging.basicConfig(level=logging.INFO, filename='app.log')
logger = logging.getLogger(__name__)

# MySQL connection pool configuration
pool_config = {
    "pool_name": "oola_pool",
    "pool_size": 5,
    "host": "localhost",
    "user": "root",
    "password": "password",  # Replace with your MySQL password
    "database": "OOLA",
    "port": 3306
}

def connect_to_db():
    try:
        return MySQLConnectionPool(**pool_config).get_connection()
    except Error as e:
        logger.error(f"Database connection error: {e}")
        return None

def hash_existing_passwords():
    conn = connect_to_db()
    if not conn:
        logger.error("Failed to connect to database")
        print("Failed to connect to database")
        return
    
    cursor = conn.cursor()
    try:
        # Fetch all users' IDs and passwords
        cursor.execute("SELECT user_id, password FROM users")
        users = cursor.fetchall()
        
        if not users:
            print("No users found in the database")
            return
        
        # Update each password with its hashed version
        for user_id, password in users:
            hashed_password = generate_password_hash(password)
            cursor.execute("UPDATE users SET password = %s WHERE user_id = %s", (hashed_password, user_id))
            logger.info(f"Updated password for user_id {user_id}")
        
        conn.commit()
        print(f"Successfully hashed passwords for {len(users)} users")
    
    except Exception as e:
        logger.error(f"Error updating passwords: {str(e)}")
        print(f"Error: {str(e)}")
        conn.rollback()
    
    finally:
        cursor.close()
        conn.close()

if __name__ == "__main__":
    hash_existing_passwords()