import mysql.connector
from mysql.connector import Error

try:
    connection = mysql.connector.connect(
        host="localhost",
        user="root",
        password="password",  # Replace with your password
        port=3306
    )
    if connection.is_connected():
        print("Connected to MySQL server")
        cursor = connection.cursor()
        cursor.execute("SHOW DATABASES")
        for db in cursor:
            print(db)
        cursor.close()
        connection.close()
    else:
        print("Connection failed")
except Error as e:
    print(f"Error: {e}")