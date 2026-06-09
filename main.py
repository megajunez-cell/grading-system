"""
Grading System - Entry Point
Run this file to start the application:
    python main.py
Then open: http://localhost:5000
Default login: admin / admin123
"""
import subprocess
import sys
import os

def setup():
    """Initialize database on first run."""
    os.makedirs("database", exist_ok=True)
    os.makedirs("uploads", exist_ok=True)
    if not os.path.exists("database/grading.db"):
        print("Setting up database...")
        subprocess.run([sys.executable, "database.py"], check=True)
    else:
        print("Database already exists, skipping setup.")

if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    setup()
    print("\n" + "="*45)
    print("  Grading System")
    print("  URL: http://localhost:5000")
    print("  Login: admin / admin123")
    print("="*45 + "\n")
    from app import app
    app.run(host="0.0.0.0", port=5000, debug=False)
