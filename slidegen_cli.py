#!/usr/bin/env python3
from dotenv import load_dotenv
from slidegen.cli import main

# Load environment variables from .env file
load_dotenv()

if __name__ == "__main__":
    main()

