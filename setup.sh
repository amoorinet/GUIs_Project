#!/bin/bash
# chmod +X setup.sh
# ./setup.sh

# # Set QT_QPA_PLATFORM environment variable
export QT_QPA_PLATFORM=offscreen
echo "QT_QPA_PLATFORM is set to $QT_QPA_PLATFORM"

python project.py
pytest test_project.py
