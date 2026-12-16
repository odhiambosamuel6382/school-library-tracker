# School Library Project Tracker

A Python project tracker that reads Excel, calculates progress, auto-colors tasks, and draws a dashboard chart.

## Features
- View, Add, and Mark tasks as Done from terminal
- Calculates Total / Done / Progress % automatically
- Auto-colors Excel: Green = Done, Yellow = In Progress, Red = Not Started
- Bar chart dashboard with Matplotlib

## Files
- `tracker.py` - V1: Reads Excel and calculates progress
- `tracker_v2.py` - V2: Interactive menu to add/mark tasks
- `chart.py` - Draws progress bar chart
- `color_tracker.py` - Colors Excel file automatically
- `data.xlsx` - Project data (9 tasks, 33% complete)

## How to Run
pip install openpyxl matplotlib
py tracker_v2.py
py chart.py
py color_tracker.py

## Built With
Python, openpyxl, matplotlib, VS Code
