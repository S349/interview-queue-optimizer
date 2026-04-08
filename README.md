# Career Fair Interview Queue Optimizer ⚙️📊

This Python algorithm automates and optimizes interview scheduling for large-scale career fairs. It was developed to eliminate manual scheduling inefficiencies, prevent candidate clashes, and minimize wait times using an Operations Research approach. 

## The Problem
Handling hundreds of candidate interview slots across multiple companies manually is prone to bottlenecks and human error. Candidates often face overlapping interview times or unnecessarily long gaps between sessions.

## The Solution
This script takes a raw spreadsheet of candidate choices and outputs a perfectly optimized schedule matrix. 

**Key Features:**
* **Grid Search Optimization:** Tests different lookahead depths and gap requirements to find the perfect schedule.
* **Constraint Satisfaction:** Ensures candidates have adequate breaks between interviews based on their total workload.
* **Zero Violations:** Iterates through possible schedules until it achieves a zero-clash, highly practical output.
* **Automated Reporting:** Generates clean, color-coded Excel sheets detailing the master grid and individual candidate itineraries.

## Tech Stack
* Python
* Pandas & NumPy (Data manipulation)
* OpenPyXL (Excel formatting and output generation)

## How to Run
1. Ensure your input file is named `mock_schedule.xlsx` and placed in the same directory.
2. Run `career_fair_scheduler.py`.
3. The script will output the optimal schedule, a grid log, and a candidate summary to your folder.
