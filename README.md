# Visualizations comparison Of the Data Analysis between Python and Excel for Construction Projects.

      ## Table of Contents
1. [Project Files](#1-project-files)
2. [About The Application](#2-about-the-application)
3. [Application Idea](#3-application-idea)
4. [Application by Microsoft Excel (Worksheet)](#4-application-by-microsoft-excel-worksheet)
5. [Application by Python](#5-application-by-python)
6. [How to Setup Requirements and Run and Test Code](#6-how-to-setup-requirements-and-run-and-test-code)
7. [Program Output](#7-program-output)
8. [Notes and Remarks](#8-notes-and-remarks)

  ## 1. Project Files

1. `project.py` - Python code
2. `test_project.py` - Test code
3. `EXCEL_PROJECT.xlsx` - Application simulation - filtered data by excel furmula
4. `GUI_PROJECT.xlsx` - Data file that needs to be filtered by python code
5. `setup.sh` - Script to install requirements and run the code and tests
6. `requirements.txt` - Contains the packages and libraries required for the code
7. `README.md` - This README file
8. `output1`,`output2`,`output3`,`output4` and (`output` will generate will code run)

## 2. About the Application

This application supports users such as managers, planning engineers, or other stakeholders who are interested in decision making or project progress
## 3. Application Idea

The idea of the application originally stems from another application that was developed using Microsoft Excel (workbook).

## 4. Application by Microsoft Excel (Worksheet)
### Sheet1: raw_data
This sheet contains raw data that exactly matches the raw data used for the Python application.
### Sheet2: application
This sheet is where the application logic has been implemented using Excel formulas.
### Demonstration of Excel Application
Excel application Mockup
**Output 1**
![Output 1](./images/output1.png)

**Output 2**
![Output 2](./images/output2.png)

    The Excel application consists of two array formulas

#### 4-1 - Formula for Calculations

**amoorinet formula**
'''excel
=IF(AND(cluster="All Clusters",zone="All Zones"),FILTER(data_to_filter,((INDEX(data_to_filter,,5)>=start_date)*(INDEX(data_to_filter,,5)<=end_date)*(INDEX(data_to_filter,,4)=1)),"Please Select Cluster and Zone"),FILTER(FILTER(data_to_filter,((INDEX(data_to_filter,,5)>=start_date)*(INDEX(data_to_filter,,5)<=end_date)*(INDEX(data_to_filter,,4)=1))),((INDEX(FILTER(data_to_filter,((INDEX(data_to_filter,,5)>=start_date)*(INDEX(data_to_filter,,5)<=end_date)*(INDEX(data_to_filter,,4)=1))),,2)=zone)*(INDEX(FILTER(data_to_filter,((INDEX(data_to_filter,,5)>=start_date)*(INDEX(data_to_filter,,5)<=end_date)*(INDEX(data_to_filter,,4)=1))),,3)=cluster)),"Please Select Cluster and Zone"))

This formula performs filtering based on the selected cluster, zone, and date range.

4-2 - Formula for Changing Headers

**header formula**
'''excel
=INDEX(HSTACK(IF(SEQUENCE(5),raw_data!$C$3:$E$3),INDEX(raw_data!$F$3:$O$3,SEQUENCE(5,2))),XMATCH(application!$B$1,TRANSPOSE(FILTER(raw_data!$F$2:$O$2,raw_data!$F$2:$O$2<>0))),SEQUENCE(,5))
      This formula dynamically updates the headers based on the selected level.

  # 5. Application by Python

    a. Program Overview
      The program is a desktop application built using the PyQt6 library, providing a graphical user interface (GUI) for filtering and displaying construction project data based on various criteria. The application allows users to filter data by floor type, cluster, zone, and date range, and then displays the filtered data in a table.

  Python Application Mockup

### Output 3
![Output 3](./images/output3.png)

### Output 4
![Output 4](./images/output4.png)

### Output will creat after code
![Output ](./images/output.png)

  Demonstration Video

[Project Demonstration Video](https://www.youtube.com/@amoorinet../videos)

b. Key Components and Functionality

    Data Loading and Preparation

    The data is loaded from an Excel file into a Pandas DataFrame.
    This file contains information about different construction activities across various zones and clusters.
    The data is processed to ensure that date columns are in the correct datetime format and that any leading or trailing spaces in column names are removed.

# User Interface Setup

  • The GUI is created using PyQt6, with the following key elements:
    • Combo Boxes: For selecting floor type, cluster, and zone.
    • Date Edits: For selecting the start and end dates.
    • Push Button: To trigger the filtering of data.
    • Table Widget: To display the filtered data.

c. Class and Function Details
`FloorDataFilter` Class
  • This is the main class of the application, inheriting from QMainWindow, which sets up the entire UI and handles user interactions.

c. Class and Function Details

  Initialization (`__init__` Method)
    • Purpose: Initializes the main window and sets up the GUI elements.
    • Functionality:
      • Combo Box for Floor Type: Provides options for different floor construction • activities.
      • Combo Box for Cluster: Provides options for selecting specific clusters or all clusters. Changing this combo box updates the available zones.
      • Combo Box for Zone: Updates based on the selected cluster.
      • Date Edits: Allow users to select a date range for filtering data.
      • Filter Button: When clicked, it triggers the data filtering process.
      • Table Widget: Displays the filtered data.

  Zone Update (`update_zones` Method)
    • Purpose: Updates the list of zones in the zone combo box based on the selected cluster.
    • Functionality:
      • Each cluster is associated with specific zones:
        • Cluster 1: Zones 1-5
        • Cluster 2: Zones 6-10
        • Cluster 3: Zones 11-15
        • Cluster 4: Zones 16-20
  All Clusters: Option to view all zones

  Data Filtering (`filter_data` Method)
    • Purpose: Retrieves the user-selected criteria and filters the DataFrame accordingly.
    • Functionality:
      • Filters data by floor type, cluster, zone, and date range.
      • Only rows with 100% completion in the selected floor type are included.

  Table Update (`update_table` Method)
    • Purpose: Updates the table widget to display the filtered data.
    • Functionality:
      • Clears any existing rows and columns.
      • Sets the column headers.
      • Populates the table with the filtered data.

  Rendering Offscreen and Saving (`render_offscreen_and_save` Method)
    • Purpose: Renders the window offscreen and saves it as an image.
    • Functionality:
      • Creates a QImage object to hold the image of the window.
      • Uses a QPainter object to render the window onto the QImage.
      • Saves the rendered image to a file named output.png.

5-1. Python Code Functions
`main()`
  • Purpose: This is the entry point of the program.
  • Functionality: Initializes and runs the application.

`load_data(file_path)`
  • Purpose: To load data from an Excel file into a pandas DataFrame.
  • Functionality:
    • Checks if the file exists.
    • Reads the Excel file into a DataFrame.
    • Processes the data to ensure correct formatting.

`filter_data(raw_data, floor_type, cluster, zone, start_date, end_date)`
  • Purpose: To filter the data based on floor type, date range, cluster, and zone.
  • Functionality:
    • Retrieves the relevant headers, filter column, and date column for the specified floor type.
    • Filters the data based on the selected criteria.

`get_headers_and_filters(floor_type)`
  • Purpose: To get the headers, filter column, and date column for a given floor type.
  • Functionality:
    • Returns different sets of headers, filter column, and date column based on the specified floor type.

5-2. Test Python Code
`sample_data Fixture`
  • Purpose: Provides sample data for the tests.
  • Functionality:
    • Creates a pandas DataFrame with sample data.
    • Returns the DataFrame for use in test functions.

`test_load_data`
  • Purpose: Tests the load_data function.
  • Functionality:
    • Loads data from GUI_PROJECT.xlsx.
    • Asserts that the DataFrame is not empty and contains the expected columns.

`test_filter_data`
  • Purpose: Tests the filter_data function.
  • Functionality:
    • Uses the sample_data fixture to provide input data.
    • Filters the data based on specific criteria.
    • Asserts that the filtered data is not empty and meets the expected conditions.

`test_get_headers_and_filters`
  • Purpose: Tests the get_headers_and_filters function.
  • Functionality:
    • Retrieves the headers, filter column, and date column for a given floor type.
    • Asserts that the returned values match the expected values.

  ## 6. How to Setup Requirements and Run and Test Code
    step-1. open terminal
     $
    step-2. Navigate to the project directory
     $ cd project
    step-3. Make the setup script executable:
     project/ $ chmod +x setup.sh
    step-4. Run the setup script
     project/ $ ./setup.sh

  ## 7. Program Output
    • Sure for professional coder there way to reflect output through codespaces
    • One mock-up picture of GUI application will reflect on project file after code run
    • I face real challenge to reflect output on local PC, and this challenge will remain and it will my future project
    • to verify that the code are works and output as my required, an identical copy of the code was run on local PC through Visual Studio
  ## 8. Notes and Remarks
    • Some requirements in the chmod.sh may not be used due to attempting to reflect the output on a local machine PC.
    • The mockup of the Python application was generated from the same code run on a local machine PC.
    • The attached vedio as well created from same code run through visual studio on local machine

