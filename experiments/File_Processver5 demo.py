import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import NamedStyle
import openpyxl
from tkinter.messagebox import showinfo

"""Author Michael McNerney. This code version for Oberstown system is a demo version to try out error zero values 
replacement for instances occurring in the data frame  for Education Block meter in Energy cntr so there are no zeros 
recorded in the final Excel report"""

#---------------------------------------------Functions-----------------------------------------------------
def show_message():
    showinfo(message='The Process is completed! Please close the Data Log Processor Application before running again.')

#-------------------------------- define paths and variables required-------------------------------------------
# first we define the base path to the csv source folder which stays constant and create a var for each csv file name
# so,we can easily use the same base path and just add the file name we want at any stage.

base_path = "/home/michael/Desktop/Archive" #Linux path format for this test file to be changed back for win version

file_name1 = "D0080211.csv"
file_name2 = "D0061803.csv"
file_name3 = "D0061801.csv"
file_name4 = "D0061807.csv"
file_name5 = "D0061805.csv"
file_name6 = "D0051206.csv"
file_name7 = "D0051208.csv"
file_name8 = "D0051210.csv"
file_name9 = "D0050106.csv"
file_name10 = "D0050110.csv"
file_name11 = "D0041102.csv"
file_name12 = "D0041108.csv"
file_name13 = "D0041104.csv"
file_name14 = "D0041106.csv"
file_name15 = "D0031801.csv"
file_name16 = "D0031807.csv"
file_name17 = "D0031803.csv"
file_name18 = "D0031805.csv"
file_name19 = "D0020106.csv"
file_name20 = "D0020110.csv"
file_name21 = "D0021206.csv"
file_name22 = "D0021208.csv"
file_name23 = "D0021210.csv"
file_name24 = "D0011102.csv"
file_name25 = "D0011106.csv"
file_name26 = "D0011108.csv"
file_name27 = "D0011104.csv"
file_name28 = "D0071506.csv"
file_name29 = "D0071508.csv"
file_name30 = "D0071510.csv"
file_name31 = "D0070106.csv"
file_name32 = "D0071105.csv"
file_name33 = "D0081406.csv"
file_name34 = "D0081408.csv"
file_name35 = "D0081410.csv"
file_name36 = "D0080209.csv"
file_name37 = "D0110101.csv"
file_name38 = "D0110103.csv"
file_name39 = "D0110107.csv"
file_name40 = "D0110105.csv"
file_name41 = "D0120101.csv"
file_name42 = "D0120103.csv"
file_name43 = "D0090101.csv"
file_name44 = "D0090102.csv"
file_name45 = "D0090103.csv"
file_name46 = "D0090104.csv"
file_name47 = "D0090105.csv"
file_name48 = "D0090106.csv"
file_name49 = "D0090107.csv"
file_name50 = "D0090108.csv"
file_name51 = "D0090117.csv"
file_name52 = "D0100101.csv"
file_name53 = "D0100103.csv"
file_name54 = "D0100107.csv"

# set up the final destination folder for cleaned meter files.

base_dest_path = "/home/michael/Desktop/Renamed_xlsx" #Linux path format for this test file to be changed back
# for win version at  Oberstown

# set up the new column headers we will use in place of original file header for each new reformatted  file processed.
column_names = ['A', 'Intervals', '00:15', '00:30', '00:45', '01:00',
                '01:15', '01:30', '01:45', '02:00', '02:15', '02:30', '02:45', '03:00', '03:15', '03:30', '03:45',
                '04:00', '04:15', '04:30', '04:45', '05:00', '05:15', '05:30', '05:45', '06:00', '06:15', '06:30',
                '06:45', '07:00', '07:15', '07:30', '07:45', '08:00', '08:15', '08:30', '08:45', '09:00', '09:15',
                '09:30', '09:45', '10:00', '10:15', '10:30', '10:45', '11:00', '11:15', '11:30', '11:45', '12:00',
                '12:15', '12:30', '12:45', '13:00', '13:15', '13:30', '13:45', '14:00', '14:15', '14:30', '14:45',
                '15:00', '15:15', '15:30', '15:45', '16:00', '16:15', '16:30', '16:45', '17:00', '17:15', '17:30',
                '17:45', '18:00', '18:15', '18:30', '18:45', '19:00', '19:15', '19:30', '19:45', '20:00', '20:15',
                '20:30', '20:45', '21:00', '21:15', '21:30', '21:45', '22:00', '22:15', '22:30', '22:45', '23:00',
                '23:15', '23:30', '23:45', '24:00']

#----------------------------------Main code section------------------------------------------------------------

Eng_Cntr_Educ_Blk_meter = pd.read_csv(base_path + "/" + file_name48, index_col=False, skiprows=[0])
Eng_Cntr_Educ_Blk_meter.columns = column_names
Eng_Cntr_Educ_Blk_meter['A'] = pd.to_datetime(Eng_Cntr_Educ_Blk_meter['A'], unit='D', origin='1899-12-30')

Eng_Cntr_Educ_Blk_meter.rename(columns={"A": "Eng_Cntr_Educ_Blk"}, inplace=True)

# new code added to read the Eng_Cntr_Educ_Blk_meter data frame, make a copy to make the error cleaning changes on
# flatten readings into one continues sequence.
# replace zeros and forward fill.
# restore original 96-column structure of the data frane.

# first make a copy of the original data frame to retain it intact.
cleaned_meter = Eng_Cntr_Educ_Blk_meter.copy()

# Identify the 96 reading columns
reading_columns = column_names[2:]

# Make a copy of the original readings
cleaned_readings = cleaned_meter[reading_columns].copy()

# Flatten readings into one continuous sequence
readings = cleaned_readings.to_numpy().flatten()

# Replace zeros with missing values and forward fill
readings = pd.Series(readings).replace(0, pd.NA).ffill()

# Restore the original 96-column structure
cleaned_meter[reading_columns] = (
    readings.to_numpy().reshape(cleaned_readings.shape)
)
cleaned_meter['Total_Day'] = cleaned_meter['24:00'] - cleaned_meter['00:15']

# following is a set of tests to check  to output of old and new DF --------------------------------------------
Eng_Cntr_Educ_Blk_meter['Total_Day'] = (
    Eng_Cntr_Educ_Blk_meter['24:00'] -
    Eng_Cntr_Educ_Blk_meter['00:15']
)
print("Original zero readings:",
      (Eng_Cntr_Educ_Blk_meter[reading_columns] == 0).sum().sum())

print("Cleaned zero readings:",
      (cleaned_meter[reading_columns] == 0).sum().sum())
# Flatten the cleaned readings into one sequence
readings = cleaned_meter[reading_columns].to_numpy().flatten()

# Calculate the difference between consecutive readings
differences = pd.Series(readings).diff()

# Find the positions where readings decrease
decrease_positions = differences[differences < 0].index

# Display the decreases
for position in decrease_positions[:20]:
    print(
        f"Position {position}: "
        f"{readings[position - 1]} -> {readings[position]} "
        f"(Difference: {differences[position]})"
    )
print(cleaned_meter[['Eng_Cntr_Educ_Blk', '00:15', '24:00', 'Total_Day']].head(35))
print(Eng_Cntr_Educ_Blk_meter[['Eng_Cntr_Educ_Blk', 'Total_Day']].head(35))
# Check for backwards movements
check_readings = cleaned_meter[reading_columns].to_numpy().flatten()

differences = pd.Series(check_readings).diff()

print("Number of backwards movements:", (differences < 0).sum())
print(cleaned_meter[['Eng_Cntr_Educ_Blk', 'Total_Day']].head(35))

# find line numbers for backwards values
values = cleaned_meter[reading_columns].to_numpy().flatten()
differences = pd.Series(values).diff()

for pos in differences[differences < 0].index:
    row = pos // len(reading_columns)
    col = pos % len(reading_columns)

    print(
        "Excel row:", row + 2,
        "Date:", cleaned_meter.iloc[row]['Eng_Cntr_Educ_Blk'],
        "Time:", reading_columns[col]
    )


#------------------------------------------------------------------------------------------------

# now let's write it as xlsx file format using the new cleaned_meter df as the source.
# first we need to set up some format styles to be applied to the Excel sheet date column using the named_style module
ewb = pd.ExcelWriter(base_dest_path + "/" + "Eng_Cntr_Educ_Blk_meter.xlsx", engine="openpyxl")
nsmmyy = NamedStyle(name="cd1", number_format="DD-MM-YY")
nsmmmyy = NamedStyle(name="cd2", number_format="MMM-YY")
nsbyy = NamedStyle(name="cd3", number_format="MMMM-YY")
# now that the style has been set up for Excel Writer we can  write the file.
#Eng_Cntr_Educ_Blk_meter.to_excel(excel_writer=ewb, sheet_name="Eng_Cntr_Educ_Blk_mtr")
cleaned_meter.to_excel(excel_writer=ewb, sheet_name="Eng_Cntr_Educ_Blk_mtr")
# after this we have to format the Eng_Cntr_Educ_Blk_meter date column using the NamedStyles set up
ws = ewb.book["Eng_Cntr_Educ_Blk_mtr"]
for i in range(1, len(cleaned_meter) + 2):
    ws.cell(row=i, column=2).style = nsmmyy
    # ws.cell(row=i, column=3).style = nsmmmyy
    # ws.cell(row=i, column=2).style = nsbyy
ewb.close()

# Finally we need to sort out the Eng_Cntr_Educ_Blk_meter column width value in the completed Excel sheet
worksheet = openpyxl.load_workbook(base_dest_path + "/" + "Eng_Cntr_Educ_Blk_meter.xlsx")
sheet = worksheet.active
sheet.column_dimensions['B'].width = 19
worksheet.save(base_dest_path + "/" + "Eng_Cntr_Educ_Blk_meter.xlsx")
worksheet.close()

# now run the process completed message
show_message()
