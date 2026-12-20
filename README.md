# Project Greenhouse Sensor Calibration

Python script for calibrating the gas sensors we use in Project Greenhouse, which is part of the FIRE research program at the University of Maryland with Dr. Danielle Niu.

Our sensors measure methane as a voltage, so they have to be calibrated before the field data can be converted into ppm. To do that, we put a sensor and a LI-COR gas analyzer in a closed system and compare their readings as the methane level changes. This script takes both files and makes the calibration curve. It can also be used for CO2 and relative humidity.

## What the code does

- Cleans the sensor and LI-COR data by removing warm-up time, glitches, and bad readings
- Lines up the clocks from the two instruments
- Finds the plateaus where the gas level was steady and lets you drop any that look wrong
- Fits a calibration curve and gives the R² and error
- Checks if the curve covers the range we expect in the field
- Saves a plot and an Excel file with the calibration data and charts

## Running the code

```
pip install numpy pandas matplotlib openpyxl
python calcur_pgh.py
```

It will ask what you're calibrating (CH4, CO2, or RH), the two file paths, a name for the run, and how to line up the clocks. The sensor name has to be changed near the top of the script for each new sensor.

The curve only works for the range it was calibrated in, so field readings outside of that range shouldn't be trusted...
