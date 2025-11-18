# MEP-Main-Signal-Detect

## Overview
This project provides tools for processing and analyzing MEP (Motor Evoked Potential) signal data. It includes Python scripts and Jupyter notebooks for data manipulation, feature extraction, and machine learning analysis.

## interact_csv_add_binary.py
This script is used to process CSV files containing MEP data. It adds a binary column to the CSV based on specific criteria (such as signal detection or thresholding). 

### Usage
1. Place your CSV files in the appropriate directory.
2. Run the script using Python:
   ```
   python interact_csv_add_binary.py
   ```
3. The script will prompt for input or process files as coded, and output updated CSV files with an added binary column.

### Example
- Input: `Left_MEP_Clear_DataXX_range_result.csv`
- Output: Same file with an extra binary column indicating detected signal presence or classification.

## LSTM_Signal.ipynb
This Jupyter notebook demonstrates how to use an LSTM (Long Short-Term Memory) neural network to analyze MEP signal data. It covers:
- Loading and preprocessing signal data
- Building and training an LSTM model
- Evaluating model performance
- Visualizing results

### How to Use
1. Open the notebook in Jupyter or VS Code.
2. Follow the cells step by step to understand the workflow.
3. Modify parameters or data paths as needed for your dataset.

## Requirements
- Python 3.x
- pandas, numpy, matplotlib, tensorflow/keras (for LSTM)

Install dependencies with:
```
pip install pandas numpy matplotlib tensorflow
```

## Contact
For questions or issues, please contact the project owner.
