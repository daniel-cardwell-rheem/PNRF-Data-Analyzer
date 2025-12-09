'''
import pandas as pd
import numpy as np
import os
import sys
import matplotlib.pyplot as plt

# Ensure parent project directory is on sys.path so imports like
# `from PNRF_Reader import ...` work when this file is run from
# the `RPM_Collection` folder.
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from DataFrame_Reciever import extract_data, recording

# End Imports

# Get the Cycle Master Channel
cycle = extract_data(recording, "Motor.out.Cycle_Master")

waveform_df = extract_data(recording, "Motor.out.M")

def align_cycles_and_compute_avg_rpm(waveform_df, cycle):
    
    data = pd.DataFrame({'M_raw': waveform_df, 'Cycle_Master_inst': cycle})

    # Group by cycle and compute mean
    cycle_mean = data.groupby('Cycle_Master_inst')['M_raw'].mean()

    return cycle_mean

avg_t = align_cycles_and_compute_avg_rpm(waveform_df['Value'], cycle['Value'])

# Plot Torque
def plot_rpm(rpm_df):
    plt.figure(figsize=(12, 6))
    plt.plot(rpm_df['Time'], rpm_df['RPM'], color='red')
    plt.title('RPM over Time')
    plt.xlabel('Time (s)')
    plt.ylabel('RPM')
    plt.grid(True)
    plt.show()

plot_rpm(avg_t)
'''

# ------------------------------------------------------------
# Python Script: Compute Cycle-Based Mean Torque and Plot Torque vs Time
# Requires: pywin32 (install via `pip install pywin32`)
#           matplotlib (install via `pip install matplotlib`)
# ------------------------------------------------------------

from win32com.client import Dispatch
import numpy as np
import matplotlib.pyplot as plt

# -----------------------------
# CONFIGURATION
# -----------------------------
PNRF_FILE = r"AM_APEX_Eff_1011.pnrf"  # Change to your PNRF file path
RECORDER_INDEX = 1  # Adjust based on your file structure
CYCLE_CHANNEL_INDEX = 2  # Index or name for Cycle_Master_inst
TORQUE_CHANNEL_INDEX = 3  # Index or name for M_raw
START_TIME = 0      # Start time in seconds
END_TIME = 60       # End time in seconds

# Enumerations from SDK
DataSourceSelect_Mixed = 3
DataSourceResultType_Double64 = 4

# -----------------------------
# STEP 1: Initialize COM and Load File
# -----------------------------
print("Loading PNRF file...")
loader = Dispatch('Perception.Loaders.PNRF')
recording = loader.LoadRecording(PNRF_FILE)
print(f"Loaded recording: {recording.Title}")

# -----------------------------
# STEP 2: Access Channels
# -----------------------------
cycle_channel = recording.Recorders.Item(RECORDER_INDEX).Channels.Item(CYCLE_CHANNEL_INDEX)
torque_channel = recording.Recorders.Item(RECORDER_INDEX).Channels.Item(TORQUE_CHANNEL_INDEX)

print(f"Cycle channel: {cycle_channel.Name}")
print(f"Torque channel: {torque_channel.Name}")

# -----------------------------
# STEP 3: Create Data Sources
# -----------------------------
cycle_src = cycle_channel.DataSource(DataSourceSelect_Mixed)
torque_src = torque_channel.DataSource(DataSourceSelect_Mixed)

# -----------------------------
# STEP 4: Fetch Data Segments
# -----------------------------
cycle_segments = cycle_src.Data(START_TIME, END_TIME)
torque_segments = torque_src.Data(START_TIME, END_TIME)

# For simplicity, use first segment (extend for multiple segments if needed)
cycle_seg = cycle_segments.Item(1)
torque_seg = torque_segments.Item(1)

# -----------------------------
# STEP 5: Extract Waveform Data
# -----------------------------
cycle_data = cycle_seg.Waveform(DataSourceResultType_Double64, 1, cycle_seg.NumberOfSamples, 1)
torque_data = torque_seg.Waveform(DataSourceResultType_Double64, 1, torque_seg.NumberOfSamples, 1)

cycle_values = list(cycle_data)
torque_values = list(torque_data)

# Generate time axis using StartTime and SampleInterval
time_axis = [cycle_seg.StartTime + i * cycle_seg.SampleInterval for i in range(len(torque_values))]

print(f"Samples fetched: Cycle={len(cycle_values)}, Torque={len(torque_values)}")

# -----------------------------
# STEP 6: Compute Cycle-Based Mean Torque
# -----------------------------
cycle_means = []
start_idx = 0

for i in range(1, len(cycle_values)):
    if cycle_values[i] != cycle_values[i - 1]:  # Detect cycle change
        cycle_means.append(np.mean(torque_values[start_idx:i]))
        start_idx = i

# Handle last cycle
if start_idx < len(torque_values):
    cycle_means.append(np.mean(torque_values[start_idx:]))

# -----------------------------
# STEP 7: Plot Torque vs Time
# -----------------------------
plt.figure(figsize=(10, 5))
plt.plot(time_axis, torque_values, label="Torque (Nm)", color="blue")
plt.title("Torque vs Time")
plt.xlabel("Time (s)")
plt.ylabel("Torque (Nm)")
plt.grid(True)
plt.legend()
plt.tight_layout()
plt.show()

# -----------------------------
# STEP 8: Output Cycle Means
# -----------------------------
print("\nCycle-Based Mean Torque:")
for idx, mean_val in enumerate(cycle_means, start=1):
    print(f"Cycle {idx}: {mean_val:.3f} Nm")

print("\nProcessing complete.")