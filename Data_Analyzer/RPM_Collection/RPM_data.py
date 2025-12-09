import pandas as pd
import matplotlib.pyplot as plt
import os
import sys

# Ensure parent project directory is on sys.path so imports like
# `from PNRF_Reader import ...` work when this file is run from
# the `RPM_Collection` folder.
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

from DataFrame_Reciever import extract_data, recording

# Global Variable
PPR = 512  # Pulses Per Revolution

# Get the data frame from the PNRF file
df = extract_data(recording, "Motor.out.rpm_B")

# Detect rising edges and compute time differences
def comp_dt(df):
    rising_edge = df[(df['Value'].shift(1) == 0) & (df['Value'] == 1)]
    pulse_times = rising_edge['Time'].values  # 1D array
    dt = pd.Series(pulse_times).diff()        # time differences
    return pulse_times, dt

pulse_times, dt = comp_dt(df)

'''
# Debug: Print first 100 rising edge times and pulse_times
print("First 100 rising edge times:\n", df[(df['Value'].shift(1) == 0) & (df['Value'] == 1)]['Time'].head(100).to_string(index=False))
print("First 100 pulse times:\n", pulse_times[:100])

# Create CSV of first 100 dt values for debugging
debug_dt_df = pd.DataFrame({'Time': pulse_times[1:101], 'dt': dt[1:101]})
debug_csv_filename = "debug_dt.csv"
print("Saving debug dt CSV to:", os.path.abspath(debug_csv_filename))
debug_dt_df.to_csv(debug_csv_filename, index=False)
'''

# Compute RPM
def get_rpm_data(pulse_times, dt):
    rpm = (60 / (dt * PPR))  # RPM formula
    '''
    # Debug: Print first 100 RPM calculations
    for i in range(1, 101):
        print(f"RPM calculation for pulse {i}: RPM = 60 / (dt * {PPR}) = 60 / ({dt.iloc[i]} * {PPR}) = {rpm.iloc[i]}")
    '''
    rpm_df = pd.DataFrame({'Time': pulse_times[1:], 'RPM': rpm[1:]})
    return rpm_df

rpm_df = get_rpm_data(pulse_times, dt)

# First pass smoothing to remove spikes looking forward
def smooth_rpm(rpm_df):
    for i in range(len(rpm_df) - 10):
        forward = rpm_df.iloc[i + 1:i + 11]['RPM']
        current_rpm = rpm_df.iloc[i]['RPM']
        
        if (current_rpm > forward.mean()) and ((current_rpm - forward.mean()) > 50):
            rpm_df.iloc[i, rpm_df.columns.get_loc('RPM')] = forward.iloc[0]

    return rpm_df

rpm_df = smooth_rpm(rpm_df)

# Second pass smoothing to remove spikes looking backward
def smooth_rpm_backward(rpm_df):
    for i in range(10, len(rpm_df)):
        backward = rpm_df.iloc[i - 10:i]['RPM']
        current_rpm = rpm_df.iloc[i]['RPM']
        
        if (current_rpm > backward.mean()) and ((current_rpm - backward.mean()) > 50):
            rpm_df.iloc[i, rpm_df.columns.get_loc('RPM')] = backward.iloc[-1]

    return rpm_df

rpm_df = smooth_rpm_backward(rpm_df)

'''
def export_waveform_csv(rpm_df):
    # --- Export waveform data to CSV ---
    csv_filename = "rpm.csv"
    print("Saving CSV to:", os.path.abspath(csv_filename))
    rpm_df.to_csv(csv_filename, index=False)
    print(f"Waveform data exported to '{csv_filename}'")

export_waveform_csv(rpm_df)
'''

# Plot RPM
def plot_rpm(rpm_df):
    plt.figure(figsize=(12, 6))
    plt.plot(rpm_df['Time'], rpm_df['RPM'], color='red')
    plt.title('RPM over Time')
    plt.xlabel('Time (s)')
    plt.ylabel('RPM')
    plt.grid(True)
    plt.show()

plot_rpm(rpm_df)

# Average RPM
def compute_average_rpm(rpm_df):
    chunk_size = 1_000_000  # Adjust based on memory

    total_sum = 0
    total_count = 0

    for chunk in rpm_df.groupby(rpm_df.index // chunk_size):
        total_sum += chunk['RPM'].sum()
        total_count += chunk['RPM'].count()

    average_rpm = total_sum / total_count
    print(f"Average RPM: {average_rpm}")
    return average_rpm

average_rpm = compute_average_rpm(rpm_df)