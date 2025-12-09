import os
import pandas as pd
import win32com.client
import pythoncom
import matplotlib.pyplot as plt

# Initialize COM
pythoncom.CoInitialize()

# --- Configuration ---
file_path = r"AM_APEX_Eff_1011.pnrf"
target_channel_name = "Motor.out.rpm_B"
DataSourceSelect_Mixed = 3
DataSourceResultType_Double64 = 4

# --- Load the PNRF file ---
loader = win32com.client.Dispatch("Perception.Loaders.PNRF")
can_load = loader.CanLoadRecording(file_path)
print("Can load:", can_load)

if can_load < 90:
    print("Loader is not confident about this file. Loading aborted.")
    exit()

recording = loader.LoadRecording(file_path)
print("Recording object loaded successfully.")

def extract_data(recording, target_channel_name):
    # --- Extract waveform data ---
    waveform_data = []
    channel_found = False

    for recorder in recording.Recorders:
        for channel in recorder.Channels:
            if channel.Name.strip() == target_channel_name:
                print(f"Found channel: {target_channel_name}")
                channel_found = True

                data_source = channel.DataSource(DataSourceSelect_Mixed)
                start_time = data_source.Sweeps.StartTime
                end_time = data_source.Sweeps.EndTime
                #print(f"Data available from {start_time} to {end_time} seconds")

                segments = data_source.Data(start_time, end_time)

                for segment in segments:
                    num_samples = segment.NumberOfSamples
                    seg_start = segment.StartTime
                    sample_interval = segment.SampleInterval
                    values = segment.Waveform(DataSourceResultType_Double64, 1, num_samples, 1)

                    waveform_data.extend({
                        "Time": seg_start + n * sample_interval,
                        "Value": values[n]
                    } for n in range(num_samples))
                break
        if channel_found:
            break

    if not channel_found:
        print(f"Channel '{target_channel_name}' not found.")
        exit()

    # --- Save to DataFrame ---
    waveform_df = pd.DataFrame(waveform_data)
    print(f"Waveform data loaded. Shape: {waveform_df.shape}")
    #print(waveform_df.head())
    return waveform_df

waveform_df = extract_data(recording, target_channel_name)

def export_waveform_csv(waveform_df):
    # --- Export waveform data to CSV ---
    csv_filename = "Motor_out_rpm_B.csv"
    print("Saving CSV to:", os.path.abspath(csv_filename))
    waveform_df.to_csv(csv_filename, index=False)
    print(f"Waveform data exported to '{csv_filename}'")

export_waveform_csv(waveform_df)
