# %% [markdown]
# # Boiler plate  requires the HBK PNRF Reader SDK to be installed and registered on the system.
# ###### Raw PNRF needed to test the code.
# ###### https://www.hbkworld.com/en/services-support/support/support-hbm/downloads/downloads-software/support-downloads-perception#!ref_hbm.com
# ###### search for Downloads for Genesis HighSpeed Interface: "PNRF Reader Toolkit"
# ###### PNRF Reader SDK can be found at: C:\Program Files\Common Files\HBM\Components
# ###### This code snippet demonstrates how to create a COM object for the PNRF Reader SDK using Python.
# ###### Import the required modules for COM interaction
# import win32com.client  # Provides access to COM objects from Python
# import pythoncom         # Needed to initialize COM in this process
# pythoncom.CoInitialize() # Initialize the COM library for the current thread
# ###### Create the PNRFLoader COM object to access the PNRF Reader SDK
# loader = win32com.client.Dispatch("Perception.Loaders.PNRF")
# print(loader)  # Print the COM object to confirm successful creation
# ###### The loader object can now be used to interact with the PNRF Reader SDK.

# %%
# Import the required modules for COM interaction
import win32com.client  # Provides access to COM objects from Python
import pythoncom         # Needed to initialize COM in this process
pythoncom.CoInitialize() # Initialize the COM library for the current thread

# %%
# Create the PNRFLoader COM object to access the PNRF Reader SDK
loader = win32com.client.Dispatch("Perception.Loaders.PNRF")
print(loader)  # Print the COM object to confirm successful creation

# %%
# --- Section 1: Define the path to your PNRF file ---
# VARIABLE: file_path (str)
#   - This variable holds the full path to your .pnrf data file as a raw string (note the 'r' prefix).
#   - You can change this path to point to any PNRF file you want to analyze.
file_path = r"AM_APEX_Eff_1011.pnrf"


# --- Section 2: Check if the file can be loaded by the PNRF Reader SDK ---
# OBJECT: loader
#   - This is a COM object created earlier using win32com.client.Dispatch.
#   - It represents the PNRFLoader from the Perception SDK, which is used to interact with PNRF files.
# METHOD: CanLoadRecording(file_path)
#   - This method checks if the file at 'file_path' can be loaded by the loader.
#   - Returns an integer: 100 means guaranteed to load, values less than 100 mean less certainty.
can_load = loader.CanLoadRecording(file_path)  # Call the method and store the result in 'can_load'


# Print the result to see if the file is compatible with the loader.
# VARIABLE: can_load (int)
#   - This variable now holds the result of the compatibility check.
print("Can load:", can_load)  # Expect 100 for a valid file; values like 95 may still work

# %%
# --- Section 3: Attempt to Load the PNRF File ---
# OBJECT: recording
#   - This will be a COM object representing the loaded PNRF recording.
#   - We use the loader object's LoadRecording() method to load the file.
#   - Only attempt to load if can_load is 90 or higher (per SDK guidance).

if can_load >= 90:
    recording = loader.LoadRecording(file_path)  # METHOD: LoadRecording(file_path)
    print("Recording object loaded successfully.")
else:
    print("Loader is not confident about this file. Loading aborted.")

# --- Section 4: Inspect Basic Metadata of the Recording ---
# Let's print out some basic information to confirm the file loaded and see what metadata is available.

if can_load >= 90:
    # PROPERTY: Title
    #   - The title of the recording, if available in the file.
    print("Recording Title:", recording.Title)
    
    # PROPERTY: Recorders.Count
    #   - The number of recorders in the file (a recorder is a logical grouping of channels).
    print("Number of Recorders:", recording.Recorders.Count)
    
    # PROPERTY: Channels.Count
    #   - The total number of channels in the file (channels hold the actual data streams).
    print("Number of Channels:", recording.Channels.Count)

# %%
# --- Section 5: List All Recorders and Channels in the Recording ---
# This section will help you explore the structure of your PNRF file by listing all recorders and their channels.
# Each recorder is a logical grouping of channels (data streams).
# Each channel typically represents a physical measurement (e.g., voltage, current, speed, torque, etc.).

if can_load >= 90:
    # OBJECT: recorders
    #   - This is a collection of all recorder objects in the recording.
    recorders = recording.Recorders
    print("\nList of Recorders:")
    for i in range(1, recorders.Count + 1):  # COM collections are 1-based
        recorder = recorders.Item(i)  # METHOD: Item(index) retrieves the i-th recorder
        print(f"  Recorder {i}: Name = {recorder.Name}, PhysicalName = {recorder.PhysicalName}")
        
        # OBJECT: channels
        #   - This is a collection of all channel objects in the current recorder.
        channels = recorder.Channels
        print(f"    Channels in Recorder {i}:")
        for j in range(1, channels.Count + 1):  # COM collections are 1-based
            channel = channels.Item(j)  # METHOD: Item(index) retrieves the j-th channel
            # PROPERTIES: Name, ChannelType
            print(f"      Channel {j}: Name = {channel.Name}, Type = {channel.ChannelType}")

# %%
# --- Install pandas in the current Jupyter environment ---
# The exclamation mark runs the command in the environment your notebook is using.
!pip install pandas

# %%
# --- Section 6: Save the List of Recorders to a pandas DataFrame ---
# This section demonstrates how to collect recorder information into a DataFrame for easy analysis and export.

import pandas as pd  # Import pandas for DataFrame support

if can_load >= 90:
    # Prepare a list to hold recorder info as dictionaries
    recorder_list = []
    recorders = recording.Recorders
    for i in range(1, recorders.Count + 1):  # COM collections are 1-based
        recorder = recorders.Item(i)
        # Create a dictionary for each recorder with its properties
        recorder_info = {
            "RecorderIndex": i,
            "Name": recorder.Name,
            "PhysicalName": recorder.PhysicalName
        }
        recorder_list.append(recorder_info)  # Add to the list

    # Create a DataFrame from the list of dictionaries
    recorders_df = pd.DataFrame(recorder_list)
    print("Recorders DataFrame:")
    print(recorders_df)

# %%
# --- Section 7: Save the List of Channel Names to a CSV File ---
# This section collects all channel names (with their recorder info) into a DataFrame and exports it to a CSV.

import pandas as pd  # Import pandas for DataFrame support

if can_load >= 90:
    # Prepare a list to hold channel info as dictionaries
    channel_list = []
    recorders = recording.Recorders
    for i in range(1, recorders.Count + 1):  # COM collections are 1-based
        recorder = recorders.Item(i)
        recorder_name = recorder.Name
        recorder_index = i
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):  # COM collections are 1-based
            channel = channels.Item(j)
            # Create a dictionary for each channel with its properties
            channel_info = {
                "RecorderIndex": recorder_index,
                "RecorderName": recorder_name,
                "ChannelIndex": j,
                "ChannelName": channel.Name,
                "ChannelType": channel.ChannelType
            }
            channel_list.append(channel_info)  # Add to the list

    # Create a DataFrame from the list of dictionaries
    channels_df = pd.DataFrame(channel_list)
    print("Channels DataFrame:")
    print(channels_df)

    # Export the DataFrame to a CSV file
    csv_filename = "pnrf_channels.csv"
    channels_df.to_csv(csv_filename, index=False)
    print(f"Channel names and info saved to {csv_filename}")
    

# %%
# --- Section 8: Extract Waveform Data for a Specific Channel and Save to a DataFrame ---
# This section demonstrates how to find a channel by name, extract its waveform data, and save it to a pandas DataFrame (not to CSV).

import pandas as pd  # Ensure pandas is imported

# --- Step 1: Define the target channel name ---
target_channel_name = "Inverter.out.u_1"  # Change this if you want a different channel

# --- Step 2: Find the channel object ---
channel_found = False
waveform_df = None  # This will hold the DataFrame with waveform data
if can_load >= 90:
    recorders = recording.Recorders
    for i in range(1, recorders.Count + 1):
        recorder = recorders.Item(i)
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):
            channel = channels.Item(j)
            if channel.Name.strip() == target_channel_name:
                print(f"Found channel '{target_channel_name}' in Recorder {i}, Channel {j}")
                channel_found = True

                # --- Step 3: Get the DataSource for the channel ---
                # Use DataSourceSelect_Mixed (3) to get all available data
                DataSourceSelect_Mixed = 3
                data_source = channel.DataSource(DataSourceSelect_Mixed)

                # --- Step 4: Get the available time range for the data ---
                start_time = data_source.Sweeps.StartTime
                end_time = data_source.Sweeps.EndTime
                print(f"Available data from {start_time} to {end_time} seconds")

                # --- Step 5: Fetch the data segments for the full range ---
                segments = data_source.Data(start_time, end_time)

                # --- Step 6: Extract waveform data from all segments ---
                waveform_data = []
                for seg_idx in range(1, segments.Count + 1):
                    segment = segments.Item(seg_idx)
                    num_samples = segment.NumberOfSamples
                    seg_start = segment.StartTime
                    sample_interval = segment.SampleInterval

                    # DataSourceResultType_Double64 = 4 for floating point data
                    DataSourceResultType_Double64 = 4
                    reduction = 1  # No reduction, get all samples
                    values = segment.Waveform(DataSourceResultType_Double64, 1, num_samples, reduction)

                    # Build time and value pairs
                    for n in range(num_samples):
                        time = seg_start + n * sample_interval
                        value = values[n]
                        waveform_data.append({"Time": time, "Value": value})

                # --- Step 7: Save the waveform data to a DataFrame (not to CSV) ---
                waveform_df = pd.DataFrame(waveform_data)
                print(f"Waveform data for '{target_channel_name}' loaded into DataFrame. Shape: {waveform_df.shape}")
                print(waveform_df.head())  # Show the first few rows
                break  # Stop after finding the first match
        if channel_found:
            break

if not channel_found:
    print(f"Channel '{target_channel_name}' not found in the file.")

# %%
!pip install matplotlib

# %%
# --- Section 9: Scatter Plot of Waveform Data (Time vs Value) ---
# This cell generates a scatter plot of the waveform data using matplotlib, displays it inline, and saves it to a PNG file.

# Import matplotlib for plotting
import matplotlib.pyplot as plt

# Check if waveform_df exists and is not empty
if 'waveform_df' in locals() and waveform_df is not None and not waveform_df.empty:
    # Create a scatter plot: Time (X) vs Value (Y)
    plt.figure(figsize=(12, 6))  # Set the figure size (width, height in inches)
    plt.scatter(waveform_df['Time'], waveform_df['Value'], s=1, color='blue', alpha=0.7)  # s=1 for small dots
    plt.title(f"Waveform Scatter Plot: {target_channel_name}")
    plt.xlabel("Time (seconds)")
    plt.ylabel("Value")
    plt.grid(True)  # Show grid lines for easier reading
    plt.tight_layout()  # Adjust layout to prevent label cutoff

    # Save the plot to a PNG file BEFORE calling plt.show()
    # plt.show() can clear the figure, so always save first to avoid blank images.
    plot_filename = f"waveform_scatter_{target_channel_name.replace('.', '_')}.png"
    plt.savefig(plot_filename)
    print(f"Scatter plot saved as {plot_filename}")

    plt.show()  # Display the plot inline in the notebook
else:
    print("waveform_df is not available or is empty. Please run the previous cell to extract waveform data first.")

# %%


# %%
# --- Section 13: Extract and Plot Waveform Data for Channel at Index 109 in channels_df ---
# This cell extracts waveform data for the channel at index 109 in channels_df and generates a scatter plot, saving it to a PNG file.

# Step 1: Get the channel name from channels_df at index 109
if 'channels_df' in locals() and len(channels_df) > 109:
    channel_row_109 = channels_df.iloc[109]
    target_channel_name_109 = channel_row_109['ChannelName']
    print(f"Channel at index 109: {target_channel_name_109}")
else:
    print("channels_df is not available or does not have index 109.")
    target_channel_name_109 = None

# Step 2: Find the channel object and extract waveform data
channel_found_109 = False
waveform_df_109 = None  # This will hold the DataFrame with waveform data
if target_channel_name_109 is not None and can_load >= 90:
    recorders = recording.Recorders
    for i in range(1, recorders.Count + 1):
        recorder = recorders.Item(i)
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):
            channel = channels.Item(j)
            if channel.Name.strip() == target_channel_name_109:
                print(f"Found channel '{target_channel_name_109}' in Recorder {i}, Channel {j}")
                channel_found_109 = True

                # Get the DataSource for the channel
                DataSourceSelect_Mixed = 3
                data_source = channel.DataSource(DataSourceSelect_Mixed)

                # Get the available time range for the data
                start_time = data_source.Sweeps.StartTime
                end_time = data_source.Sweeps.EndTime
                print(f"Available data from {start_time} to {end_time} seconds")

                # Fetch the data segments for the full range
                segments = data_source.Data(start_time, end_time)

                # Extract waveform data from all segments
                waveform_data = []
                for seg_idx in range(1, segments.Count + 1):
                    segment = segments.Item(seg_idx)
                    num_samples = segment.NumberOfSamples
                    seg_start = segment.StartTime
                    sample_interval = segment.SampleInterval

                    DataSourceResultType_Double64 = 4
                    reduction = 1  # No reduction, get all samples
                    values = segment.Waveform(DataSourceResultType_Double64, 1, num_samples, reduction)

                    if values is None:
                        print(f"Warning: No data returned for segment {seg_idx} in channel '{target_channel_name_109}'. Skipping this segment.")
                        continue

                    for n in range(num_samples):
                        time = seg_start + n * sample_interval
                        value = values[n]
                        waveform_data.append({"Time": time, "Value": value})

                waveform_df_109 = pd.DataFrame(waveform_data)
                print(f"Waveform data for '{target_channel_name_109}' loaded into DataFrame. Shape: {waveform_df_109.shape}")
                print(waveform_df_109.head())
                break
        if channel_found_109:
            break

if not channel_found_109:
    print(f"Channel '{target_channel_name_109}' not found in the file.")

# Step 3: Plot and save the waveform data for the selected channel
import matplotlib.pyplot as plt

if waveform_df_109 is not None and not waveform_df_109.empty:
    plt.figure(figsize=(12, 6))
    plt.scatter(waveform_df_109['Time'], waveform_df_109['Value'], s=1, color='red', alpha=0.7)
    plt.title(f"Waveform Scatter Plot: {target_channel_name_109}")
    plt.xlabel("Time (seconds)")
    plt.ylabel("Value")
    plt.grid(True)
    plt.tight_layout()
    plot_filename = f"waveform_scatter_{str(target_channel_name_109).replace('.', '_')}.png"
    plt.savefig(plot_filename)
    print(f"Scatter plot saved as {plot_filename}")
    plt.show()
else:
    print("waveform_df_109 is not available or is empty. Please check the channel index or extraction step.")

# %%
# --- Section 14: Scan All Channels for Non-Empty Waveform Data ---
# This cell checks each channel in channels_df to see if it has any waveform data, and prints a summary list.

# This can take a while for large files!
# It will print the index, channel name, and number of samples for each channel with data.

# You can adjust 'max_channels' to limit how many channels to check (set to None to check all).
import pandas as pd
max_channels = None  # Set to an integer to limit, or None to check all channels
channels_with_data = []
channels_checked = 0
if 'channels_df' in locals() and can_load >= 90:
    total_channels = len(channels_df) if max_channels is None else min(len(channels_df), max_channels)
    print(f"Scanning {total_channels} channels for waveform data...")
    for idx in range(total_channels):
        channel_row = channels_df.iloc[idx]
        channel_name = channel_row['ChannelName']
        channel_found = False
        num_samples_total = 0
        recorders = recording.Recorders
        for i in range(1, recorders.Count + 1):
            recorder = recorders.Item(i)
            channels = recorder.Channels
            for j in range(1, channels.Count + 1):
                channel = channels.Item(j)
                if channel.Name.strip() == channel_name:
                    channel_found = True
                    DataSourceSelect_Mixed = 3
                    data_source = channel.DataSource(DataSourceSelect_Mixed)
                    start_time = data_source.Sweeps.StartTime
                    end_time = data_source.Sweeps.EndTime
                    segments = data_source.Data(start_time, end_time)
                    for seg_idx in range(1, segments.Count + 1):
                        segment = segments.Item(seg_idx)
                        num_samples = segment.NumberOfSamples
                        values = segment.Waveform(4, 1, num_samples, 1)
                        if values is not None:
                            num_samples_total += len(values)
                    break
            if channel_found:
                break
        if num_samples_total > 0:
            print(f"Index {idx}: '{channel_name}' has {num_samples_total} samples.")
            channels_with_data.append({'Index': idx, 'ChannelName': channel_name, 'NumSamples': num_samples_total})
        channels_checked += 1
    print(f"\nScan complete. {len(channels_with_data)} channels with data found out of {channels_checked} checked.")
    # Create a DataFrame from the results and display it
    channels_with_data_df = pd.DataFrame(channels_with_data)
    print("\nChannels with data DataFrame:")
    print(channels_with_data_df)
else:
    print("channels_df is not available or file not loaded.")

# %%
# --- Section 8 (Redo): Extract Waveform Data for 'Motor.out.n_inst' and Save to a DataFrame ---
# This section finds the channel 'Motor.out.n_inst', extracts its waveform data, and saves it to a pandas DataFrame.

import pandas as pd  # Ensure pandas is imported

# --- Step 1: Define the target channel name ---
target_channel_name = "Motor.out.M"  # Change this if you want a different channel

# --- Step 2: Find the channel object ---
channel_found = False
waveform_df = None  # This will hold the DataFrame with waveform data
if can_load >= 90:
    recorders = recording.Recorders
    for i in range(1, recorders.Count + 1):
        recorder = recorders.Item(i)
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):
            channel = channels.Item(j)
            if channel.Name.strip() == target_channel_name:
                print(f"Found channel '{target_channel_name}' in Recorder {i}, Channel {j}")
                channel_found = True

                # --- Step 3: Get the DataSource for the channel ---
                DataSourceSelect_Mixed = 3
                data_source = channel.DataSource(DataSourceSelect_Mixed)

                # --- Step 4: Get the available time range for the data ---
                start_time = data_source.Sweeps.StartTime
                end_time = data_source.Sweeps.EndTime
                print(f"Available data from {start_time} to {end_time} seconds")

                # --- Step 5: Fetch the data segments for the full range ---
                segments = data_source.Data(start_time, end_time)

                # --- Step 6: Extract waveform data from all segments ---
                waveform_data = []
                for seg_idx in range(1, segments.Count + 1):
                    segment = segments.Item(seg_idx)
                    num_samples = segment.NumberOfSamples
                    seg_start = segment.StartTime
                    sample_interval = segment.SampleInterval

                    DataSourceResultType_Double64 = 4
                    reduction = 1  # No reduction, get all samples
                    values = segment.Waveform(DataSourceResultType_Double64, 1, num_samples, reduction)# idk what a segement is.  Also this block looks over complicated.  It does more than just extract waveform data. AM_17SEP2025

                    for n in range(num_samples):
                        time = seg_start + n * sample_interval
                        value = values[n]
                        waveform_data.append({"Time": time, "Value": value})

                # --- Step 7: Save the waveform data to a DataFrame (not to CSV) ---
                waveform_df = pd.DataFrame(waveform_data)
                print(f"Waveform data for '{target_channel_name}' loaded into DataFrame. Shape: {waveform_df.shape}")
                print(waveform_df.head())
                break  # Stop after finding the first match
        if channel_found:
            break

if not channel_found:
    print(f"Channel '{target_channel_name}' not found in the file.")


# %%
import matplotlib.pyplot as plt

plt.figure(figsize=(8,6))
plt.scatter(waveform_df['Value'], waveform_df['Time'], alpha=0.7)  #this is suppose to be speed ramp data of about 3 ramps from 0 rpm to about 500 rpm.  IDK what this data represents but its not motor.out.n
plt.xlabel('Motor.out.n [RPM]')
plt.ylabel('motor_out_torque_nm')
plt.title(str('motor rpm'))
plt.grid(True)
plt.show()

# %%
#import os
#import pandas as pd

def pnrf_channel_info(file_path, loader):
    """
    Extracts channel info from a .pnrf file using the Perception SDK COM loader.
    Returns a DataFrame with columns: [file name, channel name, number of samples].
    """
    file_name = os.path.basename(file_path)
    data = []

    # Open the recording
    recording = loader.LoadRecording(file_path)
    recorders = recording.Recorders

    # Loop through all recorders and their channels (COM collections are 1-based)
    for i in range(1, recorders.Count + 1):
        recorder = recorders.Item(i)
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):
            channel = channels.Item(j)
            channel_name = channel.Name
            # Get number of samples (may need to use DataSource for actual data)
            try:
                DataSourceSelect_Mixed = 3
                data_source = channel.DataSource(DataSourceSelect_Mixed)
                segments = data_source.Data(data_source.Sweeps.StartTime, data_source.Sweeps.EndTime)
                num_samples = sum(segments.Item(seg_idx).NumberOfSamples for seg_idx in range(1, segments.Count + 1))
            except Exception:
                num_samples = None  # If data source is not available
            data.append([file_name, channel_name, num_samples])

    # Clean up (release the recording)
    recording = None

    df = pd.DataFrame(data, columns=["file name", "channel name", "number of samples"])
    return df

# Example usage:
loader = win32com.client.Dispatch("Perception.Loaders.PNRF")
file_path = r"C:\Users\aaron.moore\OneDrive - Rheem Manufacturing Company\Documents\Lab Projects\VSCode\PNRF env\PNRF\AM_APEX_Eff_1011.pnrf"
df = pnrf_channel_info(file_path, loader)
print(df)

# %%
#import os
#import pandas as pd

def pnrf_channel_info(file_path, loader):
    """
    Extracts channel info from a .pnrf file using the Perception SDK COM loader.
    Returns a DataFrame with columns: [file name, channel name, number of samples].
    """
    file_name = os.path.splitext(os.path.basename(file_path))[0]  # No extension
    data = []

    # Open the recording
    recording = loader.LoadRecording(file_path)
    recorders = recording.Recorders

    for i in range(1, recorders.Count + 1):
        recorder = recorders.Item(i)
        channels = recorder.Channels
        for j in range(1, channels.Count + 1):
            channel = channels.Item(j)
            channel_name = channel.Name
            try:
                DataSourceSelect_Mixed = 3
                data_source = channel.DataSource(DataSourceSelect_Mixed)
                segments = data_source.Data(data_source.Sweeps.StartTime, data_source.Sweeps.EndTime)
                num_samples = sum(segments.Item(seg_idx).NumberOfSamples for seg_idx in range(1, segments.Count + 1))
            except Exception:
                num_samples = None
            data.append([file_name, channel_name, num_samples])

    recording = None
    df = pd.DataFrame(data, columns=["file name", "channel name", "number of samples"])
    return file_name, df

# Usage:
file_path = r"C:\Users\aaron.moore\OneDrive - Rheem Manufacturing Company\Documents\Lab Projects\VSCode\PNRF env\PNRF\AM_APEX_Eff_1011.pnrf"
loader = win32com.client.Dispatch("Perception.Loaders.PNRF")
file_name, df = pnrf_channel_info(file_path, loader)

# Assign to a dynamic variable name (not recommended, but possible)
globals()[f"{file_name}_df"] = df

# Now you can access AM_APEX_Eff_1011_df
print(AM_APEX_Eff_1011_df.head())


