import minimalmodbus
import tkinter as tk
from tkinter import ttk, messagebox
from tkcalendar import Calendar
import mysql.connector
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import time
from datetime import datetime, timedelta
import serial
import babel.numbers


# Define global variables
db = None
cursor = None
plc_connected = False  # Flag to indicate PLC connection status
instrument = None  # Placeholder for the PLC instrument object
sensor_coil = None
sensor_coil_modbus = None
weight_register = None
weight_register_modbus = None
dropping_coils_modbus = []
dropping_coils = []
station_no = None
serial_port = None
parity = None
baudrate = None
databits = None
stopbits = None
modbus_mode = None

def save_to_txt(mysql_host, mysql_user, mysql_password):
    with open("db_config.txt", "w") as file:  # Open in write mode to replace existing data
        file.write(f"mysql_host = {mysql_host}\n")
        file.write(f"mysql_user = {mysql_user}\n")
        file.write(f"mysql_password = {mysql_password}\n")
    messagebox.showinfo("Information Saved", "User information saved to db_config.txt")

def get_user_input():
    dialog = tk.Toplevel()
    dialog.title("MySQL Information")

    # Labels and Entry widgets for user input
    tk.Label(dialog, text="MySQL Host:").grid(row=0, column=0, padx=10, pady=5)
    host_entry = tk.Entry(dialog)
    host_entry.grid(row=0, column=1, padx=10, pady=5)

    tk.Label(dialog, text="MySQL User:").grid(row=1, column=0, padx=10, pady=5)
    user_entry = tk.Entry(dialog)
    user_entry.grid(row=1, column=1, padx=10, pady=5)

    tk.Label(dialog, text="MySQL Password:").grid(row=2, column=0, padx=10, pady=5)
    password_entry = tk.Entry(dialog, show="*")
    password_entry.grid(row=2, column=1, padx=10, pady=5)

    # Button to save user input
    def save_input():
        mysql_host = host_entry.get()
        mysql_user = user_entry.get()
        mysql_password = password_entry.get()
        
        if mysql_host and mysql_user and mysql_password:  # Check if all inputs are provided
            save_to_txt(mysql_host, mysql_user, mysql_password)
            dialog.destroy()  # Close the dialog window after saving
        else:
            messagebox.showwarning("Missing Information", "Please provide all required information.")

    save_button = tk.Button(dialog, text="Save", command=save_input)
    save_button.grid(row=3, column=0, columnspan=2, padx=10, pady=10)

def get_database_values():
    global station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode, sensor_coil,sensor_coil_modbus, weight_register,weight_register_modbus, dropping_coils_modbus
    try:
        # Connect to MySQL
        connect_to_mysql()

        # Fetch communication parameters from the database
        cursor.execute("SELECT station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode FROM communication_parameter WHERE id = 1")
        communication_params = cursor.fetchone()

        # Fetch PLC components from the database
        cursor.execute("SELECT name, component_address, modbus_address FROM plc_component")
        plc_components = cursor.fetchall()

        if communication_params:
            station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode = communication_params

            # Populate the fields inside communication_frame
            station_no_var.set(station_no)
            serial_port_var.set(serial_port)
            parity_var.set(parity)
            baudrate_var.set(str(baudrate))
            databits_var.set(str(databits))
            stopbits_var.set(str(stopbits))
            modbus_mode_var.set(modbus_mode)

            
            print("PLC connected successfully!")
        else:
            print("No communication parameters found in the database for ID=1")

        if plc_components:
            for name, component_address, modbus_address in plc_components:
                if name == 'Sensor':
                    sensor_coil_modbus = modbus_address
                    sensor_coil = component_address
                elif name == 'Weight':
                    weight_register_modbus = modbus_address
                    weight_register = component_address
                elif name.startswith('Dropping'):
                    dropping_coils_modbus.append(modbus_address)
                    dropping_coils.append(component_address)
        
            sensor_var.set(sensor_coil)
            sensor_modbus_var.set(sensor_coil_modbus)

            weight_var.set(weight_register)
            weight_modbus_var.set(weight_register_modbus)

            dropping_1_var.set(dropping_coils[0])
            dropping_2_var.set(dropping_coils[1])
            dropping_3_var.set(dropping_coils[2])
            dropping_4_var.set(dropping_coils[3])
            dropping_5_var.set(dropping_coils[4])
            dropping_6_var.set(dropping_coils[5])
            dropping_7_var.set(dropping_coils[6])

            dropping_1_modbus_var.set(dropping_coils_modbus[0])
            dropping_2_modbus_var.set(dropping_coils_modbus[1])
            dropping_3_modbus_var.set(dropping_coils_modbus[2])
            dropping_4_modbus_var.set(dropping_coils_modbus[3])
            dropping_5_modbus_var.set(dropping_coils_modbus[4])
            dropping_6_modbus_var.set(dropping_coils_modbus[5])
            dropping_7_modbus_var.set(dropping_coils_modbus[6])
            
    except mysql.connector.Error as e:
        print(f"MySQL error: {e}")

def connect_to_plc():
    global plc_connected, instrument, station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode, sensor_coil,sensor_coil_modbus, weight_register,weight_register_modbus, dropping_coils_modbus
    try:
        # Connect to PLC with fetched parameters
        instrument = minimalmodbus.Instrument(serial_port, station_no)
        instrument.serial.baudrate = baudrate
        instrument.serial.databits = databits
        instrument.serial.parity = getattr(minimalmodbus.serial, f"PARITY_{parity.upper()}")
        instrument.serial.stopbits = stopbits
        instrument.modbus_mode = getattr(minimalmodbus, f"MODE_{modbus_mode.upper()}")
        
        plc_connected = True
        print("PLC connected successfully!")
    except mysql.connector.Error as e:
        print(f"MySQL error: {e}")
    except serial.serialutil.SerialException as e:
        print("PLC not connected:", e)
        plc_connected = False

def connect_to_mysql():
    global db, cursor
    # MySQL credentials
    try:
        # Read MySQL credentials from file
        with open("db_config.txt", "r") as file:
            mysql_config = {}
            for line in file:
                key, value = line.strip().split("=")
                mysql_config[key.strip()] = value.strip()

        # Connect to MySQL
        db = mysql.connector.connect(
            host=mysql_config["mysql_host"],
            user=mysql_config["mysql_user"],
            password=mysql_config["mysql_password"],
            database="xinje"
        )
        cursor = db.cursor()
        print("Connected to MySQL successfully!")
    except mysql.connector.Error as e:
        error_message = f"Error connecting to MySQL: {e}"
        print(error_message)
        messagebox.showerror("Connection Error", error_message)
        get_user_input()

def read_and_save():
    global plc_connected
    try:
        # Check if db is None (not connected to MySQL)
        if db is None:
            print("Not connected to MySQL. Trying to reconnect...")
            get_database_values()

        # Check if PLC connection status has changed
        if not plc_connected:
            print("PLC not connected. Trying to reconnect...")
            connect_to_plc()



        # If PLC was not connected previously but connected now, reset plc_connected flag
        if not plc_connected and instrument:
            plc_connected = True
            print("PLC connected successfully!")

        dropping_coil_values = {}
        i = 1
        mysql_table = []

        # Read register
        weight_register_value = instrument.read_register(weight_register_modbus)
        print(f"Value of weight_register ({weight_register}): {weight_register_value}")
        mysql_table.append(weight_register_value)

        # Loop to read coils and save their values
        for dropping_coil in dropping_coils_modbus:
            dropping_coil_value = instrument.read_bit(dropping_coil)
            if dropping_coil_value == 0:
                mysql_table.append(None)
            else:
                mysql_table.append(weight_register_value)
            dropping_coil_values[f"dropping_{i}_value"] = dropping_coil_value
            print(f"Value of dropping_{i}_coil ({dropping_coil}): {dropping_coil_value}")
            i += 1

        print(mysql_table)

        # Prepare and execute MySQL query to insert mysql_table into the table
        query = "INSERT INTO variable (weight, dropping_1, dropping_2, dropping_3, dropping_4, dropping_5, dropping_6, dropping_7) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)"
        mysql_record_tuple = tuple(mysql_table)  # Convert mysql_table list to a tuple
        cursor.executemany(query, [mysql_record_tuple])  # Pass the tuple inside a list
        db.commit()

        # Print coil values
        for key, value in dropping_coil_values.items():
            print(f"{key}: {value}")
        display_today_summary()
    except (minimalmodbus.InvalidResponseError, minimalmodbus.NoResponseError) as e:
        error_message = f"Modbus communication error: {e}"
        print(error_message)
        messagebox.showerror("Modbus Communication Error", error_message)
    except mysql.connector.Error as e:
        error_message = f"MySQL error: {e}"
        print(error_message)
        messagebox.showerror("MySQL Error", error_message)
    except serial.serialutil.SerialException as e:
        error_message = f"Serial communication error: {e}"
        print(error_message)
        messagebox.showerror("Serial Communication Error", error_message)
    except Exception as e:
        error_message = f"An error occurred: {e}"
        print(error_message)
        messagebox.showerror("Error", error_message)
    #finally:
        # Retry after 10 seconds
        #root.after(10000, read_and_save)

def read_input():
    global plc_connected, instrument, station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode, sensor_coil,sensor_coil_modbus, weight_register,weight_register_modbus, dropping_coils_modbus

    # Check if db is None (not connected to MySQL)
    if db is None:
        print("Not connected to MySQL. Trying to reconnect...")
        get_database_values()
    # Check if PLC connection status has changed
    if not plc_connected:
        print("PLC not connected. Trying to reconnect...")
        connect_to_plc()

    # Check if instrument is None
    if instrument is None:
        print("Instrument object is None. Trying to reconnect...")
        connect_to_plc()

    # If instrument is still None, exit the function
    if instrument is None:
        print("Unable to establish connection to PLC.")
        return

    # Read coil
    coil_address = sensor_coil_modbus
    coil_value = instrument.read_bit(coil_address)
    if coil_value == 1:
        read_and_save()
        print(f"Sensor input {coil_address}: {coil_value}")
    root.after(100, read_input)

# Define other functions and GUI setup...

def save_to_excel(start_time, end_time):
    selected_droppings = [f"dropping_{i+1}" for i in range(7) if dropping_vars[i].get()]
    all_checked = all(dropping_vars[i].get() for i in range(7))
    
    if not selected_droppings:
        print("Error", "Please select at least one dropping column.")
        return
    
    dropping_filter = ' OR '.join(f"{column} IS NOT NULL" for column in selected_droppings)
    time_filter = "timestamp BETWEEN %s AND %s"
    
    if all_checked:  # If all checkboxes are checked, select all columns
        query = f"SELECT * FROM variable WHERE {time_filter}"
    else:  # Otherwise, filter by dropping columns and time range
        query = f"SELECT id, timestamp, weight, {', '.join(selected_droppings)} FROM variable WHERE ({dropping_filter}) AND {time_filter}"
    
    cursor.execute(query, (start_time, end_time))
    records = cursor.fetchall()
    
    wb = Workbook()
    ws = wb.active
    
    # Merge cells A1 to A10 and make font bold
    ws.merge_cells('A1:J1')
    ws['A1'].font = Font(bold=True)
    
    # Add time range to cell A1
    ws['A1'] = f"Time Range: {start_time} to {end_time}"
    
    # Write column headers
    for col, description in enumerate(cursor.description, start=1):
        ws.cell(row=2, column=col, value=description[0])
    
    # Write records to the worksheet
    for row_index, record in enumerate(records, start=3):
        for col_index, value in enumerate(record, start=1):
            ws.cell(row=row_index, column=col_index, value=value)
    
    # Calculate statistics
    num_columns = len(cursor.description)
    last_row_index = row_index + 1
    
    for col_index in range(3, num_columns + 1):  # Starting from weight column
        column_letter = get_column_letter(col_index)
        ws[f"{column_letter}{last_row_index}"] = f"=SUM({column_letter}3:{column_letter}{last_row_index - 1})"  # Total
        ws[f"{column_letter}{last_row_index + 1}"] = f"=COUNT({column_letter}3:{column_letter}{last_row_index - 1})"  # Count
        ws[f"{column_letter}{last_row_index + 2}"] = f"=AVERAGE({column_letter}3:{column_letter}{last_row_index - 1})"  # Average
        ws[f"{column_letter}{last_row_index + 3}"] = f"=MAX({column_letter}3:{column_letter}{last_row_index - 1})"  # Max
        ws[f"{column_letter}{last_row_index + 4}"] = f"=MIN({column_letter}3:{column_letter}{last_row_index - 1})"  # Min
    
    # Add labels for statistics
    ws[f"A{last_row_index}"].value = "Total"
    ws[f"A{last_row_index + 1}"].value = "Count"
    ws[f"A{last_row_index + 2}"].value = "Average"
    ws[f"A{last_row_index + 3}"].value = "Max"
    ws[f"A{last_row_index + 4}"].value = "Min"
    
    # Apply styles
    for row_index in range(last_row_index, last_row_index + 5):
        for col_index in range(1, num_columns + 1):
            cell = ws.cell(row=row_index, column=col_index)
            cell.alignment = Alignment(horizontal='center')
            if row_index == last_row_index:
                cell.font = Font(bold=True)
            if col_index >= 3:  # Apply fill color to statistic cells
                cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    # Save the workbook with current date and time as filename
    current_time = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = f"records_{current_time}.xlsx"
    wb.save(filename)
    print(f"Records saved to {filename}")

def get_time_range():
    start_time = start_cal.get_date() + " " + ":".join([start_time_entry_hour.get(), start_time_entry_minute.get(), start_time_entry_second.get()])
    end_time = end_cal.get_date() + " " + ":".join([end_time_entry_hour.get(), end_time_entry_minute.get(), end_time_entry_second.get()])
    
    try:
        save_to_excel(start_time, end_time)
        messagebox.showinfo("Success", f"Records saved to Excel file with time range: {start_time} to {end_time}")
    except Exception as e:
        messagebox.showerror("Error", f"An error occurred while saving to Excel: {e}")


# GUI setup
root = tk.Tk()
root.title("Time Range Selector")

# Define StringVar objects to store communication parameters
station_no_var = tk.StringVar()
serial_port_var = tk.StringVar()
parity_var = tk.StringVar()
baudrate_var = tk.StringVar()
databits_var = tk.StringVar()
stopbits_var = tk.StringVar()
modbus_mode_var = tk.StringVar()

sensor_var = tk.StringVar()
sensor_modbus_var = tk.StringVar()

weight_var = tk.StringVar()
weight_modbus_var = tk.StringVar()

dropping_1_var = tk.StringVar()
dropping_2_var = tk.StringVar()
dropping_3_var = tk.StringVar()
dropping_4_var = tk.StringVar()
dropping_5_var = tk.StringVar()
dropping_6_var = tk.StringVar()
dropping_7_var = tk.StringVar()


dropping_1_modbus_var = tk.StringVar()
dropping_2_modbus_var = tk.StringVar()
dropping_3_modbus_var = tk.StringVar()
dropping_4_modbus_var = tk.StringVar()
dropping_5_modbus_var = tk.StringVar()
dropping_6_modbus_var = tk.StringVar()
dropping_7_modbus_var = tk.StringVar()

# Configure rows and columns to expand with window size
for i in range(3):
    root.grid_rowconfigure(i, weight=1)
for i in range(2):
    root.grid_columnconfigure(i, weight=1)

# Adding tabs
notebook = ttk.Notebook(root)
notebook.grid(row=0, column=0, columnspan=2, sticky="nsew")

# Home tab
home_tab = ttk.Frame(notebook)
notebook.add(home_tab, text='Home')

# Main frame 1
main_frame1 = ttk.LabelFrame(home_tab, text="Main Frame 1", padding="10")
main_frame1.grid(row=0, column=0, padx=10, pady=10, sticky="w")

# Frame for start date and time
start_frame = ttk.LabelFrame(main_frame1, text="Start Date and Time", padding="10")
start_frame.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

start_cal = Calendar(start_frame, selectmode="day", date_pattern="yyyy-mm-dd")
start_cal.grid(row=0, column=0, columnspan=3, padx=5, pady=5, sticky="nsew")

def on_entry_click(event, widget, placeholder):
    if widget.get() == placeholder:
        widget.delete(0, "end")  # delete all the text in the entry
        widget.insert(0, '')  # Insert blank for user input
        widget.config(foreground='black')

def on_focusout(event, widget, placeholder):
    if not widget.get():
        widget.insert(0, placeholder)
        widget.config(foreground='grey')

def validate_spinbox_contents(action, value_if_allowed, widget, placeholder):
    if action == '1':  # insert
        if value_if_allowed.isdigit():
            return True
        else:
            return False
    else:
        return True

# Placeholder text
placeholder_hour = "HH"
placeholder_minute = "MM"
placeholder_second = "SS"

# Spin boxes
start_time_entry_hour = ttk.Spinbox(start_frame, from_=0, to=23, format="%02.0f", width=2, wrap=True)
start_time_entry_hour.insert(0, placeholder_hour)
start_time_entry_hour.config(foreground='grey')
start_time_entry_hour.bind('<FocusIn>', lambda event, widget=start_time_entry_hour, placeholder=placeholder_hour: on_entry_click(event, widget, placeholder_hour))
start_time_entry_hour.bind('<FocusOut>', lambda event, widget=start_time_entry_hour, placeholder=placeholder_hour: on_focusout(event, widget, placeholder_hour))
start_time_entry_hour.grid(row=1, column=0, padx=(0, 5), pady=5, sticky="nsew")

start_time_entry_minute = ttk.Spinbox(start_frame, from_=0, to=59, format="%02.0f", width=2, wrap=True)
start_time_entry_minute.insert(0, placeholder_minute)
start_time_entry_minute.config(foreground='grey')
start_time_entry_minute.bind('<FocusIn>', lambda event, widget=start_time_entry_minute, placeholder=placeholder_minute: on_entry_click(event, widget, placeholder_minute))
start_time_entry_minute.bind('<FocusOut>', lambda event, widget=start_time_entry_minute, placeholder=placeholder_minute: on_focusout(event, widget, placeholder_minute))
start_time_entry_minute.grid(row=1, column=1, padx=(0, 5), pady=5, sticky="nsew")

start_time_entry_second = ttk.Spinbox(start_frame, from_=0, to=59, format="%02.0f", width=2, wrap=True)
start_time_entry_second.insert(0, placeholder_second)
start_time_entry_second.config(foreground='grey')
start_time_entry_second.bind('<FocusIn>', lambda event, widget=start_time_entry_second, placeholder=placeholder_second: on_entry_click(event, widget, placeholder_second))
start_time_entry_second.bind('<FocusOut>', lambda event, widget=start_time_entry_second, placeholder=placeholder_second: on_focusout(event, widget, placeholder_second))
start_time_entry_second.grid(row=1, column=2, padx=(0, 5), pady=5, sticky="nsew")

# Frame for end date and time
end_frame = ttk.LabelFrame(main_frame1, text="End Date and Time", padding="10")
end_frame.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")

end_cal = Calendar(end_frame, selectmode="day", date_pattern="yyyy-mm-dd")
end_cal.grid(row=0, column=0, columnspan=3, padx=5, pady=5, sticky="nsew")

end_time_entry_hour = ttk.Spinbox(end_frame, from_=0, to=23, format="%02.0f", width=2, wrap=True)
end_time_entry_hour.insert(0, placeholder_hour)
end_time_entry_hour.config(foreground='grey')
end_time_entry_hour.bind('<FocusIn>', lambda event, widget=end_time_entry_hour, placeholder=placeholder_hour: on_entry_click(event, widget, placeholder))
end_time_entry_hour.bind('<FocusOut>', lambda event, widget=end_time_entry_hour, placeholder=placeholder_hour: on_focusout(event, widget, placeholder_hour))
end_time_entry_hour.grid(row=1, column=0, padx=(0, 5), pady=5, sticky="nsew")

end_time_entry_minute = ttk.Spinbox(end_frame, from_=0, to=59, format="%02.0f", width=2, wrap=True)
end_time_entry_minute.insert(0, placeholder_minute)
end_time_entry_minute.config(foreground='grey')
end_time_entry_minute.bind('<FocusIn>', lambda event, widget=end_time_entry_minute, placeholder=placeholder_minute: on_entry_click(event, widget, placeholder_minute))
end_time_entry_minute.bind('<FocusOut>', lambda event, widget=end_time_entry_minute, placeholder=placeholder_minute: on_focusout(event, widget, placeholder_minute))
end_time_entry_minute.grid(row=1, column=1, padx=(0, 5), pady=5, sticky="nsew")

end_time_entry_second = ttk.Spinbox(end_frame, from_=0, to=59, format="%02.0f", width=2, wrap=True)
end_time_entry_second.insert(0, placeholder_second)
end_time_entry_second.config(foreground='grey')
end_time_entry_second.bind('<FocusIn>', lambda event, widget=end_time_entry_second, placeholder=placeholder_second: on_entry_click(event, widget, placeholder_second))
end_time_entry_second.bind('<FocusOut>', lambda event, widget=end_time_entry_second, placeholder=placeholder_second: on_focusout(event, widget, placeholder_second))
end_time_entry_second.grid(row=1, column=2, padx=(0, 5), pady=5, sticky="nsew")

# Create a new frame for today's summary
summary_frame = ttk.LabelFrame(home_tab, text="Today's Summary", padding="10")
summary_frame.grid(row=1, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

# Function to fetch and display today's summary for each column
def display_today_summary():
    # Get the current date
    current_date = datetime.now().date()

    # Set the start and end times for today (08:00 to 18:00)
    start_time = datetime.combine(current_date, datetime.min.time()) + timedelta(hours=8)
    end_time = datetime.combine(current_date, datetime.min.time()) + timedelta(hours=18)

    try:
        # Initialize dictionaries to store summary values for each column
        summary_values = {
            'weight': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_1': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_2': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_3': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_4': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_5': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_6': {'total': 0, 'count': 0, 'max': None, 'min': None},
            'dropping_7': {'total': 0, 'count': 0, 'max': None, 'min': None},
        }

        # Query the database for records between start_time and end_time
        cursor.execute("SELECT weight, dropping_1, dropping_2, dropping_3, dropping_4, dropping_5, dropping_6, dropping_7 FROM variable WHERE timestamp BETWEEN %s AND %s", (start_time, end_time))
        records = cursor.fetchall()

        # Iterate over records to calculate summary values for each column
        for record in records:
            for i, column in enumerate(['weight', 'dropping_1', 'dropping_2', 'dropping_3', 'dropping_4', 'dropping_5', 'dropping_6', 'dropping_7']):
                value = record[i]
                if value is not None:  # Exclude NULL values
                    summary_values[column]['total'] += value
                    summary_values[column]['count'] += 1

                    # Update max and min values for each column
                    if summary_values[column]['max'] is None or value > summary_values[column]['max']:
                        summary_values[column]['max'] = value
                    if summary_values[column]['min'] is None or value < summary_values[column]['min']:
                        summary_values[column]['min'] = value

        # Clear previous summary treeview
        for item in summary_tree.get_children():
            summary_tree.delete(item)


        # Insert row headings and summary values for each column
        for column, values in summary_values.items():
            total = values['total']
            count = values['count']
            max_value = values['max']
            min_value = values['min']
            average = total / count if count > 0 else 0
            summary_tree.insert("", "end", values=(column, total, count, average, max_value, min_value))

    except mysql.connector.Error as e:
        print(f"MySQL error: {e}")
        messagebox.showerror("MySQL Error", f"An error occurred while fetching today's summary: {e}")

# Create a Treeview widget for displaying the summary
summary_tree = ttk.Treeview(summary_frame, columns=("","Total", "Count", "Average", "Max", "Min"), show="headings")
summary_tree.heading("", text="")
summary_tree.heading("Total", text="Total")
summary_tree.heading("Count", text="Count")
summary_tree.heading("Average", text="Average")
summary_tree.heading("Max", text="Max")
summary_tree.heading("Min", text="Min")
summary_tree.pack()




# Settings tab
settings_tab = ttk.Frame(notebook)
notebook.add(settings_tab, text='Settings')

# Frame for communication parameters
communication_frame = ttk.LabelFrame(settings_tab, text="Communication Parameters", padding="10")
communication_frame.grid(row=0, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

station_no_var = tk.StringVar(value="")
serial_port_var = tk.StringVar(value="")
baudrate_var = tk.StringVar(value="")
databits_var = tk.StringVar(value="")
parity_var = tk.StringVar(value="")
stopbits_var = tk.StringVar(value="")
modbus_mode_var = tk.StringVar(value="")

baudrate_label = ttk.Label(communication_frame, text="Baudrate(B):")
baudrate_label.grid(row=0, column=0, padx=5, pady=5)
baudrate_entry = ttk.Entry(communication_frame, textvariable=baudrate_var)
baudrate_entry.grid(row=0, column=1, padx=5, pady=5)

databits_label = ttk.Label(communication_frame, text="Databits:")
databits_label.grid(row=1, column=0, padx=5, pady=5)
databits_entry = ttk.Entry(communication_frame, textvariable=databits_var)
databits_entry.grid(row=1, column=1, padx=5, pady=5)

parity_label = ttk.Label(communication_frame, text="Parity(P):")
parity_label.grid(row=2, column=0, padx=5, pady=5)
parity_entry = ttk.Entry(communication_frame, textvariable=parity_var)
parity_entry.grid(row=2, column=1, padx=5, pady=5)

stopbits_label = ttk.Label(communication_frame, text="Stopbits:")
stopbits_label.grid(row=3, column=0, padx=5, pady=5)
stopbits_entry = ttk.Entry(communication_frame, textvariable=stopbits_var)
stopbits_entry.grid(row=3, column=1, padx=5, pady=5)

modbus_mode_label = ttk.Label(communication_frame, text="Modbus Mode:")
modbus_mode_label.grid(row=4, column=0, padx=5, pady=5)
modbus_mode_entry = ttk.Entry(communication_frame, textvariable=modbus_mode_var)
modbus_mode_entry.grid(row=4, column=1, padx=5, pady=5)

serial_port_label = ttk.Label(communication_frame, text="Serial Port(C):")
serial_port_label.grid(row=5, column=0, padx=5, pady=5)
serial_port_entry = ttk.Entry(communication_frame, textvariable=serial_port_var)
serial_port_entry.grid(row=5, column=1, padx=5, pady=5)

station_no_label = ttk.Label(communication_frame, text="Station No:")
station_no_label.grid(row=6, column=0, padx=5, pady=5)
station_no_entry = ttk.Entry(communication_frame, textvariable=station_no_var)
station_no_entry.grid(row=6, column=1, padx=5, pady=5)

def update_communication_params():
    try:
        # Connect to MySQL
        connect_to_mysql()

        # Get values from entry fields
        station_no = station_no_var.get()
        serial_port = serial_port_var.get()
        parity = parity_var.get()
        baudrate = int(baudrate_var.get())
        databits = int(databits_var.get())
        stopbits = int(stopbits_var.get())
        modbus_mode = modbus_mode_var.get()

        # Update the communication parameters in the database
        cursor.execute("UPDATE communication_parameter SET station_no = %s, serial_port = %s, parity = %s, baudrate = %s, databits = %s, stopbits = %s, modbus_mode = %s WHERE id = 1",
                       (station_no, serial_port, parity, baudrate, databits, stopbits, modbus_mode))
        db.commit()
        print("Communication parameters updated successfully!")
    except mysql.connector.Error as e:
        print(f"MySQL error: {e}")

update_params_button = ttk.Button(communication_frame, text="Update Communication Parameters", command=update_communication_params)
update_params_button.grid(row=7, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

# Frame for PLC components
plc_component_frame = ttk.LabelFrame(settings_tab, text="PLC Components", padding="10")
plc_component_frame.grid(row=0, column=3, columnspan=2, padx=10, pady=10, sticky="nsew")


sensor_address_label = ttk.Label(plc_component_frame, text="Component Address")
sensor_address_label.grid(row=0, column=1, padx=5, pady=5, sticky="w")
modbus_address_label = ttk.Label(plc_component_frame, text="Modbus Address")
modbus_address_label.grid(row=0, column=2, padx=5, pady=5, sticky="w")

sensor_label = ttk.Label(plc_component_frame, text="Sensor:", anchor="w")
sensor_label.grid(row=1, column=0, padx=5, pady=5, sticky="w")
sensor_entry = ttk.Entry(plc_component_frame, textvariable=sensor_var)
sensor_entry.grid(row=1, column=1, padx=5, pady=5, sticky="ew")
sensor_entry = ttk.Entry(plc_component_frame, textvariable=sensor_modbus_var)
sensor_entry.grid(row=1, column=2, padx=5, pady=5, sticky="ew")

weight_label = ttk.Label(plc_component_frame, text="Weight:", anchor="w")
weight_label.grid(row=2, column=0, padx=5, pady=5, sticky="w")
weight_entry = ttk.Entry(plc_component_frame, textvariable=weight_var)
weight_entry.grid(row=2, column=1, padx=5, pady=5, sticky="ew")
weight_entry = ttk.Entry(plc_component_frame, textvariable=weight_modbus_var)
weight_entry.grid(row=2, column=2, padx=5, pady=5, sticky="ew")

dropping_1_label = ttk.Label(plc_component_frame, text="Dropping 1:", anchor="w")
dropping_1_label.grid(row=3, column=0, padx=5, pady=5, sticky="w")
dropping_1_entry = ttk.Entry(plc_component_frame, textvariable=dropping_1_var)
dropping_1_entry.grid(row=3, column=1, padx=5, pady=5, sticky="ew")
dropping_1_entry = ttk.Entry(plc_component_frame, textvariable=dropping_1_modbus_var)
dropping_1_entry.grid(row=3, column=2, padx=5, pady=5, sticky="ew")

dropping_2_label = ttk.Label(plc_component_frame, text="Dropping 2:", anchor="w")
dropping_2_label.grid(row=4, column=0, padx=5, pady=5, sticky="w")
dropping_2_entry = ttk.Entry(plc_component_frame, textvariable=dropping_2_var)
dropping_2_entry.grid(row=4, column=1, padx=5, pady=5, sticky="ew")
dropping_2_entry = ttk.Entry(plc_component_frame, textvariable=dropping_2_modbus_var)
dropping_2_entry.grid(row=4, column=2, padx=5, pady=5, sticky="ew")

dropping_3_label = ttk.Label(plc_component_frame, text="Dropping 3:", anchor="w")
dropping_3_label.grid(row=5, column=0, padx=5, pady=5, sticky="w")
dropping_3_entry = ttk.Entry(plc_component_frame, textvariable=dropping_3_var)
dropping_3_entry.grid(row=5, column=1, padx=5, pady=5, sticky="ew")
dropping_3_entry = ttk.Entry(plc_component_frame, textvariable=dropping_3_modbus_var)
dropping_3_entry.grid(row=5, column=2, padx=5, pady=5, sticky="ew")

dropping_4_label = ttk.Label(plc_component_frame, text="Dropping 4:", anchor="w")
dropping_4_label.grid(row=6, column=0, padx=5, pady=5, sticky="w")
dropping_4_entry = ttk.Entry(plc_component_frame, textvariable=dropping_4_var)
dropping_4_entry.grid(row=6, column=1, padx=5, pady=5, sticky="ew")
dropping_4_entry = ttk.Entry(plc_component_frame, textvariable=dropping_4_modbus_var)
dropping_4_entry.grid(row=6, column=2, padx=5, pady=5, sticky="ew")

dropping_5_label = ttk.Label(plc_component_frame, text="Dropping 5:", anchor="w")
dropping_5_label.grid(row=7, column=0, padx=5, pady=5, sticky="w")
dropping_5_entry = ttk.Entry(plc_component_frame, textvariable=dropping_5_var)
dropping_5_entry.grid(row=7, column=1, padx=5, pady=5, sticky="ew")
dropping_5_entry = ttk.Entry(plc_component_frame, textvariable=dropping_5_modbus_var)
dropping_5_entry.grid(row=7, column=2, padx=5, pady=5, sticky="ew")

dropping_6_label = ttk.Label(plc_component_frame, text="Dropping 6:", anchor="w")
dropping_6_label.grid(row=8, column=0, padx=5, pady=5, sticky="w")
dropping_6_entry = ttk.Entry(plc_component_frame, textvariable=dropping_6_var)
dropping_6_entry.grid(row=8, column=1, padx=5, pady=5, sticky="ew")
dropping_6_entry = ttk.Entry(plc_component_frame, textvariable=dropping_6_modbus_var)
dropping_6_entry.grid(row=8, column=2, padx=5, pady=5, sticky="ew")

dropping_7_label = ttk.Label(plc_component_frame, text="Dropping 7:", anchor="w")
dropping_7_label.grid(row=9, column=0, padx=5, pady=5, sticky="w")
dropping_7_entry = ttk.Entry(plc_component_frame, textvariable=dropping_7_var)
dropping_7_entry.grid(row=9, column=1, padx=5, pady=5, sticky="ew")
dropping_7_entry = ttk.Entry(plc_component_frame, textvariable=dropping_7_modbus_var)
dropping_7_entry.grid(row=9, column=2, padx=5, pady=5, sticky="ew")


def update_plc_components():
    try:
        # Connect to MySQL
        connect_to_mysql()


        # Get values from entry fields
        sensor_coil = sensor_var.get()
        sensor_coil_modbus = int(sensor_modbus_var.get())

        weight_register = weight_var.get()
        weight_register_modbus = int(weight_modbus_var.get())

        dropping_coils[0] = dropping_1_var.get()
        dropping_coils[1] = dropping_2_var.get()
        dropping_coils[2] = dropping_3_var.get()
        dropping_coils[3] = dropping_4_var.get()
        dropping_coils[4] = dropping_5_var.get()
        dropping_coils[5] = dropping_6_var.get()
        dropping_coils[6] = dropping_7_var.get()

        dropping_coils_modbus[0] = int(dropping_1_modbus_var.get())
        dropping_coils_modbus[1] = int(dropping_2_modbus_var.get())
        dropping_coils_modbus[2] = int(dropping_3_modbus_var.get())
        dropping_coils_modbus[3] = int(dropping_4_modbus_var.get())
        dropping_coils_modbus[4] = int(dropping_5_modbus_var.get())
        dropping_coils_modbus[5] = int(dropping_6_modbus_var.get())
        dropping_coils_modbus[6] = int(dropping_7_modbus_var.get())
        

        # Update component addresses and modbus addresses in the database
        cursor.execute("""
            UPDATE plc_component
            SET
                component_address = CASE
                    WHEN name = 'Sensor' THEN %s
                    WHEN name = 'Weight' THEN %s
                    WHEN name = 'Dropping 1' THEN %s
                    WHEN name = 'Dropping 2' THEN %s
                    WHEN name = 'Dropping 3' THEN %s
                    WHEN name = 'Dropping 4' THEN %s
                    WHEN name = 'Dropping 5' THEN %s
                    WHEN name = 'Dropping 6' THEN %s
                    WHEN name = 'Dropping 7' THEN %s
                    ELSE component_address
                END,
                modbus_address = CASE
                    WHEN name = 'Sensor' THEN %s
                    WHEN name = 'Weight' THEN %s
                    WHEN name = 'Dropping 1' THEN %s
                    WHEN name = 'Dropping 2' THEN %s
                    WHEN name = 'Dropping 3' THEN %s
                    WHEN name = 'Dropping 4' THEN %s
                    WHEN name = 'Dropping 5' THEN %s
                    WHEN name = 'Dropping 6' THEN %s
                    WHEN name = 'Dropping 7' THEN %s
                    ELSE modbus_address
                END
            WHERE
                name IN ('Sensor', 'Weight', 'Dropping 1', 'Dropping 2', 'Dropping 3', 'Dropping 4', 'Dropping 5', 'Dropping 6', 'Dropping 7')
        """, (sensor_coil, weight_register, dropping_coils[0], dropping_coils[1], dropping_coils[2], dropping_coils[3], dropping_coils[4], dropping_coils[5], dropping_coils[6], sensor_coil_modbus, weight_register_modbus, dropping_coils_modbus[0], dropping_coils_modbus[1], dropping_coils_modbus[2], dropping_coils_modbus[3], dropping_coils_modbus[4], dropping_coils_modbus[5], dropping_coils_modbus[6]))
        db.commit()
        print("Communication parameters updated successfully!")
    except mysql.connector.Error as e:
        print(f"MySQL error: {e}")

update_params_button = ttk.Button(plc_component_frame, text="Update PLC Components", command=update_plc_components)
update_params_button.grid(row=10, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")


# Frame for selecting droppings
select_droppings_frame = ttk.LabelFrame(main_frame1, text="Select Droppings", padding="10")
select_droppings_frame.grid(row=0, column=2, padx=10, pady=10, sticky="nsew")

dropping_vars = []
for i in range(7):
    var = tk.BooleanVar(value=True)
    dropping_vars.append(var)
    checkbox = ttk.Checkbutton(select_droppings_frame, text=f"Dropping_{i+1}", variable=var)
    checkbox.grid(row=i, column=0, padx=5, pady=5)

# Button to get records
get_records_button = ttk.Button(main_frame1, text="Get Records", command=get_time_range)
get_records_button.grid(row=4, column=0, columnspan=3, rowspan=2, padx=10, pady=10, sticky="nsew")

# Status label
status_label = ttk.Label(home_tab, text="hhh")
status_label.grid(row=5, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

root.after(1000, read_input)
root.mainloop()