# xlsx to cisco
Python script to extract a network design from an xlsx file and generate port configuration for Cisco Apparatuses


This project is designed to read excels with multiple sheets


Expected columns in the excel for:
Router: Port, Description, IP, Mask, Gateway/Standby, Vlan Mode (containing both vlan mode and number, the vlan number will also be the decimal number in the port field)
Switch: Port, Description, IP, Vlan mode, Vland allowed(vlan number)
IE-1000 Switch: Port, Description, IP, Vlan mode, Vland allowed(vlan number)

These field columns can be in different order and the sheets can have other columns with differnt names that will not be calculated by the script (eg. Status, Notes etc.)

In case of different data definition on your field columns, please, adjust the fields either the script to match your excel file, or adjust your file to match the script
