import sys
import openpyxl
import array
ws_path = (sys.argv[1])    
class SwitchData:
    def __init__(self, port, description, ip, vlan_mode, vlan_port):
        self.port = port
        self.description = description
        self.ip = str(ip).replace(",",".") #this was made in case the net designer used , instead of .
        self.vlan_mode = vlan_mode
        self.vlan_port = vlan_port
        self.out_to_file =''
        if description != None and description != '': #in case no description is available the port will not be configured
            self.out_to_file += str("interface " + str(self.port) + "\n")
            if ip != None:
                self.out_to_file += str("description " + str(self.description) + " - " + str(self.ip) + "\n")
            else: 
                self.out_to_file += str("description " + str(self.description) + "\n")
            self.vlan_setter()
            self.out_to_file += str("shutdown" + "\n") #CAREFUL this will put all the  ports as closed, change this parameter in the output for the port you need for remote access 
        
    def vlan_setter(self):
        if "trunk" in str(self.vlan_mode).lower():
            self.out_to_file += str("switchport trunk allowed vlan " + str(self.vlan_port) + "\n")
            self.out_to_file += str("switchport mode trunk" + "\n")
        else:
            self.out_to_file += str("switchport access vlan " + str(self.vlan_port) + "\n")
            self.out_to_file += str("switchport mode access" + "\n")
    
    def print_to_file(self):
        return str(self.out_to_file  + "\n")

class IE1000Data: 
    def __init__(self, port, label, ip, vlan_mode, vlan_port):
        self.port = port
        self.label = str(label).replace(".","_")
        self.label = str(self.label).replace(" ","")
        self.ip = str(ip).replace(",", "_") #IE-1000 doesen't accept . on labels
        self.ip = str(self.ip).replace(".","_")
        self.vlan_mode = vlan_mode
        self.vlan_port = vlan_port
        self.out_to_file =''
        if label != None:
            self.out_to_file += str("interface " + str(self.port) + "\n")
            self.vlan_setter()
            self.out_to_file += str("qos dscp-remark rewrite" + "\n") #change in case of need
            if ip != None:
                self.out_to_file += str("label " + str(self.label) + "-" + str(self.ip) + "\n")
            else :
                self.out_to_file += str("label " + str(self.label) + "\n")
            self.out_to_file += str("qos dscp-remark rewrite") #change in case of need
        elif "1/8" in str(self.port): #IMPORTANT this is because IE-1000 switch uses this port as management, change in case you know what you're doing
            self.out_to_file += str("interface " + str(self.port) + "\n")
            self.out_to_file += str("switchport access vlan 2 \nswitchport hybrid native vlan 2\nswitchport hybrid allowed vlan 2\nswitchport hybrid port-type c-port\nqos dscp-remark rewrite\nlabel management" + "\n")
    def vlan_setter(self):
        if "trunk" in str(self.vlan_mode).lower():
            self.out_to_file += str("switchport trunk allowed vlan " + str(self.vlan_port) + "\n")
            self.out_to_file += str("switchport mode trunk" + "\n")
        else:
            self.out_to_file += str("switchport access vlan " + str(self.vlan_port) + "\n")
            self.out_to_file += str("switchport mode access" + "\n")
    def print_to_file(self):
        return str(self.out_to_file  + "\n")
            
class RouterData:
    def __init__(self, port, description, ip, mask, standby, vlan_mode):
        self.port = port
        self.description = description
        self.ip = str(ip).replace(",",".")
        if mask != '':
            self.mask = str(mask).replace(",",".")
        self.standby = standby
        self.vlan_mode = vlan_mode
        self.out_to_file =''
        self.out_to_file += str("interface " + str(self.port) + "\n")
        if description != None:     
            self.out_to_file += str("description " + str(self.description) + "\n")# per i router è contrario, l'ip deve configurarsi anche se non c'è la description
        if mask != '':
            self.out_to_file += str("ip address " + self.ip + " " + self.mask + "\n")
        elif ip != None:
            self.out_to_file += str("ip address " + self.ip + "\n")
        if vlan_mode != None:
            self.encapsulation()
        self.out_to_file += str("no shut" + "\n") 
        
#since the excel template has the vlan number at the end of the port, for the router, this section uses slicing to only select the end of the last part after the decimal (eg. port field "GigabitEthernet0/0/2.285" will result in "285")
    def encapsulation(self):
       vlan_port = ''
       port_field_char = str(self.port[::-1])[0]
       stringcounter = 0
       while "." not in port_field_char and "/" not in port_field_char:
            vlan_port += str(port_field_char)
            stringcounter += 1
            port_field_char = str(self.port[::-1])[stringcounter]
       vlan_port = vlan_port[::-1] #after reversing the port field to start from the last character , re-reversing the extracted data to make it back to normal
       if "trunk" in str(self.vlan_mode).lower():
            self.out_to_file += str("encapsulation dot1Q " + vlan_port + "\n")
       else:        
            self.out_to_file += str("encapsulation dot1Q " + vlan_port + " native" + "\n")
       if self.standby != None:
            self.out_to_file += str("standby " + vlan_port + " ip " + self.standby + "\n")
            
    def print_to_file(self):
        return str(self.out_to_file  + "\n")

print("extracting excel")

wb = openpyxl.load_workbook(ws_path)  #open argument passed file
sheets = wb.sheetnames #create an array with sheets name

print("compatible sheets: ")
for sheet in sheets:
    current_sheet = []
    print ("do you want to generate code for " + wb[sheet].title + " y/n")
    if input() == "y":
        ws = wb.active =  wb[sheet] 
        type_of_app = str(ws['A1'].value)
        print(type_of_app)
        print("Please specify the starting row, including the field row")
        min_row=int(input())        

        port_field = ''
        description_field = ''
        ip_field = ''
        mask_field = ''
        standby_field = ''
        vlan_port_field = ''
        vlan_mode_field = ''
        i = 0
        while i < ws.max_column:    #cycles through the columns to find what column contains fields and saves them in a relative variable for the current sheet
            curr_column = chr(65 + i)
            i += 1
            temp_str = str(curr_column) + str(min_row)
            if ("port" in str(ws[temp_str].value).lower()) or ("interface" in str(ws[temp_str].value).lower()):
                port_field = str(curr_column)
            elif "description" in str(ws[temp_str].value).lower():
                description_field = str(curr_column)
            elif "ip" in str(ws[temp_str].value).lower():
                ip_field = str(curr_column)
            elif "mask" in str(ws[temp_str].value).lower():
                mask_field = str(curr_column)
            elif("standby" in str(ws[temp_str].value).lower()) or ("gateway" in str(ws[temp_str].value).lower()):  #this project is based for a standard where the standby field can be called gateway by net designers, in case your excels alway call the field as "standby" you can remove the  "gateway" option in the above elif
                standby_field = str(curr_column)
            elif ("mode" in str(ws[temp_str].value).lower()) or "dot1q" in str(ws[temp_str].value).lower():
                vlan_mode_field = str(curr_column) 
            elif "allowed" in str(ws[temp_str].value).lower():
                vlan_port_field = str(curr_column)
        
        ip_value = None       
        print("Please specify the last value row")
        max_row=int(input()) + 1 
        print("generating inputs")
        print("------------------------------------------")
        #This is cases for a cisco Router, generic cisco Swtich or cisco IE1000, adjust this ifs with the required apparatuses 
        if "Router" in type_of_app:
            with open(str(type_of_app), "w") as f:
                min_row += 1
                while min_row < max_row:
                    if ip_field == '':
                        ip_value = None
                    else:
                        ip_value = ws[str(ip_field + str(min_row))].value
                    if (mask_field != '') or (standby_field != ''):
                        dataRouter = RouterData(ws[str(port_field + str(min_row))].value, ws[str(description_field + str(min_row))].value, ip_value , ws[str(mask_field + str(min_row))].value, ws[str(standby_field + str(min_row))].value, ws[str(vlan_mode_field + str(min_row))].value)
                    else:
                        dataRouter = RouterData(ws[str(port_field + str(min_row))].value, ws[str(description_field + str(min_row))].value,  ip_value, '', '', ws[str(vlan_mode_field + str(min_row))].value)
                    min_row += 1
                    f.write(str(dataRouter.print_to_file()) + "\n" + "!" + "\n")
        elif "IE-1000" in type_of_app:    
            with open(str(type_of_app), "w") as f:
                min_row += 1
                while min_row < max_row: #this while will cycle through all the rows selecting only the needed columns
                    if ip_field == '':
                        ip_value = None
                    else:
                        ip_value = ws[str(ip_field + str(min_row))].value
                    dataIE1000 = IE1000Data(ws[str(port_field + str(min_row))].value, ws[str(description_field + str(min_row))].value,  ip_value, ws[str(vlan_mode_field + str(min_row))].value, ws[str(vlan_port_field + str(min_row))].value)
                    min_row += 1 
                    f.write(str(dataIE1000.print_to_file()) + "\n" + "!" + "\n")
        elif "Switch" in type_of_app and "IE-1000" not in type_of_app: #this while will cycle through all the rows selecting only the needed columns    
            with open(str(type_of_app), "w") as f:
                min_row += 1
                while min_row < max_row:
                    if ip_field == '':
                        ip_value = None
                    else:
                        ip_value = ws[str(ip_field + str(min_row))].value
                    dataswitch = SwitchData(ws[str(port_field + str(min_row))].value, ws[str(description_field + str(min_row))].value,  ip_value, ws[str(vlan_mode_field + str(min_row))].value, ws[str(vlan_port_field + str(min_row))].value)
                    min_row += 1 
                    f.write(str(dataswitch.print_to_file()) + "\n" + "!" + "\n")
        else:
            print("Apparatus Type not recognized")
            continue    
        print("------------------------------------------")
        print("Please rememeber to change to no shut the ports you need open")
    else:
        print("skipping " + wb[sheet].title)
    
