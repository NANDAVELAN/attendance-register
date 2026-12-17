# Importing modules
import mysql.connector as msc
from tkinter import ttk
import tkinter as tk
from tkinter import messagebox as msg
import datetime, os, sys
import pandas as pd
import win32com.client as win32     #pywin32



date = datetime.date.today().isoformat() # YYYY-MM-DD
changes = False

def Place(event=None):
    try:
        cell_box = table.bbox(selected_iid, column)    # x, y, width, height
        entry.place(x=cell_box[0]+24, y=cell_box[1]+23, w=cell_box[2]-8, h=cell_box[3]-8)
    except Exception:
        try:
            entry.place_forget()
        except Exception:
            pass

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def CreateEntry():
    global entry, changes
    try:
        entry.destroy()
    except Exception:
        pass
    entry = tk.Entry(frame, font=(None, 18), justify="center", bg="silver")
    entry.insert(0, selected_text)
    entry.select_range(0, "end")
    entry.focus()
    Place()
    entry.bind("<FocusOut>", on_focus_lost)
    entry.bind("<Escape>", on_focus_lost)
    entry.bind("<Up>", MoveUp)
    entry.bind("<Down>", MoveDown)
    entry.bind("<Return>", MoveDown)
    table.selection_set(selected_iid)
    if not changes:
        root.title("*Attendance Register*")
        changes = True

def on_click_release(event):
    global selected_iid, selected_text, column
    region_clicked = table.identify_region(event.x, event.y)
    if region_clicked != "cell": return
    column = table.identify_column(event.x)
    selected_iid = table.focus()
    selected_text = table.item(selected_iid, "values")[int(column[1:])-1]
    if column=="#4": CreateEntry()

def on_focus_lost(event=None):
    try:
        new_value = entry.get()
        if new_value.lower()=='a': new_value = "Absent"
        elif new_value.lower()=='p': new_value = "Present"
        selected_values = table.item(selected_iid).get("values")
        selected_values[3] = new_value
        table.item(selected_iid, values=selected_values)
        entry.destroy()
    except Exception:
        pass

def go_down(event=None):
    global selected_iid
    on_focus_lost()
    selected_iid = str(int(selected_iid)+1)
    CreateEntry()

def MoveUp(event):
    global selected_iid
    try:
        if int(selected_iid)==0 or column!="#4": return
        on_focus_lost()
        selected_iid = str(int(selected_iid)-1)
        selected_text = table.item(selected_iid, "values")[int(column[1:])-1]
        cell_box = table.bbox(selected_iid, column)    # x, y, width, height
        if cell_box=='': table.yview_scroll(-1, "units")
        CreateEntry()
    except Exception:
        pass

def MoveDown(event):
    global selected_iid
    try:
        if int(selected_iid)==len(mydata)-1 or column!="#4": return
        on_focus_lost()
        selected_iid = str(int(selected_iid)+1)
        selected_text = table.item(selected_iid, "values")[int(column[1:])-1]
        cell_box = table.bbox(selected_iid, column)    # x, y, width, height
        if cell_box=='' or cell_box[1]>table.winfo_height()-50: # Here 50 is rowheight (Important)
            table.yview_scroll(+1, "units")
        CreateEntry()
    except Exception:
        pass
    
def Save(event=None):
    global changes
    lst = []
    on_focus_lost()
    for i in range(len(mydata)):
        var = table.item(i, "values")[3]
        lst.append(var)
    dataframe(lst)
    if changes:
        root.title("Attendance Register")
        changes = False
    ans = msg.askquestion("Notification", "Today's attendance has been saved. \nDo you want to open the file?")
    if ans=="yes": os.startfile("attendance12d.xlsx")

def Exit():
    if changes:
        ans = msg.askyesnocancel("Save On Close?", "Do you want to save the changes made before closing?")
        if ans==None:
            return
        elif ans==True:
            Save()
        else:
            root.destroy()
    else:
        root.destroy()

# Connecting with database
con = msc.connect(host=os.environ.get('DB_HOST', 'localhost'), user=os.environ.get('DB_USER', 'root'),
                  passwd=os.environ.get('DB_PASSWORD', ''), database=os.environ.get('DB_NAME', 'd85'))
cursor = con.cursor()
cursor.execute('select*from attendance2;')
mydata=cursor.fetchall()
con.close()

# Creating main window
root = tk.Tk()
root.state("zoomed")
root.title("Attendance Register")
root.iconbitmap(resource_path('logo.ico'))
root.bind("<MouseWheel>", on_focus_lost)
root.bind("<Control-s>", Save)
root.protocol("WM_DELETE_WINDOW", Exit)

heading = tk.Label(root, text="Attendance    of    12-D", font="TimesNewRoman 32 bold")
heading.pack()

frame = tk.Frame(root)
frame.pack(expand=True, fill="both")

save_btn = tk.Button(root, text="Save", font="Arial 24", command=Save)
save_btn.pack()

table = ttk.Treeview(frame, column=("roll_no", "uid", "name", "date"))
table.pack(expand=True, fill='both', padx=20, pady=20)
column = 3

table.heading("#0", text='')
table.heading("roll_no", text="Roll No.")
table.heading("uid", text="UID")
table.heading("name", text="Name")
table.heading("date", text=date)

table.column("#0", width=0, stretch="no")
table.column("roll_no", anchor='center')
table.column("uid", anchor='center')
table.column("name", width= 350 ,anchor ='w')
table.column("date", anchor ='center')

table.bind("<ButtonRelease-1>", on_click_release)

# Theme for the table
style = ttk.Style(root)
style.theme_use("alt")

# Font and Colour of table
style.configure("Treeview.Heading", font=(None, 20, "bold"))
style.configure("Treeview", font=(None, 18), rowheight=50)
style.map("Treeview", background=[("selected", "yellow")], foreground=[("selected", "black")])

# Adding Data
for i in range(len(mydata)):
    table.insert(parent='', index="end", iid=i, values=mydata[i]+('',))


# Define a dictionary containing attendance for 1 daya
def dataframe(lst):
    try:
        df = pd.read_excel('attendance12d.xlsx')
    except FileNotFoundError:
        ds={
            'Rno' :[mydata[i][0] for i in range (len(mydata))],
            'UID' :[mydata[i][1] for i in range (len(mydata))],
            'Name': [mydata[i][2] for i in range(len(mydata))],
            }
        df = pd.DataFrame(ds)                  

    df[date]=lst   
    df.to_excel('attendance12d.xlsx', index =False )
    ## width of the xl file
    excel = win32.gencache.EnsureDispatch('Excel.Application')
    wb = excel.Workbooks.Open(os.path.abspath('attendance12d.xlsx'))  # Excel COM needs an absolute path
    ws = wb.Worksheets("Sheet1")
    ws.Columns.AutoFit()
    wb.Save()
    excel.Application.Quit()

root.mainloop()






