import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import openpyxl, os
import matplotlib.pyplot as plt
from fpdf import FPDF
import pandas as pd

# ---------- Folders ----------
os.makedirs("reports", exist_ok=True)
os.makedirs("charts", exist_ok=True)

# ---------- EXCEL ----------
file_name = "trips.xlsx"
if not os.path.exists(file_name):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Trips"
    ws.append(["ID","Destination","Days","Hotel","Food","Transport","Total","Mood","Notes","Date"])
    wb.save(file_name)

# ---------- FUNCTIONS ----------
def validate_float(var):
    try:
        return float(var.get())
    except:
        messagebox.showerror("Error","Enter valid number!")
        return None

def calculate_total():
    h = validate_float(hotel_var)
    f = validate_float(food_var)
    t = validate_float(transport_var)
    if h is None or f is None or t is None:
        return None
    total = h+f+t
    total_var.set(f"₹ {total:.2f}")
    return total

def clear_fields():
    destination_var.set("")
    days_var.set("")
    hotel_var.set("")
    food_var.set("")
    transport_var.set("")
    total_var.set("")
    mood_var.set("😀")
    notes_var.set("")

def save_trip():
    total = calculate_total()
    if total is None: return
    mood = mood_var.get()
    notes = notes_var.get()
    wb = openpyxl.load_workbook(file_name)
    ws = wb["Trips"]
    next_id = 1 if ws.max_row==1 else ws.cell(row=ws.max_row,column=1).value +1
    ws.append([next_id,destination_var.get(),days_var.get(),hotel_var.get(),
               food_var.get(),transport_var.get(),total,mood,notes,
               datetime.now().strftime("%d-%m-%Y")])
    wb.save(file_name)
    messagebox.showinfo("Saved","Trip saved successfully!")
    clear_fields()
    view_trips()

def view_trips():
    for row in tree.get_children():
        tree.delete(row)
    wb = openpyxl.load_workbook(file_name)
    ws = wb["Trips"]
    for row in ws.iter_rows(min_row=2,values_only=True):
        tree.insert("",tk.END,values=row)

def delete_trip():
    selected = tree.focus()
    if not selected: return
    val = tree.item(selected,"values")
    wb = openpyxl.load_workbook(file_name)
    ws = wb["Trips"]
    for row in ws.iter_rows(min_row=2):
        if row[0].value == int(val[0]):
            ws.delete_rows(row[0].row,1)
            break
    wb.save(file_name)
    view_trips()

def generate_report():
    wb = openpyxl.load_workbook(file_name)
    ws = wb["Trips"]
    data = pd.DataFrame(ws.values)
    data.columns = data.iloc[0]
    data = data[1:]
    if data.empty:
        messagebox.showinfo("Info","No trips recorded!")
        return

    # Pie: Expenses
    expenses = data[['Hotel','Food','Transport']].astype(float).sum()
    plt.figure(figsize=(5,5))
    plt.pie(expenses, labels=expenses.index, autopct='%1.1f%%', startangle=90,colors=['#3498db','#2ecc71','#e74c3c'])
    plt.title("Expenses Breakdown")
    plt.savefig("charts/expenses.png")
    plt.close()

    # Bar: Top destinations
    dest_counts = data['Destination'].value_counts()
    plt.figure(figsize=(6,4))
    dest_counts.plot(kind='bar',color='#00adb5')
    plt.title("Trips by Destination")
    plt.ylabel("Number of Trips")
    plt.savefig("charts/destinations.png")
    plt.close()

    # PDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial","B",18)
    pdf.cell(0,10,"Travel Planner Report",ln=True,align="C")
    pdf.ln(10)
    pdf.image("charts/expenses.png",x=30,w=150)
    pdf.ln(10)
    pdf.image("charts/destinations.png",x=30,w=150)
    pdf.ln(10)
    pdf.set_font("Arial","B",12)
    pdf.cell(0,10,"Trips Summary:",ln=True)
    for idx,row in data.iterrows():
        pdf.set_font("Arial","",11)
        pdf.multi_cell(0,7,f"{row['ID']}. {row['Destination']} | Days: {row['Days']} | Total: ₹{row['Total']} | Mood: {row['Mood']} | Notes: {row['Notes']}")
    pdf.output(f"reports/Travel_Report_{datetime.now().strftime('%d%m%Y_%H%M%S')}.pdf")
    messagebox.showinfo("Report","PDF saved in 'reports' folder!")

# ---------- UI ----------
root = tk.Tk()
root.title("🌏 Smart Travel Planner")
root.geometry("950x700")
root.configure(bg="#1e1e2f")

style = ttk.Style(root)
style.theme_use("clam")
style.configure("Treeview",background="#2b2b3c",foreground="white",rowheight=25,fieldbackground="#2b2b3c")
style.configure("Treeview.Heading",background="#00adb5",foreground="white",font=("Arial",12,"bold"))

# Title
tk.Label(root,text="🌏 Smart Travel Expense & Mood Planner",font=("Arial",20,"bold"),fg="white",bg="#1e1e2f").pack(pady=10)

# Input Frame
frame = tk.Frame(root,bg="#2b2b3c",padx=20,pady=20)
frame.pack(pady=10)

destination_var = tk.StringVar()
days_var = tk.StringVar()
hotel_var = tk.StringVar()
food_var = tk.StringVar()
transport_var = tk.StringVar()
total_var = tk.StringVar()
mood_var = tk.StringVar(value="😀")
notes_var = tk.StringVar()

def create_entry(label,var,row):
    tk.Label(frame,text=label,fg="white",bg="#2b2b3c",font=("Arial",11)).grid(row=row,column=0,sticky="w",pady=5)
    tk.Entry(frame,textvariable=var,width=25).grid(row=row,column=1,pady=5)

create_entry("Destination",destination_var,0)
create_entry("Days",days_var,1)
create_entry("Hotel Cost",hotel_var,2)
create_entry("Food Cost",food_var,3)
create_entry("Transport Cost",transport_var,4)

tk.Label(frame,text="Total Budget",fg="white",bg="#2b2b3c").grid(row=5,column=0)
tk.Label(frame,textvariable=total_var,fg="#00ffcc",bg="#2b2b3c",font=("Arial",12,"bold")).grid(row=5,column=1)

tk.Label(frame,text="Mood",fg="white",bg="#2b2b3c").grid(row=6,column=0)
tk.OptionMenu(frame,mood_var,"😀","😐","😞").grid(row=6,column=1,sticky="w")

create_entry("Notes",notes_var,7)

# Buttons
tk.Button(frame,text="Calculate Total",command=calculate_total,bg="#00adb5",fg="white",width=15).grid(row=8,column=0,pady=10)
tk.Button(frame,text="Save Trip",command=save_trip,bg="#4CAF50",fg="white",width=15).grid(row=8,column=1,pady=10)
tk.Button(frame,text="Generate Report",command=generate_report,bg="#ff9800",fg="white",width=25).grid(row=9,column=0,columnspan=2,pady=10)

# Table
columns = ("ID","Destination","Days","Hotel","Food","Transport","Total","Mood","Notes","Date")
tree = ttk.Treeview(root,columns=columns,show="headings",height=12)
for col in columns:
    tree.heading(col,text=col)
    tree.column(col,width=90)
tree.pack(pady=10)

# Table Buttons
btn_frame = tk.Frame(root,bg="#1e1e2f")
btn_frame.pack()
tk.Button(btn_frame,text="Refresh",command=view_trips,bg="#2196F3",fg="white",width=12).grid(row=0,column=0,padx=5)
tk.Button(btn_frame,text="Delete Selected",command=delete_trip,bg="#f44336",fg="white",width=15).grid(row=0,column=1,padx=5)

view_trips()
root.mainloop()