import tkinter as tk
from tkinter import ttk,messagebox
import openpyxl
from openpyxl import load_workbook

win = tk.Tk()
win.title("Application")
win.geometry("325x500")
win.configure(bg="#f5df4e")

path = r"C:\Users\hp\OneDrive\Desktop\Employee_Info.xlsx"
A = openpyxl.load_workbook(path)
B = A["Sheet1"]

def btn_show():
    Employee_Name = ent.get()
    Address = addt.get()
    Email = emt.get()
    Contact_Number = cnt.get()
    Date_Of_Birth = dobt.get()
    Gender = gcb.get()
    Employee_Status = est.get()
    B.append([Employee_Name,Address,Email,Contact_Number,Date_Of_Birth,Gender,Employee_Status])
    A.save(path)
    
    if Employee_Name and Address and Email and Contact_Number and Date_Of_Birth and Gender and Employee_Status:
        messagebox.showinfo("Status","Your Data Captchured Successfully...!")
    else:
        messagebox.showwarning("Try again","Fill all the data")


title = tk.Label(win,text=("----< XYZ COMPANY >----"),font=("Arial",15,"bold","underline"),fg="blue",bg="#f5df4e",anchor="center")
title.grid(row= 0, column=0,columnspan=2,pady=5)    #Declared First title as title

stitle = tk.Label(win,text=("-------- Application form for Employees --------"),font=("Times New Roman",12,"bold"),fg="#fa5502",bg="#f5df4e")
stitle.grid(row= 1, column=0,columnspan=2,pady=5)   #Declared Second title as stitle

fh = tk.Label(win,text=("Employee Information:"),font=("Arial",8,"bold"),fg="black",bg="#f5df4e")
fh.grid(row= 2, column=0,pady=2,padx=10,sticky="w")     #Declared Firsh heading as fh

en = tk.Label(win,text=("Enter your name"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
en.grid(row= 3, column=0,pady=2,padx=10,sticky="w")        #Declared Employee name as en
ent = tk.Entry(win,width="25")
ent.grid(row= 3, column=1,pady=2)       #Declared Employee name Text box as ent


add = tk.Label(win,text=("Enter Your Address"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
add.grid(row= 4, column=0,pady=2,padx=10,sticky="w")    #Declare Address as add
addt = tk.Entry(win,width="25")
addt.grid(row= 4, column=1,pady=2)      #Declare Address text box as addt

em = tk.Label(win,text=("Enter Your Email"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
em.grid(row= 5, column=0,pady=2,padx=10,sticky="w")    #Declare Email as em
emt = tk.Entry(win,width="25")
emt.grid(row= 5, column=1,pady=2)      #Declare Email text box as emt

cn = tk.Label(win,text=("Enter Your Contact Number"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
cn.grid(row= 6, column=0,pady=2,padx=10,sticky="w")    #Declare Contact Number as cn
cnt = tk.Entry(win,width="25")
cnt.grid(row= 6, column=1,pady=2)      #Declare Contact text box as cnt

dob = tk.Label(win,text=("Date of birth (DD-MM-YYYY)"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
dob.grid(row= 7, column=0,pady=2,padx=10,sticky="w")    #Declare Date of Birth as dob
dobt = tk.Entry(win,width="25")
dobt.grid(row= 7, column=1,pady=2)      #Declare Date of Birth text box as dob

#g = tk.Label(win,text=("Gender (Male/Female/Other)"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
#g.grid(row= 8, column=0,pady=2,padx=10,sticky="w")    #Declare Gender as g
#gt = tk.Entry(win,width="25")
#gt.grid(row= 8, column=1,pady=2)      #Declare Gender text box as gt

gl = tk.Label(win,text=("Gender"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
gl.grid(row= 8, column=0,pady=2,padx=10,sticky="w")
glist = ['Male','Female','Other']
gcb = ttk.Combobox(win,values=glist,width="22")
gcb.grid(row= 8, column=1,pady=2)

es = tk.Label(win,text=("Employee Status"),font=("Calibri",8,"bold","underline"),bg="#f5df4e")
es.grid(row= 9, column=0,pady=2,padx=10,sticky="w")     #Declare Employee Status as es
eslist = ['Fresher','Experienced']
est = ttk.Combobox(win,values=eslist,width="22")
est.grid(row= 9, column=1,pady=2)      #Declare Employee status text box as est

btn = tk.Button(win,text="Submit",bg="#6af54e",activebackground="darkred",command=btn_show)
btn.grid(row= 10, column=0,pady=30)

cbtn = tk.Button(win,text="Close",fg="white",bg="#f52a2a",command=win.destroy)
cbtn.grid(row=10,column=1,pady=30)
