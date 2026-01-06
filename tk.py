from tkinter import *
from topleveld import *
root = Tk()
root.geometry("700x400")
root.title("اطلاعات")
root.configure(bg="#CADEE5")
root.resizable(False, False)  

l =Label(root,bg="#CADEE5", text="خوش آمدید به برنامه من", font=("Arial", 16,"bold"), pady=20)
l.pack(anchor="center")    
top_window = None
selected_item = None
filename = "sina.xlsx"
def menuo():
    menu = Menu(root)
    root.config(menu=menu)
    filemenu = Menu(menu, tearoff=0)
    menu.add_cascade(label="اطلاعات", menu=filemenu)
    filemenu.add_command(label="اضافه کردن اطلاعات", command=lambda: toplevel_1(root))


    menu.add_command(label="خروج", command=root.quit)


menuo()
root.mainloop()
