import logging
import setup_logger
import tkinter as tk
import tkinter.filedialog
from tkinter import *
from tkinter import messagebox

VERSION = "v0.5"
# localFile == Nitin's file
# remoteFile == Partner's file
class MerginatorUI:

    def __init__(self, config, mergeCallback):
        self.remoteFileTextBox = None
        self.localFileTextBox = None
        self.auditFileTextBox = None
        self.mergeCallback = mergeCallback
        self.logger = logging.getLogger('merginator.UI')
        self.window = tk.Tk()
        self.window.title(f"Merginator {VERSION}")
        self.window.eval('tk::PlaceWindow . center')
        self.window.resizable(False, False)
        self.window.geometry("370x180")

    def openFile(self, entryField):
        myfile = tkinter.filedialog.askopenfile().name
        entryField.set(myfile)


    def merge(self):
        if self.localFileTextBox.get() == "" or self.remoteFileTextBox.get() == "":
            messagebox.showerror("Empty", "Please select a file")
        else:
            messagebox.showinfo("Success", "Merge Successful")

    def Setup(self):
        remoteFileStr = StringVar()
        localFileStr = StringVar()
        auditFileStr = StringVar()

        Label(self.window, text="Nitin's File", fg="blue").grid(row=0, column=0)
        self.localFileTextBox = Entry(self.window, width= 50, textvariable=localFileStr)
        self.localFileTextBox.grid(row=1, column=0, padx=5)
        Button(self.window, text="Browse", command=lambda: self.openFile(localFileStr)).grid(row=1, column=1)

        Label(self.window, text="Partner's File", fg="Blue").grid(row=2, column=0)
        self.remoteFileTextBox = Entry(self.window, width=50, textvariable=remoteFileStr)
        self.remoteFileTextBox.grid(row=3, column=0, padx=5)
        Button(self.window, text="Browse", command=lambda: self.openFile(remoteFileStr)).grid(row=3, column=1)

        Label(self.window, text="Audit File", fg="blue").grid(row=4, column=0)
        self.auditFileTextBox = Entry(self.window, width= 50, textvariable=auditFileStr)
        self.auditFileTextBox.grid(row=5, column=0, padx=5)
        Button(self.window, text="Browse", command=lambda: self.openFile(auditFileStr)).grid(row=5, column=1)


        Button(self.window, text="Merge", font=50,
               command=lambda: self.mergeCallback(localFileStr.get(),
                remoteFileStr.get(), auditFileStr.get())).grid(row=6, column=0, columnspan=2, padx=0)

    def Run(self):
        self.window.mainloop()
