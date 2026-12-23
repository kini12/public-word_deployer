"""
Word Deployer Application

This application allows users to fill in form fields and merge that data into a Word document template.
It uses Tkinter for the GUI and mailmerge for document manipulation.

The application consists of two main classes:
1. Data class - handles data retrieval and document merging
2. App class - handles the graphical user interface

Author: kiki @VCH
"""

from mailmerge.template_message import TemplateMessage
from tkinter import *
from tkinter import messagebox
import tkinter as tk
import os


class Data:
    """
    Data class for handling data operations including retrieving form data 
    and merging it into Word documents.
    """
    
    def __init__(self):
        """Initialize the Data class."""
        # Store form data as instance variables to avoid global scope issues
        self.name_form = ""
        self.first_name_form = ""
        self.age_form = ""
        self.location_form = ""
        
    @staticmethod
    def open_output_folder():
        """
        Open the output folder in the file explorer.
        This method is called when the 'Temp' button is clicked.
        """
        os.system("explorer temp")
    
    def get_data(self):
        """
        Retrieve data from form fields and store it in instance variables.
        
        Returns:
            tuple: A tuple containing (name, first_name, age, location)
        """
        # Get values from the global entry variables
        self.name_form = name_p.get()
        self.first_name_form = first_name_p.get()
        self.age_form = age_p.get()
        self.location_form = location_p.get()
        
        return (self.name_form, self.first_name_form, self.age_form, self.location_form)
    
    def publish(self):
        """
        Publish the merged document by retrieving data and creating a new Word file.
        This method is called when the 'Publish' button is clicked.
        """
        cwd = os.getcwd()
        path = cwd
        
        # Check if output directory exists and is accessible
        if os.path.isdir(path) and os.path.exists(path):
            # Get the data from form fields
            self.get_data()
            print("Data is about to be copied into the word file")
            
            # Define template and output paths
            template_1 = "temp/file_1.docx"
            
            try:
                # Create MailMerge object and merge data
                document_1 = TemplateMessage(template_1)
                document_1.merge(
                    name_w=self.name_form,
                    first_n_w=self.first_name_form,
                    age_w=self.age_form,
                    location_w=self.location_form
                )
                
                # Write the merged document
                document_1.write('file_output.docx')
                
                # Rename the file with user's name
                os.rename(
                    'file_output.docx', 
                    "%s_%s.docx" % (self.first_name_form, self.name_form)
                )
                
                print("Data copied successfully!")
                messagebox.showinfo("Success", "Document created successfully!")
                
            except Exception as e:
                print(f"Error during document creation: {e}")
                messagebox.showerror("Error", f"Failed to create document: {str(e)}")
        else:
            print("Output not empty. Erase file in it and try again.")
            messagebox.showinfo("Warning", "Output folder not empty")


class App(tk.Frame):
    """
    GUI class for the Word Deployer application.
    Handles the user interface design and event handling.
    """
    
    def __init__(self, master=None):
        """
        Initialize the application window and UI components.
        
        Args:
            master: The parent window (Tk instance)
        """
        # Properly initialize the parent class
        super().__init__(master)
        self.master = master
        self.pack()
        
        # Create data handler instance
        self.data_handler = Data()
        
        # Initialize UI components
        self.create_widgets()
    
    def create_widgets(self):
        """
        Create and arrange all GUI widgets (labels, entries, buttons).
        """
        # Set up the main window
        self.master.title("Word Deployer")
        self.master.geometry("350x200")
        self.master.resizable(width=True, height=True)
        
        # Labels for form fields
        l1 = Label(self.master, text="Name")
        l1.grid(row=0, column=0, pady=2)
        
        l2 = Label(self.master, text="First Name")
        l2.grid(row=2, column=0, pady=2)
        
        l3 = Label(self.master, text="Age")
        l3.grid(row=4, column=0, pady=2)
        
        l4 = Label(self.master, text="Location")
        l4.grid(row=6, column=0, pady=4)
        
        # Entry fields for form data
        global name_p
        name_p = StringVar()
        e1 = Entry(self.master, width=40, bd=1, textvariable=name_p)
        e1.grid(row=0, column=1, pady=2)
        
        global first_name_p
        first_name_p = StringVar()
        e2 = Entry(self.master, width=40, bd=1, textvariable=first_name_p)
        e2.grid(row=2, column=1, pady=2)
        
        global age_p
        age_p = StringVar()
        e3 = Entry(self.master, width=40, bd=1, textvariable=age_p)
        e3.grid(row=4, column=1, pady=2)
        
        global location_p
        location_p = StringVar()
        e4 = Entry(self.master, width=40, bd=1, textvariable=location_p)
        e4.grid(row=6, column=1, pady=2)
        
        # Buttons with their respective commands
        b1 = Button(
            self.master, 
            text="Publish", 
            width=16, 
            borderwidth=1, 
            relief="raised", 
            activebackground="green", 
            overrelief="sunken", 
            command=self.data_handler.publish
        )
        b1.grid(row=11, column=1, pady=2)
        
        b2 = Button(
            self.master,
            text="Temp", 
            width=16, 
            borderwidth=1, 
            relief="raised", 
            fg="blue", 
            activebackground="green", 
            overrelief="sunken", 
            command=Data.open_output_folder
        )
        b2.grid(row=12, column=1, pady=2)
        
        b3 = Button(
            self.master,
            text="Fermer", 
            width=16, 
            borderwidth=1, 
            relief="raised", 
            activebackground="green", 
            overrelief="sunken", 
            command=self.master.quit
        )
        b3.grid(row=13, column=1, pady=2)


# Main application execution
if __name__ == "__main__":
    """
    Entry point of the application.
    Creates and runs the main Tkinter window.
    """
    # Create the main window
    root = tk.Tk()
    
    # Create and run the application
    app = App(master=root)
    app.mainloop()  