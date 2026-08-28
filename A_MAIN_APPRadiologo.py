import os
import sys
import subprocess
import shutil
from docx import Document
from docx.shared import Pt, RGBColor
import pandas as pd
import datetime as dt
import tkinter as tk
from tkcalendar import *
from tkinter import Tk,ttk, Label, Button, Entry, Frame, filedialog, messagebox, END
from B_Library_APPRadiologo import *


def main():
    app1 = Application()
    app1.mainloop()

class Application(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Guardar en Excel y buscar machote')
        #self.geometry('750x480')
        self.resizable(0,0)
        self.config(bg='#5abeb6')

        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.rowconfigure(2, weight=1)
        self.rowconfigure(3, weight=1)
        
        
        Top_frame1 = InputForm(self,bg='#E74C3C')
        Top_frame1.grid(row=0, column=0,columnspan=3, sticky='nsew', padx=5, pady=5)
        Mid_Left_frame = LabelsForm(self,bg='#5abeb6')
        Mid_Left_frame.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)
        self.entry_form = EntryForm(self, bg='#5abeb6')
        self.entry_form.grid(row=1, column=1, sticky="nsew", padx=5, pady=5)
        self.calendar_form = CalendarForm(self, bg='#489891')
        self.calendar_form.grid(row=1, column=2, sticky="nsew", padx=5, pady=5)
        Bottom_frame = ButtonForm(self, target_instance=self.entry_form,calendar_instance=self.calendar_form, bg='gray16', pady=3)
        Bottom_frame.grid(row=2, column=0,columnspan=3, sticky="nsew", padx=5, pady=5)
        btm_frame2 = InputForm(self,bg='lavender',pady=3)
        btm_frame2.grid(row=3, column=0, sticky="nsew", padx=5, pady=5)

        self.entry_form.update_price()

class InputForm(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent,**kwargs)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

class CalendarForm(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent,**kwargs)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        

        self.Fecha = tk.Label(self, text ='Fecha Estudio', width=10,).grid(row=0, column=0, padx=5, pady= (10,5))
        self.current_date = dt.datetime.now()
        self.date_string = self.current_date.strftime("%d/%m/%Y")
        self.ingresa_Fecha = tk.Label(self, text=self.date_string, width=10, font = ('Arial',12),fg='black',bg="#4de0d7", borderwidth=3, relief="sunken")
        self.ingresa_Fecha.grid(row=0, column=1, padx=(5,25), pady= (10,5))
        
        self.Instruc_1 = tk.Label(self, text ='Elija una fecha del calendario', width=30,)
        self.Instruc_1.grid(row=1, column=0,columnspan= 2,pady= (10,17))
        
        #Calendar widget
        self.cal = Calendar(self, selectmode="day",locale='es_ES',date_pattern='dd/mm/yyyy',font="Arial 12")
        self.cal.grid(row=2, column=0, columnspan= 2, sticky="s", padx=5, pady=(5,25))
        #rowspan=2, 
        # Bind the calendar selection event to the function
        self.cal.bind("<<CalendarSelected>>", self.update_label)

      # Get the selected date from the calendar and update the label text
    def update_label(self, _event=None):
        self.ingresa_Fecha.config(text=f"{self.cal.get_date()}")  

class LabelsForm(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent,**kwargs)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        self.Paciente = tk.Label(self, text ='Paciente', width=12).grid(row=0, column=0,sticky='wn', padx=5, pady=(5,10))
        self.FechaNac = tk.Label(self, text ='Fecha Nacimiento', width=12).grid(row=1, column=0,sticky='wn', padx=5, pady=5)
        self.Telefono = tk.Label(self, text ='Teléfono', width=12).grid(row=2, column=0,sticky='n', padx=5, pady=(0,5)) 
        self.T_estudio = tk.Label(self, text ='Tipo de Estudio', width=12).grid(row=3, column=0,sticky=tk.W, padx=5, pady=(11,5))
        self.estudio = tk.Label(self, text ='Estudio', width=12).grid(row=4, column=0,sticky=tk.W, padx=5, pady=(11,5))
        self.Area_rev = tk.Label(self, text ='Diagnostico/Area', width=12).grid(row=5, column=0,sticky=tk.W, padx=5, pady=(11,5))
        self.Tipo_Paciente = tk.Label(self, text ='Tipo de Paciente', width=12).grid(row=6, column=0,sticky=tk.W, padx=5, pady=(11,5))
        self.comment = tk.Label(self, text='Comentario:',width=12).grid(row=7, column=0,sticky='ws', padx=5, pady=(10,70))
        
class EntryForm(tk.Frame):
    def __init__(self, parent, **kwargs):
        super().__init__(parent,**kwargs)

    
        self.nomb_Paciente1= []
        self.FechaNac1= []
        self.Telefono1= []
        self.fecha1= []
        self.T_Estudio1= []
        self.estudio1= []
        self.Area_rev1= []
        self.Tipo_Paciente1= []
        self.Comment1= []
        self.Costo1=[]
        self.Ingreso1=[]
        self.combo1_var = tk.StringVar()
        self.combo2_var = tk.StringVar()
        self.combo3_var = tk.StringVar()
        self.combo4_var = tk.StringVar()
        self.source_file_path = ""
        self.doc = None
        self.result_value = None

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        
        #OBJ_1_Entry_1 paciente 
        self.ingresa_paciente = ttk.Entry(self, width=30)
        self.ingresa_paciente.grid(row=0, column=0, sticky='wn', padx=5, pady=5)
         #OBJ_2_Entry_2 Fecha Nacimiento 
        #self.ingresa_FechaNac = ttk.Entry(self, width=30)
        self.ingresa_FechaNac = DateEntry(self, width=28,date_pattern='dd/mm/yyyy')
        self.ingresa_FechaNac.grid(row=1, column=0, sticky='wn', padx=5, pady=5)
        #OBJ_2_Entry_3 Telefono 
        self.ingresa_telefono = ttk.Entry(self, width=29)
        self.ingresa_telefono.grid(row=2, column=0, sticky='wn', padx=5, pady=5)
        #OBJ_3_Combobox 1 estudio US/TAC/RX
        #Combobox (Do not chain .grid() on the same line) /////'state="readonly"' prevents users from typing custom text
        self.ingresa_T_estudio = self.combo1 = ttk.Combobox(self, width=27, textvariable=self.combo1_var, state="readonly")
        self.ingresa_T_estudio['values'] = list(Libreria_Estudios.keys())
        self.ingresa_T_estudio.grid(row=3, column=0,sticky=tk.W, padx=5, pady=5)
        self.ingresa_T_estudio.set(list(Libreria_Estudios.keys())[0])
        # OBJ_4_Combobox 2 (Subcategory)
        self.ingresa_estudio = self.combo2 = ttk.Combobox(self, width=27, textvariable=self.combo2_var, state="readonly")
        self.ingresa_estudio.grid(row=4, column=0,sticky=tk.W, padx=5, pady=5)
        #OBJ_5_Combobox 3 (Item) 
        self.ingresa_Area_rev = self.combo3 = ttk.Combobox(self, width=19,textvariable=self.combo3_var, state="readonly")
        self.ingresa_Area_rev.grid(row=5, column=0,sticky=tk.W, padx=5, pady=5)
        #OBJ_6_Combobox 4 citado o urgencias
        self.ingresa_Tipo_Paciente = self.combo4 = ttk.Combobox(self,width=15 ,values=Val_Tip_Pac,textvariable=self.combo4_var, state="readonly")
        self.ingresa_Tipo_Paciente.grid(row=6, column=0,sticky=tk.W, padx=5, pady=5)
        self.ingresa_Tipo_Paciente.set(Val_Tip_Pac[0])
        #OBJ_7_Entry_3 comentario
        self.ingresa_Comment = ttk.Entry(self, width=30) 
        self.ingresa_Comment.grid(row=7, column=0,sticky='ws', padx=5, pady=5)        
        
        #BIND Of comboboxes with the respective functions using lambda
        self.ingresa_T_estudio.bind("<<ComboboxSelected>>", lambda e: (self.update_subcategories(e),self.update_price(e)))
        self.ingresa_estudio.bind("<<ComboboxSelected>>", lambda e: (self.update_items(e),self.update_price(e)))
        self.ingresa_Tipo_Paciente.bind("<<ComboboxSelected>>", self.update_price)

        #OBJ_8_Entry_3 comentario
        self.Price_Title = tk.Label(self, text='Precio a paciente $',width=13).grid(row=8, column=0,sticky='w', padx=5, pady=(5,0))
        self.r_Price_lbl = tk.Label(self, text='Elije estudios',width=13)
        self.r_Price_lbl.grid(row=9, column=0,sticky='w', padx=5, pady=(2,5))

        self.r_Pay_lbl = tk.Label(self, text='Elije estudios',width=12)
        self.r_Pay_lbl.grid(row=9, column=0,sticky='e', padx=(5,5), pady=5)
       

        self.update_subcategories()
  

    def update_subcategories(self, _event=None):
        # Get selected category
        cat = self.combo1_var.get()
        # Update second combobox values based on category
        subcategories = list(Libreria_Estudios.get(cat, {}).keys())
        self.combo2['values'] = subcategories
        
        # Reset downstream selections
        if subcategories:
            self.combo2_var.set(subcategories[0])
        else:
            self.combo2_var.set('')
        self.update_items()

    def update_items(self,event=None):
        # Get selected category and subcategory
        cat = self.combo1_var.get()
        subcat = self.combo2_var.get()
        # Update third combobox values based on subcategory
        items = Libreria_Estudios.get(cat, {}).get(subcat, [])
        
        if isinstance(items, dict):
            items = list(items.keys())
        
        self.combo3['values'] = items

        # Reset third selection
        if items:
            self.combo3_var.set(items[0])
        else:
            self.combo3_var.set('')

    def update_price(self, _event=None):
        # Get active criteria combination from dropdown vars
        val1 = self.combo1_var.get().strip()
        val2 = self.combo2_var.get().strip()
        val4 = self.combo4_var.get().strip()
        # Look up the selected combination
        PrecioU_key = (val1, val2, val4)
        Price_US = Precios_E.get(PrecioU_key)
        Pay_US = Cobros_E.get(PrecioU_key)
        PrecioRTO_key = (val1, val2)
        Price_RTO = Precios_R_T_O.get(PrecioRTO_key)
        Pay_RTO = Cobros_R_T_O_Jos.get(PrecioRTO_key)
            
        if val1 == "ULTRASONIDO" and PrecioU_key in Precios_E:
            self.r_Price_lbl.config(text=f"{Price_US}", fg="green")
            self.r_Pay_lbl.config(text=f"{Pay_US}", fg="green")
        elif val1 == "TOMOGRAFIA" or val1 == "RADIOGRAFIA" or val1 == "OTROS" and PrecioRTO_key in Precios_R_T_O: 
            self.r_Price_lbl.config(text=f"{Price_RTO}", fg="green")
            self.r_Pay_lbl.config(text=f"{Pay_RTO}", fg="green")
        else:
            # Fallback if the user picked a combination not present in your data list
            self.r_Price_lbl.config(text="No Existe", fg="red")
            self.r_Pay_lbl.config(text="No Existe", fg="red")

    def agregar_datos(self,fecha_valor, _event=None):
        
        self.nomb_Paciente1.append(self.ingresa_paciente.get())
        self.FechaNac1.append(self.ingresa_FechaNac.get())
        self.Telefono1.append(self.ingresa_telefono .get())
        self.fecha1.append(fecha_valor)
        self.T_Estudio1.append(self.ingresa_T_estudio.get())
        self.estudio1.append(self.ingresa_estudio.get())
        self.Area_rev1.append(self.ingresa_Area_rev.get())
        self.Tipo_Paciente1.append(self.ingresa_Tipo_Paciente.get())
        self.Comment1.append(self.ingresa_Comment.get())
        Costotxt1 = self.r_Price_lbl.cget("text")
        self.Costo1.append(float(Costotxt1))
        Ingresotxt1 = self.r_Pay_lbl.cget("text")
        self.Ingreso1.append(float(Ingresotxt1))

        self.ingresa_paciente.delete(0,END)
        self.ingresa_FechaNac.delete(0,END)
        self.ingresa_telefono.delete(0,END)
        #self.ingresa_Fecha.config(text="")
        #ingresa_T_estudio.delete(0,END)
        #self.ingresa_estudio.set('')
        #self.ingresa_Area_rev.set('')
        #self.ingresa_Tipo_Paciente.set('')
        self.ingresa_Comment.delete(0,END)

    def guardar_datos(self):                                                                                                               
        self.datos = {'Paciente':self.nomb_Paciente1, 'Fecha Nacimiento':self.FechaNac1 ,'Teléfono':self.Telefono1, 'Fecha':self.fecha1, 'Tipo_de_estudio':self.T_Estudio1, 'Estudio':self.estudio1, 'Area_revisada':self.Area_rev1 ,'Tipo_de_paciente':self.Tipo_Paciente1,'Comentario':self.Comment1,'Costo':self.Costo1,'Ingreso':self.Ingreso1}
        self.df_new = pd.DataFrame(self.datos,columns =  ['Paciente', 'Fecha Nacimiento', 'Teléfono', 'Fecha', 'Tipo_de_estudio', 'Estudio', 'Area_revisada','Tipo_de_paciente','Comentario','Costo','Ingreso']) 
        self.file_path = "C:\Users\USUARIO\Documents\DR. JOSAFAT\SUMA DE ESTUDIOS\Registro_DrHJCM.xlsx"
        self.sheet_name = "Ingresos"
        self.df_existing = pd.read_excel(self.file_path, sheet_name=self.sheet_name)
        self.df_combined = pd.concat([self.df_existing, self.df_new], ignore_index=True)
        self.df_combined.to_excel(self.file_path, sheet_name=self.sheet_name, index=False)

    def open_word_file(self):
        # Get active criteria combination from dropdown vars
        val1 = self.combo1_var.get().strip()
        val2 = self.combo2_var.get().strip()
        val3 = self.combo3_var.get().strip()
        # Look up the selected combination
        search_key = (val1, val2, val3)
        file_path = file_mapping.get(search_key)
        self.doc = Document(file_path)
        self.file_name = os.path.basename(file_path)

        if not file_path:
            messagebox.showwarning("Error", f"No existe ruta registrada en:\n{search_key}")
            return

        if not os.path.exists(file_path):
            messagebox.showerror("Error", f"File path does not exist on this machine:\n{file_path}")
            return

        try:
            # Check operating system to fire correct platform open call
            if sys.platform == "win32":
                os.startfile(file_path)
            elif sys.platform == "darwin":  # macOS
                subprocess.run(["open", file_path], check=True)
            else:  # Linux/Unix
                subprocess.run(["xdg-open", file_path], check=True)
        except PackageNotFoundError:
            messagebox.showwarning(
            "File Error",
            f"The package was not found or is invalid:\n{file_path}\n\n"
            f"Please check if the file exists or is corrupted."
            )
        except Exception as e:
            messagebox.showerror("System Error", f"Could not launch file. Engine error:\n{str(e)}")
        
        

    def save_word_document(self):
    
        if not self.doc:
            messagebox.showwarning("Warning", 
            "Abra un documento con la aplicación")
            return
        # Get selected values from the 3 comboboxes
        val_pa = self.ingresa_paciente.get()
        val1 = self.combo1_var.get().strip()
        val2 = self.combo2_var.get().strip()
        val3 = self.combo3_var.get().strip()
        val4 = self.combo4_var.get().strip()
        
        selected_key = (val1, val2, val3,val4)
        Key_Ncode = Estudio_ID.get(selected_key)
        if Key_Ncode is None:
        # Prevent the crash by assigning a fallback code or alerting the user
            print(f"⚠️ Warning: Selección {selected_key} no encontrada en diccionario")
            Ncode = "CODIGO_NO_ENCONTRADO" 
            messagebox.showwarning("Error de Código", f"No se encontró un código para:\n{selected_key}")
        else:
        # Only iterate and join if the key was actually found
            Ncode = "".join(map(str, Key_Ncode))

        # Check if all comboboxes have a selection
        if not val_pa or not val1 or not val2 or not val3 or not val4:
            messagebox.showerror("Error", "Elija un valor de todas las listas")
            return
        
        # Create a dynamic filename based on selections

        filename = f"{val_pa}_{Ncode}.docx"
        current_date = dt.datetime.now().strftime("%d/%m/%Y")

        new_filename = filename
        #run = p.add_run()

        save_dir = r"C:\Users\USUARIO\Documents\DR. JOSAFAT\SUMA DE ESTUDIOS"
        if save_dir:

            base_name, extension = os.path.splitext(new_filename)
            save_path = os.path.join(save_dir, new_filename)
            counter = 1

            while os.path.exists(save_path):
                    # Creates a new name like "filename (1).docx", "filename (2).docx"
                    unique_filename = f"{base_name} ({counter}){extension}"
                    save_path = os.path.join(save_dir, unique_filename)
                    counter += 1

            try:
                # Save the file
                
                #cambria 12
                p = self.doc.paragraphs[0].insert_paragraph_before()
                self.doc.paragraphs[1].insert_paragraph_before(f"FECHA: {current_date}")
                 
                run = p.add_run(f"NOMBRE: {val_pa}")
                
                run.font.name = "Cambria"
                run.font.size = Pt(12)
                run.font.color.rgb = RGBColor(0, 0, 0)
                #self.doc.add_paragraph(f"Subcategory: {val3}")
                #run.font.size = Pt(12) 
                self.doc.save(save_path)
                final_name = os.path.basename(save_path)
                messagebox.showinfo("Exito", f"Archivo guardado como:\n{final_name}")
            except Exception as e:
                messagebox.showerror("Error al guardar", f"Ocurrio un error: {e}")

class ButtonForm(tk.Frame):
    def __init__(self, parent, target_instance,calendar_instance,**kwargs):
        super().__init__(parent,**kwargs)

        self.target = target_instance
        self.calendar = calendar_instance

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        # Button to open Word File
        self.Open_Wfile_btn = tk.Button(self,width=20,font = ('Arial',12, 'bold'), text="Abrir Machote",highlightbackground = 'gray16', command=self.target.open_word_file)
        self.Open_Wfile_btn.grid(row=0, column=0,sticky='w', padx=5, pady=5)
        # Save Word file with patient data
        self.save_Word_button = tk.Button(self,font = ('Arial',12, 'bold'), text="Guardar con nombre del paciente y estudio",wraplength=150, command=self.target.save_word_document, bg="green", highlightbackground = 'gray16', fg="black")
        self.save_Word_button.grid(row=1, column=0,sticky='w', padx=5, pady=5)  
        # Button to add data to Microsoft excel
        #self.agregar_btn = tk.Button(self, width=20, font = ('Arial',12, 'bold'), text='Agregar paciente', bg='#dc143c', highlightbackground = 'gray16',bd=5,command=self.ejecutar_agregar) #lambda:[self.ejecutar_agregar,self.target.guardar_datos,]
        self.agregar_btn = tk.Button(self, width=20, font = ('Arial',12, 'bold'), text='Agregar paciente', bg='#dc143c', highlightbackground = 'gray16',bd=5,command=lambda:[self.ejecutar_agregar(),self.target.guardar_datos(),]) 
        self.agregar_btn.grid (row=0, column=0,sticky='w', padx=(250,0), pady=5)
        #archivo = Label(frame2, text ='Ingrese Nombre del archivo', width=25, bg='gray16',font = ('Arial',12, 'bold'), fg='white')
        #archivo.grid(column=0, row=0, pady=10, padx= 10)
        #self.guardar_excel_btn = tk.Button(self, width=20, font = ('Arial',12, 'bold'), text='Guardar', bg='green2', highlightbackground = 'gray16',bd=5, command = self.target.guardar_datos)
        #self.guardar_excel_btn.grid(row=0, column=3,sticky=tk.W, padx=5, pady=10)

         

    def ejecutar_agregar(self):
        # Extract the text string right before execution
        fecha_seleccionada = self.calendar.ingresa_Fecha.cget("text")
        # Pass it dynamically to the EntryForm function
        self.target.agregar_datos(fecha_seleccionada)



        
if __name__ == "__main__":

    main()


