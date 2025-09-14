from tkinter import messagebox
from tkinter.messagebox import askyesno
import pandas as pd
from pandastable import Table, TableModel, config
from tkinter.ttk import *
from tkinter import *
from tkscrolledframe import ScrolledFrame
from tkinter import filedialog as fd
from PIL import Image, ImageTk
import xlrd
from openpyxl import load_workbook

# Excel Data pulling portion
omyxl = pd.read_excel('DATABASE.xlsx')
xl = pd.ExcelFile('DATABASE.xlsx')
oxlsheetnames = xl.sheet_names  # Getting all sheet name of a specific excel file
osheetno = len(oxlsheetnames)


def get_all_column(sheet_n):
    over_1 = pd.read_excel('DATABASE.xlsx', sheet_name=sheet_n)
    ocol = over_1.columns.tolist()
    return ocol


def get_unique_column_value(sh_name, col_name):
    over_a = pd.read_excel('DATABASE.xlsx', sheet_name=sh_name)
    over_b = over_a[col_name].unique()
    ocol_b = over_b.tolist()
    return ocol_b


#########################################################################

# GUI portion
root = Tk()
root.title("E-Configure")
root.geometry("1600x900")
root.resizable(False, False)

# Assiging frame for different portion of the GUI
header_frame = Frame(root, height=80)
header_frame.pack(side=TOP, fill=X)

button_frame = Frame(root, width=300, bg='#CCCCCC')
button_frame.pack(side=LEFT, fill=Y, pady=5, padx=5, ipadx=5)

data_frame = Frame(root, height=200)
data_frame.pack(side=TOP, fill=X, padx=5, pady=5)

table_frame = Frame(root, width=1000, height=350, bg='#A9A9A9')
table_frame.pack(side=TOP, fill=X, padx=5)

footer_frame = Frame(root, height=350, bg='#A9A9A9')
footer_frame.pack(side=TOP, fill=X, padx=5, pady=5)

# Image and logo
image = Image.open('epac.png')
img = image.resize((300, 45))

my_image = ImageTk.PhotoImage(img)

img_lbl_1 = Label(header_frame, image=my_image)
img_lbl_1.pack(side=RIGHT, padx=10, pady=10)

# Creating label
lbl_1 = Label(button_frame, text="Select Item:", bg='#CCCCCC', font=('arial', 10, 'bold'))
lbl_1.place(x=5, y=5)

lbl_2 = Label(button_frame, text="Item Found:", bg='#CCCCCC', font=('arial', 10, 'bold'))
lbl_2.place(x=5, y=55)

lbl_3 = Label(button_frame, text="DESCRIPTION:", bg='#CDCDCD', font=('arial', 10, 'bold'))
lbl_3.place(x=5, y=325)

lbl_4 = Label(button_frame, text="ITEM QTY:", bg='#CCCCCC', font=('arial', 10, 'bold'))
lbl_4.place(x=175, y=325)

lbl_5 = Label(button_frame, text="©AH-Opu(since 2019)", bg='#CCCCCC', font=('arial', 9))
lbl_5.place(x=5, y=795)

lbl_6 = Label(header_frame, text="SWITCHGEAR E-CONFIGURE TOOL", font=('arial', 20, 'bold', 'italic'), fg='red')
lbl_6.pack(side=LEFT, padx=10)

lbl_7 = Label(data_frame, text='ACTIVE STHEET WINDOW', font=('Arial', 11, 'bold', 'underline'))
lbl_7.pack(fill='x', side=BOTTOM)

# Entry box for found item and message
entry_1 = Entry(button_frame, width=9, justify=CENTER)
entry_1.place(x=86, y=57)

#  Entry box for column count to be added in description
entry_2 = Entry(button_frame, width=6, justify=CENTER)
entry_2.insert(0, '6')
entry_2.place(x=105, y=327)

# Entry box for Item Qty
entry_3 = Entry(button_frame, width=7, justify=CENTER)
entry_3.insert(0, '1')
entry_3.place(x=249, y=327)

# Creating sheet selecting combobox
combo_1 = Combobox(button_frame)
combo_1.place(x=5, y=25)
combo_1['values'] = oxlsheetnames

# Creting a scrollable frame for active sheet
sf = ScrolledFrame(data_frame, height=200, width=1300)
sf.pack()
inner_frame = sf.display_widget(Frame)
sf.bind_scroll_wheel(data_frame)

listbox_list = []
lbl_list = []
current_sheet_columns = []


# Creating ScrollBox
def Select_Item():
    # Getting current sheet from the combobox and getting all column of the selcted sheet
    check_box.set(0)
    current_sheet_columns.clear()
    current_sheet = combo_1.get()
    temp_list = get_all_column(current_sheet)
    for i in range(len(temp_list)):
        current_sheet_columns.append(temp_list[i])

    ln = len(temp_list)

    lbl_list.clear()
    listbox_list.clear()
    # clearing the all previous widgets in inner_frame
    for widget in inner_frame.winfo_children():
        widget.destroy()
    # Selecting listbox and Column level using for loop in the inner frame
    for i in range(ln):
        list_var = get_unique_column_value(current_sheet, temp_list[i])
        list_var_2 = StringVar(value=list_var)

        lbl = Label(inner_frame, text=temp_list[i], font=('Arial Bold', 11), borderwidth=1, relief="solid")
        lbl.grid(row=0, column=i, padx=5)
        lbl_list.append(temp_list[i])

        my_list = Listbox(inner_frame, listvariable=list_var_2, width=30, exportselection=False, selectmode=MULTIPLE)
        my_list.grid(row=1, column=i, padx=5)
        listbox_list.append(my_list)


def Add_New_Item_database():
    new_pop = Tk()
    new_pop.title("ADD NEW ITEM")
    new_pop.geometry("1400x200")
    new_pop.resizable(False, False)

    n_data_frame = Frame(new_pop, width=1100)
    n_data_frame.pack(fill=Y, side=RIGHT)

    n_button_frame = Frame(new_pop, width=200)
    n_button_frame.pack(fill=Y, side=LEFT)

    lbl_n1 = Label(n_button_frame, text="SELECT ITEM:")
    lbl_n1.grid(row=0, column=0, sticky=W)

    combo_n = Combobox(n_button_frame)
    combo_n.grid(row=1, column=0, sticky=W, padx=5)
    combo_n['values'] = oxlsheetnames

    kf = ScrolledFrame(n_data_frame, height=200, width=1100)
    kf.pack()
    in_frame = kf.display_widget(Frame)
    sf.bind_scroll_wheel(n_data_frame)

    nw_lbl_list = []
    nw_combo_list = []
    nw_my_df = []

    def Select_new():
        nw_my_df.clear()
        nw_lbl_list.clear()
        listbox_list.clear()

        for widget in in_frame.winfo_children():
            widget.destroy()

        nw_df = pd.read_excel('DATABASE.xlsx', sheet_name=combo_n.get())
        nw_my_df.append(nw_df)

        current_sheet = combo_n.get()
        temp_list = get_all_column(current_sheet)
        ln = len(temp_list)

        for i in range(ln):
            lbl = Label(in_frame, text=temp_list[i], font=('Arial Bold', 11), borderwidth=1, relief="solid")
            lbl.grid(row=0, column=i, padx=5, pady=5)
            nw_lbl_list.append(temp_list[i])

            list_var = get_unique_column_value(current_sheet, temp_list[i])
            new_item_combo = Combobox(in_frame, width=27, height=10)
            new_item_combo.grid(row=1, column=i, padx=5)
            new_item_combo['values'] = list_var
            nw_combo_list.append(new_item_combo)

    btn_n1 = Button(n_button_frame, text='SELECT', command=Select_new)
    btn_n1.grid(row=1, column=1, sticky=W, padx=5)

    def Add_func():
        nw_combo_val = []
        for i in range(len(nw_lbl_list)):
            nw_combo_val.append(nw_combo_list[i].get())
        nw_my_df[0].loc[len(nw_my_df[0])] = nw_combo_val
        table = Table(table_frame, dataframe=nw_my_df[0], index=False)
        table.show()

        with pd.ExcelWriter("DATABASE.xlsx", mode="a", engine="openpyxl", if_sheet_exists="replace") as writer:
            nw_my_df[0].to_excel(writer, sheet_name=combo_n.get(), index=False)
            print(nw_my_df[0])

        messagebox.showinfo("showinfo", "New Item Added to Database")

    def Repeatablity_Check():
        database_model = get_unique_column_value(combo_n.get(), 'MODEL')
        database_article_no = get_unique_column_value(combo_n.get(), 'Article_No')
        cur_model = nw_combo_list[1].get()
        cur_article_no = nw_combo_list[2].get()

        for i in range(len(database_model)):
            if database_model[i] == cur_model:
                messagebox.showwarning("Warning", "Model Name Repeated")
        for j in range(len(database_article_no)):
            if database_article_no[j] == cur_article_no:
                messagebox.showwarning("Warning", "Article No Name Repeated")

    btn_n2 = Button(n_button_frame, text='ADD Item', command=Add_func, width=15)
    btn_n2.grid(row=3, column=0, sticky=W, padx=5, pady=5)

    btn_n3 = Button(n_button_frame, text='Repeatablity Check', command=Repeatablity_Check, width=15)
    btn_n3.grid(row=2, column=0, sticky=W, padx=5, pady=5)

    new_pop.attributes('-topmost', True)
    new_pop.mainloop()


selected_col = []
selected_itm = []
my_table = []
my_df = []


def Filter():
    selected_itm.clear()
    selected_col.clear()
    my_table.clear()
    my_df.clear()
    multi_enable = False

    for widget in table_frame.winfo_children():
        widget.destroy()
        widget.update()

    for i in range(len(lbl_list)):

        if (listbox_list[i].curselection()) == ():
            continue
        elif (len(listbox_list[i].curselection())) > 1:
            mg = StringVar()
            mg.set('Multi !!')
            entry_1.config(textvariable=mg, foreground="red")
            multi_enable = True
            break
        elif (len(listbox_list[i].curselection())) == 1:
            itm = listbox_list[i].get(listbox_list[i].curselection())
            selected_col.append(lbl_list[i])
            selected_itm.append(itm)

    if not multi_enable:

        total_string = ''
        for j in range(len(selected_itm)):
            my_string = selected_col[j] + "==" + '"' + selected_itm[j] + '"'
            total_string += my_string
            if j == (len(selected_itm) - 1):
                break
            total_string += " & "

        if total_string:
            df = pd.read_excel('DATABASE.xlsx', sheet_name=combo_1.get())
            df = df.query(total_string)
            entry_1.config(textvariable=IntVar(value=len(df.index)), foreground="Blue")
            my_df.append(df)
            if df.empty:
                mgs = StringVar()
                mgs.set('No Item!')
                entry_1.config(textvariable=mgs, foreground="red")
        else:
            df = pd.read_excel('DATABASE.xlsx', sheet_name=combo_1.get())
            entry_1.config(textvariable=IntVar(value=len(df.index)), foreground="Blue")
            my_df.append(df)

        table = Table(table_frame, dataframe=df, maxcellwidth=700)
        table.adjustColumnWidths(limit=30)
        table.show()
        my_table.append(table)


final_df_lst = []


def Export_to_excel():
    filetypes = (('excel file', '*.xlsx'), ('All files', '*.*'))

    filename = fd.askopenfilename(title='Open a file', initialdir='/', filetypes=filetypes)

    writer = pd.ExcelWriter(filename, mode="a", engine="openpyxl", if_sheet_exists="overlay")
    final_df_lst[0].to_excel(writer, index=True, sheet_name='Sheet1', startrow=writer.sheets['Sheet1'].max_row)
    writer.save()
    messagebox.showinfo(title=NONE, message='BOQ exported to selected Excel file')


def Add_item_to_boq():
    for widget in footer_frame.winfo_children():
        widget.destroy()
        widget.update()

    custom_bq_col = []
    for i in custom_bq_list.curselection():
        custom_bq_col.append(custom_bq_list.get(i))

    final_df = pd.DataFrame(columns=['DESCRIPTION', 'MODEL', 'ARTICLE NO', 'QTY'])
    final_df_lst.append(final_df)

    lbl = Label(footer_frame, text="CREATED BOQ", font=('Arial', 11, 'bold', 'underline'), bg='#A9A9A9')
    lbl.pack()

    row = my_table[0].getSelectedRow()
    des_str = ''

    if check_box.get() == 1:
        rww = []
        for x in range(len(custom_bq_col)):
            rww.append(my_df[0].iloc[row][custom_bq_col[x]])
        cl = custom_bq_col
        for i in range(0, len(cl)):
            des_str = des_str + str(cl[i]) + ':' + str(rww[i]) + ';'

    else:
        rw = my_df[0].iloc[row].tolist()
        cl = my_df[0].columns.tolist()
        val = int(entry_2.get())
        for i in range(3, val + 3):
            des_str = des_str + str(cl[i]) + ':' + str(rw[i]) + ';'

    final_df_lst[0].loc[len(final_df_lst[0]), 'DESCRIPTION'] = des_str
    final_df_lst[0].loc[len(final_df_lst[0]) - 1, 'MODEL'] = my_df[0].iloc[row, 1]
    final_df_lst[0].loc[len(final_df_lst[0]) - 1, 'ARTICLE NO'] = my_df[0].iloc[row, 2]
    final_df_lst[0].loc[len(final_df_lst[0]) - 1, 'QTY'] = int(entry_3.get())
    rw_list = []

    for j in range(len(final_df_lst[0])):
        var = final_df_lst[0].iloc[j].tolist()
        var.insert(0, j)
        rw_list.append(var)

    style = Style()
    style.theme_use("default")
    style.map("Treeview")

    columns = ('C1', 'C2', 'C3', 'C4', 'C5')
    tree = Treeview(footer_frame, columns=columns, show='headings')
    tree.pack(side=LEFT, fill=X, expand=True)

    scrollbar = Scrollbar(footer_frame, orient=VERTICAL, command=tree.yview, width=20)
    tree.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side=RIGHT, fill=Y)

    tree.column('C1', width=50, stretch=False)
    tree.column('C3', width=150, stretch=False)
    tree.column('C4', width=150, stretch=False)
    tree.column('C5', width=50, stretch=False)

    tree.heading('C1', text='SN')
    tree.heading('C2', text='Description')
    tree.heading('C3', text='Model')
    tree.heading('C4', text='Article No')
    tree.heading('C5', text='Qty')

    def DeleteItem():
        item = tree.selection()[0]
        idx = tree.index(item)
        final_df_lst[0].drop(final_df_lst[0].index[idx], inplace=True)
        final_df_lst[0].reset_index(drop=True, inplace=True)
        tree.delete(item)

    bt = Button(button_frame, text="DELETE BOQ ITM", command=DeleteItem)
    bt.place(x=80, y=720)

    for tpl in rw_list:
        tree.insert('', 'end', values=tpl)


def Clear_boq():
    answer = askyesno(title='confirmation', message='Are you sure that you want to Clear?')

    if answer:
        for widget in footer_frame.winfo_children():
            widget.destroy()
            widget.update()

        final_df_lst.clear()


custom_bq_list = Listbox(button_frame, width=30, exportselection=False, selectmode=MULTIPLE)


def Custom_Des():
    for i in range(len(current_sheet_columns)):
        custom_bq_list.insert(i, current_sheet_columns[i])
    if check_box.get() == 1:
        custom_bq_list.place(x=50, y=510)

    elif check_box.get() == 0:
        custom_bq_list.place_forget()
        custom_bq_list.delete(0, END)


# def Add_Custom_BOQ():


# Button
btn_1 = Button(button_frame, text='SELECT', command=Select_Item, width=20)
btn_1.place(x=155, y=22)

btn_2 = Button(button_frame, text='FILTER', command=Filter, width=20)
btn_2.place(x=155, y=52)

btn_3 = Button(button_frame, text='ADD ITEM TO BOQ', width=19, command=Add_item_to_boq)
btn_3.place(x=159, y=355)

btn_4 = Button(button_frame, text='CLEAR BOQ', width=19, command=Clear_boq)
btn_4.place(x=5, y=355)

btn_5 = Button(button_frame, text='ADD NEW ITEM DATABASE', command=Add_New_Item_database)
btn_5.place(x=70, y=110)

btn_6 = Button(button_frame, text='EXPORT BOQ TO EXCEL', command=Export_to_excel)
btn_6.place(x=80, y=420)

check_box = IntVar()
check_btn_1 = Checkbutton(button_frame, text="Custom Description",
                          variable=check_box, onvalue=1, offvalue=0, command=Custom_Des)
check_btn_1.place(x=80, y=470)


def on_closing():
    if messagebox.askokcancel("Quit", "Did you save the BOQ?"):
        root.destroy()


root.protocol("WM_DELETE_WINDOW", on_closing)

root.mainloop()
