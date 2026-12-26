import pandas as pd
print(pd.__version__)

# Loading Excel File into file object #
excel_data= r"C:/Users/rupal/Downloads/SaaS Product Analytics Dataset.xlsx"

# Loading sheets into individual objects #
print("--------------------Loading Sheets into object --------------------------")
customer=pd.read_excel(excel_data,sheet_name="Customers")
subscription=pd.read_excel(excel_data,sheet_name="Subscriptions")
usage=pd.read_excel(excel_data,sheet_name="Product_Usage")
ticket=pd.read_excel(excel_data,sheet_name="Support_Tickets")

#Checking null values #
print("--------------------Checking null values --------------------------")
print(customer.isnull().sum())
print(subscription.isnull().sum())
print(usage.isnull().sum())
print(ticket.isnull().sum())

#Chcking for duplicates #
print("--------------------Checking and Removing Duplicates --------------------------")
customer=customer.drop_duplicates()
subscription=subscription.drop_duplicates()
usage=usage.drop_duplicates()
ticket=ticket.drop_duplicates()

print(customer.duplicated().sum())
print(subscription.duplicated().sum())
print(usage.duplicated().sum())
print(ticket.duplicated().sum())

#checking datatypes #
print("--------------------Checking Datatypes --------------------------")
print(customer.dtypes)
print(subscription.dtypes)
print(usage.dtypes)
print(ticket.dtypes)

#Checking Data Qualities
print("--------------------Checking DataQualities --------------------------")
print(subscription["Status"].value_counts()) ;  '''Active - 60   Cancelled - 20'''
print(ticket["Ticket_Status"].value_counts()) ; '''Closed-105 Open-25'''
print(subscription["Monthly_Fee_INR"].value_counts()) ;'''4999 - 35 ,1999 - 31, 9999 -  14'''

# Extracting Date only from date and time column
customer["Signup_Date"]=pd.to_datetime(customer["Signup_Date"]).dt.date
subscription["Start_Date"]=pd.to_datetime(subscription["Start_Date"]).dt.date
subscription["End_Date"]=pd.to_datetime(subscription["End_Date"]).dt.date
usage["Usage_Date"]=pd.to_datetime(usage["Usage_Date"]).dt.date
ticket["Opened_Date"]=pd.to_datetime(ticket["Opened_Date"]).dt.date
ticket["Closed_Date"]=pd.to_datetime(ticket["Closed_Date"]).dt.date

with pd.ExcelWriter("D:/DataAnalyst/Cleaned_SaaS_Data.xlsx", engine="openpyxl") as writer:

    customer.to_excel(writer, sheet_name="Customers", index=False)

    subscription.to_excel(writer, sheet_name="Subscriptions", index=False)

    usage.to_excel(writer, sheet_name="Product_Usage", index=False)

    ticket.to_excel(writer, sheet_name="Support_Tickets", index=False)

print("Cleaned data saved successfully!")