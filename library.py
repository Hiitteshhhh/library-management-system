import pandas as pd

excel = pd.ExcelFile("library.xlsx")

for sheet in excel.sheet_names:
    df = pd.read_excel(excel, sheet_name=sheet)
    df.to_csv(sheet + ".csv", index=False)

print("All sheets converted")

file = "technical coding 2Library Management 1.xlsx"

# ---------------- LOGIN ----------------

username = "admin"
password = "1234"

u = input("Enter Username: ")
p = input("Enter Password: ")

if u == username and p == password:

    print("Login Successful")

    while True:

        print("\n------ LIBRARY SYSTEM ------")
        print("1. View Books")
        print("2. Add Book")
        print("3. Search Book")
        print("4. Issue Book")
        print("5. Return Book")
        print("6. View Users")
        print("7. Add User")
        print("8. Reports")
        print("9. Exit")

        choice = input("Enter Choice: ")

# ---------------- VIEW BOOKS ----------------

        if choice == "1":

            data = pd.read_excel(file, sheet_name="Master List of Books")
            print("\nBooks Available")
            print(data)

# ---------------- ADD BOOK ----------------

        elif choice == "2":

            name = input("Enter Book Name: ")
            author = input("Enter Author Name: ")

            data = pd.read_excel(file, sheet_name="Master List of Books")

            new_row = {
                "Book Name": name,
                "Author": author
            }

            data = pd.concat([data, pd.DataFrame([new_row])], ignore_index=True)

            with pd.ExcelWriter(file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                data.to_excel(writer, sheet_name="Master List of Books", index=False)

            print("Book Added Successfully")

# ---------------- SEARCH BOOK ----------------

        elif choice == "3":

            book = input("Enter Book Name: ")

            data = pd.read_excel(file, sheet_name="Master List of Books")

            result = data[data["Book Name"].astype(str).str.contains(book, case=False)]

            print("Search Result")
            print(result)

# ---------------- ISSUE BOOK ----------------

        elif choice == "4":

            user = input("Enter User Name: ")
            book = input("Enter Book Name: ")

            data = pd.read_excel(file, sheet_name="Book Issue")

            new_row = {
                "User": user,
                "Book": book
            }

            data = pd.concat([data, pd.DataFrame([new_row])], ignore_index=True)

            with pd.ExcelWriter(file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                data.to_excel(writer, sheet_name="Book Issue", index=False)

            print("Book Issued Successfully")

# ---------------- RETURN BOOK ----------------

        elif choice == "5":

            user = input("Enter User Name: ")
            book = input("Enter Book Name: ")

            data = pd.read_excel(file, sheet_name="Return Book")

            new_row = {
                "User": user,
                "Book": book
            }

            data = pd.concat([data, pd.DataFrame([new_row])], ignore_index=True)

            with pd.ExcelWriter(file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                data.to_excel(writer, sheet_name="Return Book", index=False)

            print("Book Returned Successfully")

# ---------------- VIEW USERS ----------------

        elif choice == "6":

            data = pd.read_excel(file, sheet_name="User Management")
            print("User List")
            print(data)

# ---------------- ADD USER ----------------

        elif choice == "7":

            name = input("Enter User Name: ")
            email = input("Enter Email: ")

            data = pd.read_excel(file, sheet_name="User Management")

            new_row = {
                "User Name": name,
                "Email": email
            }

            data = pd.concat([data, pd.DataFrame([new_row])], ignore_index=True)

            with pd.ExcelWriter(file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                data.to_excel(writer, sheet_name="User Management", index=False)

            print("User Added Successfully")

# ---------------- REPORT ----------------

        elif choice == "8":

            data = pd.read_excel(file, sheet_name="Reports ")
            print("Library Report")
            print(data)

# ---------------- EXIT ----------------

        elif choice == "9":

            print("Logout Successful")
            break

        else:
            print("Invalid Choice")

else:
    print("Invalid Username or Password")
