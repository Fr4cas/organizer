

# --------------------------------------------------
# Configuration
# --------------------------------------------------

MENU_OPTIONS = {
    "1": "Run dropdown extraction",
    "Q": "Quit",
}


# --------------------------------------------------
# 1. Console display
# --------------------------------------------------

def print_menu():

    print("\nDROPDOWN EXTRACTION")

    for key, label in MENU_OPTIONS.items():
        print(f"[{key}] {label}")


# --------------------------------------------------
# 2. Interactive loop
# --------------------------------------------------

def run_menu():

    while True:

        print_menu()

        choice = input("\nEnter a choice: ").strip().upper()

        if choice == "Q":
            return

        if choice == "1":
            print("Dropdown extraction is not implemented yet.")

        else:
            print("Invalid choice.")
