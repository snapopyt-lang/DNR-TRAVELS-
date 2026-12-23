
from flask import Flask, render_template, request
import os
import csv

app = Flask(__name__)

# Bus Stops
stops = [
    "Chandrapur",
    "Bhadravati",
    "Warora",
    "Dongargaon",
    "Jamtha",
    "Wainganga",
    "Chhatrapati Square",
    "Nagpur City",
    "Ajni"
]

# Fare List
prices = [0, 50, 100, 150, 200, 250, 300, 330, 350]

# Booking List
bookings = []


# Load Previous Bookings
def load_data():
    bookings.clear()

    if os.path.exists("dnr_bookings.txt"):
        file = open("dnr_bookings.txt", "r")

        for line in file:
            data = line.strip().split("|")

            if len(data) == 7:
                bookings.append(data)

        file.close()


# Save Booking Data
def save_data():
    file = open("dnr_bookings.txt", "w")

    for data in bookings:
        file.write("|".join(data) + "\n")

    file.close()


# Generate PNR
def get_pnr():
    number = 1001

    if os.path.exists("dnr_pnr.txt"):
        file = open("dnr_pnr.txt", "r")
        number = int(file.read())
        file.close()

    elif len(bookings) > 0:
        for data in bookings:
            if int(data[0]) >= number:
                number = int(data[0]) + 1

    return number


# Save Next PNR
def save_pnr(number):
    file = open("dnr_pnr.txt", "w")
    file.write(str(number))
    file.close()


# Export Data to Excel
def export_excel():
    file = open("DNR_Bookings.csv", "w", newline="")
    writer = csv.writer(file)

    writer.writerow([
        "PNR",
        "Passenger Name",
        "Age",
        "From",
        "To",
        "Fare",
        "Payment"
    ])

    for data in bookings:
        writer.writerow(data)

    file.close()


# Website Home Page
@app.route("/", methods=["GET", "POST"])
def home():

    message = ""
    result = []
    show_all = False

    if request.method == "POST":

        action = request.form.get("action")

        # Book Ticket
        if action == "book":

            name = request.form.get("name", "").strip()
            age = request.form.get("age", "")
            start = int(request.form.get("start"))
            end = int(request.form.get("end"))
            payment = request.form.get("payment")

            if name == "" or age == "":
                message = "Please enter passenger details."

            elif not age.isdigit() or int(age) < 1 or int(age) > 120:
                message = "Please enter a valid age."

            elif start < 0 or end >= len(stops) or start >= end:
                message = "Please select a valid route."

            else:

                fare = prices[end] - prices[start]
                pnr = get_pnr()

                data = [
                    str(pnr),
                    name.replace("|", " "),
                    age,
                    stops[start],
                    stops[end],
                    str(fare),
                    payment
                ]

                bookings.append(data)

                save_data()
                save_pnr(pnr + 1)
                export_excel()

                result = data
                message = "Ticket booked successfully!"

        # Search Ticket
        elif action == "search":

            pnr = request.form.get("pnr", "")

            for data in bookings:

                if data[0] == pnr:
                    result = data
                    message = "Ticket found!"
                    break

            if result == []:
                message = "PNR not found."

        # Show All PNR
        elif action == "all":

            show_all = True

            if len(bookings) == 0:
                message = "No bookings available."

        # Cancel Ticket
        elif action == "cancel":

            pnr = request.form.get("pnr", "")
            found = False

            for data in bookings:

                if data[0] == pnr:
                    bookings.remove(data)
                    found = True
                    break

            if found:
                save_data()
                export_excel()
                message = "Ticket cancelled successfully."

            else:
                message = "PNR not found."

        # Update Excel
        elif action == "excel":

            export_excel()
            message = "Excel records updated successfully."

    return render_template(
        "index.html",
        stops=stops,
        bookings=bookings,
        result=result,
        message=message,
        show_all=show_all
    )


# Start Website
if __name__ == "__main__":

    load_data()
    export_excel()

    app.run(
    host="0.0.0.0",
    port=int(os.environ.get("PORT", 5000)),
    debug=False
)

    
