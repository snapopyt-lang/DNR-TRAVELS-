
from flask import Flask, render_template, request, send_file
import os
import csv
import io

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
        with open("dnr_bookings.txt", "r") as file:
            for line in file:
                data = line.strip().split("|")

                if len(data) == 7:
                    bookings.append(data)


# Save Booking Data
def save_data():
    with open("dnr_bookings.txt", "w") as file:
        for data in bookings:
            file.write("|".join(data) + "\n")


# Generate PNR
def get_pnr():
    number = 1001

    if os.path.exists("dnr_pnr.txt"):
        with open("dnr_pnr.txt", "r") as file:
            number = int(file.read())

    elif len(bookings) > 0:
        for data in bookings:
            if int(data[0]) >= number:
                number = int(data[0]) + 1

    return number


# Save Next PNR
def save_pnr(number):
    with open("dnr_pnr.txt", "w") as file:
        file.write(str(number))


# Create Excel CSV File
def export_excel():
    output = io.StringIO()
    writer = csv.writer(output)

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

    file_data = io.BytesIO(
        output.getvalue().encode("utf-8-sig")
    )

    file_data.seek(0)

    return send_file(
        file_data,
        mimetype="text/csv",
        as_attachment=True,
        download_name="DNR_Bookings.csv"
    )


# Load Data When Website Starts
load_data()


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
                message = "Ticket cancelled successfully."

            else:
                message = "PNR not found."

        # Download Excel
        elif action == "excel":

            return export_excel()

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

    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=False
    )
